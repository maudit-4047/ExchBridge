"""
Live on-premises Exchange inventory synchronization scoped strictly to configured OUs
or an existing allow-list CSV (never pulling unrelated OUs across the forest).
Uses .env credentials (ONPREM_EWS_SERVER, ONPREM_ADMIN_USER, ONPREM_ADMIN_PASSWORD,
SOURCE_MAILBOX_OUS) via Exchange Remote PowerShell first, with EWS/ADSI fallback.
"""

import csv
import json
import os
import re
import subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse

from config import BASE_DIR, Config

Account = None
DELEGATE = None
IMPERSONATION = None
OnPremExchangeAuth = None


def _ensure_ews_deps():
    """Lazily loads exchangelib and OnPremExchangeAuth only when EWS operations run."""
    global Account, DELEGATE, IMPERSONATION, OnPremExchangeAuth
    if Account is None or DELEGATE is None or IMPERSONATION is None:
        try:
            from exchangelib import Account as _Account, DELEGATE as _DELEGATE, IMPERSONATION as _IMPERSONATION
            if Account is None:
                Account = _Account
            DELEGATE = _DELEGATE
            IMPERSONATION = _IMPERSONATION
        except ImportError:
            if Account is None:
                raise
            DELEGATE = DELEGATE or "delegate"
            IMPERSONATION = IMPERSONATION or "impersonation"
    if OnPremExchangeAuth is None:
        from auth.onprem_auth import OnPremExchangeAuth as _OnPremAuth
        OnPremExchangeAuth = _OnPremAuth

_START_MARKER = "__INV_JSON_START__"
_END_MARKER = "__INV_JSON_END__"
_EWS_SKIP_FOLDER_NAMES = frozenset({
    "recoverable items",
    "deletions",
    "purges",
    "versions",
    "audits",
    "sync issues",
    "conflicts",
    "local failures",
    "server failures",
    "finder",
    "common views",
    "schedule",
    "shortcuts",
    "views",
    "conversation action settings",
    "quick step settings",
    "recipient cache",
})


def parse_ou_list(raw: str) -> list[str]:
    """
    Parses SOURCE_MAILBOX_OUS while preserving internal commas in LDAP DistinguishedNames
    (e.g. 'OU=Staff,DC=contoso,DC=com;OU=Workshop,DC=contoso,DC=com').
    """
    txt = (raw or "").strip()
    if not txt:
        return []
    if ";" in txt or "\n" in txt or "|" in txt:
        parts = re.split(r"[;\n|]+", txt)
    elif "=" in txt:
        # Single LDAP DistinguishedName like 'OU=Staff,DC=contoso,DC=com'
        parts = [txt]
    else:
        parts = txt.split(",")
    out = []
    seen = set()
    for p in parts:
        cleaned = p.strip().strip('"').strip("'")
        if cleaned and cleaned.lower() not in seen:
            seen.add(cleaned.lower())
            out.append(cleaned)
    return out


def resolve_exchange_host(server_val: str) -> str:
    """Extracts bare Exchange server hostname/FQDN from either host or full EWS URL."""
    s = (server_val or "").strip()
    if not s:
        return ""
    if "://" in s:
        parsed = urlparse(s)
        return (parsed.hostname or "").strip()
    return s.split("/", 1)[0].split(":", 1)[0].strip()


def format_bytes_human(num_bytes: int) -> str:
    """Formats raw byte count cleanly to match source_inventory.csv display values."""
    val = max(0, int(num_bytes or 0))
    if val >= 1024 ** 3:
        return f"{val / (1024 ** 3):.2f} GB"
    if val >= 1024 ** 2:
        return f"{val / (1024 ** 2):.2f} MB"
    if val >= 1024:
        return f"{val / 1024:.2f} KB"
    return f"{val} B"


def _parse_size_to_bytes_local(val: str) -> int:
    s = str(val or "").strip()
    if not s:
        return 0
    if s.isdigit():
        return int(s)
    parts = s.replace(",", "").split()
    try:
        num = float(parts[0])
    except Exception:
        return 0
    unit = parts[1].upper() if len(parts) > 1 else "B"
    scale = {"B": 1, "KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3, "TB": 1024 ** 4}.get(unit, 1)
    return int(num * scale)


def load_seed_rows(seed_paths: list[Path] = None) -> list[dict]:
    """Reads existing allow-list inventory rows as fallback scope & size metadata."""
    candidates = seed_paths or [
        BASE_DIR / "ad_inventory.csv",
        BASE_DIR / "source_inventory.csv",
        Path("C:/temp/OnPrem_Mailbox_Stats.csv"),
    ]
    for p in candidates:
        if not p or not p.exists():
            continue
        rows = []
        try:
            with open(p, mode="r", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                for r in reader:
                    email = (
                        r.get("Primary SMTP Address")
                        or r.get("PrimarySmtpAddress")
                        or r.get("Email")
                        or r.get("email")
                        or ""
                    ).strip()
                    if "@" not in email:
                        continue
                    rows.append({
                        "display_name": (r.get("Display Name") or r.get("DisplayName") or email.split("@")[0]).strip(),
                        "email": email,
                        "account_status": (r.get("Account Status") or r.get("AccountStatus") or "Active").strip() or "Active",
                        "item_count": int(str(r.get("Item Count") or r.get("ItemCount") or "0").replace(",", "").strip() or 0),
                        "size_bytes": _parse_size_to_bytes_local(r.get("Total Size") or r.get("TotalItemSize") or "0"),
                    })
            if rows:
                return rows
        except Exception:
            continue
    return []


def _ps_quote(val: str) -> str:
    return "'" + str(val or "").replace("'", "''") + "'"


def _build_remote_exo_powershell_script(ous: list[str], seed_emails: list[str], uris: list[str]) -> str:
    """Builds PowerShell script reading credentials from env vars (never argv) and scoping strictly to OUs or allow-list."""
    uri_arr = ", ".join(_ps_quote(u) for u in uris)
    ou_arr = ", ".join(_ps_quote(o) for o in ous)
    seed_arr = ", ".join(_ps_quote(e) for e in seed_emails)
    return f"""
$ErrorActionPreference = 'Stop'
$user = $env:ONPREM_PS_USER
$pwRaw = $env:ONPREM_PS_PASS
$env:ONPREM_PS_PASS = ''
if (-not $user -or -not $pwRaw) {{ throw 'Missing ONPREM_ADMIN_USER / ONPREM_ADMIN_PASSWORD in .env' }}
$sec = ConvertTo-SecureString $pwRaw -AsPlainText -Force
$cred = New-Object System.Management.Automation.PSCredential($user, $sec)

$uris = @({uri_arr})
$authModes = @('Negotiate', 'Kerberos', 'Basic')
$sess = $null
$opt = New-PSSessionOption -SkipCACheck -SkipCNCheck -SkipRevocationCheck
foreach ($u in $uris) {{
    foreach ($a in $authModes) {{
        try {{
            $sess = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri $u -Authentication $a -Credential $cred -SessionOption $opt -ErrorAction Stop
            if ($sess) {{ break }}
        }} catch {{
            $sess = $null
        }}
    }}
    if ($sess) {{ break }}
}}
if (-not $sess) {{ throw 'Could not open Remote Exchange PowerShell session to Exchange server.' }}

try {{
    Import-PSSession $sess -CommandName Get-Mailbox, Get-MailboxStatistics -AllowClobber | Out-Null
    $ous = @({ou_arr})
    $seeds = @({seed_arr})
    $mbxMap = @{{}}

    if ($ous.Count -gt 0) {{
        foreach ($ou in $ous) {{
            $found = Get-Mailbox -OrganizationalUnit $ou -RecipientTypeDetails UserMailbox,SharedMailbox -ResultSize Unlimited -ErrorAction Stop
            foreach ($m in $found) {{
                $k = $m.PrimarySmtpAddress.ToString().ToLowerInvariant()
                if ($k -and -not $mbxMap.ContainsKey($k)) {{ $mbxMap[$k] = $m }}
            }}
        }}
    }} else {{
        foreach ($addr in $seeds) {{
            $m = Get-Mailbox -Identity $addr -ErrorAction SilentlyContinue
            if ($m) {{
                $k = $m.PrimarySmtpAddress.ToString().ToLowerInvariant()
                if ($k -and -not $mbxMap.ContainsKey($k)) {{ $mbxMap[$k] = $m }}
            }}
        }}
    }}

    $outRows = @()
    foreach ($kv in $mbxMap.GetEnumerator() | Sort-Object Name) {{
        $m = $kv.Value
        $itemCount = 0L
        $totalBytes = 0L
        try {{
            $st = Get-MailboxStatistics -Identity $m.Identity -ErrorAction Stop
            if ($st.ItemCount) {{ $itemCount += [int64]$st.ItemCount }}
            if ($st.TotalItemSize -and $st.TotalItemSize.Value) {{
                $rawSz = $st.TotalItemSize.Value.ToString()
                if ($rawSz -match '\\(([\\d,]+)\\s+bytes\\)') {{
                    $totalBytes += [int64]($Matches[1] -replace ',','')
                }}
            }}
        }} catch {{}}

        if ($m.ArchiveStatus -eq 'Active' -and $m.ArchiveDatabase) {{
            try {{
                $ast = Get-MailboxStatistics -Identity $m.Identity -Archive -ErrorAction Stop
                if ($ast.ItemCount) {{ $itemCount += [int64]$ast.ItemCount }}
                if ($ast.TotalItemSize -and $ast.TotalItemSize.Value) {{
                    $rawAsz = $ast.TotalItemSize.Value.ToString()
                    if ($rawAsz -match '\\(([\\d,]+)\\s+bytes\\)') {{
                        $totalBytes += [int64]($Matches[1] -replace ',','')
                    }}
                }}
            }} catch {{}}
        }}

        $acctStatus = if ($m.ExchangeUserAccountControl -match 'AccountDisabled') {{ 'Disabled' }} else {{ 'Active' }}
        $outRows += [PSCustomObject]@{{
            display_name   = [string]$m.DisplayName
            email          = $m.PrimarySmtpAddress.ToString()
            account_status = $acctStatus
            item_count     = $itemCount
            size_bytes     = $totalBytes
        }}
    }}

    Write-Output '{_START_MARKER}'
    Write-Output ($outRows | ConvertTo-Json -Compress)
    Write-Output '{_END_MARKER}'
}} finally {{
    if ($sess) {{ Remove-PSSession $sess -ErrorAction SilentlyContinue }}
}}
"""


def _run_remote_exo_powershell(ous: list[str], seed_emails: list[str]) -> list[dict]:
    """Queries Exchange Management PowerShell remotely using .env ONPREM_* credentials."""
    host = resolve_exchange_host(Config.ONPREM_EWS_SERVER)
    if not host or not Config.ONPREM_ADMIN_USER or not Config.ONPREM_ADMIN_PASSWORD:
        raise RuntimeError("Missing ONPREM_EWS_SERVER, ONPREM_ADMIN_USER, or ONPREM_ADMIN_PASSWORD in .env")

    uris = []
    if Config.ONPREM_POWERSHELL_URI:
        uris.append(Config.ONPREM_POWERSHELL_URI)
    uris.extend([f"http://{host}/PowerShell/", f"https://{host}/PowerShell/"])
    uris = list(dict.fromkeys(uris))

    script = _build_remote_exo_powershell_script(ous, seed_emails, uris)
    env = dict(os.environ)
    env["ONPREM_PS_USER"] = Config.ONPREM_ADMIN_USER
    env["ONPREM_PS_PASS"] = Config.ONPREM_ADMIN_PASSWORD

    proc = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", "-"],
        input=script,
        text=True,
        capture_output=True,
        env=env,
        timeout=180,
    )
    if proc.returncode != 0:
        err_msg = (proc.stderr or proc.stdout or "").strip().splitlines()
        tail = " | ".join(err_msg[-3:]) if err_msg else f"exit={proc.returncode}"
        raise RuntimeError(f"Remote Exchange PowerShell failed: {tail}")

    stdout = proc.stdout or ""
    if _START_MARKER not in stdout or _END_MARKER not in stdout:
        raise RuntimeError("Remote Exchange PowerShell did not emit inventory JSON payload.")
    payload = stdout.split(_START_MARKER, 1)[1].split(_END_MARKER, 1)[0].strip()
    if not payload or payload == "null":
        return []
    parsed = json.loads(payload)
    if isinstance(parsed, dict):
        parsed = [parsed]
    return [
        {
            "display_name": str(r.get("display_name") or "").strip(),
            "email": str(r.get("email") or "").strip(),
            "account_status": str(r.get("account_status") or "Active").strip(),
            "item_count": int(r.get("item_count") or 0),
            "size_bytes": int(r.get("size_bytes") or 0),
        }
        for r in parsed
        if "@" in str(r.get("email") or "")
    ]


def _discover_ou_mailboxes_via_adsi(ous: list[str]) -> list[dict]:
    """Queries domain Active Directory OUs via built-in .NET DirectorySearcher when WinRM PS is unavailable."""
    ou_arr = ", ".join(_ps_quote(o) for o in ous)
    script = f"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.DirectoryServices
$user = $env:ONPREM_PS_USER
$pwRaw = $env:ONPREM_PS_PASS
$env:ONPREM_PS_PASS = ''
$ous = @({ou_arr})
$rootDse = [ADSI]'LDAP://RootDSE'
$defaultNc = [string]$rootDse.defaultNamingContext
$domainDns = ($defaultNc -split ',' | Where-Object {{ $_ -like 'DC=*' }} | ForEach-Object {{ $_.Substring(3) }}) -join '.'

function Resolve-OuDn([string]$spec) {{
    if ($spec -match '(?i)(OU|DC|CN)=') {{ return $spec }}
    $trimmed = $spec.Trim('/')
    if ($domainDns -and $trimmed.ToLowerInvariant().StartsWith($domainDns.ToLowerInvariant() + '/')) {{
        $trimmed = $trimmed.Substring($domainDns.Length + 1)
    }}
    $segs = $trimmed -split '/' | Where-Object {{ $_ }}
    [array]::Reverse($segs)
    $ouParts = $segs | ForEach-Object {{ "OU=$_" }}
    return (($ouParts -join ',') + ',' + $defaultNc)
}}

$rows = @{{}}
foreach ($ou in $ous) {{
    $dn = Resolve-OuDn $ou
    $entry = if ($user -and $pwRaw) {{ New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dn", $user, $pwRaw) }} else {{ New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dn") }}
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($entry)
    $searcher.Filter = '(&(objectCategory=person)(objectClass=user)(mail=*))'
    $searcher.PageSize = 500
    @('displayName','mail','userAccountControl','msExchMailboxGuid') | ForEach-Object {{ [void]$searcher.PropertiesToLoad.Add($_) }}
    foreach ($res in $searcher.FindAll()) {{
        $props = $res.Properties
        if (-not $props['mail'] -or -not $props['msExchMailboxGuid']) {{ continue }}
        $mail = [string]$props['mail'][0]
        $k = $mail.ToLowerInvariant()
        if ($rows.ContainsKey($k)) {{ continue }}
        $uac = if ($props['useraccountcontrol']) {{ [int]$props['useraccountcontrol'][0] }} else {{ 0 }}
        $status = if (($uac -band 2) -ne 0) {{ 'Disabled' }} else {{ 'Active' }}
        $disp = if ($props['displayname']) {{ [string]$props['displayname'][0] }} else {{ $mail.Split('@')[0] }}
        $rows[$k] = [PSCustomObject]@{{ display_name=$disp; email=$mail; account_status=$status }}
    }}
}}
Write-Output '{_START_MARKER}'
Write-Output (($rows.Values | Sort-Object email) | ConvertTo-Json -Compress)
Write-Output '{_END_MARKER}'
"""
    env = dict(os.environ)
    env["ONPREM_PS_USER"] = Config.ONPREM_ADMIN_USER
    env["ONPREM_PS_PASS"] = Config.ONPREM_ADMIN_PASSWORD
    proc = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", "-"],
        input=script,
        text=True,
        capture_output=True,
        env=env,
        timeout=60,
    )
    if proc.returncode != 0:
        return []
    stdout = proc.stdout or ""
    if _START_MARKER not in stdout or _END_MARKER not in stdout:
        return []
    payload = stdout.split(_START_MARKER, 1)[1].split(_END_MARKER, 1)[0].strip()
    if not payload or payload == "null":
        return []
    parsed = json.loads(payload)
    if isinstance(parsed, dict):
        parsed = [parsed]
    return [r for r in parsed if "@" in str(r.get("email") or "")]


def _count_ews_mailbox_items(auth, email: str) -> int:
    """Walks EWS folder tree for one mailbox using .env credentials and sums total_count."""
    _ensure_ews_deps()
    last_err = None
    for access_type in (DELEGATE, IMPERSONATION):
        try:
            acc = Account(
                primary_smtp_address=email,
                config=auth.config,
                autodiscover=False,
                access_type=access_type,
            )
            root_c = getattr(acc, "msg_folder_root", None) or getattr(acc, "root", None)
            if root_c is None:
                continue
            total = 0
            seen_ids = set()
            for f in root_c.walk():
                fid = getattr(f, "id", None)
                if fid and fid in seen_ids:
                    continue
                if fid:
                    seen_ids.add(fid)
                name_l = str(getattr(f, "name", "") or "").strip().lower()
                if name_l in _EWS_SKIP_FOLDER_NAMES:
                    continue
                total += int(getattr(f, "total_count", 0) or 0)
            return total
        except Exception as ex:
            last_err = ex
            continue
    raise RuntimeError(f"EWS count failed for {email}: {last_err}")


def refresh_via_ews(targets: list[dict], workers: int = 4) -> list[dict]:
    """Updates live item counts for scoped mailboxes via EWS while preserving known sizes."""
    if not targets:
        return []
    _ensure_ews_deps()
    auth = OnPremExchangeAuth()
    auth.configure_pool(workers, 1)

    results = []
    with ThreadPoolExecutor(max_workers=max(1, min(6, workers))) as pool:
        futs = {pool.submit(_count_ews_mailbox_items, auth, row["email"]): row for row in targets}
        for fut in as_completed(futs):
            row = dict(futs[fut])
            try:
                cnt = fut.result()
                if cnt > 0:
                    row["item_count"] = cnt
            except Exception:
                pass
            results.append(row)

    results.sort(key=lambda r: r["email"].lower())
    return results


def write_inventory_csv(target_path: Path, rows: list[dict]) -> Path:
    """Atomically writes dashboard-compatible source inventory CSV."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target_path.with_suffix(target_path.suffix + ".tmp")
    with open(tmp_path, mode="w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Display Name", "Primary SMTP Address", "Account Status", "Item Count", "Total Size"])
        for r in sorted(rows, key=lambda x: str(x.get("display_name") or x.get("email") or "").lower()):
            w.writerow([
                r.get("display_name") or r["email"].split("@")[0],
                r["email"],
                r.get("account_status") or "Active",
                int(r.get("item_count") or 0),
                format_bytes_human(int(r.get("size_bytes") or 0)),
            ])
    tmp_path.replace(target_path)
    return target_path


def refresh_inventory_csv(
    target_path: Path = None,
    ous: list[str] = None,
    seed_paths: list[Path] = None,
    prefer_ews: bool = False,
) -> dict:
    """
    Refreshes on-prem inventory CSV scoped strictly to SOURCE_MAILBOX_OUS or existing allow-list CSV.
    Tries Remote Exchange PowerShell first (counts + bytes), then ADSI+EWS fallback (live counts).
    """
    out_path = target_path or (BASE_DIR / "ad_inventory.csv")
    eff_ous = ous if ous is not None else parse_ou_list(Config.SOURCE_MAILBOX_OUS)
    seed_rows = load_seed_rows(seed_paths)
    seed_by_email = {r["email"].lower(): r for r in seed_rows}
    seed_emails = [r["email"] for r in seed_rows]

    if not eff_ous and not seed_emails:
        raise RuntimeError(
            "No OU scope or baseline inventory found. Set SOURCE_MAILBOX_OUS in .env "
            "or keep source_inventory.csv beside main.py."
        )

    rows: list[dict] = []
    source_used = ""
    ps_error = ""

    if not prefer_ews:
        try:
            rows = _run_remote_exo_powershell(eff_ous, seed_emails)
            if rows:
                source_used = "remote_powershell"
        except Exception as ex:
            ps_error = str(ex)
            rows = []

    if not rows:
        ews_targets = []
        if eff_ous:
            ad_rows = _discover_ou_mailboxes_via_adsi(eff_ous)
            for ar in ad_rows:
                em_l = ar["email"].lower()
                prior = seed_by_email.get(em_l, {})
                ews_targets.append({
                    "display_name": ar.get("display_name") or prior.get("display_name") or ar["email"].split("@")[0],
                    "email": ar["email"],
                    "account_status": ar.get("account_status") or prior.get("account_status") or "Active",
                    "item_count": prior.get("item_count", 0),
                    "size_bytes": prior.get("size_bytes", 0),
                })
        if not ews_targets and seed_rows:
            ews_targets = list(seed_rows)

        if not ews_targets:
            raise RuntimeError(f"Could not discover mailboxes for OU scope ({ps_error or 'ADSI returned 0 users'}).")

        rows = refresh_via_ews(ews_targets)
        source_used = "ews_fallback"

    write_inventory_csv(out_path, rows)
    return {
        "path": str(out_path),
        "method": source_used,
        "powershell_note": ps_error,
        "ous": eff_ous,
        "mailboxes": len(rows),
        "total_items": sum(int(r.get("item_count") or 0) for r in rows),
        "total_bytes": sum(int(r.get("size_bytes") or 0) for r in rows),
    }


_M365_SKIP_FOLDER_NAMES = frozenset({
    "recoverable items",
    "recoverableitems",
    "deletions",
    "purges",
    "versions",
    "audits",
    "substrateholds",
})


def _collect_m365_store_usage(session, auth, user_ctx: str, is_archive_store: bool = False) -> tuple[int, int]:
    """
    Sums live M365 sizeInBytes and totalItemCount across all mail folders and nested subfolders
    of either Primary (is_archive_store=False) or In-Place Archive (is_archive_store=True).
    """
    from graph.http import execute_graph_request

    api_root = Config.GRAPH_API_BETA
    base = f"{api_root}/users/{user_ctx}/mailFolders"
    total_bytes = 0
    total_items = 0
    seen_ids: set[str] = set()
    pending_parents: list[str] = []

    def _consume_nodes(nodes: list[dict], check_root_skip: bool = False):
        nonlocal total_bytes, total_items
        for f in nodes:
            fid = f.get("id")
            name_l = (f.get("displayName") or "").strip().lower()
            is_root = check_root_skip or not f.get("parentFolderId")
            if name_l in _M365_SKIP_FOLDER_NAMES:
                continue
            if not is_archive_store and is_root and ("online archive" in name_l or "in-place archive" in name_l):
                continue
            if fid and fid in seen_ids:
                continue
            if fid:
                seen_ids.add(fid)
            total_bytes += int(f.get("sizeInBytes") or 0)
            total_items += int(f.get("totalItemCount") or 0)
            if f.get("childFolders"):
                _consume_nodes(f["childFolders"], check_root_skip=False)
            elif fid and int(f.get("childFolderCount") or 0) > 0:
                pending_parents.append(fid)

    def _get_paginated(url: str, root_pass: bool = False):
        next_u = url
        while next_u:
            hdrs = auth.get_headers()
            res = execute_graph_request(
                auth,
                lambda u=next_u, h=hdrs: session.get(u, headers=h, timeout=20),
                headers=hdrs,
                retry_404=False,
            )
            if res is None or res.status_code != 200:
                break
            data = res.json()
            _consume_nodes(data.get("value", []), check_root_skip=root_pass)
            next_u = data.get("@odata.nextLink")

    _get_paginated(f"{base}?$top=250", root_pass=True)

    visited_parents: set[str] = set()
    while pending_parents:
        batch_pids = []
        while pending_parents and len(batch_pids) < 20:
            pid = pending_parents.pop(0)
            if pid not in visited_parents:
                visited_parents.add(pid)
                batch_pids.append(pid)
        if not batch_pids:
            continue

        failed_pids = list(batch_pids)
        saw_429 = False
        if not is_archive_store:
            try:
                pid_by_req_id = {str(i): pid for i, pid in enumerate(batch_pids)}
                batch_reqs = [
                    {"id": rid, "method": "GET", "url": f"/users/{user_ctx}/mailFolders/{pid}/childFolders?$top=250"}
                    for rid, pid in pid_by_req_id.items()
                ]
                hdrs = auth.get_headers()
                b_res = execute_graph_request(
                    auth,
                    lambda h=hdrs, r=batch_reqs: session.post(f"{api_root}/$batch", headers=h, json={"requests": r}, timeout=25),
                    headers=hdrs,
                    retry_404=False,
                )
                if b_res is not None and b_res.status_code == 200:
                    succeeded_pids: set[str] = set()
                    for item in b_res.json().get("responses", []):
                        rid = str(item.get("id", ""))
                        st_code = int(item.get("status", 0) or 0)
                        if st_code == 200:
                            if rid in pid_by_req_id:
                                succeeded_pids.add(pid_by_req_id[rid])
                            body = item.get("body") or {}
                            _consume_nodes(body.get("value", []), check_root_skip=False)
                            if body.get("@odata.nextLink"):
                                _get_paginated(body["@odata.nextLink"], root_pass=False)
                        elif st_code == 429:
                            saw_429 = True
                    failed_pids = [pid for pid in batch_pids if pid not in succeeded_pids]
            except Exception:
                failed_pids = list(batch_pids)

        if failed_pids:
            if saw_429:
                import time
                time.sleep(1.0)
            for pid in failed_pids:
                _get_paginated(f"{base}/{pid}/childFolders?$top=250", root_pass=False)

    return total_bytes, total_items


def has_valid_m365_config() -> bool:
    """Returns True only when .env has non-placeholder M365 app credentials."""
    cid = (getattr(Config, "M365_CLIENT_ID", "") or "").strip()
    tid = (getattr(Config, "M365_TENANT_ID", "") or "").strip()
    sec = (getattr(Config, "M365_CLIENT_SECRET", "") or "").strip()
    if not cid or not tid or not sec:
        return False
    return "your_" not in cid.lower() and "your_" not in tid.lower() and "your_" not in sec.lower()


def refresh_m365_stats(
    target_path: Path = None,
    seed_paths: list[Path] = None,
    workers: int = 3,
) -> dict:
    """
    Collects read-only live M365 Primary & Online Archive sizes/item counts via Graph
    for scoped mailboxes and atomically writes m365_live_stats.json for dashboard comparison.
    """
    if not has_valid_m365_config():
        raise RuntimeError("M365 credentials are not configured in .env")

    from auth.m365_auth import M365Auth
    from core.discovery import CloudDiscovery
    from graph.archive import _ArchiveSession
    from graph.http import build_graph_session, execute_graph_request

    out_path = target_path or (BASE_DIR / "m365_live_stats.json")
    seed_rows = load_seed_rows(seed_paths)
    if not seed_rows:
        raise RuntimeError("No source mailboxes found in ad_inventory.csv or source_inventory.csv.")

    auth = M365Auth()
    discovery = CloudDiscovery(auth)
    tenant_index = discovery.get_all_target_mailboxes()

    matched_targets = []
    for sr in seed_rows:
        m = discovery.match_source_to_target(
            source_email=sr["email"],
            source_display_name=sr.get("display_name", ""),
            tenant_index=tenant_index,
        )
        if m:
            matched_targets.append((sr["email"].lower(), m))

    if not matched_targets:
        raise RuntimeError("No M365 target mailboxes matched the scoped source inventory.")

    prim_sess = build_graph_session(pool_connections=8, pool_maxsize=16)
    arch_sess = _ArchiveSession()
    from requests.adapters import HTTPAdapter
    arch_adapter = HTTPAdapter(pool_connections=8, pool_maxsize=16, max_retries=0)
    arch_sess.mount("https://", arch_adapter)
    arch_sess.mount("http://", arch_adapter)

    def _inspect_one(src_email_l: str, m365_info: dict) -> tuple[str, dict]:
        gid = m365_info["target_guid"]
        p_bytes, p_items = _collect_m365_store_usage(prim_sess, auth, gid, is_archive_store=False)

        archive_mbx_id = None
        try:
            hdrs = auth.get_headers()
            s_res = execute_graph_request(
                auth,
                lambda h=hdrs: arch_sess.get(f"{Config.GRAPH_API_BETA}/users/{gid}/settings/exchange", headers=h, timeout=15),
                headers=hdrs,
                retry_404=False,
            )
            if s_res is not None and s_res.status_code == 200:
                archive_mbx_id = s_res.json().get("inPlaceArchiveMailboxId") or None
        except Exception:
            archive_mbx_id = None

        a_bytes = 0
        a_items = 0
        if archive_mbx_id:
            a_bytes, a_items = _collect_m365_store_usage(arch_sess, auth, archive_mbx_id, is_archive_store=True)

        return src_email_l, {
            "source_email": src_email_l,
            "m365_email": (m365_info.get("primary_smtp") or "").lower(),
            "m365_guid": gid.lower(),
            "primary_bytes": p_bytes,
            "primary_items": p_items,
            "archive_active": bool(archive_mbx_id),
            "archive_bytes": a_bytes,
            "archive_items": a_items,
            "total_bytes": p_bytes + a_bytes,
            "total_items": p_items + a_items,
        }

    mailboxes_out: dict[str, dict] = {}
    with ThreadPoolExecutor(max_workers=max(1, min(4, workers))) as pool:
        futs = {pool.submit(_inspect_one, src_l, m): src_l for src_l, m in matched_targets}
        for fut in as_completed(futs):
            try:
                src_l, rec = fut.result()
                mailboxes_out[src_l] = rec
            except Exception:
                continue

    if not mailboxes_out:
        raise RuntimeError("Failed to collect live M365 mailbox stats from Graph.")

    payload = {
        "updated_at": datetime.now(timezone.utc).isoformat(),
        "mailboxes": mailboxes_out,
    }
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_suffix(out_path.suffix + ".tmp")
    tmp_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    tmp_path.replace(out_path)

    return {
        "path": str(out_path),
        "updated_at": payload["updated_at"],
        "mailboxes": len(mailboxes_out),
        "primary_items": sum(r["primary_items"] for r in mailboxes_out.values()),
        "primary_bytes": sum(r["primary_bytes"] for r in mailboxes_out.values()),
        "archive_items": sum(r["archive_items"] for r in mailboxes_out.values()),
        "archive_bytes": sum(r["archive_bytes"] for r in mailboxes_out.values()),
        "total_items": sum(r["total_items"] for r in mailboxes_out.values()),
        "total_bytes": sum(r["total_bytes"] for r in mailboxes_out.values()),
    }
