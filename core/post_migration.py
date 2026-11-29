import os
import csv
import re
from pathlib import Path
from datetime import datetime
from config import Config, BASE_DIR

class PostMigrationManager:
    """
    Generates standalone, ready-to-run PowerShell post-migration scripts per mailbox.
    Handles:
    - 150 MB message size restrictions (MaxReceiveSize & MaxSendSize)
    - Active Directory server-level email forwardings (DeliverToMailboxAndForward)
    - Mailbox delegation (FullAccess, SendAs, SendOnBehalf)
    - Pre-flight existence checks in M365 (e.g. warns gracefully if delegate is not yet provisioned)
    - Mailbox audit logging
    """

    KNOWN_USERS = {}

    # Known on-prem configurations verified during discovery
    KNOWN_FORWARDINGS = {}

    KNOWN_PERMISSIONS = {}

    def __init__(self):
        self.output_dir = BASE_DIR / "post_migration_tasks"
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.temp_dir = Path("C:/temp/post_migration_tasks")
        try:
            self.temp_dir.mkdir(parents=True, exist_ok=True)
        except Exception:
            pass

    def resolve_email(self, raw_str: str) -> str:
        """Resolves an on-premises AD DN, domain login, or display name to an email address."""
        if not raw_str:
            return ""
        raw_clean = str(raw_str).strip()
        
        # If already an email address
        if "@" in raw_clean:
            # Handle EXCH\user@domain or similar
            if "\\" in raw_clean:
                raw_clean = raw_clean.split("\\")[-1]
            return raw_clean.lower()

        # Handle AD DN path (e.g. mail.contoso.com/Exchange Users/Company/User Name)
        if "/" in raw_clean:
            name_part = raw_clean.split("/")[-1].strip().lower()
            if name_part in self.KNOWN_USERS:
                return self.KNOWN_USERS[name_part]

        # Handle domain login (e.g. DOMAIN\username)
        if "\\" in raw_clean:
            user_part = raw_clean.split("\\")[-1].strip().lower()
            if user_part in self.KNOWN_USERS:
                return self.KNOWN_USERS[user_part]
            # Try removing dots or domain
            simple = user_part.replace(".", "")
            if simple in self.KNOWN_USERS:
                return self.KNOWN_USERS[simple]
            if user_part not in ("administrator", "system", "exchange"):
                return f"{user_part.replace(' ', '.')}@contoso.com"

        clean_lower = raw_clean.lower()
        if clean_lower in self.KNOWN_USERS:
            return self.KNOWN_USERS[clean_lower]

        return ""

    def get_forwarding_info(self, target_email: str) -> dict:
        """Finds any server-level forwarding from on-prem CSV exports or built-in registry."""
        email_clean = target_email.strip().lower()

        # 1. Check user-exported CSVs in C:\temp\
        for csv_name in ["OnPrem_All_Forwarding.csv", "OnPrem_Forwarding.csv"]:
            p = Path("C:/temp") / csv_name
            if p.exists():
                try:
                    with open(p, mode="r", encoding="utf-8-sig") as f:
                        reader = csv.DictReader(f)
                        for row in reader:
                            row_email = (row.get("PrimarySmtpAddress") or row.get("Identity") or "").strip().lower()
                            if row_email == email_clean or email_clean in row_email:
                                fwd_raw = row.get("ForwardingAddress") or row.get("ForwardingSmtpAddress") or ""
                                d_fwd_str = str(row.get("DeliverToMailboxAndForward", "True")).strip().lower()
                                deliver_and_forward = d_fwd_str in ("true", "$true", "1")
                                target_fwd = self.resolve_email(fwd_raw)
                                if target_fwd:
                                    return {"forward_to": target_fwd, "deliver_and_forward": deliver_and_forward}
                except Exception:
                    pass

        # 2. Fall back to known verified on-prem configurations
        if email_clean in self.KNOWN_FORWARDINGS:
            return self.KNOWN_FORWARDINGS[email_clean]

        return None

    def get_permissions_info(self, target_email: str) -> list:
        """Finds mailbox permissions (FullAccess, SendAs) from on-prem CSV exports or built-in registry."""
        email_clean = target_email.strip().lower()
        perms = []
        seen = set()

        # 1. Check user-exported CSVs in C:\temp\
        for csv_name in ["OnPrem_Mailbox_Permissions.csv", "OnPrem_Permissions.csv"]:
            p = Path("C:/temp") / csv_name
            if p.exists():
                try:
                    with open(p, mode="r", encoding="utf-8-sig") as f:
                        reader = csv.DictReader(f)
                        for row in reader:
                            row_mbx = (row.get("Identity") or row.get("Mailbox") or "").strip().lower()
                            if row_mbx == email_clean or email_clean in row_mbx:
                                trustee_raw = (row.get("User") or row.get("Trustee") or "").strip()
                                access_raw = (row.get("AccessRights") or "FullAccess").strip()
                                # Skip system administrators and self
                                if any(x in trustee_raw.lower() for x in ["administrator", "s-1-5", "nt authority", "discovery"]):
                                    continue
                                trustee_email = self.resolve_email(trustee_raw)
                                if trustee_email and trustee_email != email_clean:
                                    key = (trustee_email, access_raw)
                                    if key not in seen:
                                        seen.add(key)
                                        perms.append({"trustee": trustee_email, "access": access_raw})
                except Exception:
                    pass

        # 2. Check pending SendAs log
        send_as_csv = Path("C:/temp/Pending_SendAs_Permissions.csv")
        if send_as_csv.exists():
            try:
                with open(send_as_csv, mode="r", encoding="utf-8-sig") as f:
                    reader = csv.DictReader(f)
                    for row in reader:
                        if (row.get("Mailbox") or "").strip().lower() == email_clean:
                            t = self.resolve_email(row.get("Trustee"))
                            if t and (t, "SendAs") not in seen:
                                seen.add((t, "SendAs"))
                                perms.append({"trustee": t, "access": "SendAs"})
            except Exception:
                pass

        # 3. Fall back to known verified on-prem permissions
        if not perms and email_clean in self.KNOWN_PERMISSIONS:
            perms = list(self.KNOWN_PERMISSIONS[email_clean])

        return perms

    def generate_task(self, target_email: str, display_name: str = None) -> Path:
        """
        Generates a self-contained, idempotent PowerShell script for the mailbox.
        """
        email_clean = target_email.strip().lower()
        disp_name = display_name or email_clean.split("@")[0].capitalize()
        safe_name = re.sub(r'[^a-zA-Z0-9_\-]', '_', email_clean)
        
        fwd_info = self.get_forwarding_info(email_clean)
        perms_list = self.get_permissions_info(email_clean)

        lines = [
            f"# ====================================================================",
            f"# ENTERPRISE M365 POST-MIGRATION TASK",
            f"# Mailbox : {disp_name} <{email_clean}>",
            f"# Date    : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            f"# ====================================================================",
            f"# Run this script in Exchange Online PowerShell after migration.",
            f"# It is completely idempotent and safe to re-run multiple times.",
            f"",
            f"Write-Host '=====================================================' -ForegroundColor Cyan",
            f"Write-Host 'Running Post-Migration Tasks for: {email_clean}' -ForegroundColor Green",
            f"Write-Host '=====================================================' -ForegroundColor Cyan",
            f"",
            f"# Step 0: Ensure Exchange Online PowerShell Session",
            f"if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) {{",
            f"    Write-Host '[*] Connecting to Exchange Online PowerShell...' -ForegroundColor Yellow",
            f"    Connect-ExchangeOnline",
            f"}}",
            f"",
            f"$Target = '{email_clean}'",
            f"$mbx = Get-Mailbox -Identity $Target -ErrorAction SilentlyContinue",
            f"if (-not $mbx) {{",
            f"    Write-Error \"[!] Mailbox '$Target' was not found in Microsoft 365 Exchange Online!\"",
            f"    exit 1",
            f"}}",
            f"",
            f"# Step 1: Set 150 MB Max Message Size Restrictions (Prevents large CAD/Photo rejections)",
            f"Write-Host '`n[1/4] Applying 150 MB Message Size Limits...' -ForegroundColor Cyan",
            f"Set-Mailbox -Identity $Target -MaxReceiveSize 150MB -MaxSendSize 150MB",
            f"Write-Host '   [OK] MaxSendSize & MaxReceiveSize set to 150 MB (153,600 KB)' -ForegroundColor Green",
            f"",
            f"# Step 2: Enable Mailbox Audit Logging",
            f"Write-Host '`n[2/4] Enabling Mailbox Audit Logging...' -ForegroundColor Cyan",
            f"Set-Mailbox -Identity $Target -AuditEnabled $true",
            f"Write-Host '   [OK] Mailbox auditing enabled.' -ForegroundColor Green",
            f"",
            f"# Step 3: Server-Level Email Forwarding"
        ]

        if fwd_info:
            fwd_to = fwd_info["forward_to"]
            d_fwd = "$true" if fwd_info.get("deliver_and_forward", True) else "$false"
            lines.extend([
                f"Write-Host '`n[3/4] Configuring Email Forwarding to {fwd_to}...' -ForegroundColor Cyan",
                f"$fwdRecipient = Get-Recipient -Identity '{fwd_to}' -ErrorAction SilentlyContinue",
                f"if ($fwdRecipient) {{",
                f"    Set-Mailbox -Identity $Target -ForwardingSmtpAddress '{fwd_to}' -DeliverToMailboxAndForward {d_fwd}",
                f"    Write-Host '   [OK] Email forwarding active -> {fwd_to} (DeliverToMailboxAndForward: {d_fwd})' -ForegroundColor Green",
                f"}} else {{",
                f"    Write-Warning \"   [WARN] Forwarding target '{fwd_to}' does not exist in M365 tenant yet.\"",
                f"    Write-Warning \"      -> Create '{fwd_to}' in M365 Admin Center first, then re-run this script.\"",
                f"}}"
            ])
        else:
            lines.extend([
                f"Write-Host '`n[3/4] Email Forwarding...' -ForegroundColor Cyan",
                f"Write-Host '   [INFO] No server-level email forwarding configured on source.' -ForegroundColor Gray"
            ])

        lines.extend([
            f"",
            f"# Step 4: Mailbox Permissions & Delegation (FullAccess / SendAs)"
        ])

        if perms_list:
            lines.append(f"Write-Host '`n[4/4] Configuring Mailbox Permissions & Delegation...' -ForegroundColor Cyan")
            for p in perms_list:
                trustee = p["trustee"]
                access = p.get("access", "FullAccess")
                lines.extend([
                    f"# Permission: {access} to {trustee}",
                    f"$tRecipient = Get-Recipient -Identity '{trustee}' -ErrorAction SilentlyContinue",
                    f"if ($tRecipient) {{"
                ])
                if "fullaccess" in access.lower():
                    lines.append(f"    Add-MailboxPermission -Identity $Target -User '{trustee}' -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction SilentlyContinue")
                    lines.append(f"    Write-Host '   [OK] Granted FullAccess to {trustee}' -ForegroundColor Green")
                elif "sendas" in access.lower():
                    lines.append(f"    Add-RecipientPermission -Identity $Target -Trustee '{trustee}' -AccessRights SendAs -Confirm:$false -ErrorAction SilentlyContinue")
                    lines.append(f"    Write-Host '   [OK] Granted SendAs to {trustee}' -ForegroundColor Green")
                elif "sendonbehalf" in access.lower():
                    lines.append(f"    Set-Mailbox -Identity $Target -GrantSendOnBehalfTo @{{Add='{trustee}'}} -ErrorAction SilentlyContinue")
                    lines.append(f"    Write-Host '   [OK] Granted SendOnBehalf to {trustee}' -ForegroundColor Green")
                lines.extend([
                    f"}} else {{",
                    f"    Write-Warning \"   [WARN] Trustee '{trustee}' does not exist in M365 tenant yet.\"",
                    f"    Write-Warning \"      -> Create '{trustee}' in M365 Admin Center first, then re-run this script.\"",
                    f"}}"
                ])
        else:
            lines.extend([
                f"Write-Host '`n[4/4] Mailbox Delegation...' -ForegroundColor Cyan",
                f"Write-Host '   [INFO] No custom mailbox delegates configured on source.' -ForegroundColor Gray"
            ])

        lines.extend([
            f"",
            f"Write-Host '=====================================================' -ForegroundColor Cyan",
            f"Write-Host 'Post-Migration Tasks Completed for $Target' -ForegroundColor Green",
            f"Write-Host '=====================================================' -ForegroundColor Cyan",
            f"Get-Mailbox -Identity $Target | Select-Object DisplayName, PrimarySmtpAddress, MaxReceiveSize, MaxSendSize, ForwardingSmtpAddress, DeliverToMailboxAndForward | Format-List",
            f""
        ])

        script_content = "\r\n".join(lines)

        # Write to primary output directory
        target_file = self.output_dir / f"{safe_name}.ps1"
        with open(target_file, mode="w", encoding="utf-8") as f:
            f.write(script_content)

        # Mirror copy to C:\temp\post_migration_tasks\
        try:
            temp_file = self.temp_dir / f"{safe_name}.ps1"
            with open(temp_file, mode="w", encoding="utf-8") as f:
                f.write(script_content)
        except Exception:
            pass

        # Update Master Runner
        self.update_master_runner()

        return target_file

    def update_master_runner(self):
        """Generates a master runner script that executes all post-migration tasks sequentially."""
        all_scripts = sorted(list(self.output_dir.glob("*.ps1")))
        runner_file = self.output_dir / "Run_All_PostMigration.ps1"
        
        lines = [
            "# ====================================================================",
            "# ENTERPRISE M365 POST-MIGRATION MASTER RUNNER",
            "# Executes all per-mailbox post-migration tasks in sequence",
            "# ====================================================================",
            "",
            "if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) {",
            "    Write-Host '[*] Connecting to Exchange Online PowerShell...' -ForegroundColor Yellow",
            "    Connect-ExchangeOnline",
            "}",
            "",
            "$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path",
            "$Tasks = Get-ChildItem -Path $ScriptDir -Filter '*.ps1' | Where-Object { $_.Name -ne 'Run_All_PostMigration.ps1' }",
            "",
            "Write-Host \"[*] Found $($Tasks.Count) post-migration task scripts to execute...`n\" -ForegroundColor Cyan",
            "",
            "foreach ($task in $Tasks) {",
            "    Write-Host \"------------------------------------------------------------\" -ForegroundColor Yellow",
            "    Write-Host \"Executing: $($task.Name)\" -ForegroundColor Yellow",
            "    Write-Host \"------------------------------------------------------------\" -ForegroundColor Yellow",
            "    & $task.FullName",
            "    Write-Host ''",
            "}",
            "",
            "Write-Host '============================================================' -ForegroundColor Green",
            "Write-Host 'ALL POST-MIGRATION TASKS HAVE FINISHED EXECUTING.' -ForegroundColor Green",
            "Write-Host '============================================================' -ForegroundColor Green",
            ""
        ]

        with open(runner_file, mode="w", encoding="utf-8") as f:
            f.write("\r\n".join(lines))

        try:
            temp_runner = self.temp_dir / "Run_All_PostMigration.ps1"
            with open(temp_runner, mode="w", encoding="utf-8") as f:
                f.write("\r\n".join(lines))
        except Exception:
            pass

    def generate_all_known(self) -> list:
        """Discovers and generates post-migration scripts for all discovered mailboxes."""
        targets = set()

        # 1. Known dictionary
        for email in self.KNOWN_USERS.values():
            if "@" in email:
                targets.add(email.lower())

        # 2. Check batch.json if present
        for json_path in [BASE_DIR / "batch.json", Path("C:/temp/batch.json")]:
            if json_path.exists():
                try:
                    import json
                    with open(json_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    for item in data.get("accounts", []):
                        em = item.get("source_user") or item.get("source_email")
                        if em and "@" in em:
                            targets.add(em.strip().lower())
                except Exception:
                    pass

        generated = []
        for em in sorted(targets):
            disp = em.split("@")[0].replace(".", " ").title()
            task_path = self.generate_task(em, display_name=disp)
            generated.append(task_path)

        self.update_master_runner()
        return generated
