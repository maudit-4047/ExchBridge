import threading
import requests
from config import Config
from auth.m365_auth import M365Auth
from db.state_db import MigrationStateDB

# Map common Exchange on-prem folder names to M365 Graph well-known names
WELL_KNOWN_MAP = {
    "inbox": "inbox",
    "sent items": "sentitems",
    "drafts": "drafts",
    "deleted items": "deleteditems",
    "junk e-mail": "junkemail",
    "junk email": "junkemail",
    "archive": "archive",
    "notes": "notes",
}

class FolderManager:
    def __init__(self, m365_auth: M365Auth, state_db: MigrationStateDB):
        self.auth = m365_auth
        self.db = state_db
        self._lock = threading.RLock()

    def preload_user_folders(self, target_user: str, is_archive: bool = False):
        """
        Pre-populates SQLite cache with the target user's existing folder hierarchy
        in a single API call using $expand=childFolders and includeHiddenFolders=true.
        Eliminates per-folder network roundtrips during migration.
        """
        headers = self.auth.get_headers()
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders?$expand=childFolders($levels=max)&includeHiddenFolders=true&$top=250"
        try:
            res = requests.get(url, headers=headers, timeout=20)
            if res.status_code == 200:
                folders = res.json().get("value", [])
                for f in folders:
                    self._cache_folder_recursive(target_user, f, [], is_archive)
        except Exception:
            # Non-blocking optimization; fallback to on-demand discovery
            pass

    def get_primary_mailbox_storage_bytes(self, target_user: str) -> int:
        """
        Inspects real-time storage consumption of the target user's Primary Mailbox
        across all nested Primary folders (excluding Online Archive / Recoverable Items).
        Automatically falls back from v1.0 $select=sizeInBytes -> /beta -> unfiltered /v1.0
        when OData rejects $select=sizeInBytes, then falls back to Primary-only DB stats.
        """
        candidates = [
            (Config.GRAPH_API_BASE, "$select=id,displayName,sizeInBytes,childFolderCount,parentFolderId&$top=250"),
            (Config.GRAPH_API_BETA, "$top=250"),
            (Config.GRAPH_API_BASE, "$top=250"),
        ]

        total_bytes = 0
        seen_ids: set[str] = set()
        pending_parents: list[str] = []
        saw_size_prop = False

        def _sum_folder_tree(nodes: list[dict], check_root_skip: bool = False):
            nonlocal total_bytes, saw_size_prop
            for f in nodes:
                if "sizeInBytes" in f and f.get("sizeInBytes") is not None:
                    saw_size_prop = True
                fid = f.get("id")
                name_clean = (f.get("displayName") or "").strip().lower()
                is_root = check_root_skip or not f.get("parentFolderId")
                if is_root and (
                    "online archive" in name_clean
                    or "in-place archive" in name_clean
                    or name_clean == "recoverable items"
                ):
                    continue
                if fid and fid in seen_ids:
                    continue
                if fid:
                    seen_ids.add(fid)
                total_bytes += int(f.get("sizeInBytes") or 0)
                inline_children = f.get("childFolders")
                if inline_children:
                    _sum_folder_tree(inline_children, check_root_skip=False)
                elif fid and int(f.get("childFolderCount") or 0) > 0:
                    pending_parents.append(fid)

        def _consume_paginated_children(first_url: str):
            next_child = first_url
            while next_child:
                res_c = requests.get(next_child, headers=self.auth.get_headers(), timeout=20)
                if res_c.status_code != 200:
                    break
                payload_c = res_c.json()
                _sum_folder_tree(payload_c.get("value", []), check_root_skip=False)
                next_child = payload_c.get("@odata.nextLink")

        got_data = False
        active_api_root = Config.GRAPH_API_BASE
        active_query = "$top=250"

        for api_root, query_str in candidates:
            total_bytes = 0
            seen_ids.clear()
            pending_parents.clear()
            saw_size_prop = False
            got_data = False
            saw_non_empty = False
            try:
                next_url = f"{api_root}/users/{target_user}/mailFolders?{query_str}"
                while next_url:
                    res = requests.get(next_url, headers=self.auth.get_headers(), timeout=20)
                    if res.status_code != 200:
                        got_data = False
                        break
                    data = res.json()
                    nodes = data.get("value", [])
                    if nodes:
                        saw_non_empty = True
                    _sum_folder_tree(nodes, check_root_skip=True)
                    got_data = True
                    next_url = data.get("@odata.nextLink")
            except Exception:
                got_data = False

            if got_data and (not saw_non_empty or saw_size_prop):
                active_api_root = api_root
                active_query = query_str
                break
            got_data = False

        if got_data and pending_parents:
            active_base = f"{active_api_root}/users/{target_user}/mailFolders"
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

                batch_handled = False
                try:
                    batch_reqs = [
                        {
                            "id": str(i),
                            "method": "GET",
                            "url": f"/users/{target_user}/mailFolders/{pid}/childFolders?{active_query}",
                        }
                        for i, pid in enumerate(batch_pids)
                    ]
                    b_res = requests.post(
                        f"{active_api_root}/$batch",
                        headers=self.auth.get_headers(),
                        json={"requests": batch_reqs},
                        timeout=25,
                    )
                    if b_res.status_code == 200:
                        batch_handled = True
                        for item in b_res.json().get("responses", []):
                            st_code = int(item.get("status", 0) or 0)
                            if st_code == 200:
                                body = item.get("body") or {}
                                _sum_folder_tree(body.get("value", []), check_root_skip=False)
                                nxt = body.get("@odata.nextLink")
                                if nxt:
                                    _consume_paginated_children(nxt)
                except Exception:
                    batch_handled = False

                if not batch_handled:
                    for pid in batch_pids:
                        try:
                            _consume_paginated_children(f"{active_base}/{pid}/childFolders?{active_query}")
                        except Exception:
                            continue

        if total_bytes == 0:
            try:
                if callable(getattr(self.db, "get_primary_mail_bytes", None)):
                    prim_raw = int(self.db.get_primary_mail_bytes(target_user) or 0)
                    if prim_raw > 0:
                        total_bytes = int(prim_raw * 0.80)
                else:
                    st = self.db.get_mailbox_stats(target_user)
                    if st and st.get("total_bytes", 0) > 0:
                        # Raw MIME wire bytes typically overstate M365 store size by ~20%
                        total_bytes = int(st["total_bytes"] * 0.80)
            except Exception:
                pass

        return total_bytes

    def _cache_folder_recursive(self, target_user: str, folder_node: dict, parent_path: list[str], is_archive: bool):
        disp_name = folder_node.get("displayName")
        f_id = folder_node.get("id")
        if not disp_name or not f_id:
            return

        current_path = parent_path + [disp_name]
        path_str = "/".join(current_path)
        self.db.save_folder_mapping(target_user, path_str, f_id, is_archive)

        for child in folder_node.get("childFolders", []):
            self._cache_folder_recursive(target_user, child, current_path, is_archive)

    def get_or_create_folder(self, target_user: str, folder_path_parts: list[str], is_archive: bool = False) -> str:
        """
        Ensures the complete folder path exists in the target mailbox (e.g. ['Inbox', 'Projects', '2024']).
        Supports hidden and system folders using includeHiddenFolders=true and OData single-quote escaping.
        Thread-safe for concurrent worker lazy folder creation.
        Returns the target Graph folder ID.
        """
        full_path_str = "/".join(folder_path_parts)
        with self._lock:
            # Check cached mapping first
            cached_id = self.db.get_folder_mapping(target_user, full_path_str, is_archive)
            if cached_id:
                return cached_id

            headers = self.auth.get_headers()
            base_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders"

            parent_id = None
            current_path_accumulator = []

            for index, folder_name in enumerate(folder_path_parts):
                current_path_accumulator.append(folder_name)
                partial_path = "/".join(current_path_accumulator)

                # Check if this segment is already known
                step_id = self.db.get_folder_mapping(target_user, partial_path, is_archive)
                if step_id:
                    parent_id = step_id
                    continue

                # Check well-known folders for top level
                if index == 0:
                    normalized = folder_name.lower().strip()
                    if normalized in WELL_KNOWN_MAP:
                        wk_name = WELL_KNOWN_MAP[normalized]
                        res = requests.get(f"{base_url}/{wk_name}?includeHiddenFolders=true", headers=headers)
                        if res.status_code == 200:
                            step_id = res.json()["id"]
                            self.db.save_folder_mapping(target_user, partial_path, step_id, is_archive)
                            parent_id = step_id
                            continue

                # OData single-quote escaping (e.g. O'Sullivan -> O''Sullivan)
                safe_folder_name = folder_name.replace("'", "''")

                # Search existing child folders (including hidden folders)
                list_url = f"{base_url}/{parent_id}/childFolders" if parent_id else base_url
                filter_query = f"$filter=displayName eq '{safe_folder_name}'&includeHiddenFolders=true"
                res = requests.get(f"{list_url}?{filter_query}", headers=headers)

                found = False
                if res.status_code == 200 and res.json().get("value"):
                    step_id = res.json()["value"][0]["id"]
                    found = True

                # If not found, create it (with 429 / ApplicationThrottled retry backoff)
                if not found:
                    create_payload = {"displayName": folder_name}
                    import time as _t
                    for _attempt in range(12):
                        create_res = requests.post(
                            f"{list_url}?includeHiddenFolders=true",
                            headers=headers,
                            json=create_payload
                        )
                        if create_res.status_code not in (429, 503, 504) and "ApplicationThrottled" not in create_res.text:
                            break
                        try:
                            _wait = int(float(create_res.headers.get("Retry-After") or min(10 * (_attempt + 1), 60)))
                        except Exception:
                            _wait = min(10 * (_attempt + 1), 60)
                        print(f"      [WAIT] Folder create '{folder_name}' throttled ({create_res.status_code}), retrying {_attempt + 1}/12 in {_wait}s...")
                        _t.sleep(_wait)
                    if create_res.status_code in (200, 201):
                        step_id = create_res.json()["id"]
                    elif create_res.status_code == 409 or "ErrorFolderExists" in create_res.text:
                        refetch = requests.get(f"{list_url}?{filter_query}", headers=headers)
                        if refetch.status_code == 200 and refetch.json().get("value"):
                            step_id = refetch.json()["value"][0]["id"]
                            found = True
                        else:
                            # Fallback query without filter: scan top 100 items directly
                            scan_res = requests.get(f"{list_url}?includeHiddenFolders=true&$top=100", headers=headers)
                            if scan_res.status_code == 200:
                                for candidate in scan_res.json().get("value", []):
                                    if candidate.get("displayName", "").strip().lower() == folder_name.strip().lower():
                                        step_id = candidate["id"]
                                        found = True
                                        break
                            if not found:
                                # Fallback: if collision is due to a system reserved name at root (e.g. Contacts), create as safe alternative
                                alt_name = f"{folder_name} (Mail)"
                                alt_res = requests.post(
                                    f"{list_url}?includeHiddenFolders=true",
                                    headers=headers,
                                    json={"displayName": alt_name}
                                )
                                if alt_res.status_code in (200, 201):
                                    step_id = alt_res.json()["id"]
                                    found = True
                                else:
                                    raise RuntimeError(f"Folder exists collision but could not resolve ID for '{folder_name}'")
                    else:
                        raise RuntimeError(f"Failed to create folder '{folder_name}' for {target_user}: {create_res.text}")

                self.db.save_folder_mapping(target_user, partial_path, step_id, is_archive)
                parent_id = step_id

            return parent_id

