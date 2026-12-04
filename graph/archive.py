import random
import threading
import time
from urllib.parse import urlparse
import requests
from requests.adapters import HTTPAdapter
from config import Config
from auth.m365_auth import M365Auth
from db.state_db import MigrationStateDB

ARCHIVE_WELL_KNOWN_MAP = {
    "inbox": "inbox",
    "sent items": "sentitems",
    "drafts": "drafts",
    "deleted items": "deleteditems",
    "junk e-mail": "junkemail",
    "junk email": "junkemail",
    "archive": "archive",
}


class _ArchiveSession(requests.Session):
    """Preserves Bearer auth across Microsoft Graph 308 auxiliary-archive redirects."""

    def rebuild_auth(self, prepared_request, response):
        super().rebuild_auth(prepared_request, response)
        if "Authorization" not in prepared_request.headers and "Authorization" in response.request.headers:
            host = (urlparse(prepared_request.url).hostname or "").lower()
            if host.endswith((".microsoft.com", ".office365.com", ".office.com")):
                prepared_request.headers["Authorization"] = response.request.headers["Authorization"]


class ArchiveManager:
    def __init__(self, m365_auth: M365Auth, state_db: MigrationStateDB):
        self.auth = m365_auth
        self.db = state_db
        self._lock = threading.RLock()
        self._archive_mbx_cache = {}
        self._folder_id_cache = {}
        self.session = _ArchiveSession()
        adapter = HTTPAdapter(pool_connections=10, pool_maxsize=50, max_retries=0)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def _request(self, method: str, url: str, timeout: int = 15, **kwargs) -> requests.Response:
        """Executes a Graph archive request with 429 App-Pool rotation and 5xx retry."""
        retries = 0
        throttle_retries = 0
        pool_size = getattr(self.auth, "pool_size", 1)
        max_throttle = max(Config.MAX_RETRIES, pool_size + 3)
        headers = self.auth.get_headers()

        while True:
            try:
                res = self.session.request(method, url, headers=headers, timeout=timeout, **kwargs)
            except requests.exceptions.RequestException:
                if retries >= Config.MAX_RETRIES:
                    raise
                time.sleep((1.5 ** retries) + random.uniform(0.5, 1.5))
                retries += 1
                continue

            if res.status_code in (429, 500, 502, 503, 504):
                retry_hdr = res.headers.get("Retry-After")
                wait_time = int(retry_hdr) + random.uniform(0.5, 1.5) if (retry_hdr and retry_hdr.isdigit()) else min(120, (1.5 ** retries) + random.uniform(0.5, 1.5))
                if res.status_code == 429 and throttle_retries < max_throttle:
                    if pool_size > 1 and hasattr(self.auth, "report_throttle"):
                        curr_tok = headers.get("Authorization", "").replace("Bearer ", "")
                        self.auth.report_throttle(retry_after=wait_time, current_token=curr_tok)
                        min_cd = self.auth.get_min_cooldown_seconds() if hasattr(self.auth, "get_min_cooldown_seconds") else 0.0
                        wait_time = min(max(wait_time, min_cd), 300.0) + random.uniform(1.0, 3.0) if min_cd > 0 else min(wait_time, random.uniform(1.0, 2.5))
                    time.sleep(wait_time)
                    headers = self.auth.get_headers()
                    throttle_retries += 1
                    continue
                if res.status_code != 429 and retries < Config.MAX_RETRIES:
                    time.sleep(wait_time)
                    headers = self.auth.get_headers()
                    retries += 1
                    continue

            return res

    def get_archive_mailbox_id(self, target_user: str) -> str:
        """
        Resolves the MBX:... identifier for the In-Place Archive via settings/exchange.
        """
        with self._lock:
            if target_user in self._archive_mbx_cache:
                return self._archive_mbx_cache[target_user]

        cached_mbx = self.db.get_folder_mapping(target_user, "__ARCHIVE_MAILBOX_ID__", is_archive=True)
        if cached_mbx and str(cached_mbx).startswith("MBX:"):
            with self._lock:
                self._archive_mbx_cache[target_user] = cached_mbx
            return cached_mbx

        url = f"{Config.GRAPH_API_BETA}/users/{target_user}/settings/exchange"
        try:
            res = self._request("GET", url, timeout=15)
            if res.status_code == 200:
                archive_mbx = res.json().get("inPlaceArchiveMailboxId")
                if archive_mbx:
                    self.db.save_folder_mapping(target_user, "__ARCHIVE_MAILBOX_ID__", archive_mbx, is_archive=True)
                    with self._lock:
                        self._archive_mbx_cache[target_user] = archive_mbx
                    return archive_mbx
        except Exception:
            pass
        return None

    def has_online_archive(self, target_user: str) -> bool:
        """
        Strict check for true M365 In-Place Online Archive mailbox.
        """
        return bool(self.get_archive_mailbox_id(target_user))

    def get_archive_root_id(self, target_user: str) -> str:
        """
        Resolves msgfolderroot ID in the Online Archive mailbox when supported,
        otherwise returns empty string so top-level folders resolve directly under /mailFolders.
        """
        cached_id = self.db.get_folder_mapping(target_user, "__TRUE_ONLINE_ARCHIVE_ROOT__", is_archive=True)
        if cached_id == "__TOP_LEVEL__":
            return ""

        mbx = self.get_archive_mailbox_id(target_user)
        if not mbx:
            raise RuntimeError(f"No auxiliary In-Place Online Archive mailbox found for {target_user}.")

        root_url = f"{Config.GRAPH_API_BETA}/users/{mbx}/mailFolders/msgfolderroot"
        try:
            res = self._request("GET", root_url, timeout=15)
            if res.status_code == 200 and res.json().get("id"):
                root_id = res.json()["id"]
                self.db.save_folder_mapping(target_user, "__TRUE_ONLINE_ARCHIVE_ROOT__", root_id, is_archive=True)
                return root_id
        except Exception:
            pass

        # Fall back to direct /mailFolders creation at top level rather than nesting under folders[0]
        return ""

    def get_or_create_archive_folder(self, target_user: str, folder_path_parts: list[str]) -> str:
        """
        Mirrors the folder structure inside the M365 Online Archive mailbox.
        Returns the target Archive Graph Folder ID.
        """
        full_path_str = "ARCHIVE/" + "/".join(folder_path_parts)
        cache_key = (target_user, full_path_str)

        with self._lock:
            if cache_key in self._folder_id_cache:
                return self._folder_id_cache[cache_key]

            cached_id = self.db.get_folder_mapping(target_user, full_path_str, is_archive=True)
            if cached_id:
                self._folder_id_cache[cache_key] = cached_id
                return cached_id

            mbx = self.get_archive_mailbox_id(target_user)
            target_context = mbx if mbx else target_user
            archive_root_id = self.get_archive_root_id(target_user)

            base_url = f"{Config.GRAPH_API_BETA}/users/{target_context}/mailFolders"

            parent_id = archive_root_id or None
            current_path_acc = []

            for index, folder_name in enumerate(folder_path_parts):
                current_path_acc.append(folder_name)
                partial_path = "ARCHIVE/" + "/".join(current_path_acc)
                partial_key = (target_user, partial_path)

                step_id = self._folder_id_cache.get(partial_key) or self.db.get_folder_mapping(target_user, partial_path, is_archive=True)
                if step_id:
                    self._folder_id_cache[partial_key] = step_id
                    parent_id = step_id
                    continue

                if index == 0:
                    normalized = folder_name.lower().strip()
                    if normalized in ARCHIVE_WELL_KNOWN_MAP:
                        wk_name = ARCHIVE_WELL_KNOWN_MAP[normalized]
                        wk_res = self._request("GET", f"{base_url}/{wk_name}?includeHiddenFolders=true", timeout=15)
                        if wk_res.status_code == 200 and wk_res.json().get("id"):
                            step_id = wk_res.json()["id"]
                            self.db.save_folder_mapping(target_user, partial_path, step_id, is_archive=True)
                            self._folder_id_cache[partial_key] = step_id
                            parent_id = step_id
                            continue

                safe_folder_name = folder_name.replace("'", "''")
                list_url = f"{base_url}/{parent_id}/childFolders" if parent_id else base_url
                filter_query = f"$filter=displayName eq '{safe_folder_name}'&includeHiddenFolders=true"
                res = self._request("GET", f"{list_url}?{filter_query}", timeout=15)

                found = False
                if res.status_code == 200 and res.json().get("value"):
                    step_id = res.json()["value"][0]["id"]
                    found = True

                if not found:
                    create_payload = {"displayName": folder_name}
                    create_res = self._request(
                        "POST",
                        f"{list_url}?includeHiddenFolders=true",
                        json=create_payload,
                        timeout=15
                    )
                    if create_res.status_code in (200, 201):
                        step_id = create_res.json()["id"]
                    elif create_res.status_code == 409 or "ErrorFolderExists" in create_res.text:
                        refetch = self._request("GET", f"{list_url}?{filter_query}", timeout=15)
                        if refetch.status_code == 200 and refetch.json().get("value"):
                            step_id = refetch.json()["value"][0]["id"]
                            found = True
                        else:
                            scan_res = self._request("GET", f"{list_url}?includeHiddenFolders=true&$top=100", timeout=15)
                            if scan_res.status_code == 200:
                                for candidate in scan_res.json().get("value", []):
                                    if candidate.get("displayName", "").strip().lower() == folder_name.strip().lower():
                                        step_id = candidate["id"]
                                        found = True
                                        break
                        if not found:
                            raise RuntimeError(f"Folder exists collision but could not resolve ID for '{folder_name}'")
                    else:
                        raise RuntimeError(f"Failed to create archive folder '{folder_name}' for {target_user}: {create_res.text}")

                self.db.save_folder_mapping(target_user, partial_path, step_id, is_archive=True)
                self._folder_id_cache[partial_key] = step_id
                parent_id = step_id

            return parent_id
