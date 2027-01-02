import threading
from config import Config
from auth.m365_auth import M365Auth
from graph.http import build_graph_session, execute_graph_request, paginate_graph_get

class ContactManager:
    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth
        self.session = build_graph_session(pool_connections=10, pool_maxsize=50)
        self._lock = threading.RLock()
        self._folder_cache = {}

    def get_or_create_contact_folder(self, target_user: str, folder_path_parts: list[str]) -> str:
        """Resolves or creates nested Outlook contactFolders under the user mailbox."""
        path_key = "/".join(folder_path_parts)
        cache_key = (target_user.lower(), path_key.lower())
        with self._lock:
            if cache_key in self._folder_cache:
                return self._folder_cache[cache_key]

            parent_id = None
            acc = []
            for segment in folder_path_parts:
                acc.append(segment)
                partial_key = (target_user.lower(), "/".join(acc).lower())
                if partial_key in self._folder_cache:
                    parent_id = self._folder_cache[partial_key]
                    continue

                base = (
                    f"{Config.GRAPH_API_BASE}/users/{target_user}/contactFolders/{parent_id}/childFolders"
                    if parent_id
                    else f"{Config.GRAPH_API_BASE}/users/{target_user}/contactFolders"
                )
                existing = paginate_graph_get(self.session, self.auth, f"{base}?$top=200")
                step_id = None
                for candidate in existing:
                    if (candidate.get("displayName") or "").strip().lower() == segment.strip().lower():
                        step_id = candidate["id"]
                        break

                if not step_id:
                    headers = self.auth.get_headers(content_type="application/json")
                    create_res = execute_graph_request(
                        self.auth,
                        lambda: self.session.post(base, headers=headers, json={"displayName": segment}, timeout=20),
                        headers=headers,
                    )
                    if create_res.status_code not in (200, 201):
                        raise RuntimeError(f"Failed creating contact folder '{segment}': {create_res.text}")
                    step_id = create_res.json()["id"]

                self._folder_cache[partial_key] = step_id
                parent_id = step_id

            return parent_id

    def build_payload(self, contact_data: dict) -> dict:
        """Constructs a sparse JSON payload containing non-empty fields and Outlook categories."""
        payload = {}
        disp_name = contact_data.get("display_name") or "Contact"
        payload["displayName"] = disp_name

        if contact_data.get("first_name"):
            payload["givenName"] = contact_data["first_name"]
        if contact_data.get("last_name"):
            payload["surname"] = contact_data["last_name"]
        if contact_data.get("company_name"):
            payload["companyName"] = contact_data["company_name"]
        if contact_data.get("job_title"):
            payload["jobTitle"] = contact_data["job_title"]
        if contact_data.get("department"):
            payload["department"] = contact_data["department"]
        if contact_data.get("office_location"):
            payload["officeLocation"] = contact_data["office_location"]
        if contact_data.get("mobile_phone"):
            payload["mobilePhone"] = contact_data["mobile_phone"]
        if contact_data.get("business_phones"):
            b_phones = list(dict.fromkeys(str(p).strip() for p in contact_data["business_phones"] if str(p).strip()))
            if b_phones:
                # Microsoft Graph strictly rejects more than 2 businessPhones entries.
                payload["businessPhones"] = b_phones[:2]
        if contact_data.get("home_phones"):
            h_phones = list(dict.fromkeys(str(p).strip() for p in contact_data["home_phones"] if str(p).strip()))
            if h_phones:
                payload["homePhones"] = h_phones[:2]
        if contact_data.get("emails"):
            payload["emailAddresses"] = [
                {"address": email, "name": disp_name}
                for email in contact_data["emails"] if email
            ]
        if contact_data.get("personal_notes"):
            payload["personalNotes"] = str(contact_data["personal_notes"])
        cats = [str(c).strip() for c in (contact_data.get("categories") or []) if str(c).strip()]
        if cats:
            payload["categories"] = cats

        return payload

    def create_contact(self, target_user: str, contact_data: dict, folder_id: str = None) -> str:
        """Creates a single contact in the default Contacts folder or specified contactFolder."""
        path = f"contactFolders/{folder_id}/contacts" if folder_id else "contacts"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}"
        headers = self.auth.get_headers(content_type="application/json")
        payload = self.build_payload(contact_data)

        res = execute_graph_request(
            self.auth,
            lambda: self.session.post(url, headers=headers, json=payload, timeout=20),
            headers=headers,
        )
        if res.status_code in (200, 201):
            return res.json().get("id")
        raise RuntimeError(f"Contact creation failed: HTTP {res.status_code} - {res.text}")

    def create_contacts_batch(self, target_user: str, items_batch: list[tuple[str, dict]], folder_id: str = None) -> list[tuple[str, str, str]]:
        """
        Creates up to 20 contacts in a single HTTP POST request using Microsoft Graph $batch API.
        Takes a list of (item_id, contact_data).
        Returns list of (item_id, created_contact_id, error_message).
        """
        if not items_batch:
            return []

        # Graph $batch allows up to 20 requests per batch
        batch_requests = []
        id_map = {}
        rel_path = f"/users/{target_user}/contactFolders/{folder_id}/contacts" if folder_id else f"/users/{target_user}/contacts"
        for idx, (item_id, contact_data) in enumerate(items_batch):
            req_id = str(idx + 1)
            id_map[req_id] = item_id
            payload = self.build_payload(contact_data)
            batch_requests.append({
                "id": req_id,
                "method": "POST",
                "url": rel_path,
                "headers": {"Content-Type": "application/json"},
                "body": payload
            })

        batch_url = f"{Config.GRAPH_API_BASE}/$batch"
        headers = self.auth.get_headers(content_type="application/json")
        res = execute_graph_request(
            self.auth,
            lambda: self.session.post(batch_url, headers=headers, json={"requests": batch_requests}, timeout=30),
            headers=headers,
        )

        results = []
        if res.status_code == 200:
            responses = res.json().get("responses", [])
            for r in responses:
                req_id = r.get("id")
                orig_item_id = id_map.get(req_id, "unknown")
                status = r.get("status", 500)
                body = r.get("body", {})

                if status in (200, 201):
                    created_id = body.get("id") or "migrated-contact"
                    results.append((orig_item_id, created_id, None))
                else:
                    err_msg = body.get("error", {}).get("message", f"HTTP {status}")
                    results.append((orig_item_id, None, err_msg))
        else:
            # Batch call level failure: fallback to reporting all as failed
            for item_id, _ in items_batch:
                results.append((item_id, None, f"Batch HTTP {res.status_code}: {res.text}"))

        return results

    def list_contacts(self, target_user: str, folder_id: str = None) -> list[dict]:
        """Lists existing contacts for backfill matching."""
        path = f"contactFolders/{folder_id}/contacts" if folder_id else "contacts"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}?$select=id,displayName,emailAddresses,mobilePhone,categories,personalNotes&$top=200"
        return paginate_graph_get(self.session, self.auth, url)

    def update_contact(self, target_user: str, contact_id: str, patch_payload: dict, folder_id: str = None) -> bool:
        """Patches an existing contact (used during backfill for categories)."""
        if not patch_payload:
            return True
        path = f"contactFolders/{folder_id}/contacts/{contact_id}" if folder_id else f"contacts/{contact_id}"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}"
        headers = self.auth.get_headers(content_type="application/json")
        res = execute_graph_request(
            self.auth,
            lambda: self.session.patch(url, headers=headers, json=patch_payload, timeout=20),
            headers=headers,
        )
        return res.status_code in (200, 204)


