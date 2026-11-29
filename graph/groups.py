import requests
from config import Config
from auth.m365_auth import M365Auth

class GroupManager:
    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth

    def get_or_create_distribution_list(self, display_name: str, primary_smtp: str, member_emails: list[str] = None) -> str:
        """
        Idempotent Distribution Group Manager.
        - If group already exists -> reuses existing group without error.
        - If member already in group -> skips without HTTP 400/409 duplicate errors.
        - Supports multiple users in the same distribution group seamlessly.
        """
        headers = self.auth.get_headers(content_type="application/json")
        clean_email = primary_smtp.strip().lower()
        mail_nickname = clean_email.split("@")[0]

        # 1. Check if group already exists (by email or mailNickname)
        search_url = f"{Config.GRAPH_API_BASE}/groups?$filter=mail eq '{clean_email}' or mailNickname eq '{mail_nickname}'"
        res_search = requests.get(search_url, headers=headers)
        
        group_id = None
        if res_search.status_code == 200 and res_search.json().get("value"):
            group_id = res_search.json()["value"][0]["id"]
            # Group exists already! Simply ensure members are synced
            if member_emails:
                self._add_group_members_idempotent(group_id, member_emails)
            return group_id

        # 2. Group does not exist -> Create it cleanly
        create_url = f"{Config.GRAPH_API_BASE}/groups"
        payload = {
            "displayName": display_name,
            "mailNickname": mail_nickname,
            "mail": clean_email,
            "mailEnabled": True,
            "securityEnabled": True,
            "groupTypes": []
        }

        res = requests.post(create_url, headers=headers, json=payload)
        
        # If created successfully
        if res.status_code in (200, 201):
            group_id = res.json()["id"]
            if member_emails:
                self._add_group_members_idempotent(group_id, member_emails)
            return group_id
        
        # Handle race condition: If another process created it simultaneously (HTTP 409 Conflict)
        if res.status_code == 409 or "already exists" in res.text.lower():
            res_retry = requests.get(search_url, headers=headers)
            if res_retry.status_code == 200 and res_retry.json().get("value"):
                group_id = res_retry.json()["value"][0]["id"]
                if member_emails:
                    self._add_group_members_idempotent(group_id, member_emails)
                return group_id

        raise RuntimeError(f"Failed to create Distribution List '{display_name}': HTTP {res.status_code} - {res.text}")

    def _add_group_members_idempotent(self, group_id: str, member_emails: list[str]):
        """
        Fetches current group members first to avoid duplicate member errors (HTTP 400).
        Only adds users who are not already members.
        """
        headers = self.auth.get_headers(content_type="application/json")
        
        # 1. Fetch existing group members to prevent duplicate addition errors
        members_url = f"{Config.GRAPH_API_BASE}/groups/{group_id}/members?$select=id,mail,userPrincipalName&$top=999"
        res_current_members = requests.get(members_url, headers=headers)
        
        existing_member_ids = set()
        existing_member_emails = set()
        
        if res_current_members.status_code == 200:
            for m in res_current_members.json().get("value", []):
                existing_member_ids.add(m.get("id"))
                if m.get("mail"):
                    existing_member_emails.add(m["mail"].lower())
                if m.get("userPrincipalName"):
                    existing_member_emails.add(m["userPrincipalName"].lower())

        # 2. Add each user safely
        for email in member_emails:
            clean = email.strip().lower()
            if not clean:
                continue

            # Skip if already a member!
            if clean in existing_member_emails:
                continue

            # Lookup target user ID in M365
            user_url = f"{Config.GRAPH_API_BASE}/users/{clean}?$select=id"
            res_user = requests.get(user_url, headers=headers)
            if res_user.status_code == 200:
                user_id = res_user.json()["id"]
                
                if user_id in existing_member_ids:
                    continue

                add_url = f"{Config.GRAPH_API_BASE}/groups/{group_id}/members/$ref"
                member_payload = {
                    "@odata.id": f"https://graph.microsoft.com/v1.0/directoryObjects/{user_id}"
                }
                requests.post(add_url, headers=headers, json=member_payload)
                existing_member_ids.add(user_id)
                existing_member_emails.add(clean)
