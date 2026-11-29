from config import Config
from auth.m365_auth import M365Auth
from graph.http import build_graph_session, execute_graph_request, paginate_graph_get

class MailboxSettingsManager:
    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth
        self.session = build_graph_session()
        self.last_error = None

    def configure_mailbox_regional_settings(
        self,
        target_user: str,
        timezone: str = "AUS Eastern Standard Time",
        locale: str = "en-AU",
        date_format: str = "dd/MM/yyyy",
        time_format: str = "HH:mm"
    ) -> bool:
        """
        Pre-configures mailbox language, date format, time format, and timezone.
        Eliminates the first-run browser setup prompt when users open Outlook on the Web (OWA)
        and guarantees date formatting adheres to enterprise standards.
        Requires MailboxSettings.ReadWrite.
        """
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailboxSettings"
        headers = self.auth.get_headers(content_type="application/json")

        payload = {
            "dateFormat": date_format,
            "timeFormat": time_format,
            "timeZone": timezone,
            "language": {
                "locale": locale,
                "displayName": "English (Australia)" if locale == "en-AU" else "English"
            }
        }

        try:
            res = execute_graph_request(self.auth, lambda: self.session.patch(url, headers=headers, json=payload, timeout=15), headers=headers)
            return res.status_code in (200, 204)
        except Exception:
            return False

    def sync_working_hours(self, target_user: str, working_hours_data: dict) -> bool:
        """
        Syncs Outlook Calendar Working Hours and TimeZone to Microsoft 365.
        Ensures team availability scheduling works accurately on Day 1.
        Requires MailboxSettings.ReadWrite.
        """
        if not working_hours_data:
            return True

        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailboxSettings/workingHours"
        headers = self.auth.get_headers(content_type="application/json")

        payload = {
            "daysOfWeek": working_hours_data.get("days_of_week", ["monday", "tuesday", "wednesday", "thursday", "friday"]),
            "startTime": working_hours_data.get("start_time", "08:30:00.0000000"),
            "endTime": working_hours_data.get("end_time", "17:00:00.0000000"),
            "timeZone": {
                "name": working_hours_data.get("time_zone", "AUS Eastern Standard Time")
            }
        }

        res = execute_graph_request(self.auth, lambda: self.session.patch(url, headers=headers, json=payload, timeout=15), headers=headers)
        return res.status_code in (200, 204)

    def sync_email_forwarding(self, target_user: str, forwarding_email: str, deliver_and_forward: bool = True) -> bool:
        """Replicates email forwarding natively using Microsoft Graph REST API."""
        if not forwarding_email:
            return True

        clean_forward = forwarding_email.strip().lower()
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders/inbox/messageRules"
        headers = self.auth.get_headers(content_type="application/json")

        rule_payload = {
            "displayName": f"Auto-Forward to {clean_forward}",
            "sequence": 1,
            "isEnabled": True,
            "conditions": {},
            "actions": {
                "forwardTo": [
                    {
                        "emailAddress": {
                            "address": clean_forward
                        }
                    }
                ],
                "stopProcessingRules": False
            }
        }

        if not deliver_and_forward:
            rule_payload["actions"]["delete"] = True

        res = execute_graph_request(self.auth, lambda: self.session.post(url, headers=headers, json=rule_payload, timeout=15), headers=headers)
        return res.status_code in (200, 201)

    def sync_proxy_addresses(self, target_user_guid: str, source_aliases: list[str]) -> bool:
        """Syncs secondary SMTP aliases (proxyAddresses) via Graph REST."""
        if not source_aliases:
            return True

        url = f"{Config.GRAPH_API_BASE}/users/{target_user_guid}"
        headers = self.auth.get_headers(content_type="application/json")

        res_current = execute_graph_request(self.auth, lambda: self.session.get(f"{url}?$select=proxyAddresses", headers=headers, timeout=15), headers=headers)
        if res_current.status_code != 200:
            return False

        current_proxies = set(res_current.json().get("proxyAddresses", []))
        modified = False
        for alias in source_aliases:
            clean = alias.strip().lower()
            if not clean:
                continue
            formatted = f"smtp:{clean}"
            if formatted not in current_proxies and f"SMTP:{clean}" not in current_proxies:
                current_proxies.add(formatted)
                modified = True

        if modified:
            patch_payload = {"proxyAddresses": list(current_proxies)}
            res_patch = execute_graph_request(self.auth, lambda: self.session.patch(url, headers=headers, json=patch_payload, timeout=15), headers=headers)
            return res_patch.status_code in (200, 204)

        return True

    def sync_automatic_replies(self, target_user: str, oof_settings: dict) -> bool:
        """Pushes Out-of-Office (Automatic Replies) via Graph REST."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailboxSettings/automaticRepliesSetting"
        headers = self.auth.get_headers(content_type="application/json")

        payload = {
            "status": oof_settings.get("status", "disabled"),
            "externalAudience": oof_settings.get("external_audience", "all"),
            "internalReplyMessage": oof_settings.get("internal_reply", ""),
            "externalReplyMessage": oof_settings.get("external_reply", "")
        }

        if oof_settings.get("scheduled_start") and oof_settings.get("scheduled_end"):
            payload["scheduledStartDateTime"] = {
                "dateTime": oof_settings["scheduled_start"],
                "timeZone": "Australia/Sydney"
            }
            payload["scheduledEndDateTime"] = {
                "dateTime": oof_settings["scheduled_end"],
                "timeZone": "Australia/Sydney"
            }

        res = execute_graph_request(self.auth, lambda: self.session.patch(url, headers=headers, json=payload, timeout=15), headers=headers)
        return res.status_code in (200, 204)

    def create_inbox_rule(self, target_user: str, rule_name: str, rule_payload: dict) -> bool:
        """Creates an Outlook Inbox Sorting Rule via Graph REST with full predicates, exceptions, and actions."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders/inbox/messageRules"
        headers = self.auth.get_headers(content_type="application/json")

        rule_data = {
            "displayName": (rule_name or "Migrated Rule")[:255],
            "sequence": max(1, int(rule_payload.get("sequence", 1) or 1)),
            "isEnabled": bool(rule_payload.get("is_enabled", True)),
            "conditions": rule_payload.get("conditions") or {},
            "actions": rule_payload.get("actions") or {},
        }
        if rule_payload.get("exceptions"):
            rule_data["exceptions"] = rule_payload["exceptions"]

        res = execute_graph_request(
            self.auth,
            lambda: self.session.post(url, headers=headers, json=rule_data, timeout=20),
            headers=headers,
        )
        if res.status_code in (200, 201):
            self.last_error = None
            return True
        self.last_error = f"HTTP {res.status_code}: {res.text}"
        return False

    def list_inbox_rules(self, target_user: str) -> list[dict]:
        """Lists existing Inbox messageRules in Microsoft 365."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders/inbox/messageRules?$top=200"
        return paginate_graph_get(self.session, self.auth, url)

    def delete_inbox_rule(self, target_user: str, rule_id: str) -> bool:
        """Deletes a specific Inbox messageRule (e.g., replacing an older empty placeholder rule)."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/mailFolders/inbox/messageRules/{rule_id}"
        headers = self.auth.get_headers()
        res = execute_graph_request(
            self.auth,
            lambda: self.session.delete(url, headers=headers, timeout=15),
            headers=headers,
        )
        return res.status_code in (200, 204)

    def list_master_categories(self, target_user: str) -> list[dict]:
        """Lists existing Outlook master categories in Microsoft 365."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/outlook/masterCategories?$top=200"
        return paginate_graph_get(self.session, self.auth, url)

    def sync_master_categories(self, target_user: str, categories: list[dict]) -> dict:
        """
        Mirrors Exchange Master Category names and preset colors (preset0..preset24 / none)
        into /users/{id}/outlook/masterCategories via MailboxSettings.ReadWrite.
        """
        stats = {"created": 0, "updated": 0, "skipped": 0, "errors": 0}
        if not categories:
            return stats

        existing_by_name = {}
        try:
            for item in self.list_master_categories(target_user):
                dn = (item.get("displayName") or "").strip().lower()
                if dn:
                    existing_by_name[dn] = item
        except Exception as ex:
            self.last_error = str(ex)
            stats["errors"] += 1
            return stats

        base_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/outlook/masterCategories"
        for cat in categories:
            name = (cat.get("displayName") or "").strip()
            if not name:
                continue
            color = (cat.get("color") or "none").strip()
            key = name.lower()

            if key in existing_by_name:
                cur_cat = existing_by_name[key]
                cur_color = (cur_cat.get("color") or "none").strip().lower()
                if cur_color == "none" and color != "none":
                    patch_url = f"{base_url}/{cur_cat['id']}"
                    headers = self.auth.get_headers(content_type="application/json")
                    res = execute_graph_request(
                        self.auth,
                        lambda u=patch_url, h=headers, c=color: self.session.patch(u, headers=h, json={"color": c}, timeout=15),
                        headers=headers,
                    )
                    if res.status_code in (200, 204):
                        stats["updated"] += 1
                    else:
                        stats["errors"] += 1
                else:
                    stats["skipped"] += 1
                continue

            headers = self.auth.get_headers(content_type="application/json")
            res = execute_graph_request(
                self.auth,
                lambda n=name, c=color, h=headers: self.session.post(base_url, headers=h, json={"displayName": n, "color": c}, timeout=15),
                headers=headers,
            )
            if res.status_code in (200, 201):
                stats["created"] += 1
                existing_by_name[key] = res.json() if res.content else {"displayName": name, "color": color}
            elif res.status_code == 409:
                stats["skipped"] += 1
            else:
                stats["errors"] += 1
                self.last_error = f"HTTP {res.status_code}: {res.text}"

        return stats

    def assign_full_access(self, target_mailbox: str, delegate_email: str) -> bool:
        """Grants FullAccess / Auto-mapping via Graph REST."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_mailbox}/mailboxSettings/userDelegates"
        headers = self.auth.get_headers(content_type="application/json")

        payload = {
            "user": {
                "emailAddress": {
                    "address": delegate_email
                }
            },
            "deliverMeetingRequests": "delegatesAndSendInformationToMe",
            "permissions": {
                "calendar": "editor",
                "inbox": "editor",
                "contacts": "editor"
            }
        }
        res = execute_graph_request(self.auth, lambda: self.session.post(url, headers=headers, json=payload, timeout=15), headers=headers)
        return res.status_code in (200, 201)

    def assign_send_on_behalf(self, target_mailbox: str, delegate_email: str) -> bool:
        """Grants SendOnBehalf via Graph REST."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_mailbox}"
        headers = self.auth.get_headers(content_type="application/json")

        payload = {
            "grantSendOnBehalfTo": [
                {"emailAddress": {"address": delegate_email}}
            ]
        }
        res = execute_graph_request(self.auth, lambda: self.session.patch(url, headers=headers, json=payload, timeout=15), headers=headers)
        return res.status_code in (200, 204)
