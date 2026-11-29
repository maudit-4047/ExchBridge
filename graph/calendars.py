import threading
from config import Config
from auth.m365_auth import M365Auth
from graph.http import build_graph_session, execute_graph_request, paginate_graph_get

class CalendarManager:
    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth
        self.session = build_graph_session(pool_connections=10, pool_maxsize=50)
        self._lock = threading.RLock()
        self._calendar_cache = {}

    @staticmethod
    def append_participants_to_body(body_text: str, organizer: str = "", required: list[str] = None, optional: list[str] = None, resources: list[str] = None) -> str:
        """Embeds organizer and attendee details cleanly into the event body without triggering Graph invite emails."""
        required = [x for x in (required or []) if x]
        optional = [x for x in (optional or []) if x]
        resources = [x for x in (resources or []) if x]
        if not (organizer or required or optional or resources):
            return body_text or ""

        marker = "--- Original Meeting Participants ---"
        existing = body_text or ""
        if marker in existing:
            return existing

        lines = [marker]
        if organizer:
            lines.append(f"Organizer: {organizer}")
        if required:
            lines.append(f"Required Attendees: {', '.join(required)}")
        if optional:
            lines.append(f"Optional Attendees: {', '.join(optional)}")
        if resources:
            lines.append(f"Resources: {', '.join(resources)}")

        is_html = "<html" in existing.lower() or "<p" in existing.lower() or "<div" in existing.lower() or "<br" in existing.lower()
        if is_html:
            block_html = "<br><br>" + "<br>".join(lines)
            idx = existing.lower().rfind("</body>")
            if idx != -1:
                return existing[:idx] + block_html + existing[idx:]
            return existing + block_html
        sep = "\n\n" if existing.strip() else ""
        return f"{existing}{sep}" + "\n".join(lines)

    def get_or_create_calendar(self, target_user: str, calendar_name: str) -> str:
        """Finds or creates a named secondary Outlook calendar in M365."""
        clean_name = (calendar_name or "").strip()
        cache_key = (target_user.lower(), clean_name.lower())
        with self._lock:
            if cache_key in self._calendar_cache:
                return self._calendar_cache[cache_key]

            list_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/calendars?$top=200"
            calendars = paginate_graph_get(self.session, self.auth, list_url)
            for cal in calendars:
                if (cal.get("name") or "").strip().lower() == clean_name.lower():
                    self._calendar_cache[cache_key] = cal["id"]
                    return cal["id"]

            headers = self.auth.get_headers(content_type="application/json")
            create_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/calendars"
            res = execute_graph_request(
                self.auth,
                lambda: self.session.post(create_url, headers=headers, json={"name": clean_name}, timeout=20),
                headers=headers,
            )
            if res.status_code not in (200, 201):
                raise RuntimeError(f"Failed creating secondary calendar '{clean_name}': {res.text}")
            cal_id = res.json()["id"]
            self._calendar_cache[cache_key] = cal_id
            return cal_id

    def build_payload(self, event_data: dict, include_recurrence: bool = True) -> dict:
        """Constructs an event payload with categories, recurrence, timezone normalization, and zero attendee spam."""
        start_val = event_data.get("start_dt") or event_data.get("start_iso", "")
        end_val = event_data.get("end_dt") or event_data.get("end_iso", "")
        if "+" in start_val:
            start_val = start_val.split("+")[0]
        if start_val.endswith("Z"):
            start_val = start_val[:-1]
        if "+" in end_val:
            end_val = end_val.split("+")[0]
        if end_val.endswith("Z"):
            end_val = end_val[:-1]

        is_all_day = bool(event_data.get("is_all_day", False))
        if is_all_day and start_val and end_val:
            try:
                from datetime import datetime, timedelta
                s_dt = datetime.fromisoformat(start_val).replace(hour=0, minute=0, second=0, microsecond=0)
                e_dt = datetime.fromisoformat(end_val)
                # Microsoft Graph strictly enforces: All-day events MUST have duration of at least 24h
                if e_dt <= s_dt or (e_dt - s_dt) < timedelta(hours=24):
                    e_dt = s_dt + timedelta(days=1)
                elif e_dt.hour != 0 or e_dt.minute != 0:
                    e_dt = (e_dt + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
                start_val = s_dt.isoformat()
                end_val = e_dt.isoformat()
            except Exception:
                pass

        body_str = self.append_participants_to_body(
            event_data.get("body", ""),
            organizer=event_data.get("organizer", ""),
            required=event_data.get("required_attendees"),
            optional=event_data.get("optional_attendees"),
            resources=event_data.get("resources"),
        )

        payload = {
            "subject": event_data.get("subject", "Migrated Event"),
            "body": {
                "contentType": "HTML" if "<" in body_str else "Text",
                "content": body_str
            },
            "start": {
                "dateTime": start_val,
                "timeZone": event_data.get("timezone", "UTC")
            },
            "end": {
                "dateTime": end_val,
                "timeZone": event_data.get("timezone", "UTC")
            },
            "location": {
                "displayName": event_data.get("location", "")
            },
            "isAllDay": is_all_day
        }

        cats = [str(c).strip() for c in (event_data.get("categories") or []) if str(c).strip()]
        if cats:
            payload["categories"] = cats

        if event_data.get("show_as"):
            payload["showAs"] = event_data["show_as"]
        if event_data.get("sensitivity"):
            payload["sensitivity"] = event_data["sensitivity"]
        if event_data.get("is_reminder_on") is not None:
            payload["isReminderOn"] = bool(event_data["is_reminder_on"])
            if event_data.get("reminder_minutes") is not None:
                payload["reminderMinutesBeforeStart"] = int(event_data["reminder_minutes"])

        if include_recurrence and event_data.get("recurrence"):
            payload["recurrence"] = event_data["recurrence"]

        return payload

    def create_event(self, target_user: str, event_data: dict, calendar_id: str = None) -> str:
        """Creates a calendar event in the default or named calendar."""
        path = f"calendars/{calendar_id}/events" if calendar_id else "events"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}"
        headers = self.auth.get_headers(content_type="application/json")
        payload = self.build_payload(event_data, include_recurrence=True)

        res = execute_graph_request(
            self.auth,
            lambda: self.session.post(url, headers=headers, json=payload, timeout=20),
            headers=headers,
        )
        if res.status_code == 400 and "recurrence" in payload:
            fallback_payload = self.build_payload(event_data, include_recurrence=False)
            res = execute_graph_request(
                self.auth,
                lambda: self.session.post(url, headers=headers, json=fallback_payload, timeout=20),
                headers=headers,
            )
        if res.status_code not in (200, 201):
            raise RuntimeError(f"Microsoft Graph API Error {res.status_code}: {res.text}")
        return res.json().get("id") or "migrated-event"

    def create_events_batch(self, target_user: str, items_batch: list[tuple[str, dict]], calendar_id: str = None) -> list[tuple[str, str, str]]:
        """
        Creates up to 20 calendar events in a single HTTP POST request using Microsoft Graph $batch API.
        Automatically retries individual items without recurrence if Graph rejects a legacy recurrence rule.
        """
        if not items_batch:
            return []

        batch_requests = []
        id_map = {}
        data_map = {}
        rel_path = f"/users/{target_user}/calendars/{calendar_id}/events" if calendar_id else f"/users/{target_user}/events"
        for idx, (item_id, event_data) in enumerate(items_batch):
            req_id = str(idx + 1)
            id_map[req_id] = item_id
            data_map[item_id] = event_data
            payload = self.build_payload(event_data, include_recurrence=True)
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
                    created_id = body.get("id") or "migrated-event"
                    results.append((orig_item_id, created_id, None))
                elif status == 400 and data_map.get(orig_item_id, {}).get("recurrence"):
                    try:
                        single_url = f"{Config.GRAPH_API_BASE}{rel_path}"
                        fb_headers = self.auth.get_headers(content_type="application/json")
                        fb_payload = self.build_payload(data_map[orig_item_id], include_recurrence=False)
                        fb_res = execute_graph_request(
                            self.auth,
                            lambda: self.session.post(single_url, headers=fb_headers, json=fb_payload, timeout=20),
                            headers=fb_headers,
                        )
                        if fb_res.status_code in (200, 201):
                            results.append((orig_item_id, fb_res.json().get("id") or "migrated-event", None))
                            continue
                    except Exception:
                        pass
                    err_msg = body.get("error", {}).get("message", f"HTTP {status}")
                    results.append((orig_item_id, None, err_msg))
                else:
                    err_msg = body.get("error", {}).get("message", f"HTTP {status}")
                    results.append((orig_item_id, None, err_msg))
        else:
            for item_id, _ in items_batch:
                results.append((item_id, None, f"Batch HTTP {res.status_code}: {res.text}"))

        return results

    def list_events(self, target_user: str, calendar_id: str = None) -> list[dict]:
        """Lists existing events for backfill matching without duplicating entries."""
        path = f"calendars/{calendar_id}/events" if calendar_id else "events"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}?$select=id,subject,start,end,isAllDay,categories,recurrence,body&$top=200"
        return paginate_graph_get(self.session, self.auth, url)

    def update_event(self, target_user: str, event_id: str, patch_payload: dict, calendar_id: str = None) -> bool:
        """Patches an existing event (used during backfill for categories, participants body, or recurrence)."""
        if not patch_payload:
            return True
        path = f"calendars/{calendar_id}/events/{event_id}" if calendar_id else f"events/{event_id}"
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/{path}"
        headers = self.auth.get_headers(content_type="application/json")
        res = execute_graph_request(
            self.auth,
            lambda: self.session.patch(url, headers=headers, json=patch_payload, timeout=20),
            headers=headers,
        )
        if res.status_code == 400 and "recurrence" in patch_payload:
            reduced = {k: v for k, v in patch_payload.items() if k != "recurrence"}
            if not reduced:
                return False
            res = execute_graph_request(
                self.auth,
                lambda: self.session.patch(url, headers=headers, json=reduced, timeout=20),
                headers=headers,
            )
        return res.status_code in (200, 204)

