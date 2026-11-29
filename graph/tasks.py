import threading
from config import Config
from auth.m365_auth import M365Auth
from graph.http import build_graph_session, execute_graph_request, paginate_graph_get


class MissingTasksPermissionError(PermissionError):
    """Raised when Entra ID app registrations lack Tasks.ReadWrite.All admin consent."""


class TaskManager:
    """Migrates Exchange Tasks and Task subfolders into Microsoft To Do via Graph API."""

    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth
        self.session = build_graph_session()
        self._lock = threading.RLock()
        self._list_cache = {}

    @staticmethod
    def _ensure_permission(res):
        if res.status_code in (401, 403):
            raise MissingTasksPermissionError(
                f"HTTP {res.status_code} accessing To Do Tasks (grant Tasks.ReadWrite.All application permission + admin consent): {res.text}"
            )

    def get_or_create_task_list(self, target_user: str, list_name: str = None) -> str:
        """Resolves default To Do task list or creates a named task list for custom folders."""
        key_name = (list_name or "__default__").strip()
        cache_key = (target_user.lower(), key_name.lower())
        with self._lock:
            if cache_key in self._list_cache:
                return self._list_cache[cache_key]

            headers = self.auth.get_headers()
            url = f"{Config.GRAPH_API_BASE}/users/{target_user}/todo/lists?$top=200"
            lists = []
            next_url = url
            while next_url:
                headers = self.auth.get_headers()
                res = execute_graph_request(self.auth, lambda u=next_url, h=headers: self.session.get(u, headers=h, timeout=20), headers=headers)
                self._ensure_permission(res)
                if res.status_code != 200:
                    raise RuntimeError(f"Failed listing To Do task lists ({res.status_code}): {res.text}")
                data = res.json() if res.content else {}
                lists.extend(data.get("value", []))
                next_url = data.get("@odata.nextLink")

            if not list_name or list_name.strip().lower() in ("tasks", "to do"):
                for item in lists:
                    if item.get("wellknownListName") == "defaultList":
                        self._list_cache[cache_key] = item["id"]
                        return item["id"]
                if lists:
                    self._list_cache[cache_key] = lists[0]["id"]
                    return lists[0]["id"]

            for item in lists:
                if (item.get("displayName") or "").strip().lower() == key_name.lower():
                    self._list_cache[cache_key] = item["id"]
                    return item["id"]

            create_headers = self.auth.get_headers(content_type="application/json")
            create_url = f"{Config.GRAPH_API_BASE}/users/{target_user}/todo/lists"
            create_res = execute_graph_request(
                self.auth,
                lambda: self.session.post(create_url, headers=create_headers, json={"displayName": key_name}, timeout=20),
                headers=create_headers,
            )
            self._ensure_permission(create_res)
            if create_res.status_code not in (200, 201):
                raise RuntimeError(f"Failed creating To Do task list '{key_name}': {create_res.text}")
            list_id = create_res.json()["id"]
            self._list_cache[cache_key] = list_id
            return list_id

    def list_tasks(self, target_user: str, list_id: str) -> list[dict]:
        """Lists existing tasks in a To Do list for backfill deduplication."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/todo/lists/{list_id}/tasks?$top=200"
        try:
            return paginate_graph_get(self.session, self.auth, url)
        except RuntimeError as ex:
            if "401" in str(ex) or "403" in str(ex):
                raise MissingTasksPermissionError(str(ex)) from ex
            raise

    @staticmethod
    def _clean_dt(dt_iso: str) -> str:
        if not dt_iso:
            return ""
        val = str(dt_iso)
        if "+" in val:
            val = val.split("+")[0]
        if val.endswith("Z"):
            val = val[:-1]
        return val

    def build_payload(self, task_data: dict) -> dict:
        """Builds a Microsoft Graph todoTask payload."""
        status_map = {
            "notstarted": "notStarted",
            "inprogress": "inProgress",
            "completed": "completed",
            "waitingonothers": "waitingOnOthers",
            "deferred": "deferred",
        }
        imp_map = {"low": "low", "normal": "normal", "high": "high"}
        tz = task_data.get("timezone") or "UTC"

        payload = {
            "title": (task_data.get("title") or "Untitled Task")[:255],
            "importance": imp_map.get(str(task_data.get("importance") or "normal").lower(), "normal"),
            "status": status_map.get(str(task_data.get("status") or "notstarted").lower(), "notStarted"),
        }

        body_text = task_data.get("body") or ""
        if body_text:
            is_html = "<html" in body_text.lower() or "<p" in body_text.lower() or "<div" in body_text.lower()
            payload["body"] = {
                "contentType": "html" if is_html else "text",
                "content": body_text,
            }

        if task_data.get("start_iso"):
            payload["startDateTime"] = {"dateTime": self._clean_dt(task_data["start_iso"]), "timeZone": tz}
        if task_data.get("due_iso"):
            payload["dueDateTime"] = {"dateTime": self._clean_dt(task_data["due_iso"]), "timeZone": tz}
        if task_data.get("completed_iso") and payload["status"] == "completed":
            payload["completedDateTime"] = {"dateTime": self._clean_dt(task_data["completed_iso"]), "timeZone": tz}

        if task_data.get("is_reminder_on") and task_data.get("reminder_iso"):
            payload["isReminderOn"] = True
            payload["reminderDateTime"] = {"dateTime": self._clean_dt(task_data["reminder_iso"]), "timeZone": tz}

        cats = [str(c).strip() for c in (task_data.get("categories") or []) if str(c).strip()]
        if cats:
            payload["categories"] = cats

        return payload

    def create_task(self, target_user: str, list_id: str, task_data: dict) -> str:
        """Creates a single todoTask in the specified Microsoft To Do list."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/todo/lists/{list_id}/tasks"
        headers = self.auth.get_headers(content_type="application/json")
        payload = self.build_payload(task_data)
        res = execute_graph_request(
            self.auth,
            lambda: self.session.post(url, headers=headers, json=payload, timeout=20),
            headers=headers,
        )
        self._ensure_permission(res)
        if res.status_code not in (200, 201):
            raise RuntimeError(f"Task creation failed ({res.status_code}): {res.text}")
        return res.json().get("id") or "migrated-task"

    def update_task(self, target_user: str, list_id: str, task_id: str, patch_payload: dict) -> bool:
        """Patches an existing todoTask (used during backfill)."""
        url = f"{Config.GRAPH_API_BASE}/users/{target_user}/todo/lists/{list_id}/tasks/{task_id}"
        headers = self.auth.get_headers(content_type="application/json")
        res = execute_graph_request(
            self.auth,
            lambda: self.session.patch(url, headers=headers, json=patch_payload, timeout=20),
            headers=headers,
        )
        self._ensure_permission(res)
        return res.status_code in (200, 204)
