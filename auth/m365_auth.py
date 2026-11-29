import time
import threading
import msal
from config import Config

class M365Auth:
    """
    Microsoft 365 Authentication Manager with Multi-App Registration Pooling.
    Distributes API load across multiple Azure AD App Registrations to circumvent
    Microsoft Graph's 10-minute token bucket rate limit (HTTP 429 Retry-After 280s).
    """

    def __init__(self, tenant_id: str = None, app_pool: list[dict] = None):
        self.tenant_id = tenant_id or Config.M365_TENANT_ID
        self._lock = threading.Lock()
        self._current_index = 0

        # Discover configured app pool
        configured_pool = app_pool if app_pool is not None else Config.get_m365_app_pool()
        if not configured_pool and Config.M365_CLIENT_ID and Config.M365_CLIENT_SECRET:
            configured_pool = [{
                "client_id": Config.M365_CLIENT_ID,
                "client_secret": Config.M365_CLIENT_SECRET,
                "name": "App-1 (Default)"
            }]

        self._apps = []
        authority = f"https://login.microsoftonline.com/{self.tenant_id}"
        for entry in (configured_pool or []):
            cid = entry.get("client_id", "").strip()
            csec = entry.get("client_secret", "").strip()
            name = entry.get("name") or cid[:8]
            if cid and csec:
                msal_app = msal.ConfidentialClientApplication(
                    client_id=cid,
                    client_credential=csec,
                    authority=authority
                )
                self._apps.append({
                    "client_id": cid,
                    "name": name,
                    "msal_app": msal_app,
                    "token": None,
                    "expires_at": 0.0,
                    "throttled_until": 0.0
                })

        if not self._apps:
            # Fallback initialization if secrets are empty (e.g. initial dry run / setup)
            self._apps.append({
                "client_id": Config.M365_CLIENT_ID or "placeholder",
                "name": "App-Placeholder",
                "msal_app": None,
                "token": None,
                "expires_at": 0.0,
                "throttled_until": 0.0
            })

    @property
    def pool_size(self) -> int:
        return len(self._apps)

    def get_access_token(self, app_index: int = None, force_refresh: bool = False) -> str:
        """
        Returns a valid Graph API access token.
        If app_index is None, automatically selects an unthrottled app from the pool
        via round-robin distribution. Auto-refreshes tokens 5 minutes prior to expiry.
        """
        now = time.time()
        with self._lock:
            selected_idx = None
            if app_index is not None and 0 <= app_index < len(self._apps):
                # Use assigned app if it is healthy (not currently throttled)
                if now >= self._apps[app_index]["throttled_until"]:
                    selected_idx = app_index

            if selected_idx is None:
                # Find an app candidate that is not currently throttled via round-robin
                for offset in range(len(self._apps)):
                    candidate_idx = (self._current_index + offset) % len(self._apps)
                    if now >= self._apps[candidate_idx]["throttled_until"]:
                        selected_idx = candidate_idx
                        self._current_index = (candidate_idx + 1) % len(self._apps)
                        break

                # If all apps are currently throttled, pick the one whose cooldown expires earliest
                if selected_idx is None:
                    selected_idx = min(range(len(self._apps)), key=lambda i: self._apps[i]["throttled_until"])

            app_entry = self._apps[selected_idx]

            # Return cached token if valid
            if not force_refresh and app_entry["token"] and now < (app_entry["expires_at"] - 300):
                return app_entry["token"]

            if not app_entry["msal_app"]:
                raise RuntimeError("MSAL application is not configured. Check M365_CLIENT_ID and M365_CLIENT_SECRET.")

            scopes = ["https://graph.microsoft.com/.default"]
            result = app_entry["msal_app"].acquire_token_for_client(scopes=scopes)

            if "access_token" in result:
                app_entry["token"] = result["access_token"]
                app_entry["expires_at"] = now + result.get("expires_in", 3600)
                return app_entry["token"]
            else:
                err = result.get("error_description", result.get("error"))
                raise RuntimeError(f"Failed to acquire M365 token for {app_entry['name']}: {err}")

    def get_headers(self, content_type: str = "application/json", app_index: int = None) -> dict:
        """Returns standard HTTP headers authorized with a token from the app pool."""
        headers = {
            "Authorization": f"Bearer {self.get_access_token(app_index=app_index)}"
        }
        if content_type:
            headers["Content-Type"] = content_type
        return headers

    def report_throttle(self, retry_after: float = 60.0, current_token: str = None) -> int:
        """
        Reports that an App Registration received an HTTP 429 throttle response.
        Marks the active App Registration as throttled and immediately rotates to
        the next unthrottled App Registration in the pool.
        Returns the new active pool index.
        """
        now = time.time()
        with self._lock:
            target_idx = None
            if current_token:
                for i, app_entry in enumerate(self._apps):
                    if app_entry["token"] == current_token:
                        target_idx = i
                        break

            if target_idx is None:
                target_idx = (self._current_index - 1) % len(self._apps)

            app_entry = self._apps[target_idx]
            app_entry["throttled_until"] = now + max(5.0, retry_after)
            app_name = app_entry["name"]

            # Advance to the next unthrottled app
            for offset in range(1, len(self._apps) + 1):
                next_idx = (target_idx + offset) % len(self._apps)
                if now >= self._apps[next_idx]["throttled_until"]:
                    self._current_index = next_idx
                    next_app = self._apps[next_idx]["name"]
                    print(f"      [POOL] App '{app_name}' throttled for {retry_after:.0f}s. Rotated to '{next_app}'.")
                    return next_idx

            # All apps throttled: point to whichever app cools down earliest
            earliest_idx = min(range(len(self._apps)), key=lambda i: self._apps[i]["throttled_until"])
            self._current_index = earliest_idx
            cooldown_sec = max(1.0, self._apps[earliest_idx]["throttled_until"] - now)
            earliest_name = self._apps[earliest_idx]["name"]
            print(f"      [POOL] ALL {len(self._apps)} apps throttled! Next available: '{earliest_name}' in {cooldown_sec:.0f}s.")
            return earliest_idx

    def get_min_cooldown_seconds(self) -> float:
        """Returns 0.0 if at least one app is ready, otherwise seconds until the earliest app cools down."""
        now = time.time()
        with self._lock:
            ready = [app for app in self._apps if now >= app["throttled_until"]]
            if ready:
                return 0.0
            earliest = min(app["throttled_until"] for app in self._apps)
            return max(1.0, earliest - now)

    def rotate_app(self) -> int:
        """Manually rotates to the next App Registration in the pool."""
        with self._lock:
            self._current_index = (self._current_index + 1) % len(self._apps)
            return self._current_index

    def get_pool_status(self) -> list[dict]:
        """Returns diagnostic status of all registered applications in the pool."""
        now = time.time()
        status = []
        with self._lock:
            for i, app in enumerate(self._apps):
                is_throttled = now < app["throttled_until"]
                remaining = max(0, int(app["throttled_until"] - now)) if is_throttled else 0
                status.append({
                    "index": i,
                    "name": app["name"],
                    "client_id": app["client_id"],
                    "is_throttled": is_throttled,
                    "throttle_remaining_sec": remaining,
                    "token_cached": bool(app["token"])
                })
        return status
