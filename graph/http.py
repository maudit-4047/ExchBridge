import random
import time
from urllib.parse import urlparse
import requests
from requests.adapters import HTTPAdapter
from config import Config
from auth.m365_auth import M365Auth


class GraphSession(requests.Session):
    """HTTP session that preserves Bearer auth across Microsoft 308 redirects."""

    def rebuild_auth(self, prepared_request, response):
        super().rebuild_auth(prepared_request, response)
        if "Authorization" not in prepared_request.headers and "Authorization" in response.request.headers:
            host = (urlparse(prepared_request.url).hostname or "").lower()
            if host.endswith((".microsoft.com", ".office365.com", ".office.com")):
                prepared_request.headers["Authorization"] = response.request.headers["Authorization"]


def build_graph_session(pool_connections: int = 10, pool_maxsize: int = 50) -> GraphSession:
    """Builds a pooled GraphSession for HTTP calls."""
    session = GraphSession()
    adapter = HTTPAdapter(pool_connections=pool_connections, pool_maxsize=pool_maxsize, max_retries=0)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


def execute_graph_request(
    auth: M365Auth,
    request_func,
    headers: dict = None,
    retry_404: bool = False,
):
    """
    Executes a Microsoft Graph HTTP call with exponential backoff and multi-app 429 rotation.
    """
    retries = 0
    throttle_retries = 0
    pool_size = getattr(auth, "pool_size", 1) or 1
    max_throttle_retries = max(Config.MAX_RETRIES, pool_size + 3)
    backoff = 1.5

    while retries <= Config.MAX_RETRIES and throttle_retries <= max_throttle_retries:
        try:
            res = request_func()
        except requests.exceptions.RequestException:
            if retries >= Config.MAX_RETRIES:
                raise
            wait_time = (backoff ** retries) + random.uniform(0.5, 1.5)
            time.sleep(wait_time)
            retries += 1
            continue

        if res.status_code == 429:
            retry_header = res.headers.get("Retry-After")
            if retry_header and retry_header.isdigit():
                wait_time = int(retry_header) + random.uniform(0.5, 1.5)
            else:
                wait_time = min(120, (backoff ** throttle_retries) + random.uniform(0.5, 1.5))

            if pool_size > 1:
                curr_token = headers.get("Authorization", "").replace("Bearer ", "") if headers else None
                auth.report_throttle(retry_after=wait_time, current_token=curr_token)
                min_cd = auth.get_min_cooldown_seconds() if hasattr(auth, "get_min_cooldown_seconds") else 0.0
                if min_cd > 0:
                    wait_time = min(max(wait_time, min_cd), 300.0) + random.uniform(1.0, 2.0)
                    print(f"    [WAIT] All App IDs throttled (HTTP 429). Backing off {wait_time:.1f}s...")
                else:
                    wait_time = min(wait_time, random.uniform(0.8, 2.0))
            else:
                print(f"    [WAIT] Graph rate-limit (HTTP 429). Sleeping {wait_time:.1f}s...")
            time.sleep(wait_time)
            if pool_size > 1 and headers is not None and "Authorization" in headers:
                headers["Authorization"] = f"Bearer {auth.get_access_token()}"
            throttle_retries += 1
            continue

        if res.status_code in (500, 502, 503, 504) or (retry_404 and res.status_code == 404 and retries < 2):
            if retries >= Config.MAX_RETRIES:
                return res
            retry_header = res.headers.get("Retry-After")
            wait_time = int(retry_header) if (retry_header and retry_header.isdigit()) else min(60, (backoff ** retries) + random.uniform(0.5, 1.5))
            time.sleep(wait_time)
            retries += 1
            continue

        return res

    return res


def paginate_graph_get(session: requests.Session, auth: M365Auth, url: str, timeout: int = 20) -> list[dict]:
    """Fetches all paginated Graph items following @odata.nextLink."""
    items = []
    next_url = url
    while next_url:
        headers = auth.get_headers()
        res = execute_graph_request(auth, lambda u=next_url, h=headers: session.get(u, headers=h, timeout=timeout), headers=headers)
        if res.status_code != 200:
            raise RuntimeError(f"Graph GET failed ({res.status_code}) on {next_url}: {res.text}")
        data = res.json() if res.content else {}
        items.extend(data.get("value", []))
        next_url = data.get("@odata.nextLink")
    return items
