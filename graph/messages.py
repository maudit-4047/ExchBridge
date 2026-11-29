import time
import random
import threading
import requests
import base64
from email import policy
from email.parser import BytesParser
from email.utils import parsedate_to_datetime
from urllib.parse import urlparse
from requests.adapters import HTTPAdapter
from config import Config
from auth.m365_auth import M365Auth


class _GraphSession(requests.Session):
    """Preserves Bearer auth across Microsoft Graph 308 auxiliary-archive redirects."""

    def rebuild_auth(self, prepared_request, response):
        super().rebuild_auth(prepared_request, response)
        if "Authorization" not in prepared_request.headers and "Authorization" in response.request.headers:
            host = (urlparse(prepared_request.url).hostname or "").lower()
            if host.endswith((".microsoft.com", ".office365.com", ".office.com")):
                prepared_request.headers["Authorization"] = response.request.headers["Authorization"]


class IsReadBatcher:
    """Batches Primary mailbox isRead=True PATCH requests into Graph POST /$batch (up to 20 per HTTP call)."""

    MAX_BATCH = 20

    def __init__(self, message_manager):
        self.mm = message_manager
        self._lock = threading.Lock()
        self._pending: list[tuple[str, str]] = []

    def add(self, target_user: str, msg_id: str):
        batch_slice = None
        with self._lock:
            self._pending.append((target_user, msg_id))
            if len(self._pending) >= self.MAX_BATCH:
                batch_slice = self._pending[:self.MAX_BATCH]
                del self._pending[:self.MAX_BATCH]
        if batch_slice:
            self._send_batch(batch_slice)

    def flush(self):
        while True:
            with self._lock:
                if not self._pending:
                    return
                batch_slice = self._pending[:self.MAX_BATCH]
                del self._pending[:self.MAX_BATCH]
            self._send_batch(batch_slice)

    def _send_batch(self, pairs: list[tuple[str, str]]):
        if not pairs:
            return
        batch_url = f"{Config.GRAPH_API_BASE}/$batch"
        remaining = list(enumerate(pairs))
        for attempt in range(4):
            if not remaining:
                return
            payload = {
                "requests": [
                    {
                        "id": str(idx),
                        "method": "PATCH",
                        "url": f"/users/{u}/messages/{mid}",
                        "headers": {"Content-Type": "application/json"},
                        "body": {"isRead": True},
                    }
                    for idx, (u, mid) in remaining
                ]
            }
            try:
                headers = self.mm.auth.get_headers(content_type="application/json")
                res = self.mm._execute_with_retry(
                    lambda p=payload, h=headers: self.mm.session.post(batch_url, headers=h, json=p, timeout=30),
                    headers=headers,
                )
                body = res.json() if res.content else {}
                retry_next = []
                by_id = {str(r.get("id")): r for r in (body.get("responses") or [])}
                for idx, pair in remaining:
                    resp_item = by_id.get(str(idx))
                    if resp_item and int(resp_item.get("status", 200)) in (429, 500, 502, 503, 504):
                        retry_next.append((idx, pair))
                if not retry_next:
                    return
                remaining = retry_next
                time.sleep(min(15.0, (1.5 ** attempt) + random.uniform(0.3, 1.0)))
            except Exception:
                return


class MessageManager:
    def __init__(self, m365_auth: M365Auth):
        self.auth = m365_auth
        self.session = _GraphSession()
        adapter = HTTPAdapter(pool_connections=32, pool_maxsize=128, max_retries=0)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    @staticmethod
    def _api_base(target_user: str) -> str:
        """Archive MBX:... identifiers require the Graph /beta endpoint."""
        return Config.GRAPH_API_BETA if str(target_user).startswith("MBX:") else Config.GRAPH_API_BASE

    def _execute_with_retry(self, request_func, headers: dict = None):
        """
        Executes a Graph request with jittered exponential backoff
        and handles HTTP 429 Retry-After headers dynamically.
        When Multi-App Pooling is active, HTTP 429 rotates immediately to an alternate App ID,
        or backs off until the earliest cooldown expires if all apps in the pool are throttled.
        """
        retries = 0
        throttle_retries = 0
        max_throttle_retries = max(Config.MAX_RETRIES, self.auth.pool_size + 3)
        backoff = 1.5
        while retries <= Config.MAX_RETRIES and throttle_retries <= max_throttle_retries:
            try:
                res = request_func()
            except requests.exceptions.RequestException as e:
                wait_time = (backoff ** retries) + random.uniform(0.5, 1.5)
                print(f"      [!] Network glitch: {e}. Retrying in {wait_time:.1f}s...")
                time.sleep(wait_time)
                retries += 1
                continue

            if res.status_code in (200, 201, 202):
                return res

            # Handle Throttling (HTTP 429), Server Errors (500, 502, 503, 504), or Transient Replica Sync Lag (HTTP 404)
            if res.status_code in (429, 500, 502, 503, 504) or (res.status_code == 404 and retries < 3):
                retry_header = res.headers.get("Retry-After")
                if retry_header and retry_header.isdigit():
                    wait_time = int(retry_header) + random.uniform(0.5, 1.5)
                elif res.status_code == 404:
                    wait_time = 2.0 + random.uniform(0.5, 1.0)
                else:
                    wait_time = min(120, (backoff ** retries) + random.uniform(0.5, 1.5))
                
                if res.status_code == 429:
                    if self.auth.pool_size > 1:
                        curr_token = headers.get("Authorization", "").replace("Bearer ", "") if headers else None
                        self.auth.report_throttle(retry_after=wait_time, current_token=curr_token)
                        min_cooldown = self.auth.get_min_cooldown_seconds() if hasattr(self.auth, "get_min_cooldown_seconds") else 0.0
                        if min_cooldown > 0:
                            wait_time = min(max(wait_time, min_cooldown), 300.0) + random.uniform(1.0, 3.0)
                            print(f"      [WAIT] All App IDs throttled (HTTP 429). Backing off for {wait_time:.1f}s until next pool cooldown...")
                        else:
                            wait_time = min(wait_time, random.uniform(1.0, 2.5))
                            print(f"      [WAIT] Graph rate-limit (HTTP 429). Switching to alternate App ID in {wait_time:.1f}s...")
                    else:
                        print(f"      [WAIT] Graph rate-limit (HTTP 429). Backing off for {wait_time:.1f}s...")
                    time.sleep(wait_time)
                    if self.auth.pool_size > 1 and headers is not None and "Authorization" in headers:
                        headers["Authorization"] = f"Bearer {self.auth.get_access_token()}"
                    throttle_retries += 1
                    continue

                if res.status_code == 404:
                    print(f"      [WAIT] Waiting for M365 store replica sync (HTTP 404). Retrying in {wait_time:.1f}s...")
                else:
                    print(f"      [WAIT] Graph server busy (HTTP {res.status_code}). Backing off for {wait_time:.1f}s...")
                time.sleep(wait_time)
                retries += 1
                continue

            # Unhandled HTTP error
            raise RuntimeError(f"Microsoft Graph API Error {res.status_code}: {res.text}")

        raise TimeoutError(f"Exceeded max retries (network/5xx={retries}, throttle={throttle_retries}) against Microsoft Graph API.")

    def import_mime_message(self, target_user: str, target_folder_id: str, mime_bytes: bytes, item_obj=None, use_old_method: bool = False, is_read_queue=None) -> str:
        """
        Unified Message Ingestion Entry Point (supports up to 150 MB):
        - Primary Mailbox (`not MBX:`): Payloads > 20 MB route directly to chunked createUploadSession
          (supports up to 150 MB attachments without hitting Graph importMime gateway timeouts).
        - Online Archive (`MBX:...`): Graph does not support /messages/{id}/attachments or
          createUploadSession on auxiliary archive mailboxes, so MBX targets MUST use importMime
          directly up to 150 MB (only falling back to legacy single-POST when <= 3 MB).
        """
        is_archive_target = str(target_user).startswith("MBX:")

        if use_old_method:
            return self.import_mime_legacy(target_user, target_folder_id, mime_bytes, item_obj=item_obj)

        # Only bypass importMime -> chunked uploadSession at 20 MB for Primary mailboxes;
        # MBX: auxiliary archive mailboxes require importMime directly (up to 150 MB).
        if not is_archive_target and len(mime_bytes) > 20 * 1024 * 1024:
            return self.import_mime_legacy(target_user, target_folder_id, mime_bytes, item_obj=item_obj)

        try:
            return self.import_mime_direct(target_user, target_folder_id, mime_bytes, item_obj=item_obj, is_read_queue=is_read_queue)
        except Exception as ex:
            if is_archive_target:
                # On MBX: archives, legacy path can only handle <= 3 MB single-POST (no uploadSession support).
                try:
                    return self.import_mime_legacy(target_user, target_folder_id, mime_bytes, item_obj=item_obj)
                except Exception as leg_ex:
                    raise RuntimeError(f"importMime failed on Online Archive ({ex}); archive legacy fallback blocked ({leg_ex})")
            print(f"      [!] importMime failed ({ex}). Falling back to legacy JSON ingestion...")
            return self.import_mime_legacy(target_user, target_folder_id, mime_bytes, item_obj=item_obj)

    def import_mime_direct(self, target_user: str, target_folder_id: str, mime_bytes: bytes, item_obj=None, is_read_queue=None) -> str:
        """
        Direct Microsoft Graph Beta importMime Ingestion:
        Streams Base64-encoded RFC 822 MIME directly into M365 via:
        POST /beta/users/{id}/mailFolders/{id}/importMime
        
        Key Architecture & Advantages:
        1. Permanently resolves the [Draft] tag: creates messages natively with isDraft=false.
        2. Supports multi-attachment and large-attachment emails up to 150 MB in a single atomic call.
        3. Preserves authentic transport headers, Message-ID, inline CID images, and RFC body structure.
        4. Incorporates previous method tricks:
           - Injects / normalizes RFC 2822 Date header with UTC timezone if missing from raw EWS export.
           - Detects if EWS stripped attachments from raw MIME export and delegates to legacy EWS extractor.
           - Synchronizes read/unread state (is_read) so historical emails do not appear as false unreads.
        """
        # Extract top-level RFC 822 header block (up to first blank line, max 64 KB)
        # so multi-KB Exchange/DKIM/ARC headers do not cut off Content-Type inspection.
        sep_candidates = [pos for pos in (mime_bytes.find(b"\r\n\r\n"), mime_bytes.find(b"\n\n")) if pos != -1]
        header_end = min(sep_candidates) if sep_candidates else min(len(mime_bytes), 65536)
        header_block = mime_bytes[:min(header_end, 65536)]
        header_lower = header_block.lower()

        # Trick 1: Validate and inject Date header if missing from raw EWS MIME export
        if not header_lower.startswith(b"date:") and b"\ndate:" not in header_lower:
            dt = getattr(item_obj, 'datetime_received', None) or getattr(item_obj, 'datetime_sent', None)
            if dt:
                from email.utils import format_datetime
                from datetime import timezone
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=timezone.utc)
                date_hdr_bytes = f"Date: {format_datetime(dt)}\r\n".encode("ascii", errors="ignore")
                mime_bytes = date_hdr_bytes + mime_bytes

        # Trick 2: Detect EWS-stripped attachments
        # If on-premises EWS stripped attachments from raw MIME export (e.g. ItemAttachment),
        # but item_obj.attachments contains attachments, fall back to legacy JSON ingestion
        # where EWS attachment extraction logic is available.
        if item_obj and getattr(item_obj, 'attachments', None) and len(item_obj.attachments) > 0:
            if b"multipart" not in header_lower and b"attachment" not in header_lower:
                return self.import_mime_legacy(target_user, target_folder_id, mime_bytes, item_obj=item_obj)

        # Base64-encode RFC 822 MIME stream
        b64_content = base64.b64encode(mime_bytes).decode('ascii')
        req_timeout = max(90, min(600, 45 + (len(b64_content) // (256 * 1024))))
        
        import_url = f"{Config.GRAPH_API_BETA}/users/{target_user}/mailFolders/{target_folder_id}/importMime"
        headers = self.auth.get_headers(content_type="text/plain")

        res = self._execute_with_retry(
            lambda: self.session.post(import_url, headers=headers, data=b64_content, timeout=req_timeout),
            headers=headers,
        )
        del b64_content
        
        created_msg = res.json() if res.content else {}
        msg_id = created_msg.get("id") or "migrated-item"

        # Trick 3: Read/Unread State & Sent Items Timestamp Synchronization
        # Graph /beta importMime preserves Received: headers for Inbox mail, but Sent Items
        # lack Received: headers (only Date:), causing M365 to stamp migration time on
        # sentDateTime/receivedDateTime unless MAPI 0x0E06/0x0039 are patched.
        folder_name = ""
        if item_obj:
            folder_obj = getattr(item_obj, 'folder', None)
            if folder_obj:
                folder_name = str(getattr(folder_obj, 'name', '') or '').lower()

        is_sent_folder = "sent" in folder_name
        need_is_read = (
            not is_sent_folder
            and item_obj
            and getattr(item_obj, 'is_read', False) is True
            and not created_msg.get("isRead", False)
        )

        iso_date = None
        if item_obj:
            dt = (
                (getattr(item_obj, 'datetime_sent', None) or getattr(item_obj, 'datetime_received', None))
                if is_sent_folder
                else (getattr(item_obj, 'datetime_received', None) or getattr(item_obj, 'datetime_sent', None))
            )
            if dt:
                iso_date = self._to_utc_iso(dt)

        need_date_patch = False
        if iso_date and msg_id != "migrated-item":
            if is_sent_folder:
                need_date_patch = (
                    self._dates_differ(created_msg.get("sentDateTime"), iso_date)
                    or self._dates_differ(created_msg.get("receivedDateTime"), iso_date)
                )
            else:
                recv_dt = created_msg.get("receivedDateTime")
                sent_dt = created_msg.get("sentDateTime")
                if self._dates_differ(recv_dt, iso_date) or (sent_dt and self._dates_differ(sent_dt, iso_date)):
                    need_date_patch = True

        if need_is_read or need_date_patch:
            if need_is_read and not need_date_patch and is_read_queue is not None and not str(target_user).startswith("MBX:"):
                is_read_queue.add(target_user, msg_id)
            else:
                try:
                    patch_body = {}
                    if need_is_read:
                        patch_body["isRead"] = True
                    if need_date_patch:
                        patch_body["singleValueExtendedProperties"] = [
                            {"id": "SystemTime 0x0E06", "value": iso_date},
                            {"id": "SystemTime 0x0039", "value": iso_date},
                        ]
                    patch_url = f"{self._api_base(target_user)}/users/{target_user}/messages/{msg_id}"
                    patch_headers = self.auth.get_headers(content_type="application/json")
                    self._execute_with_retry(lambda: self.session.patch(patch_url, headers=patch_headers, json=patch_body), headers=patch_headers)
                except Exception:
                    # Non-fatal: Message is already successfully imported into target folder
                    pass

        return msg_id

    @staticmethod
    def _to_utc_iso(dt) -> str:
        from datetime import datetime, timezone
        offset = dt.utcoffset() if dt.tzinfo is not None else None
        plain = datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second, tzinfo=timezone.utc)
        if offset:
            plain = plain - offset
        return plain.strftime("%Y-%m-%dT%H:%M:%SZ")

    @staticmethod
    def _dates_differ(m365_iso: str | None, ews_iso: str) -> bool:
        """Returns True if m365_iso is missing or differs from ews_iso by more than 12 hours."""
        if not m365_iso or not ews_iso:
            return bool(ews_iso)
        try:
            from datetime import datetime, timezone
            m_dt = datetime.fromisoformat(str(m365_iso).replace("Z", "+00:00"))
            e_dt = datetime.fromisoformat(str(ews_iso).replace("Z", "+00:00"))
            if m_dt.tzinfo is None:
                m_dt = m_dt.replace(tzinfo=timezone.utc)
            if e_dt.tzinfo is None:
                e_dt = e_dt.replace(tzinfo=timezone.utc)
            return abs((m_dt - e_dt).total_seconds()) > 43200
        except Exception:
            return str(m365_iso)[:10] != str(ews_iso)[:10]

    def list_folder_tree_ids(self, target_user: str, root_folder_id: str, label_prefix: str = "Sent Items") -> list[tuple[str, str]]:
        """Returns [(folder_id, label), ...] for root_folder_id and all descendant childFolders."""
        api_base = self._api_base(target_user)
        headers = self.auth.get_headers()
        result = [(root_folder_id, label_prefix)]
        queue = [(root_folder_id, label_prefix)]
        while queue:
            fid, lbl = queue.pop(0)
            next_url = f"{api_base}/users/{target_user}/mailFolders/{fid}/childFolders?$select=id,displayName&$top=100"
            while next_url:
                try:
                    res = self._execute_with_retry(
                        lambda u=next_url: self.session.get(u, headers=headers, timeout=60),
                        headers=headers,
                    )
                    data = res.json() if res.content else {}
                except Exception:
                    break
                for ch in data.get("value", []):
                    cid = ch.get("id")
                    cname = ch.get("displayName") or cid
                    if cid:
                        clbl = f"{lbl} / {cname}"
                        result.append((cid, clbl))
                        queue.append((cid, clbl))
                next_url = data.get("@odata.nextLink")
        return result

    def list_folder_messages_with_dates(self, target_user: str, folder_id: str) -> list[dict]:
        """Lists messages in a target M365 folder with id, internetMessageId, subject, and timestamps."""
        api_base = self._api_base(target_user)
        headers = self.auth.get_headers()
        next_url = (
            f"{api_base}/users/{target_user}/mailFolders/{folder_id}/messages"
            "?$select=id,internetMessageId,subject,sentDateTime,receivedDateTime&$top=200"
        )
        items = []
        while next_url:
            res = self._execute_with_retry(
                lambda u=next_url: self.session.get(u, headers=headers, timeout=60),
                headers=headers,
            )
            data = res.json() if res.content else {}
            items.extend(data.get("value", []))
            next_url = data.get("@odata.nextLink")
        return items

    def patch_message_dates(self, target_user: str, msg_id: str, iso_date: str) -> None:
        """Patches MAPI 0x0E06 (delivery time) and 0x0039 (client submit time) on an existing M365 message."""
        api_base = self._api_base(target_user)
        patch_url = f"{api_base}/users/{target_user}/messages/{msg_id}"
        patch_headers = self.auth.get_headers(content_type="application/json")
        patch_body = {
            "singleValueExtendedProperties": [
                {"id": "SystemTime 0x0E06", "value": iso_date},
                {"id": "SystemTime 0x0039", "value": iso_date},
            ]
        }
        self._execute_with_retry(
            lambda: self.session.patch(patch_url, headers=patch_headers, json=patch_body, timeout=60),
            headers=patch_headers,
        )

    def import_mime_legacy(self, target_user: str, target_folder_id: str, mime_bytes: bytes, item_obj=None) -> str:
        """
        Legacy JSON Message Reconstruction Ingestion (--old-method):
        Parses RFC 822 MIME into individual JSON fields (Subject, From, To, Body, Attachments)
        and uploads via Graph POST /messages and chunked createUploadSession.
        """
        import base64
        from email import policy
        from email.parser import BytesParser
        from email.utils import parsedate_to_datetime

        size_mb = len(mime_bytes) / (1024 * 1024)

        # Parse MIME structure cleanly using RFC 5322 modern policy (BytesParser)
        # This automatically handles unfolded headers, non-ASCII charsets, and nested multipart
        parsed_msg = BytesParser(policy=policy.default).parsebytes(mime_bytes)

        def safe_decode(val):
            if val is None: return ""
            return str(val)

        subject = str(parsed_msg.get('Subject') or 'No Subject')
        from_hdr = str(parsed_msg.get('From') or '')
        to_hdr = str(parsed_msg.get('To') or '')
        cc_hdr = str(parsed_msg.get('Cc') or '')
        bcc_hdr = str(parsed_msg.get('Bcc') or '')
        reply_to = str(parsed_msg.get('Reply-To') or '')
        importance = str(parsed_msg.get('Importance') or 'normal').lower()
        
        # Parse exact original received & sent timestamps
        date_hdr = parsed_msg.get('Date')
        iso_date = None
        if date_hdr:
            try:
                dt = parsed_msg.get('Date').datetime if hasattr(parsed_msg.get('Date'), 'datetime') else parsedate_to_datetime(str(date_hdr))
                if dt.tzinfo is None:
                    from datetime import timezone
                    dt = dt.replace(tzinfo=timezone.utc)
                iso_date = dt.isoformat()
            except Exception:
                pass

        def parse_recipients(recipients_raw):
            if not recipients_raw: return []
            result = []
            for item in recipients_raw.split(','):
                item = item.strip()
                if not item: continue
                if '<' in item and '>' in item:
                    n = item.split('<')[0].strip(' "\'')
                    addr = item.split('<')[1].split('>')[0].strip()
                else:
                    n = item.split('@')[0]
                    addr = item
                addr = addr.strip(' "\'<>')
                # Strict email address check: Graph requires a valid email address with an @ sign
                if addr and '@' in addr:
                    result.append({"emailAddress": {"name": n or addr, "address": addr}})
            return result

        # Extract Body and Attachments
        html_body = ""
        plain_body = ""
        attachments = []

        def robust_decode(payload_bytes, charset_hint):
            if not payload_bytes: return ""
            encodings = [charset_hint, 'utf-8', 'windows-1252', 'iso-8859-1', 'ascii']
            for enc in [e for e in encodings if e]:
                try:
                    return payload_bytes.decode(enc)
                except (UnicodeDecodeError, LookupError):
                    continue
            return payload_bytes.decode('utf-8', errors='replace')

        if parsed_msg.is_multipart():
            for part in parsed_msg.walk():
                content_type = (part.get_content_type() or "").lower()
                disposition = str(part.get("Content-Disposition") or "").lower()
                
                # Robust filename extraction (check Content-Disposition filename and Content-Type name parameter)
                fn = part.get_filename()
                if not fn:
                    fn = part.get_param("name", header="content-type")
                fn = safe_decode(fn) if fn else ""

                raw_cid = part.get("Content-ID")
                cid = raw_cid.strip("<> ") if raw_cid else None

                # A part is plain/html body text ONLY if it's text/html or text/plain, has NO filename, and is NOT marked attachment
                is_pure_text = content_type in ["text/html", "text/plain"] and not fn and "attachment" not in disposition
                is_container = content_type.startswith("multipart/")

                # Attachment detection:
                # Any part with a filename, or Content-Disposition: attachment,
                # or inline image with CID or filename, or any non-container binary part (application/pdf, etc.)
                is_att = not is_container and not is_pure_text and (
                    bool(fn) or
                    "attachment" in disposition or
                    bool(cid) or
                    (not content_type.startswith("text/"))
                )

                if is_att:
                    att_name = fn or (f"inline_{cid}.png" if cid else f"attachment_{len(attachments)+1}.dat")
                    payload = part.get_payload(decode=True)
                    if payload:
                        inline_hint = ("inline" in disposition) or (bool(cid) and "attachment" not in disposition)
                        att_dict = {
                            "@odata.type": "#microsoft.graph.fileAttachment",
                            "name": att_name,
                            "contentType": content_type or "application/octet-stream",
                            "contentBytes": base64.b64encode(payload).decode('ascii'),
                            "isInline": False,
                            "_inline_hint": inline_hint,
                        }
                        if cid:
                            att_dict["contentId"] = cid
                        attachments.append(att_dict)

                elif content_type == "text/html":
                    payload = part.get_payload(decode=True)
                    if payload and not html_body:
                        html_body = robust_decode(payload, part.get_content_charset())

                elif content_type == "text/plain":
                    payload = part.get_payload(decode=True)
                    if payload and not plain_body:
                        plain_body = robust_decode(payload, part.get_content_charset())
        else:
            payload = parsed_msg.get_payload(decode=True)
            if payload:
                raw_text = robust_decode(payload, parsed_msg.get_content_charset())
                if "<html" in raw_text.lower() or "<body" in raw_text.lower() or "<p" in raw_text.lower() or "<div" in raw_text.lower():
                    html_body = raw_text
                else:
                    plain_body = raw_text

        # If attachments were stripped from raw MIME by on-prem Exchange EWS,
        # extract them directly from the live EWS item_obj attachments collection!
        if item_obj and getattr(item_obj, 'attachments', None):
            existing_names = {a["name"].lower() for a in attachments}
            for att in item_obj.attachments:
                att_name = safe_decode(getattr(att, 'name', None)) or "attachment.dat"
                if att_name.lower() not in existing_names:
                    try:
                        if not getattr(att, 'parent_item', None):
                            att.parent_item = item_obj
                        if getattr(item_obj, 'account', None) and not getattr(att.parent_item, 'account', None):
                            att.parent_item.account = item_obj.account

                        att_content = None
                        if hasattr(att, 'content'):
                            att_content = att.content
                        elif hasattr(att, 'item') and hasattr(att.item, 'mime_content'):
                            att_content = att.item.mime_content

                        if att_content:
                            att_dict = {
                                "@odata.type": "#microsoft.graph.fileAttachment",
                                "name": att_name,
                                "contentType": getattr(att, 'content_type', 'application/octet-stream') or 'application/octet-stream',
                                "contentBytes": base64.b64encode(att_content).decode('ascii'),
                                "isInline": False,
                                "_inline_hint": bool(getattr(att, 'is_inline', False)),
                            }
                            cid = getattr(att, 'content_id', None)
                            if cid:
                                att_dict["contentId"] = cid.strip("<>")
                            attachments.append(att_dict)
                            existing_names.add(att_name.lower())
                    except Exception as att_read_err:
                        pass

        # ALWAYS prioritize HTML body over plain text so newsletters, tables, and styles render rich HTML
        if html_body:
            body_content = html_body
            body_type = "html"
        else:
            body_content = plain_body
            body_type = "text"

        # Attachment Clean-up & Inline vs Card Resolution:
        # 1. Skip Exchange-generated ghost text snippets (Untitled attachment 00588.txt, ATT000*.txt < 1 KB)
        # 2. Document/drawing/archive files and standalone user photos (IMG_*, or explicit non-CID attachments)
        #    remain isInline = False so Outlook displays them as proper attachment cards.
        # 3. Embedded CID signature/branding images referenced inside HTML (<img src="cid:...">)
        #    keep isInline = True so signature logos stay inside the body instead of flooding Inbox previews.
        doc_extensions = (
            '.pdf', '.dwg', '.dgn', '.dxf', '.zip', '.rar', '.7z',
            '.xlsx', '.xls', '.xlsm', '.docx', '.doc', '.pptx', '.ppt',
            '.csv', '.txt', '.rtf', '.msg', '.eml'
        )
        html_lower = (html_body or "").lower()
        filtered_attachments = []
        for a in attachments:
            name = a.get("name", "")
            name_lower = name.lower()
            inline_hint = bool(a.pop("_inline_hint", False))
            raw_bytes_len = len(a.get("contentBytes", "")) * 3 // 4

            # Filter out Exchange/iPhone phantom text artifacts (< 1 KB)
            if name_lower.startswith(("untitled attachment", "att000")) and name_lower.endswith((".txt", ".htm")) and raw_bytes_len < 1024:
                continue

            cid = a.get("contentId")
            is_image = (a.get("contentType") or "").lower().startswith("image/") or name_lower.endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg'))
            is_referenced_in_html = bool(cid and f"cid:{cid.lower()}" in html_lower)
            if name_lower.startswith("img_") or name_lower.endswith(doc_extensions):
                a["isInline"] = False
            elif cid and is_image and (is_referenced_in_html or inline_hint):
                a["isInline"] = True
            else:
                a["isInline"] = False
            filtered_attachments.append(a)
        attachments = filtered_attachments

        message_payload = {
            "subject": subject,
            "body": {
                "contentType": body_type,
                "content": body_content
            }
        }

        if from_hdr:
            from_name = from_hdr.split('<')[0].strip(' "\'') if '<' in from_hdr else from_hdr.split('@')[0]
            from_addr = from_hdr.split('<')[1].split('>')[0].strip() if '<' in from_hdr else from_hdr
            message_payload["from"] = {"emailAddress": {"name": from_name or from_addr, "address": from_addr}}
            message_payload["sender"] = {"emailAddress": {"name": from_name or from_addr, "address": from_addr}}

        to_recipients = parse_recipients(to_hdr)
        if to_recipients: message_payload["toRecipients"] = to_recipients

        cc_recipients = parse_recipients(cc_hdr)
        if cc_recipients: message_payload["ccRecipients"] = cc_recipients

        bcc_recipients = parse_recipients(bcc_hdr)
        if bcc_recipients: message_payload["bccRecipients"] = bcc_recipients

        if reply_to:
            rt_list = parse_recipients(reply_to)
            if rt_list: message_payload["replyTo"] = rt_list

        if importance in ['low', 'normal', 'high']:
            message_payload["importance"] = importance

        if iso_date:
            message_payload["sentDateTime"] = iso_date
            message_payload["receivedDateTime"] = iso_date

        # Total payload size calculation
        total_att_bytes = sum(len(a["contentBytes"]) * 3 // 4 for a in attachments)
        total_payload_est = sum(len(a["contentBytes"]) for a in attachments) + len(body_content.encode('utf-8', errors='replace'))
        
        # Graph API POST /messages limit is 4 MB body ceiling (~3.0 MB raw attachments)
        can_single_post = (total_payload_est <= 3.0 * 1024 * 1024)

        api_base = self._api_base(target_user)
        headers = self.auth.get_headers(content_type="application/json")
        messages_url = f"{api_base}/users/{target_user}/mailFolders/{target_folder_id}/messages"

        if can_single_post:
            # Fast-path: Single atomic POST request with all attachments and PR_MESSAGE_FLAGS = 1
            if attachments:
                message_payload["attachments"] = attachments
            message_payload["isDraft"] = False
            message_payload["singleValueExtendedProperties"] = [
                {"id": "Integer 0x0E07", "value": "1"} # MSGFLAG_READ = 1 (No draft bit 8)
            ]
            if iso_date:
                message_payload["singleValueExtendedProperties"].append({"id": "SystemTime 0x0E06", "value": iso_date})
                message_payload["singleValueExtendedProperties"].append({"id": "SystemTime 0x0039", "value": iso_date})

            res = self._execute_with_retry(lambda: self.session.post(messages_url, headers=headers, json=message_payload), headers=headers)
            created_msg = res.json()
            return created_msg.get("id") or "migrated-item"

        else:
            # Multi-part path for emails with large attachments (> 3 MB total, like 22 PDFs).
            # Microsoft Graph does not support /messages/{id}/attachments or createUploadSession on MBX: archive stores.
            if str(target_user).startswith("MBX:"):
                raise RuntimeError(
                    f"Message '{subject}' (~{size_mb:.1f} MB) cannot use multi-step draft uploadSession on MBX: Online Archive."
                )

            # Step 1: Create message in target folder as draft (so attachments can be added)
            message_payload["isDraft"] = True
            
            res = self._execute_with_retry(lambda: self.session.post(messages_url, headers=headers, json=message_payload), headers=headers)
            created_msg = res.json()
            msg_id = created_msg.get("id")
            if not msg_id:
                raise RuntimeError(f"Failed to create draft shell for message '{subject}'")

            try:
                # Step 2: Upload each attachment to the draft message
                for att in attachments:
                    att_bytes = base64.b64decode(att["contentBytes"])
                    att_size = len(att_bytes)
                    att_name = att["name"]
                    
                    if att_size <= 2.5 * 1024 * 1024:
                        # Upload directly via POST /messages/{msg_id}/attachments
                        att_post_url = f"{api_base}/users/{target_user}/messages/{msg_id}/attachments"
                        self._execute_with_retry(lambda u=att_post_url, a=att: self.session.post(u, headers=headers, json=a, timeout=60), headers=headers)
                    else:
                        # Large attachment (> 2.5 MB): Use chunked createUploadSession (320 KiB aligned chunks)
                        session_url = f"{api_base}/users/{target_user}/messages/{msg_id}/attachments/createUploadSession"
                        session_body = {
                            "AttachmentItem": {
                                "attachmentType": "file",
                                "name": att_name,
                                "size": att_size
                            }
                        }
                        session_res = self._execute_with_retry(lambda u=session_url, b=session_body: self.session.post(u, headers=headers, json=b, timeout=60), headers=headers)
                        upload_url = session_res.json()["uploadUrl"]
                        
                        chunk_size = 10 * 327680  # 3,276,800 bytes (~3.125 MiB; exact 320 KiB Graph alignment)
                        for sb in range(0, att_size, chunk_size):
                            eb = min(sb + chunk_size, att_size) - 1
                            c_data = att_bytes[sb:eb + 1]
                            c_headers = {
                                "Content-Length": str(len(c_data)),
                                "Content-Range": f"bytes {sb}-{eb}/{att_size}"
                            }
                            self._execute_with_retry(lambda u=upload_url, h=c_headers, d=c_data: self.session.put(u, headers=h, data=d, timeout=120), headers=c_headers)

                # Step 3: Seal the message with isDraft = False & PR_MESSAGE_FLAGS = 1 (MSGFLAG_READ)
                patch_url = f"{api_base}/users/{target_user}/messages/{msg_id}"
                patch_payload = {
                    "isDraft": False,
                    "singleValueExtendedProperties": [
                        {"id": "Integer 0x0E07", "value": "1"} # MSGFLAG_READ = 1 (No draft bit 8)
                    ]
                }
                if iso_date:
                    patch_payload["singleValueExtendedProperties"].append({"id": "SystemTime 0x0E06", "value": iso_date})
                    patch_payload["singleValueExtendedProperties"].append({"id": "SystemTime 0x0039", "value": iso_date})

                self._execute_with_retry(lambda: self.session.patch(patch_url, headers=headers, json=patch_payload, timeout=60), headers=headers)
                return msg_id or "migrated-item"
            except Exception:
                # Best-effort cleanup so failed multi-part uploads do not leave orphaned [Draft] shells
                try:
                    del_headers = self.auth.get_headers(content_type=None)
                    self.session.post(f"{api_base}/users/{target_user}/messages/{msg_id}/permanentDelete", headers=del_headers, timeout=15)
                except Exception:
                    try:
                        self.session.delete(f"{api_base}/users/{target_user}/messages/{msg_id}", headers=headers, timeout=15)
                    except Exception:
                        pass
                raise

    def _upload_large_mime_session(self, target_user: str, target_folder_id: str, mime_bytes: bytes) -> str:
        """
        Streams large emails into M365 by creating the native message with full metadata
        (Subject, Sender, Recipients, Dates, isDraft=False) and uploading large MIME / attachments cleanly.
        """
        import email
        from email.header import decode_header

        total_size = len(mime_bytes)
        
        # 1. Parse header metadata from the raw RFC822 MIME
        parsed_msg = email.message_from_bytes(mime_bytes)
        
        def safe_decode(header_val):
            if not header_val: return ""
            decoded_parts = []
            for part, encoding in decode_header(header_val):
                if isinstance(part, bytes):
                    decoded_parts.append(part.decode(encoding or 'utf-8', errors='replace'))
                else:
                    decoded_parts.append(str(part))
            return "".join(decoded_parts)

        subject = safe_decode(parsed_msg.get('Subject')) or "No Subject"
        from_hdr = safe_decode(parsed_msg.get('From'))
        date_hdr = safe_decode(parsed_msg.get('Date'))

        # Build native message payload with isDraft=False so it renders as a real received message
        msg_payload = {
            "subject": subject,
            "isDraft": False
        }
        
        api_base = self._api_base(target_user)
        headers = self.auth.get_headers(content_type="application/json")
        create_url = f"{api_base}/users/{target_user}/mailFolders/{target_folder_id}/messages"
        draft_res = self._execute_with_retry(lambda: self.session.post(create_url, headers=headers, json=msg_payload), headers=headers)
        message_id = draft_res.json()["id"]

        # 2. Create upload session on the message attachment
        session_url = f"{api_base}/users/{target_user}/messages/{message_id}/attachments/createUploadSession"
        session_body = {
            "AttachmentItem": {
                "attachmentType": "file",
                "name": f"{subject[:40].replace('/', '_').replace('\\', '_')}.eml",
                "size": total_size
            }
        }
        session_res = self._execute_with_retry(lambda: self.session.post(session_url, headers=headers, json=session_body), headers=headers)
        upload_url = session_res.json()["uploadUrl"]

        # 3. Stream raw RFC822 .eml bytes in 320 KiB-aligned chunks
        chunk_size = 10 * 327680  # ~3.125 MiB (exact multiple of 320 KiB)
        for start_byte in range(0, total_size, chunk_size):
            end_byte = min(start_byte + chunk_size, total_size) - 1
            chunk_data = mime_bytes[start_byte:end_byte + 1]
            chunk_headers = {
                "Content-Length": str(len(chunk_data)),
                "Content-Range": f"bytes {start_byte}-{end_byte}/{total_size}"
            }
            res = self._execute_with_retry(lambda u=upload_url, h=chunk_headers, d=chunk_data: self.session.put(u, headers=h, data=d, timeout=120), headers=chunk_headers)

        return message_id

    def list_folder_messages_summary(self, target_user: str, folder_id: str) -> list[dict]:
        """Lists subject and created/received timestamps in a folder (e.g., Notes dedupe)."""
        api_base = self._api_base(target_user)
        next_url = f"{api_base}/users/{target_user}/mailFolders/{folder_id}/messages?$select=id,subject,receivedDateTime,categories&$top=200"
        items = []
        while next_url:
            headers = self.auth.get_headers()
            res = self._execute_with_retry(lambda u=next_url, h=headers: self.session.get(u, headers=h, timeout=20), headers=headers)
            data = res.json() if res.content else {}
            items.extend(data.get("value", []))
            next_url = data.get("@odata.nextLink")
        return items

    def create_sticky_note(self, target_user: str, notes_folder_id: str, note_data: dict) -> str:
        """Creates an Outlook Sticky Note item inside the mailbox Notes folder."""
        api_base = self._api_base(target_user)
        url = f"{api_base}/users/{target_user}/mailFolders/{notes_folder_id}/messages"
        body_content = note_data.get("body") or ""
        is_html = "<html" in body_content.lower() or "<p" in body_content.lower() or "<div" in body_content.lower()

        ext_props = [
            {"id": "Integer 0x0E07", "value": "1"},
            {"id": "String 0x001A", "value": "IPM.StickyNote"},
        ]
        iso_dt = note_data.get("created_iso")
        if iso_dt:
            ext_props.append({"id": "SystemTime 0x0E06", "value": iso_dt})
            ext_props.append({"id": "SystemTime 0x0039", "value": iso_dt})

        payload = {
            "subject": (note_data.get("subject") or "Untitled Note")[:255],
            "body": {"contentType": "html" if is_html else "text", "content": body_content},
            "isDraft": False,
            "singleValueExtendedProperties": ext_props,
        }
        cats = [str(c).strip() for c in (note_data.get("categories") or []) if str(c).strip()]
        if cats:
            payload["categories"] = cats

        headers = self.auth.get_headers(content_type="application/json")
        try:
            res = self._execute_with_retry(lambda: self.session.post(url, headers=headers, json=payload, timeout=20), headers=headers)
            return (res.json() if res.content else {}).get("id") or "migrated-note"
        except RuntimeError as ex:
            if "400" in str(ex):
                payload["singleValueExtendedProperties"] = [p for p in ext_props if p["id"] != "String 0x001A"]
                res = self._execute_with_retry(lambda: self.session.post(url, headers=headers, json=payload, timeout=20), headers=headers)
                return (res.json() if res.content else {}).get("id") or "migrated-note"
            raise
