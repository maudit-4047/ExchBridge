import mimetypes
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import timezone
from email.message import EmailMessage
from email.parser import HeaderParser
from email.policy import SMTP
from email.utils import format_datetime
from pathlib import Path
from types import SimpleNamespace

from tqdm import tqdm

from auth.m365_auth import M365Auth
from config import Config
from core.discovery import CloudDiscovery
from db.state_db import MigrationStateDB
from graph.archive import ArchiveManager
from graph.folders import FolderManager
from graph.messages import MessageManager

try:
    import pypff
except ImportError:
    pypff = None


_WRAPPER_ROOTS = {
    "top of personal folders",
    "top of outlook data file",
    "top of information store",
    "ipm_subtree",
    "root",
    "search root",
    "finder",
    "spam search folder 2",
}

_SKIP_FOLDERS = {
    "sync issues",
    "conflicts",
    "local failures",
    "server failures",
    "conversation action settings",
    "quick step settings",
    "recipient cache",
    "suggested contacts",
    "externalcontacts",
    "personmetadata",
    "yammer",
    "files",
    "social activity notifications",
    "calendar",
    "contacts",
    "tasks",
    "journal",
    "notes",
    "reminders",
}

_PRESERVE_HEADERS = (
    "from",
    "to",
    "cc",
    "bcc",
    "reply-to",
    "subject",
    "date",
    "message-id",
    "in-reply-to",
    "references",
    "thread-topic",
    "thread-index",
    "importance",
    "priority",
    "x-priority",
)


def _decode_bytes(val) -> str:
    if val is None:
        return ""
    if isinstance(val, str):
        return val
    try:
        return val.decode("utf-8")
    except Exception:
        return val.decode("cp1252", errors="replace")


def _safe_call(obj, method_name: str, default=None):
    fn = getattr(obj, method_name, None)
    if callable(fn):
        try:
            return fn()
        except Exception:
            return default
    return getattr(obj, method_name, default)


def _norm_dt(dt):
    if dt is None:
        return None
    try:
        if getattr(dt, "tzinfo", None) is None:
            return dt.replace(tzinfo=timezone.utc)
        return dt
    except Exception:
        return None


def _build_pst_mime(msg, is_sent_folder: bool) -> tuple[bytes, object, object, str]:
    """
    Rebuilds a complete RFC822 MIME message (headers, text/html body, and all
    attachments) from a pypff message for Zero-Draft Graph importMime.
    Returns (mime_bytes, datetime_received, datetime_sent, subject).
    """
    raw_headers = _safe_call(msg, "get_transport_headers", "") or ""
    parsed_hdrs = HeaderParser().parsestr(raw_headers) if raw_headers else None

    email_msg = EmailMessage(policy=SMTP)

    if parsed_hdrs:
        for h_name in _PRESERVE_HEADERS:
            vals = parsed_hdrs.get_all(h_name)
            if vals:
                for v in vals:
                    clean_v = " ".join(str(v).splitlines()).strip()
                    if clean_v:
                        email_msg[h_name] = clean_v

    subject = _safe_call(msg, "get_subject", None) or (email_msg["Subject"] if "Subject" in email_msg else "") or "(No Subject)"
    if "Subject" not in email_msg:
        email_msg["Subject"] = str(subject)

    if "From" not in email_msg:
        sender_name = _safe_call(msg, "get_sender_name", "") or ""
        sender_addr = getattr(msg, "sender_email_address", None) or ""
        if sender_addr and "@" in str(sender_addr):
            email_msg["From"] = f"{sender_name} <{sender_addr}>" if sender_name else str(sender_addr)
        elif sender_name:
            email_msg["From"] = str(sender_name)

    dt_sent = _norm_dt(
        getattr(msg, "client_submit_time", None)
        or _safe_call(msg, "get_client_submit_time", None)
        or getattr(msg, "delivery_time", None)
        or _safe_call(msg, "get_delivery_time", None)
        or getattr(msg, "creation_time", None)
        or _safe_call(msg, "get_creation_time", None)
    )
    dt_recv = _norm_dt(
        getattr(msg, "delivery_time", None)
        or _safe_call(msg, "get_delivery_time", None)
        or dt_sent
    )

    best_dt = dt_sent if is_sent_folder else (dt_recv or dt_sent)
    if "Date" not in email_msg and best_dt:
        email_msg["Date"] = format_datetime(best_dt)

    plain_body = _decode_bytes(_safe_call(msg, "get_plain_text_body", None))
    html_body = _decode_bytes(_safe_call(msg, "get_html_body", None))

    if html_body:
        email_msg.set_content(plain_body or " ", cte="base64")
        email_msg.add_alternative(html_body, subtype="html", cte="base64")
    else:
        email_msg.set_content(plain_body or "", cte="base64")

    num_att = _safe_call(msg, "get_number_of_attachments", 0) or 0
    for idx in range(num_att):
        try:
            att = msg.get_attachment(idx)
            att_size = _safe_call(att, "get_size", 0) or 0
            if att_size <= 0:
                continue
            att_bytes = att.read_buffer(att_size)
            if not att_bytes:
                continue
            att_name = (
                _safe_call(att, "get_long_filename", None)
                or _safe_call(att, "get_name", None)
                or getattr(att, "name", None)
                or f"attachment_{idx}.bin"
            )
            att_name = str(att_name).strip() or f"attachment_{idx}.bin"
            ctype, _ = mimetypes.guess_type(att_name)
            if ctype and "/" in ctype:
                maintype, subtype = ctype.split("/", 1)
            else:
                maintype, subtype = "application", "octet-stream"
            email_msg.add_attachment(
                att_bytes,
                maintype=maintype,
                subtype=subtype,
                filename=att_name,
            )
        except Exception:
            continue

    return email_msg.as_bytes(), dt_recv, dt_sent, str(subject)


class PSTMigrator:
    def __init__(self):
        self.m365_auth = M365Auth()
        self.discovery = CloudDiscovery(self.m365_auth)
        self.db = MigrationStateDB()
        self.folders = FolderManager(self.m365_auth, self.db)
        self.archive = ArchiveManager(self.m365_auth, self.db)
        self.messages = MessageManager(self.m365_auth)
        self.db_lock = threading.Lock()

    def _resolve_target(self, target_user: str) -> tuple[str, str]:
        tenant_index = self.discovery.build_tenant_index()
        match = self.discovery.match_source_to_target_fast(
            source_email=target_user,
            source_display_name=target_user,
            tenant_index=tenant_index,
        )
        if not match:
            raise RuntimeError(f"Target mailbox '{target_user}' not found in M365 tenant.")
        return match["target_guid"], match["primary_smtp"]

    def migrate_pst(self, pst_file_path: str, target_user: str, target_archive: bool = True, dry_run: bool = False):
        if not pypff:
            raise ImportError(
                "pypff library is not installed. Please run 'pip install pypff-python' or 'pip install libratom'."
            )

        path = Path(pst_file_path)
        if not path.exists():
            raise FileNotFoundError(f"PST path not found at: {pst_file_path}")

        pst_files = sorted(path.glob("*.pst")) if path.is_dir() else [path]
        if not pst_files:
            raise FileNotFoundError(f"No .pst files found in: {pst_file_path}")

        target_guid, primary_smtp = self._resolve_target(target_user)
        upload_target = target_guid

        if target_archive:
            archive_mbx = self.archive.get_archive_mailbox_id(target_guid)
            if not archive_mbx:
                raise RuntimeError(
                    f"Online Archive is NOT active for {primary_smtp} ({target_guid}). Enable In-Place Archive in M365 first or pass --target-primary."
                )
            upload_target = archive_mbx

        for pst_path in pst_files:
            pst_root_folder = pst_path.stem
            print(f"\n==================================================")
            print(f"PST MIGRATION: {pst_path.name} -> {primary_smtp} ({target_guid})")
            print(f"[*] Destination : {'ONLINE ARCHIVE (' + upload_target + ')' if target_archive else 'PRIMARY MAILBOX'}")
            print(f"[*] Root Folder : {pst_root_folder}")
            print(f"[*] Ingestion   : GRAPH BETA importMime (Zero-Draft + Date Fix)")
            print(f"[*] File Size   : {pst_path.stat().st_size / (1024 * 1024):.2f} MB")
            print(f"==================================================")

            pst = pypff.file()
            try:
                pst.open(str(pst_path))
            except Exception as open_err:
                print(f"[ERROR] Cannot open '{pst_path.name}': {open_err}")
                print("   -> Check for incomplete download (.aria2), run SCANPST.EXE, or re-copy via robocopy /Z.\n")
                continue

            try:
                root_folder = pst.get_root_folder()
                summary = {"migrated": 0, "skipped": 0, "errors": 0}
                self._walk_pst_folder(
                    root_folder,
                    target_guid,
                    upload_target,
                    [pst_root_folder],
                    target_archive,
                    dry_run,
                    pst_path.name,
                    summary,
                )
            finally:
                try:
                    pst.close()
                except Exception:
                    pass

            if not dry_run and hasattr(self.db, "prune_resolved_failed_items"):
                try:
                    self.db.prune_resolved_failed_items(target_guid)
                except Exception:
                    pass

            print(
                f"\n[OK] Completed PST: {pst_path.name} -> {primary_smtp} | "
                f"Migrated: {summary['migrated']:,}, Skipped: {summary['skipped']:,}, Errors: {summary['errors']:,}\n"
            )

    def _walk_pst_folder(
        self,
        folder,
        target_guid: str,
        upload_target: str,
        current_path: list[str],
        target_archive: bool,
        dry_run: bool,
        pst_name: str,
        summary: dict,
    ):
        folder_name = _safe_call(folder, "get_name", None)
        low_name = str(folder_name or "").strip().lower()

        if low_name in _SKIP_FOLDERS:
            return

        if folder_name and low_name not in _WRAPPER_ROOTS:
            new_path = current_path + [str(folder_name).strip()]
        else:
            new_path = current_path

        num_messages = _safe_call(folder, "get_number_of_sub_messages", 0) or 0
        if num_messages > 0 and new_path:
            folder_display = " / ".join(new_path)
            leaf_name = new_path[-1]
            is_sent_folder = "sent" in leaf_name.lower()

            if target_archive:
                target_folder_id = self.archive.get_or_create_archive_folder(target_guid, new_path)
            else:
                target_folder_id = self.folders.get_or_create_folder(target_guid, new_path)

            migrated = 0
            skipped = 0
            errors = 0
            counter_lock = threading.Lock()
            pbar = tqdm(total=num_messages, desc=folder_display[:28].ljust(28), unit="mail", leave=True)

            def process_pst_message(i):
                nonlocal migrated, skipped, errors
                subj = "(No Subject)"
                item_id = f"pst:{pst_name}:{folder_display}:{i}"
                try:
                    with self.db_lock:
                        msg = folder.get_sub_message(i)
                        ident = _safe_call(msg, "get_identifier", i)
                        item_id = f"pst:{pst_name}:{folder_display}:{ident}"
                        if self.db.is_item_migrated(target_guid, item_id):
                            with counter_lock:
                                skipped += 1
                                summary["skipped"] += 1
                                pbar.update(1)
                            return

                        mime_bytes, dt_recv, dt_sent, subj = _build_pst_mime(msg, is_sent_folder)
                        is_read = bool(getattr(msg, "is_read", True))

                    if dry_run:
                        with counter_lock:
                            migrated += 1
                            summary["migrated"] += 1
                            pbar.update(1)
                        return

                    if len(mime_bytes) > 148 * 1024 * 1024:
                        raise RuntimeError("The message exceeds the maximum supported size (150 MB).")

                    item_stub = SimpleNamespace(
                        folder=SimpleNamespace(name=leaf_name),
                        is_read=is_read,
                        datetime_received=dt_recv,
                        datetime_sent=dt_sent,
                        attachments=None,
                    )
                    self.messages.import_mime_direct(
                        upload_target,
                        target_folder_id,
                        mime_bytes,
                        item_obj=item_stub,
                    )

                    dt_iso = dt_recv.isoformat() if dt_recv else (dt_sent.isoformat() if dt_sent else None)
                    with self.db_lock:
                        self.db.record_migrated_item(
                            user_identifier=target_guid,
                            item_type="pst_mail",
                            source_item_id=item_id,
                            target_folder_id=target_folder_id,
                            size_bytes=len(mime_bytes),
                            datetime_received=dt_iso,
                        )

                    with counter_lock:
                        migrated += 1
                        summary["migrated"] += 1
                        pbar.update(1)

                except Exception as ex:
                    with self.db_lock:
                        self.db.record_failed_item(
                            user_identifier=target_guid,
                            item_type="pst_mail",
                            source_item_id=item_id,
                            subject=subj,
                            error_message=str(ex),
                        )
                    with counter_lock:
                        errors += 1
                        summary["errors"] += 1
                        pbar.update(1)

            with ThreadPoolExecutor(max_workers=Config.WORKERS_PER_MAILBOX) as executor:
                futures = [executor.submit(process_pst_message, idx) for idx in range(num_messages)]
                for _ in as_completed(futures):
                    pass

            pbar.close()

        num_subfolders = _safe_call(folder, "get_number_of_sub_folders", 0) or 0
        for s in range(num_subfolders):
            sub_folder = folder.get_sub_folder(s)
            self._walk_pst_folder(
                sub_folder,
                target_guid,
                upload_target,
                new_path,
                target_archive,
                dry_run,
                pst_name,
                summary,
            )
