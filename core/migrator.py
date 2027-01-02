import sys
import re
import time
import csv
import gc
import sqlite3
import threading
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed, wait, FIRST_COMPLETED
from datetime import datetime, timezone, timedelta
from tqdm import tqdm
from colorama import init, Fore, Style
from exchangelib import Folder, Message, CalendarItem, Contact
from exchangelib.errors import ErrorServerBusy, ErrorTimeoutExpired
from config import Config
from auth.m365_auth import M365Auth
from auth.onprem_auth import OnPremExchangeAuth
from core.discovery import CloudDiscovery
from db.state_db import MigrationStateDB
from core.logger import MigrationLogger
from graph.folders import FolderManager
from graph.archive import ArchiveManager
from graph.http import paginate_graph_get
from graph.messages import MessageManager, IsReadBatcher
from graph.calendars import CalendarManager
from graph.contacts import ContactManager
from graph.tasks import TaskManager, MissingTasksPermissionError
from graph.settings import MailboxSettingsManager
from core.post_migration import PostMigrationManager
from core.translators import (
    parse_category_list_xml,
    build_event_data_from_ews,
    build_contact_data_from_ews,
    build_task_data_from_ews,
    ews_rule_to_graph,
)

init(autoreset=True)


def _norm_verify_folder_parts(path_parts) -> tuple[str, ...]:
    out = []
    for p in path_parts or []:
        s = str(p or "").strip().lower()
        if not s:
            continue
        out.append("junk email" if s == "junk e-mail" else s)
    return tuple(out)


def _norm_verify_subject(val) -> str:
    low = str(val or "").strip().lower()
    return "" if low in ("", "no subject", "(no subject)") else low


def _parse_dt_epoch_sec(val):
    if val is None:
        return None
    try:
        if isinstance(val, datetime):
            dt = val
        else:
            s = str(val).strip()
            if not s:
                return None
            if s.endswith("Z"):
                s = s[:-1] + "+00:00"
            dt = datetime.fromisoformat(s)
        if getattr(dt, "tzinfo", None) is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return int(dt.timestamp())
    except Exception:
        return None


class _M365LiveInventory:
    """Thread-safe multiset index of healthy live M365 messages for --verify-missing recovery."""

    def __init__(self):
        self._lock = threading.Lock()
        self._next_id = 0
        self._consumed = set()
        self._by_folder_msgid = {}
        self._by_folder_subj = {}
        self._archive_year_msgid = {}
        self._archive_year_subj = {}
        self.primary_count = 0
        self.archive_count = 0

    def add_message(self, path_parts, msg_dict: dict, is_archive_store: bool = False):
        fkey = _norm_verify_folder_parts(path_parts)
        is_drafts_branch = bool(fkey) and fkey[0] == "drafts"
        if not is_drafts_branch and bool(msg_dict.get("isDraft", False)):
            return

        eid = self._next_id
        self._next_id += 1
        if is_archive_store:
            self.archive_count += 1
        else:
            self.primary_count += 1

        msgid = (msg_dict.get("internetMessageId") or "").strip().lower()
        subj = _norm_verify_subject(msg_dict.get("subject"))
        recv_ts = _parse_dt_epoch_sec(msg_dict.get("receivedDateTime"))
        sent_ts = _parse_dt_epoch_sec(msg_dict.get("sentDateTime"))
        subj_entry = (eid, recv_ts, sent_ts)

        if msgid:
            self._by_folder_msgid.setdefault((fkey, msgid), []).append(eid)
        self._by_folder_subj.setdefault((fkey, subj), []).append(subj_entry)

        if is_archive_store and fkey and fkey[0].startswith("year "):
            if msgid:
                self._archive_year_msgid.setdefault(msgid, []).append(eid)
            self._archive_year_subj.setdefault(subj, []).append(subj_entry)

    def _claim_first_unconsumed_id(self, candidates) -> bool:
        for eid in candidates:
            if eid not in self._consumed:
                self._consumed.add(eid)
                return True
        return False

    def _claim_subj_match(self, candidates, epochs: list[int], tol: int) -> bool:
        for eid, recv_ts, sent_ts in candidates:
            if eid in self._consumed:
                continue
            for t_ews in epochs:
                if recv_ts is not None and abs(t_ews - recv_ts) <= tol:
                    self._consumed.add(eid)
                    return True
                if sent_ts is not None and abs(t_ews - sent_ts) <= tol:
                    self._consumed.add(eid)
                    return True
        return False

    def filter_present_vs_missing(self, path_parts, items: list) -> tuple[list, int]:
        """
        Matches EWS items against healthy live M365 items using a two-pass algorithm:
        Pass A claims exact internetMessageId matches first so fallback Subject+Date matching
        in Pass B (for legacy POST /messages items) never collides with importMime copies.
        Returns (missing_items, matched_present_count).
        """
        fkey = _norm_verify_folder_parts(path_parts)
        matched_indices = set()
        remaining = []

        with self._lock:
            # Pass A: Exact RFC internetMessageId match
            for idx, item in enumerate(items):
                msgid = (getattr(item, "message_id", None) or "").strip().lower()
                if msgid:
                    if self._claim_first_unconsumed_id(self._by_folder_msgid.get((fkey, msgid), ())):
                        matched_indices.add(idx)
                        continue
                    if self._claim_first_unconsumed_id(self._archive_year_msgid.get(msgid, ())):
                        matched_indices.add(idx)
                        continue
                remaining.append((idx, item))

            # Pass B: Fallback (normalized Subject + timestamp) for legacy POST /messages items
            for idx, item in remaining:
                epochs = []
                for attr in ("datetime_received", "datetime_sent"):
                    ep = _parse_dt_epoch_sec(getattr(item, attr, None))
                    if ep is not None:
                        epochs.append(ep)
                if not epochs:
                    continue
                subj = _norm_verify_subject(getattr(item, "subject", None))
                folder_cands = self._by_folder_subj.get((fkey, subj), ())
                year_cands = self._archive_year_subj.get(subj, ())
                if (
                    self._claim_subj_match(folder_cands, epochs, tol=5)
                    or self._claim_subj_match(year_cands, epochs, tol=5)
                    or self._claim_subj_match(folder_cands, epochs, tol=120)
                    or self._claim_subj_match(year_cands, epochs, tol=120)
                ):
                    matched_indices.add(idx)

        missing = [it for i, it in enumerate(items) if i not in matched_indices]
        return missing, len(matched_indices)


class MigrationEngine:
    def __init__(self):
        self.m365_auth = M365Auth()
        self.onprem_auth = OnPremExchangeAuth()
        self.discovery = CloudDiscovery(self.m365_auth)
        self.db = MigrationStateDB()
        self.logger = MigrationLogger.get_logger()
        self.folders = FolderManager(self.m365_auth, self.db)
        self.archive = ArchiveManager(self.m365_auth, self.db)
        self.messages = MessageManager(self.m365_auth)
        self.calendars = CalendarManager(self.m365_auth)
        self.contacts = ContactManager(self.m365_auth)
        self.tasks = TaskManager(self.m365_auth)
        self.settings = MailboxSettingsManager(self.m365_auth)
        self.post_migration = PostMigrationManager()
        self.db_lock = threading.Lock()
        self.pending_send_as = []

    def _get_user_db_lock(self, target_id: str):
        """Returns per-mailbox DB lock if supported by MigrationStateDB, else global fallback lock."""
        lock_fn = getattr(self.db, "lock_for_user", None)
        if callable(lock_fn):
            try:
                return lock_fn(target_id)
            except Exception:
                pass
        return self.db_lock

    @staticmethod
    def _prefetch_ews_mime_batches(
        source_acc,
        items_iter,
        batch_max_items: int = 8,
        max_item_bytes: int = 4 * 1024 * 1024,
        batch_max_bytes: int = 10 * 1024 * 1024,
    ):
        """
        Yields items while batch-fetching mime_content + is_read for consecutive small/medium items
        via EWS GetItem (Account.fetch) instead of 1-by-1 item.refresh() SOAP roundtrips.
        Oversized items (>4 MB) or failed batches fall back cleanly to per-item refresh/field rebuild.
        """
        can_batch_fetch = hasattr(source_acc, "fetch") and callable(source_acc.fetch)
        if not can_batch_fetch:
            for it in items_iter:
                yield it
            return

        pending: list = []
        pending_bytes = 0

        def _flush_pending():
            nonlocal pending, pending_bytes
            if not pending:
                return []
            batch = pending
            pending = []
            pending_bytes = 0
            if len(batch) == 1:
                return batch
            try:
                fetched = list(source_acc.fetch(ids=batch, only_fields=["mime_content", "is_read"]))
                for orig_it, res_it in zip(batch, fetched):
                    if res_it is None or isinstance(res_it, Exception):
                        continue
                    mime_val = getattr(res_it, "mime_content", None)
                    if mime_val:
                        orig_it.mime_content = mime_val
                    if hasattr(res_it, "is_read"):
                        try:
                            orig_it.is_read = res_it.is_read
                        except Exception:
                            pass
            except Exception:
                # Per-item item.refresh() + field rebuild handles recovery automatically
                pass
            return batch

        for it in items_iter:
            if getattr(it, "mime_content", None):
                for flushed in _flush_pending():
                    yield flushed
                yield it
                continue

            sz = int(getattr(it, "size", 0) or 0)
            if sz > max_item_bytes:
                for flushed in _flush_pending():
                    yield flushed
                yield it
                continue

            if pending and (len(pending) >= batch_max_items or (pending_bytes + sz) > batch_max_bytes):
                for flushed in _flush_pending():
                    yield flushed

            pending.append(it)
            pending_bytes += sz

        for flushed in _flush_pending():
            yield flushed

    def log_send_as_permission(self, mailbox: str, trustee: str):
        self.pending_send_as.append({"Mailbox": mailbox, "Trustee": trustee})
        out_csv = Path("C:\\temp\\Pending_SendAs_Permissions.csv")
        out_csv.parent.mkdir(parents=True, exist_ok=True)
        
        file_exists = out_csv.exists()
        with open(out_csv, mode="a", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=["Mailbox", "Trustee", "LoggedAt"])
            if not file_exists:
                writer.writeheader()
            writer.writerow({"Mailbox": mailbox, "Trustee": trustee, "LoggedAt": datetime.now().isoformat()})

        out_ps1 = Path("C:\\temp\\Apply_SendAs_PostMigration.ps1")
        with open(out_ps1, mode="w", encoding="utf-8") as f:
            f.write("# M365 Post-Migration: SendAs Permission Replicator\n")
            f.write("# Run in ExchangeOnlineManagement PowerShell\n\n")
            f.write('$perms = Import-Csv "C:\\temp\\Pending_SendAs_Permissions.csv"\n')
            f.write("foreach ($p in $perms) {\n")
            f.write('    Write-Host "Granting SendAs on $($p.Mailbox) to $($p.Trustee)..." -ForegroundColor Cyan\n')
            f.write('    Add-RecipientPermission -Identity $p.Mailbox -Trustee $p.Trustee -AccessRights SendAs -Confirm:$false -ErrorAction SilentlyContinue\n')
            f.write("}\n")
            f.write('Write-Host "`nAll SendAs permissions successfully replicated!" -ForegroundColor Green\n')

    def migrate_user(self, source_email: str, target_email: str, 
                     source_guid: str = None, target_guid: str = None,
                     display_name: str = None, mailbox_type: str = None,
                     include_onprem_archive: bool = False, dry_run: bool = False,
                     delta_mode: bool = False, use_old_method: bool = False,
                     slot_position: int = None, use_impersonation: bool = False,
                     verify_missing: bool = False):
        
        target_id = target_guid if target_guid else target_email
        source_id = source_email
        self.db.register_mailbox_identity(email=source_email or target_email, target_guid=target_guid)
        start_time = time.time()

        def out(msg=""):
            if slot_position is not None:
                tqdm.write(str(msg))
            else:
                print(msg)

        out("\n" + "=" * 70)
        mode_label = "DELTA SYNC" if delta_mode else "FULL MIGRATION"
        out(f"=== {mode_label}: {display_name or source_email} ===")
        out(f"[*] Source: {source_email} (GUID: {source_guid or 'N/A'})")
        out(f"[*] Target: {target_email} (Target ID: {target_id})")
        if mailbox_type:
            out(f"[*] Mailbox Type: {mailbox_type}")
        if delta_mode:
            out(f"[*] Mode: DELTA SYNC (Querying newest items since last run & retrying errors)")
        else:
            out(f"[*] Order: NEWEST FIRST (Most recent emails migrate first)")
        if use_old_method:
            out(f"[*] Ingestion Engine: LEGACY JSON (--old-method)")
        else:
            out(f"[*] Ingestion Engine: GRAPH BETA importMime (Zero-Draft Direct MIME)")
        out(f"[*] Concurrency: {Config.WORKERS_PER_MAILBOX} parallel upload threads")
        if include_onprem_archive:
            out(Fore.YELLOW + f"[*] On-Premise Archive: ENABLED (Will migrate source archive)")
        if use_impersonation:
            out(Fore.YELLOW + f"[*] EWS Access: ApplicationImpersonation")
        if verify_missing:
            out(Fore.YELLOW + f"[*] Live M365 Verification: ENABLED (re-uploads missing items even if marked in SQLite)")
        out(Fore.CYAN + "=" * 70 + "\n")

        user_tag = target_email.split('@')[0] if target_email else (source_email.split('@')[0] if source_email else str(target_id)[:10])

        try:
            source_acc, use_impersonation = self._open_source_account(
                source_id,
                has_archive=include_onprem_archive,
                use_impersonation=use_impersonation,
                display_tag=user_tag,
                out_fn=out,
            )
        except Exception as e:
            out(Fore.RED + f"[!] Failed to connect to source mailbox for {source_id}: {e}")
            return

        user_summary = {
            "emails_migrated": 0,
            "emails_skipped": 0,
            "emails_errors": 0,
            "bytes_migrated": 0,
            "calendar_migrated": 0,
            "calendar_skipped": 0,
            "contacts_migrated": 0,
            "contacts_skipped": 0,
            "tasks_migrated": 0,
            "tasks_skipped": 0,
            "notes_migrated": 0,
            "notes_skipped": 0,
            "master_categories_synced": 0,
            "working_hours_details": None,
            "oof_synced": False,
            "rules_migrated": 0,
            "full_access_synced": 0,
            "send_as_logged": 0,
            "send_on_behalf_synced": 0,
            "aliases_synced": 0,
            "forwarding_to": None
        }

        # Pre-cache folder hierarchy to minimize API roundtrips and resolve hidden folders
        if not dry_run:
            self.folders.preload_user_folders(target_id)

        # 0. Sync Master Category List & Colors first so items render with colors immediately
        self._sync_master_categories(source_acc, target_id, user_summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)

        # 1. Sync Primary Mailbox (Newest First)
        ews_id_to_parts = {}
        if Config.MIGRATE_EMAILS:
            ews_id_to_parts = self._sync_mailboxes(source_acc, target_id, is_source_archive=False, summary=user_summary, dry_run=dry_run, delta_mode=delta_mode, use_old_method=use_old_method, slot_position=slot_position, user_label=user_tag, mailbox_type=mailbox_type, verify_missing=verify_missing) or {}
        else:
            ews_id_to_parts = self._collect_ews_folder_map(source_acc)

        # 2. Sync On-Premise Archive Mailbox if requested & exists
        if Config.MIGRATE_EMAILS and include_onprem_archive and getattr(source_acc, 'archive', None):
            out(Fore.YELLOW + f"\n--- [Archive Sync] Processing On-Premise In-Place Archive ---")
            self._sync_mailboxes(source_acc, target_id, is_source_archive=True, summary=user_summary, dry_run=dry_run, delta_mode=delta_mode, use_old_method=use_old_method, slot_position=slot_position, user_label=user_tag, mailbox_type=mailbox_type, verify_missing=verify_missing)

        # 3. Sync Calendar (Default + Secondary Calendars, Categories, Recurrence, Safe Participant Text)
        if Config.MIGRATE_CALENDARS:
            self._sync_calendar(source_acc, target_id, summary=user_summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)

        # 4. Sync Contacts (Default + Contact Subfolders, Categories)
        if Config.MIGRATE_CONTACTS:
            self._sync_contacts(source_acc, target_id, summary=user_summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)

        # 5. Sync Tasks (Microsoft To Do) & Notes (IPM.StickyNote)
        if Config.MIGRATE_TASKS:
            self._sync_tasks(source_acc, target_id, summary=user_summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)
        if Config.MIGRATE_NOTES:
            self._sync_notes(source_acc, target_id, summary=user_summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)

        # 6. Sync Settings, Perms, Forwarding, Real Working Hours, Full Rules & Aliases
        self._sync_mailbox_settings(source_acc, target_id, target_email, summary=user_summary, dry_run=dry_run, ews_id_to_parts=ews_id_to_parts)

        # Update Last Sync Timestamp in Mailbox DB
        if not dry_run:
            self.db.set_last_sync_time(
                user_identifier=target_id,
                sync_time_iso=datetime.now(timezone.utc).isoformat(),
                sync_type="delta" if delta_mode else "full"
            )

        # Print Final Report Card
        elapsed_sec = int(time.time() - start_time)
        hours, remainder = divmod(elapsed_sec, 3600)
        minutes, seconds = divmod(remainder, 60)
        duration_str = f"{hours}h {minutes}m {seconds}s" if hours > 0 else f"{minutes}m {seconds}s"

        out("\n" + "=" * 66)
        if dry_run:
            out(f"[DRY RUN COMPLETE] SCAN SUMMARY FOR: {display_name or target_email}")
            out(f"*** NO DATA WAS WRITTEN TO M365 (SIMULATION ONLY) ***")
        else:
            out(f"MIGRATION COMPLETED FOR: {display_name or target_email}")
        out("-" * 66)
        out(f"Total Time Taken  : {duration_str}")
        action_verb = "Scanned/Simulated" if dry_run else "Migrated"
        out(f"Emails {action_verb}   : {user_summary['emails_migrated']:,} (Skipped: {user_summary['emails_skipped']:,}, Errors: {user_summary['emails_errors']})")
        out(f"Calendar Events   : {user_summary['calendar_migrated']:,} (Skipped: {user_summary['calendar_skipped']:,})")
        out(f"Contacts Migrated : {user_summary['contacts_migrated']:,} (Skipped: {user_summary['contacts_skipped']:,})")
        out(f"Tasks Migrated    : {user_summary['tasks_migrated']:,} (Skipped: {user_summary['tasks_skipped']:,})")
        out(f"Notes Migrated    : {user_summary['notes_migrated']:,} (Skipped: {user_summary['notes_skipped']:,})")
        out(f"Master Categories : {user_summary['master_categories_synced']:,} synced")
        wh_str = user_summary['working_hours_details'] if user_summary['working_hours_details'] else "Default (08:30-17:00)"
        out(f"Working Hours     : {wh_str}")
        oof_str = "Active (Synced)" if user_summary['oof_synced'] else "None / Disabled"
        out(f"Out of Office     : {oof_str}")
        out(f"Rules Migrated    : {user_summary['rules_migrated']}")
        out(f"Exact Perms Synced: FullAccess ({user_summary['full_access_synced']}), SendOnBehalf ({user_summary['send_on_behalf_synced']})")
        if user_summary['send_as_logged'] > 0:
            out(f"SendAs Logged     : {user_summary['send_as_logged']} users added to C:\\temp\\Apply_SendAs_PostMigration.ps1")
        fwd_str = user_summary['forwarding_to'] if user_summary['forwarding_to'] else "None"
        out(f"Email Forwarding  : {fwd_str}")
        out(f"Secondary Aliases : {user_summary['aliases_synced']} aliases verified")
        if not dry_run and hasattr(self.db, "prune_resolved_failed_items"):
            try:
                self.db.prune_resolved_failed_items(target_id)
            except Exception:
                pass
        stats = self.db.get_mailbox_stats(target_id)
        out(f"Data Volume in DB : {stats['total_size_formatted']}")
        if user_summary.get('bytes_migrated', 0) > 0:
            out(f"Volume This Pass  : {self.db.format_bytes(user_summary['bytes_migrated'])}")
        out(f"Mailbox Database  : {stats['db_file']}")
        out(f"Unresolved Errors : {stats['active_errors']}")
        out(f"Last Sync Recorded: {stats['last_sync']}")
        if hasattr(self.db, "close_connections"):
            try:
                db_p = self.db.get_db_path(target_id, create_if_missing=False)
                if db_p:
                    self.db.close_connections(db_p, checkpoint=True)
            except Exception:
                pass

        # Generate / Update Per-Mailbox Post-Migration PowerShell Task Script
        try:
            task_file = self.post_migration.generate_task(target_email, display_name=display_name)
            out(Fore.GREEN + f"Post-Migration Task: {task_file}")
            out(Fore.WHITE + f"   -> Run in Exchange Online PowerShell to apply 150MB limits, forwarding & permissions.")
        except Exception as pm_err:
            self.logger.warning(f"Could not generate post-migration script: {pm_err}")

        out("=" * 66 + "\n")

    @staticmethod
    def _is_trash_or_junk_parts(path_parts: list[str]) -> bool:
        if not path_parts:
            return False
        head = path_parts[0].strip().lower()
        return head in ("deleted items", "junk email", "junk e-mail")

    def _discover_mail_folders(self, source_acc, is_source_archive: bool = False):
        """
        Discovers mail folders ordered cleanly:
        1. Inbox, Sent Items, Drafts, Outbox
        2. Custom mail folders & nested subfolders
        3. Deleted Items & Junk Email last (so trash/junk never consumes Primary quota before active folders)
        Returns (ordered_folders, ews_id_to_parts).
        """
        primary_wave = []
        custom_wave = []
        trash_junk_wave = []
        processed_folder_ids = set()
        ews_id_to_parts = {}

        def _register_fid(f_obj, parts):
            fid = getattr(f_obj, 'id', None)
            if fid:
                processed_folder_ids.add(fid)
                ews_id_to_parts[fid] = list(parts)
            return fid

        standard_first = [
            ('inbox', 'Inbox'),
            ('sent', 'Sent Items'),
            ('drafts', 'Drafts'),
            ('outbox', 'Outbox'),
        ]
        standard_last = [
            ('trash', 'Deleted Items'),
            ('junk', 'Junk Email'),
        ]

        for attr_name, folder_name in standard_first:
            try:
                f_obj = getattr(source_acc, attr_name, None)
                if f_obj is not None:
                    _register_fid(f_obj, [folder_name])
                    count = getattr(f_obj, 'total_count', 0)
                    self.logger.info(f"EWS Folder inspected: '{folder_name}' | Total items: {count} | Unread: {getattr(f_obj, 'unread_count', 0)}")
                    if count > 0:
                        primary_wave.append((f_obj, [folder_name], False))
                else:
                    self.logger.warning(f"Standard folder '{folder_name}' is None on server.")
            except Exception as ex_attr:
                self.logger.warning(f"Standard folder property '{attr_name}' for '{folder_name}' unavailable ({ex_attr}). Will discover via hierarchy walk.")

        for attr_name, folder_name in standard_last:
            try:
                f_obj = getattr(source_acc, attr_name, None)
                if f_obj is not None:
                    _register_fid(f_obj, [folder_name])
                    count = getattr(f_obj, 'total_count', 0)
                    self.logger.info(f"EWS Folder inspected: '{folder_name}' | Total items: {count} | Unread: {getattr(f_obj, 'unread_count', 0)}")
                    if count > 0:
                        trash_junk_wave.append((f_obj, [folder_name], True))
                else:
                    self.logger.warning(f"Standard folder '{folder_name}' is None on server.")
            except Exception as ex_attr:
                self.logger.warning(f"Standard folder property '{attr_name}' for '{folder_name}' unavailable ({ex_attr}). Will discover via hierarchy walk.")

        skip_names = {
            "calendar", "contacts", "tasks", "notes", "sync issues", "conflicts",
            "local failures", "server failures", "recoverable items",
            "conversation history", "recipient cache", "quick step settings"
        }
        try:
            try:
                root_container = source_acc.archive if is_source_archive else (getattr(source_acc, 'msg_folder_root', None) or getattr(source_acc, 'root', None))
            except Exception:
                root_container = getattr(source_acc, 'root', None)

            self.logger.info(f"Walking subfolders under root container: '{getattr(root_container, 'name', 'Root')}'...")
            for f in root_container.walk():
                fid = getattr(f, 'id', None)
                name_str = str(getattr(f, 'name', '') or '').strip()
                count = getattr(f, 'total_count', 0)

                if fid and fid in processed_folder_ids:
                    continue

                parts = []
                curr = f
                while curr and curr != root_container and getattr(curr, 'name', None):
                    parts.insert(0, curr.name)
                    curr = getattr(curr, 'parent', None)
                if not parts and name_str:
                    parts = [name_str]
                if not parts:
                    continue

                if any(p.lower().strip() in skip_names for p in parts) or name_str.lower() in skip_names:
                    continue
                f_cls = str(getattr(f, 'folder_class', '') or '')
                if any(f_cls.startswith(c) for c in ('IPF.Contact', 'IPF.Appointment', 'IPF.Task', 'IPF.StickyNote')):
                    continue

                _register_fid(f, parts)
                if count > 0:
                    is_tj = self._is_trash_or_junk_parts(parts)
                    target_wave = trash_junk_wave if is_tj else custom_wave
                    self.logger.info(f"Queueing folder for migration: '{' / '.join(parts)}' | Items: {count}")
                    target_wave.append((f, parts, is_tj))
        except Exception as walk_err:
            self.logger.error(f"Error walking EWS folder hierarchy: {walk_err}", exc_info=True)

        return (primary_wave + custom_wave + trash_junk_wave), ews_id_to_parts

    def _collect_ews_folder_map(self, source_acc) -> dict:
        """Collects EWS folder_id -> path_parts without syncing mail (used for backfill Inbox rule mapping)."""
        try:
            _, id_map = self._discover_mail_folders(source_acc, is_source_archive=False)
            return id_map
        except Exception:
            return {}

    _VERIFY_SYSTEM_SKIP_FOLDERS = frozenset({
        "recoverable items",
        "recoverableitems",
        "deletions",
        "purges",
        "versions",
        "sync issues",
        "conflicts",
        "local failures",
        "server failures",
        "personmetadata",
        "externalcontacts",
        "audits",
        "calendar logging",
    })

    def _build_m365_live_inventory(self, target_id: str, archive_mbx_id: str, display_tag: str, slot_position: int = None) -> _M365LiveInventory:
        """
        Scans live M365 Primary + Online Archive folders across 4 threads to build an inventory
        of already-present non-draft emails for --verify-missing recovery.
        """
        auth_obj = getattr(self, "m365_auth", None) or getattr(getattr(self, "messages", None), "auth", None)
        arch_sess = getattr(getattr(self, "archive", None), "session", None) or self.messages.session
        inv = _M365LiveInventory()

        def emit(msg: str):
            if slot_position is not None:
                tqdm.write(msg)
            else:
                print(msg)

        emit(Fore.CYAN + f"[{display_tag}] Scanning live M365 folders to verify present emails (--verify-missing)...")

        def scan_store(sess, api_base: str, ctx: str, is_archive_store: bool):
            non_empty = []

            def walk(folders: list[dict], parent_parts: list[str], depth: int = 0):
                for f in folders:
                    fid = f.get("id")
                    if not fid:
                        continue
                    disp = (f.get("displayName") or "").strip()
                    name_l = disp.lower()
                    if not is_archive_store and depth == 0 and ("online archive" in name_l or "in-place archive" in name_l):
                        continue
                    if name_l in self._VERIFY_SYSTEM_SKIP_FOLDERS:
                        continue
                    cur_parts = parent_parts + [disp]
                    if f.get("totalItemCount", 1) > 0:
                        non_empty.append((fid, cur_parts))
                    if f.get("childFolderCount", 1) == 0:
                        continue
                    children = paginate_graph_get(
                        sess,
                        auth_obj,
                        f"{api_base}/users/{ctx}/mailFolders/{fid}/childFolders?$top=100",
                        timeout=25,
                    )
                    if children:
                        walk(children, cur_parts, depth + 1)

            top = paginate_graph_get(
                sess,
                auth_obj,
                f"{api_base}/users/{ctx}/mailFolders?$top=100",
                timeout=25,
            )
            if top:
                walk(top, [], 0)

            if not non_empty:
                return

            select = "internetMessageId,subject,receivedDateTime,sentDateTime,isDraft"
            with ThreadPoolExecutor(max_workers=8) as pool:
                futs = {
                    pool.submit(
                        paginate_graph_get,
                        sess,
                        auth_obj,
                        f"{api_base}/users/{ctx}/mailFolders/{fid}/messages?$select={select}&$top=500",
                        30,
                    ): cur_parts
                    for fid, cur_parts in non_empty
                }
                for fut in as_completed(futs):
                    cur_parts = futs[fut]
                    for m in fut.result():
                        inv.add_message(cur_parts, m, is_archive_store=is_archive_store)

        scan_store(self.messages.session, Config.GRAPH_API_BASE, target_id, is_archive_store=False)
        if archive_mbx_id:
            scan_store(arch_sess, Config.GRAPH_API_BETA, archive_mbx_id, is_archive_store=True)

        msg_ok = (
            f"[{display_tag}] Live M365 Verification Index ready: "
            f"{inv.primary_count:,} in Primary, {inv.archive_count:,} in Online Archive."
        )
        emit(Fore.GREEN + msg_ok)
        self.logger.info(msg_ok)
        return inv

    def _sync_mailboxes(self, source_acc, target_id: str, is_source_archive: bool, summary: dict, dry_run: bool, delta_mode: bool = False, use_old_method: bool = False, slot_position: int = None, user_label: str = None, mailbox_type: str = None, verify_missing: bool = False):
        stage_name = "Archive Mail Folders" if is_source_archive else "Primary Mail Folders"
        mode_str = " [DELTA SYNC]" if delta_mode else " (Newest First)"
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))

        if slot_position is not None:
            tqdm.write(f"[{display_tag}] --- Scanning {stage_name}{mode_str} ---")
        else:
            print(f"--- Scanning {stage_name}{mode_str} ---")

        # Dynamic Real-Time Storage Tracking & Safe Spillover
        cutoff_date = None
        is_shared_mailbox = "shared" in str(mailbox_type or "").lower()
        has_active_archive = False
        archive_mbx_id = None
        soft_cap_gb = Config.PRIMARY_MAILBOX_CAP_GB
        hard_cap_gb = Config.PRIMARY_HARD_CAP_GB
        primary_storage_budget_bytes = int(soft_cap_gb * (1024 ** 3))
        primary_hard_budget_bytes = int(max(soft_cap_gb, hard_cap_gb) * (1024 ** 3))
        primary_bytes_consumed = 0
        storage_lock = threading.Lock()
        spillover_triggered = False
        hard_cap_triggered = False
        quota_profile = {}

        if is_source_archive:
            if not is_shared_mailbox and getattr(self, "discovery", None) is not None:
                try:
                    qp_arch = self.discovery.get_target_mailbox_quota_profile(target_id) or {}
                    is_shared_mailbox = bool(qp_arch.get("is_shared"))
                except Exception:
                    pass
            if is_shared_mailbox:
                self.logger.info(
                    f"[{display_tag}] Shared Mailbox detected — routing on-prem Archive items into Primary Mailbox."
                )
            else:
                try:
                    archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
                except Exception:
                    archive_mbx_id = None
        else:
            try:
                archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
                has_active_archive = bool(archive_mbx_id)
            except Exception:
                has_active_archive = False
                archive_mbx_id = None

            try:
                current_m365_bytes = self.folders.get_primary_mailbox_storage_bytes(target_id)
                primary_bytes_consumed = current_m365_bytes
                cur_gb = current_m365_bytes / (1024 ** 3)
                if cur_gb > 0:
                    self.logger.info(f"[{display_tag}] Target Primary Mailbox has {cur_gb:.2f} GB existing data in M365.")
            except Exception:
                primary_bytes_consumed = 0

            if getattr(self, "discovery", None) is not None:
                quota_profile = self.discovery.get_target_mailbox_quota_profile(target_id, current_primary_bytes=primary_bytes_consumed)
            else:
                quota_profile = {
                    "quota_gb": 100.0 if Config.PRIMARY_HARD_CAP_GB >= 50.0 else 50.0,
                    "soft_cap_gb": Config.PRIMARY_MAILBOX_CAP_GB,
                    "hard_cap_gb": Config.PRIMARY_HARD_CAP_GB,
                    "is_shared": False,
                    "plan_label": "Configured (.env fallback)",
                }
            soft_cap_gb = quota_profile["soft_cap_gb"]
            hard_cap_gb = quota_profile["hard_cap_gb"]
            primary_storage_budget_bytes = int(soft_cap_gb * (1024 ** 3))
            primary_hard_budget_bytes = int(max(soft_cap_gb, hard_cap_gb) * (1024 ** 3))

            is_shared_mailbox = is_shared_mailbox or bool(quota_profile.get("is_shared"))
            if is_shared_mailbox:
                has_active_archive = False

            if is_shared_mailbox:
                self.logger.info(
                    f"[{display_tag}] Shared Mailbox detected ({quota_profile['plan_label']}). All items will stream directly into Primary Mailbox (Online Archive spillover disabled)."
                )
            elif has_active_archive:
                self.logger.info(
                    f"[{display_tag}] Online Archive is ACTIVE | License Quota: {quota_profile['plan_label']} | "
                    f"Soft Spillover: {soft_cap_gb:.1f} GB | Hard Cap: {hard_cap_gb:.1f} GB | "
                    f"Protect Recent: {Config.ARCHIVE_PROTECT_RECENT_DAYS}d recv / {Config.ARCHIVE_PROTECT_LAST_MODIFIED_DAYS}d modified | "
                    f"Trash/Junk -> Archive: {Config.SPILL_TRASH_JUNK_TO_ARCHIVE} | "
                    f"Yearly Split: {Config.ARCHIVE_YEARLY_FOLDERS}"
                )
            else:
                self.logger.info(
                    f"[{display_tag}] Online Archive is NOT active ({quota_profile['plan_label']}). All items will stream into Primary Mailbox."
                )

        user_db_lock = self._get_user_db_lock(target_id)
        migrated_id_set = None
        migrated_set_lock = threading.Lock()
        live_inventory = None
        if verify_missing and Config.MIGRATE_EMAILS:
            arch_for_scan = None if is_shared_mailbox else archive_mbx_id
            live_inventory = self._build_m365_live_inventory(target_id, arch_for_scan, display_tag, slot_position=slot_position)
        elif callable(getattr(self.db, "get_migrated_id_set", None)):
            try:
                migrated_id_set = self.db.get_migrated_id_set(target_id)
            except Exception:
                migrated_id_set = None

        # Delta Sync Date Filter Calculation
        since_dt = None
        if delta_mode:
            last_sync_iso = self.db.get_watermark_sync_time(target_id)
            if last_sync_iso:
                try:
                    last_dt = datetime.fromisoformat(last_sync_iso)
                    if last_dt.tzinfo is None:
                        last_dt = last_dt.replace(tzinfo=timezone.utc)
                    since_dt = last_dt - timedelta(days=1)
                    if slot_position is not None:
                        tqdm.write(f"[{display_tag}] [DELTA] Querying items received since {since_dt.strftime('%Y-%m-%d %H:%M UTC')}")
                    else:
                        print(f"   [DELTA] Querying items received since {since_dt.strftime('%Y-%m-%d %H:%M UTC')}")
                except Exception as parse_err:
                    self.logger.warning(f"Could not parse last sync date '{last_sync_iso}': {parse_err}")

        try:
            self.logger.info(f"Connecting to EWS root container for {source_acc.primary_smtp_address}...")
            folders_to_process, ews_id_to_parts = self._discover_mail_folders(source_acc, is_source_archive=is_source_archive)
        except Exception as e:
            self.logger.error(f"Critical error during folder traversal: {e}", exc_info=True)
            folders_to_process, ews_id_to_parts = [], {}

        if not folders_to_process:
            self.logger.warning(f"No accessible folders found for {source_acc.primary_smtp_address}. Verify that '{Config.ONPREM_ADMIN_USER}' has FullAccess permission on on-premise Exchange or use --impersonation.")
            if slot_position is not None:
                tqdm.write(f"[{display_tag}] [WARN] No accessible folders found. Check on-premise FullAccess permissions.")
            else:
                print(f"   [WARN] No accessible folders found on on-premise Exchange.")
                print(f"      -> Ensure '{Config.ONPREM_ADMIN_USER}' has FullAccess permission on this mailbox.")
                print(f"      -> On Exchange Server run: Add-MailboxPermission -Identity '{source_acc.primary_smtp_address}' -User '{Config.ONPREM_ADMIN_USER}' -AccessRights FullAccess")
                print(f"      -> Or test using impersonation: python main.py --source {source_acc.primary_smtp_address} --impersonation\n")

        for folder_obj, path_parts, is_trash_or_junk in folders_to_process:
            if delta_mode and since_dt:
                try:
                    query_base = folder_obj.filter(datetime_received__gte=since_dt)
                    total_items = query_base.count()
                except Exception:
                    query_base = folder_obj.all()
                    total_items = getattr(folder_obj, 'total_count', 0)
            else:
                query_base = folder_obj.all()
                total_items = getattr(folder_obj, 'total_count', 0)

            if total_items == 0:
                continue

            folder_display = " / ".join(path_parts)
            prefix = "[ARCHIVE] " if is_source_archive else ""
            if delta_mode:
                prefix = f"[DELTA] {prefix}"
            self.logger.info(f"Processing folder '{folder_display}' ({total_items} items) [DryRun={dry_run}]...")

            folder_target_cache = {"primary": "dry-run-target-folder" if dry_run else None}
            folder_target_lock = threading.Lock()

            def _get_or_init_primary_folder_id():
                if is_source_archive and not is_shared_mailbox:
                    return self.archive.get_or_create_archive_folder(target_id, path_parts)
                with folder_target_lock:
                    if not folder_target_cache["primary"]:
                        folder_target_cache["primary"] = self.folders.get_or_create_folder(target_id, path_parts)
                    return folder_target_cache["primary"]

            bar_desc = f"[{display_tag[:10]:<10}] {folder_display[:18]:<18}" if slot_position is not None else f"{prefix}{folder_display[:28]:<28}"

            pbar = tqdm(
                total=total_items,
                desc=bar_desc,
                unit="mail",
                position=slot_position,
                leave=False if slot_position is not None else True,
                ncols=100,
                bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{rate_fmt}]"
            )

            folder_migrated = 0
            folder_skipped = 0
            folder_errors = 0
            counter_lock = threading.Lock()

            def _coerce_local_dt(dt):
                if not dt:
                    return None
                try:
                    return dt.astimezone() if getattr(dt, "tzinfo", None) else dt
                except Exception:
                    return dt

            def _extract_item_local_dt(item_obj, raw_mime: bytes = None):
                dt = getattr(item_obj, 'datetime_received', None) or getattr(item_obj, 'datetime_sent', None)
                if not dt and raw_mime:
                    try:
                        from email.parser import BytesParser
                        from email import policy
                        from email.utils import parsedate_to_datetime
                        hdr_end = raw_mime.find(b"\r\n\r\n")
                        if hdr_end == -1:
                            hdr_end = raw_mime.find(b"\n\n")
                        hdr_slice = raw_mime[:(hdr_end if hdr_end != -1 else 16384)]
                        parsed_hdr = BytesParser(policy=policy.default).parsebytes(hdr_slice, headersonly=True)
                        date_val = parsed_hdr.get("Date")
                        if date_val:
                            dt = date_val.datetime if hasattr(date_val, "datetime") else parsedate_to_datetime(str(date_val))
                    except Exception:
                        dt = None
                return _coerce_local_dt(dt)

            def _is_recent_for_primary(item_obj, raw_mime: bytes = None) -> bool:
                now_local = datetime.now().astimezone()
                local_dt = _extract_item_local_dt(item_obj, raw_mime)
                if local_dt:
                    if local_dt.year >= now_local.year:
                        return True
                    try:
                        cmp_dt = local_dt if getattr(local_dt, "tzinfo", None) else local_dt.replace(tzinfo=now_local.tzinfo)
                        if (now_local - cmp_dt) <= timedelta(days=Config.ARCHIVE_PROTECT_RECENT_DAYS):
                            return True
                    except Exception:
                        pass

                mod_dt = _coerce_local_dt(getattr(item_obj, 'last_modified_time', None))
                if mod_dt and Config.ARCHIVE_PROTECT_LAST_MODIFIED_DAYS > 0:
                    try:
                        cmp_mod = mod_dt if getattr(mod_dt, "tzinfo", None) else mod_dt.replace(tzinfo=now_local.tzinfo)
                        if (now_local - cmp_mod) <= timedelta(days=Config.ARCHIVE_PROTECT_LAST_MODIFIED_DAYS):
                            return True
                    except Exception:
                        pass
                return False

            def _resolve_archive_folder_parts(item_obj, raw_mime: bytes, default_parts: list[str]) -> list[str]:
                if not Config.ARCHIVE_YEARLY_FOLDERS:
                    return list(default_parts)
                local_dt = _extract_item_local_dt(item_obj, raw_mime)
                return [f"Year {local_dt.year}"] if local_dt else ["Year Unknown"]

            def _should_spill_to_archive(item_obj, raw_mime: bytes = None) -> bool:
                nonlocal spillover_triggered, hard_cap_triggered
                if is_shared_mailbox:
                    return False
                if is_source_archive:
                    return True
                if has_active_archive and Config.SPILL_TRASH_JUNK_TO_ARCHIVE and is_trash_or_junk:
                    with storage_lock:
                        if primary_bytes_consumed >= primary_storage_budget_bytes:
                            return True
                if has_active_archive and Config.USE_DYNAMIC_STORAGE_SPILLOVER:
                    recent_keep = _is_recent_for_primary(item_obj, raw_mime)
                    with storage_lock:
                        if primary_bytes_consumed >= primary_hard_budget_bytes:
                            if not hard_cap_triggered:
                                hard_cap_triggered = True
                                used_gb = primary_bytes_consumed / (1024 ** 3)
                                plan_lbl = quota_profile.get("plan_label", "Unknown") if isinstance(quota_profile, dict) else "Configured"
                                warn_msg = (
                                    f"[{display_tag}] [WARN] Primary mailbox reached {used_gb:.2f} GB hard cap "
                                    f"({hard_cap_gb:.1f} GB / {plan_lbl}). Overflowing remaining items (including recent/current-year) "
                                    f"into Online Archive to avoid Primary quota failure."
                                )
                                if slot_position is not None:
                                    tqdm.write(Fore.YELLOW + warn_msg)
                                else:
                                    print(Fore.YELLOW + f"   {warn_msg}")
                                self.logger.warning(warn_msg)
                            return True
                        if primary_bytes_consumed >= primary_storage_budget_bytes and not recent_keep:
                            if not spillover_triggered:
                                spillover_triggered = True
                                used_gb = primary_bytes_consumed / (1024 ** 3)
                                msg = (
                                    f"[{display_tag}] Primary mailbox capacity reached {used_gb:.2f} GB "
                                    f"(soft cap: {soft_cap_gb:.1f} GB). Spilling older items into Online Archive "
                                    f"(protecting current-year, <= {Config.ARCHIVE_PROTECT_RECENT_DAYS}d received, and <= {Config.ARCHIVE_PROTECT_LAST_MODIFIED_DAYS}d modified items up to {hard_cap_gb:.1f} GB)."
                                )
                                if slot_position is not None:
                                    tqdm.write(Fore.YELLOW + msg)
                                else:
                                    print(Fore.YELLOW + f"   {msg}")
                                self.logger.info(msg)
                            return True
                    return False
                if cutoff_date and getattr(item_obj, 'datetime_received', None):
                    try:
                        return item_obj.datetime_received < cutoff_date
                    except Exception:
                        return False
                return False

            is_read_queue = (
                IsReadBatcher(self.messages)
                if (not dry_run and not use_old_method and not is_source_archive and isinstance(self.messages, MessageManager))
                else None
            )

            def process_single_item(item):
                nonlocal folder_migrated, folder_skipped, folder_errors, primary_bytes_consumed, spillover_triggered
                try:
                    item_id = item.id

                    if live_inventory is None:
                        already_done = False
                        if migrated_id_set is not None:
                            with migrated_set_lock:
                                already_done = item_id in migrated_id_set
                        else:
                            with user_db_lock:
                                already_done = self.db.is_item_migrated(target_id, item_id)
                        if already_done:
                            with counter_lock:
                                folder_skipped += 1
                                pbar.update(1)
                            return

                    if dry_run:
                        item_bytes = getattr(item, 'size', 0) or 0
                        dry_spill = _should_spill_to_archive(item)
                        if not dry_spill and not is_source_archive:
                            with storage_lock:
                                primary_bytes_consumed += item_bytes
                        with counter_lock:
                            folder_migrated += 1
                            summary["bytes_migrated"] += item_bytes
                            pbar.update(1)
                        return

                    if not getattr(item, 'account', None):
                        item.account = source_acc

                    if not getattr(item, 'mime_content', None):
                        try:
                            item.refresh()
                        except Exception as ref_err:
                            self.logger.debug(f"[{target_id}] Failed refreshing item {item_id}: {ref_err}")
                            rebuilt_mime, refreshed_item = self._build_mime_from_ews_fields(source_acc, item)
                            if rebuilt_mime:
                                item = refreshed_item or item
                                mime_bytes = rebuilt_mime
                            else:
                                raise RuntimeError(f"EWS GetItem MIME failed ({ref_err})")
                        else:
                            mime_bytes = getattr(item, 'mime_content', None)
                    else:
                        mime_bytes = item.mime_content

                    if not mime_bytes:
                        raise RuntimeError("Empty MIME content returned from source Exchange item.")

                    target_is_archive_dest = _should_spill_to_archive(item, mime_bytes)
                    if target_is_archive_dest:
                        archive_parts = _resolve_archive_folder_parts(item, mime_bytes, path_parts)
                        dest_folder_id = self.archive.get_or_create_archive_folder(target_id, archive_parts)
                    else:
                        dest_folder_id = _get_or_init_primary_folder_id()

                    upload_target_id = (archive_mbx_id or target_id) if target_is_archive_dest else target_id
                    if is_read_queue is not None:
                        self.messages.import_mime_message(
                            upload_target_id, dest_folder_id, mime_bytes,
                            item_obj=item, use_old_method=use_old_method, is_read_queue=is_read_queue
                        )
                    else:
                        self.messages.import_mime_message(
                            upload_target_id, dest_folder_id, mime_bytes,
                            item_obj=item, use_old_method=use_old_method
                        )

                    dt_rec = getattr(item, 'datetime_received', None)
                    dt_iso = dt_rec.isoformat() if dt_rec else None
                    item_bytes = len(mime_bytes) if mime_bytes else (getattr(item, 'size', 0) or 0)

                    if not target_is_archive_dest and not is_source_archive:
                        # Raw MIME wire bytes (~base64 attachments) overstate M365 store size by ~20%
                        stored_item_bytes = max(1, int(item_bytes * 0.80)) if item_bytes > 0 else 0
                        with storage_lock:
                            primary_bytes_consumed += stored_item_bytes

                    with user_db_lock:
                        self.db.record_migrated_item(
                            user_identifier=target_id,
                            item_type="mail",
                            source_item_id=item_id,
                            internet_message_id=getattr(item, 'message_id', None),
                            target_folder_id=dest_folder_id,
                            size_bytes=item_bytes,
                            datetime_received=dt_iso
                        )
                    if migrated_id_set is not None:
                        with migrated_set_lock:
                            migrated_id_set.add(item_id)

                    with counter_lock:
                        folder_migrated += 1
                        summary["bytes_migrated"] += item_bytes
                        pbar.update(1)

                except Exception as ex:
                    with counter_lock:
                        folder_errors += 1
                        pbar.update(1)
                    with user_db_lock:
                        self.db.record_failed_item(
                            user_identifier=target_id,
                            item_type="mail",
                            source_item_id=item_id,
                            subject=getattr(item, 'subject', 'Unknown'),
                            error_message=str(ex)
                        )
                    self.logger.error(f"[{target_id}] Failed item '{getattr(item, 'subject', 'Unknown')}': {ex}")
                finally:
                    mime_bytes = None
                    try:
                        if hasattr(item, 'mime_content'):
                            item.mime_content = None
                        if hasattr(item, '_mime_content'):
                            item._mime_content = None
                        if hasattr(item, 'attachments'):
                            item.attachments = []
                    except Exception:
                        pass

            def _filter_already_migrated_stream(items_stream):
                nonlocal folder_skipped
                if migrated_id_set is None:
                    for it in items_stream:
                        yield it
                    return
                skip_batch = 0
                for it in items_stream:
                    it_id = getattr(it, "id", None)
                    with migrated_set_lock:
                        done = bool(it_id and it_id in migrated_id_set)
                    if done:
                        skip_batch += 1
                        if skip_batch >= 25:
                            with counter_lock:
                                folder_skipped += skip_batch
                                pbar.update(skip_batch)
                            skip_batch = 0
                        continue
                    if skip_batch:
                        with counter_lock:
                            folder_skipped += skip_batch
                            pbar.update(skip_batch)
                        skip_batch = 0
                    yield it
                if skip_batch:
                    with counter_lock:
                        folder_skipped += skip_batch
                        pbar.update(skip_batch)

            def _submit_items_concurrently(items_stream):
                max_in_flight = max(Config.WORKERS_PER_MAILBOX * 2, 12)
                processed_in_loop = 0
                prefetched_iter = self._prefetch_ews_mime_batches(source_acc, items_stream)
                try:
                    with ThreadPoolExecutor(max_workers=Config.WORKERS_PER_MAILBOX) as executor:
                        active_futures = set()
                        for item in prefetched_iter:
                            active_futures.add(executor.submit(process_single_item, item))
                            processed_in_loop += 1
                            if len(active_futures) >= max_in_flight:
                                done, active_futures = wait(active_futures, return_when=FIRST_COMPLETED)
                                for d in done:
                                    try:
                                        d.result()
                                    except Exception:
                                        pass
                            if processed_in_loop % 2000 == 0:
                                gc.collect()

                        for f in as_completed(active_futures):
                            try:
                                f.result()
                            except Exception:
                                pass
                finally:
                    if is_read_queue is not None:
                        is_read_queue.flush()

            max_folder_attempts = 4
            for folder_attempt in range(1, max_folder_attempts + 1):
                try:
                    if live_inventory is not None:
                        raw_items = list(
                            query_base.only(
                                'id', 'changekey', 'subject', 'message_id',
                                'datetime_received', 'datetime_sent',
                                'last_modified_time', 'size', 'has_attachments', 'is_read'
                            ).order_by('-datetime_received')
                        )
                        items_to_process, verified_present = live_inventory.filter_present_vs_missing(path_parts, raw_items)
                        del raw_items
                        with counter_lock:
                            folder_skipped += verified_present
                            pbar.update(verified_present)
                        self.logger.info(
                            f"[{display_tag}] Verify '{folder_display}': "
                            f"{verified_present:,} present in M365, {len(items_to_process):,} missing"
                        )
                        if dry_run:
                            for item in items_to_process:
                                process_single_item(item)
                        else:
                            _submit_items_concurrently(items_to_process)
                        del items_to_process
                    elif dry_run:
                        items_iter = query_base.only('id', 'datetime_received', 'last_modified_time', 'size').order_by('-datetime_received')[:total_items]
                        for item in items_iter:
                            process_single_item(item)
                    else:
                        items_iter = query_base.only(
                            'id', 'changekey', 'subject', 'message_id', 'datetime_received', 'datetime_sent', 'last_modified_time', 'size', 'has_attachments', 'is_read'
                        ).order_by('-datetime_received')
                        _submit_items_concurrently(_filter_already_migrated_stream(items_iter))
                    break
                except Exception as loop_ex:
                    is_busy = "ServerBusy" in type(loop_ex).__name__ or "cannot service this request" in str(loop_ex).lower()
                    if is_busy and folder_attempt < max_folder_attempts:
                        wait_sec = 15 * folder_attempt
                        self.logger.warning(
                            f"[{display_tag}] On-Premises Exchange busy (ErrorServerBusy). "
                            f"Backing off for {wait_sec}s (Attempt {folder_attempt}/{max_folder_attempts})..."
                        )
                        time.sleep(wait_sec)
                        continue
                    else:
                        self.logger.error(f"Error iterating folder '{folder_display}': {loop_ex}", exc_info=True)
                        break

            pbar.close()

            summary["emails_migrated"] += folder_migrated
            summary["emails_skipped"] += folder_skipped
            summary["emails_errors"] += folder_errors

        return ews_id_to_parts

    def _build_mime_from_ews_fields(self, source_acc, item):
        """
        Fallback for oversized EWS items whose combined GetItem(mime_content) exceeds
        Exchange Server's SOAP size ceiling: fetches metadata/body without mime_content
        and pulls each attachment individually via GetAttachment, rebuilding RFC822 MIME.
        """
        from email.message import EmailMessage
        from email.utils import format_datetime, formataddr

        fetched_item = None
        if hasattr(source_acc, 'fetch'):
            try:
                res = list(source_acc.fetch(
                    ids=[item],
                    only_fields=[
                        'subject', 'text_body', 'body', 'attachments',
                        'datetime_received', 'datetime_sent', 'sender',
                        'to_recipients', 'cc_recipients', 'bcc_recipients',
                        'reply_to', 'message_id', 'is_read', 'importance', 'categories',
                    ],
                ))
                if res and res[0] is not None and not isinstance(res[0], Exception):
                    fetched_item = res[0]
            except Exception as fetch_err:
                self.logger.debug(f"EWS field-level fetch fallback failed: {fetch_err}")
                return None, None
            if not fetched_item:
                return None, None

        src = fetched_item or item
        if not (fetched_item or getattr(src, 'body', None) or getattr(src, 'text_body', None) or getattr(src, 'attachments', None)):
            return None, None
        if getattr(item, 'folder', None) and not getattr(src, 'folder', None):
            try:
                src.folder = item.folder
            except Exception:
                pass
        if not getattr(src, 'account', None):
            try:
                src.account = source_acc
            except Exception:
                pass

        msg = EmailMessage()
        msg['Subject'] = str(getattr(src, 'subject', None) or 'No Subject')

        def _fmt_addr(mbx):
            if not mbx:
                return None
            addr = str(getattr(mbx, 'email_address', None) or '').strip()
            if '@' not in addr:
                return None
            name = str(getattr(mbx, 'name', None) or '').strip()
            return formataddr((name, addr)) if name else addr

        sender_str = _fmt_addr(getattr(src, 'sender', None))
        if sender_str:
            msg['From'] = sender_str

        for hdr_name, attr_name in (('To', 'to_recipients'), ('Cc', 'cc_recipients'), ('Bcc', 'bcc_recipients'), ('Reply-To', 'reply_to')):
            vals = [_fmt_addr(r) for r in (getattr(src, attr_name, None) or [])]
            vals = [v for v in vals if v]
            if vals:
                msg[hdr_name] = ', '.join(vals)

        dt = getattr(src, 'datetime_received', None) or getattr(src, 'datetime_sent', None)
        if dt:
            if getattr(dt, 'tzinfo', None) is None:
                dt = dt.replace(tzinfo=timezone.utc)
            msg['Date'] = format_datetime(dt)

        msg_id = str(getattr(src, 'message_id', None) or '').strip()
        if msg_id:
            msg['Message-ID'] = msg_id

        text_body = str(getattr(src, 'text_body', None) or '')
        html_raw = getattr(src, 'body', None)
        html_body = str(html_raw) if html_raw else ''

        if html_body and ('<html' in html_body.lower() or '<body' in html_body.lower() or '<p' in html_body.lower() or '<div' in html_body.lower()):
            msg.set_content(text_body or ' ')
            msg.add_alternative(html_body, subtype='html')
            html_part = msg.get_body(preferencelist=('html',))
        else:
            msg.set_content(text_body or html_body or '')
            html_part = None

        for att in (getattr(src, 'attachments', None) or []):
            if not getattr(att, 'parent_item', None):
                att.parent_item = src
            if not getattr(att.parent_item, 'account', None):
                att.parent_item.account = source_acc

            att_name = str(getattr(att, 'name', None) or 'attachment.dat')
            ctype = str(getattr(att, 'content_type', None) or 'application/octet-stream')
            if '/' in ctype:
                maintype, subtype = ctype.split('/', 1)
            else:
                maintype, subtype = 'application', 'octet-stream'

            if hasattr(att, 'content'):
                raw_bytes = att.content
            elif hasattr(att, 'item') and hasattr(att.item, 'mime_content'):
                raw_bytes = att.item.mime_content
                att_name = f"{att_name}.eml" if not att_name.lower().endswith('.eml') else att_name
                maintype, subtype = 'message', 'rfc822'
            else:
                raw_bytes = None

            if raw_bytes is None:
                continue

            cid = str(getattr(att, 'content_id', None) or '').strip('<> ')
            is_inline = bool(getattr(att, 'is_inline', False)) and bool(cid) and html_part is not None and not att_name.lower().startswith('img_')
            if is_inline:
                html_part.add_related(raw_bytes, maintype=maintype, subtype=subtype, cid=f"<{cid}>", filename=att_name)
            else:
                msg.add_attachment(raw_bytes, maintype=maintype, subtype=subtype, filename=att_name)

        return msg.as_bytes(), src

    def _open_source_account(self, email_address: str, has_archive: bool, use_impersonation: bool, display_tag: str, out_fn=print):
        """
        Opens on-prem EWS account via Delegate by default; if probing Inbox under Delegate fails
        (e.g., missing FullAccess), automatically falls back to ApplicationImpersonation.
        Returns (source_acc, effective_use_impersonation).
        """
        if use_impersonation:
            return self.onprem_auth.get_account(email_address, has_archive=has_archive, use_impersonation=True), True

        acc = self.onprem_auth.get_account(email_address, has_archive=has_archive, use_impersonation=False)
        try:
            _ = getattr(acc, "inbox", None)
            return acc, False
        except Exception as delegate_err:
            self.logger.warning(
                f"[{display_tag}] Delegate EWS probe failed for {email_address} ({delegate_err}); trying ApplicationImpersonation..."
            )
            try:
                imp_acc = self.onprem_auth.get_account(email_address, has_archive=has_archive, use_impersonation=True)
                _ = getattr(imp_acc, "inbox", None)
                out_fn(Fore.YELLOW + f"[*] [{display_tag}] Delegate unavailable -> switched automatically to ApplicationImpersonation")
                self.logger.info(f"[{display_tag}] Switched {email_address} automatically to ApplicationImpersonation.")
                return imp_acc, True
            except Exception:
                raise delegate_err

    def _fetch_ews_items_safe(self, folder_obj):
        retries = 0
        while retries < Config.MAX_RETRIES:
            try:
                return folder_obj.all().order_by('-datetime_received').only(
                    'id', 'changekey', 'mime_content', 'message_id', 'datetime_received', 'last_modified_time'
                ).iterator()
            except (ErrorServerBusy, ErrorTimeoutExpired):
                time.sleep(5)
                retries += 1
            except Exception:
                try:
                    return folder_obj.all().only(
                        'id', 'changekey', 'mime_content', 'message_id', 'datetime_received', 'last_modified_time'
                    ).iterator()
                except Exception:
                    return None
        return None

    def _sync_master_categories(self, source_acc, target_id: str, summary: dict, dry_run: bool, slot_position: int = None, user_label: str = None):
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))
        try:
            cal_folder = getattr(source_acc, 'calendar', None)
            if not cal_folder or not hasattr(cal_folder, 'get_user_configuration'):
                return
            uc = cal_folder.get_user_configuration('CategoryList')
            xml_data = getattr(uc, 'xml_data', None)
            categories = parse_category_list_xml(xml_data)
            if not categories:
                return
            if dry_run:
                summary["master_categories_synced"] += len(categories)
                self.logger.info(f"[{display_tag}] [DRY RUN] Found {len(categories)} Master Categories in Exchange CategoryList.")
                return
            stats = self.settings.sync_master_categories(target_id, categories)
            synced = stats.get("created", 0) + stats.get("updated", 0)
            summary["master_categories_synced"] += synced
            self.logger.info(
                f"[{display_tag}] Master Categories synced: created={stats.get('created', 0)}, "
                f"updated_colors={stats.get('updated', 0)}, existing={stats.get('skipped', 0)}, errors={stats.get('errors', 0)}"
            )
        except Exception as ex:
            # Many mailboxes legitimately have no CategoryList UserConfiguration created yet
            self.logger.debug(f"[{display_tag}] CategoryList lookup skipped: {ex}")

    def _discover_typed_folders(self, source_acc, primary_folder, folder_class_prefix: str, skip_folder_names: set[str]):
        """Returns [(ews_folder, path_parts, is_primary)] starting with primary_folder + any subfolders matching class."""
        results = []
        seen_ids = set()
        if primary_folder is not None:
            pid = getattr(primary_folder, 'id', None)
            if pid:
                seen_ids.add(pid)
            results.append((primary_folder, [getattr(primary_folder, 'name', None) or folder_class_prefix], True))

        try:
            root_container = getattr(source_acc, 'msg_folder_root', None) or getattr(source_acc, 'root', None)
            if not root_container:
                return results
            for f in root_container.walk():
                fid = getattr(f, 'id', None)
                if fid and fid in seen_ids:
                    continue
                f_cls = str(getattr(f, 'folder_class', '') or '')
                if not f_cls.startswith(folder_class_prefix):
                    continue
                parts = []
                curr = f
                while curr and curr != root_container and getattr(curr, 'name', None):
                    parts.insert(0, curr.name)
                    curr = getattr(curr, 'parent', None)
                if not parts:
                    nm = str(getattr(f, 'name', '') or '').strip()
                    if nm:
                        parts = [nm]
                if not parts:
                    continue
                if any(
                    p.strip().lower() in skip_folder_names
                    or re.fullmatch(r"\{[0-9a-f-]{8,}\}\d*", p.strip().lower())
                    for p in parts
                ):
                    continue
                if fid:
                    seen_ids.add(fid)
                results.append((f, parts, False))
        except Exception as ex:
            self.logger.debug(f"Subfolder walk for {folder_class_prefix} failed: {ex}")
        return results

    def _iter_ews_folder_resilient(self, source_acc, folder_obj, label: str, display_tag: str, chunk_size: int = 25):
        """
        Resilient EWS folder reader that survives ErrorServerBusy throttling on Exchange 2016/2019:
        1) Lists lightweight ItemIds (no server-side sorting).
        2) Fetches full items in small chunks with exponential backoff on server-busy errors.
        3) Logs per-item errors instead of aborting the whole folder.
        """
        backoffs = (15, 30, 60, 90)

        def _is_busy(err: Exception) -> bool:
            if isinstance(err, (ErrorServerBusy, ErrorTimeoutExpired)):
                return True
            msg = str(err).lower()
            return ("server cannot service" in msg or "errorserverbusy" in msg
                    or "try again later" in msg or "throttl" in msg or "timed out" in msg)

        # Step 1: Collect lightweight (id, changekey) pairs
        item_ids = None
        for attempt in range(len(backoffs) + 1):
            try:
                qs = folder_obj.all()
                qs.page_size = 50
                item_ids = [
                    (it.id, it.changekey) for it in qs.only("id", "changekey")
                    if getattr(it, "id", None)
                ]
                break
            except Exception as e:
                if attempt < len(backoffs) and _is_busy(e):
                    wait_s = backoffs[attempt]
                    self.logger.warning(f"[{display_tag}] EWS busy listing '{label}' (attempt {attempt + 1}): {e} — sleeping {wait_s}s...")
                    time.sleep(wait_s)
                else:
                    raise

        if not item_ids:
            return

        # Step 2: Fetch full items in gentle chunks with retry
        for i in range(0, len(item_ids), chunk_size):
            chunk = item_ids[i:i + chunk_size]
            fetched = None
            for attempt in range(len(backoffs) + 1):
                try:
                    fetched = list(source_acc.fetch(ids=chunk))
                    break
                except Exception as e:
                    if attempt < len(backoffs) and _is_busy(e):
                        wait_s = backoffs[attempt]
                        self.logger.warning(f"[{display_tag}] EWS busy fetching '{label}' chunk {i}-{i + len(chunk)} (attempt {attempt + 1}): {e} — sleeping {wait_s}s...")
                        time.sleep(wait_s)
                    else:
                        self.logger.error(f"[{display_tag}] Failed fetching '{label}' chunk {i}-{i + len(chunk)}: {e}")
                        fetched = []
                        break

            for obj in (fetched or []):
                if obj is None:
                    continue
                if isinstance(obj, Exception):
                    self.logger.error(f"[{display_tag}] Skipping bad item in '{label}': {obj}")
                    continue
                yield obj

    def _sync_calendar(self, source_acc, target_id: str, summary: dict, dry_run: bool, slot_position: int = None, user_label: str = None, backfill: bool = False):
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))
        if slot_position is not None:
            tqdm.write(f"[{display_tag}] --- Scanning Calendar{' [BACKFILL]' if backfill else ''} ---")
        else:
            print(Fore.CYAN + f"\n--- [2/4] Scanning Calendar{' [BACKFILL]' if backfill else ''} ---")
        try:
            cal_primary = getattr(source_acc, 'calendar', None)
            if not cal_primary:
                if slot_position is not None:
                    tqdm.write(f"[{display_tag}] No calendar folder found.")
                else:
                    print(Fore.WHITE + "   No calendar folder found.")
                return

            skip_cal_names = {"deleted items", "trash", "sync issues", "conflicts", "local failures", "server failures", "recoverable items"}
            cal_folders = self._discover_typed_folders(source_acc, cal_primary, "IPF.Appointment", skip_cal_names)
            default_tz = getattr(getattr(source_acc, 'default_timezone', None), 'ms_id', None) or 'AUS Eastern Standard Time'

            for cal_folder, cal_parts, is_default_cal in cal_folders:
                cal_label = " / ".join(cal_parts)
                total_events = getattr(cal_folder, 'total_count', 0) or 0
                if total_events == 0:
                    try:
                        total_events = cal_folder.all().count()
                    except Exception:
                        total_events = 0
                if total_events == 0:
                    continue

                target_cal_id = None
                if not is_default_cal and not dry_run:
                    try:
                        target_cal_id = self.calendars.get_or_create_calendar(target_id, cal_label)
                    except Exception as ce:
                        self.logger.error(f"[{display_tag}] Could not create secondary calendar '{cal_label}': {ce}")
                        continue

                existing_by_key = {}
                existing_by_subj = {}
                if backfill and not dry_run:
                    try:
                        for ev in self.calendars.list_events(target_id, calendar_id=target_cal_id):
                            subj = (ev.get("subject") or "").strip().lower()
                            sdt = ((ev.get("start") or {}).get("dateTime") or "")[:16]
                            existing_by_key[(subj, sdt)] = ev
                            existing_by_subj.setdefault(subj, []).append(ev)
                    except Exception as le:
                        self.logger.warning(f"[{display_tag}] Could not inspect existing events in '{cal_label}': {le}")

                cal_desc = f"[{display_tag[:10]:<10}] {cal_label[:15]:<15}" if slot_position is not None else f"Calendar ({cal_label[:16]})"
                cal_pbar = tqdm(
                    total=total_events,
                    desc=cal_desc,
                    unit="event",
                    colour="yellow",
                    position=slot_position,
                    leave=False if slot_position is not None else True,
                    ncols=100,
                    bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{rate_fmt}]"
                )

                migrated = 0
                skipped = 0
                batch_items = []

                def flush_calendar_batch():
                    nonlocal migrated
                    if not batch_items:
                        return
                    try:
                        results = self.calendars.create_events_batch(target_id, batch_items, calendar_id=target_cal_id)
                        with self._get_user_db_lock(target_id):
                            for orig_id, created_id, err_msg in results:
                                if created_id and not err_msg:
                                    self.db.record_migrated_item(target_id, "calendar", orig_id, target_folder_id=target_cal_id or "primary")
                                    migrated += 1
                                else:
                                    self.logger.error(f"[{target_id}] Failed calendar event {orig_id}: {err_msg}")
                    except Exception as b_err:
                        self.logger.error(f"[{target_id}] Calendar batch creation error: {b_err}")
                    finally:
                        cal_pbar.update(len(batch_items))
                        batch_items.clear()

                events_iter = self._iter_ews_folder_resilient(source_acc, cal_folder, cal_label, display_tag, chunk_size=25)

                for item in events_iter:
                    if str(getattr(item, 'type', '') or '') in ('Occurrence', 'Exception'):
                        skipped += 1
                        cal_pbar.update(1)
                        continue

                    if not backfill:
                        with self._get_user_db_lock(target_id):
                            if self.db.is_item_migrated(target_id, item.id):
                                skipped += 1
                                cal_pbar.update(1)
                                continue

                    if dry_run:
                        migrated += 1
                        cal_pbar.update(1)
                        continue

                    try:
                        event_data = build_event_data_from_ews(item, default_tz=default_tz)
                        if not (event_data["start_iso"] and event_data["end_iso"]):
                            skipped += 1
                            cal_pbar.update(1)
                            continue

                        if backfill:
                            subj_key = (event_data["subject"] or "").strip().lower()
                            start_key = event_data["start_iso"][:16]
                            match_ev = existing_by_key.get((subj_key, start_key))
                            if not match_ev and len(existing_by_subj.get(subj_key, [])) == 1:
                                match_ev = existing_by_subj[subj_key][0]

                            if match_ev:
                                patch_payload = {}
                                if event_data["categories"] and not match_ev.get("categories"):
                                    patch_payload["categories"] = event_data["categories"]
                                if event_data["recurrence"] and not match_ev.get("recurrence"):
                                    patch_payload["recurrence"] = event_data["recurrence"]
                                existing_body = ((match_ev.get("body") or {}).get("content") or "")
                                new_body = self.calendars.append_participants_to_body(
                                    existing_body,
                                    organizer=event_data["organizer"],
                                    required=event_data["required_attendees"],
                                    optional=event_data["optional_attendees"],
                                    resources=event_data["resources"],
                                )
                                if new_body != existing_body:
                                    patch_payload["body"] = {
                                        "contentType": "HTML" if "<" in new_body else "Text",
                                        "content": new_body,
                                    }

                                if patch_payload:
                                    if self.calendars.update_event(target_id, match_ev["id"], patch_payload, calendar_id=target_cal_id):
                                        migrated += 1
                                else:
                                    skipped += 1
                                cal_pbar.update(1)
                                continue

                        batch_items.append((item.id, event_data))
                        if len(batch_items) >= 20:
                            flush_calendar_batch()
                    except Exception as e:
                        self.logger.error(f"[{target_id}] Failed calendar event '{getattr(item, 'subject', 'No Subject')}': {e}")
                        cal_pbar.update(1)

                flush_calendar_batch()
                cal_pbar.close()
                summary["calendar_migrated"] += migrated
                summary["calendar_skipped"] += skipped

        except Exception as e:
            self.logger.error(f"[{display_tag}] Could not access calendar: {e}")
            if slot_position is not None:
                tqdm.write(Fore.RED + f"[{display_tag}] Could not access calendar: {e}")
            else:
                print(Fore.RED + f"   [!] Could not access calendar: {e}")

    def _sync_contacts(self, source_acc, target_id: str, summary: dict, dry_run: bool, slot_position: int = None, user_label: str = None, backfill: bool = False):
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))
        if slot_position is not None:
            tqdm.write(f"[{display_tag}] --- Scanning Contacts{' [BACKFILL]' if backfill else ''} ---")
        else:
            print(Fore.CYAN + f"\n--- [3/4] Scanning Contacts{' [BACKFILL]' if backfill else ''} ---")
        try:
            contacts_primary = getattr(source_acc, 'contacts', None)
            if not contacts_primary:
                if slot_position is not None:
                    tqdm.write(f"[{display_tag}] No contacts folder found.")
                else:
                    print(Fore.WHITE + "   No contacts folder found.")
                return

            skip_contact_names = {
                "deleted items", "trash", "sync issues", "conflicts", "local failures",
                "server failures", "recoverable items", "recipient cache", "quick contacts", "im contact list"
            }
            contact_folders = self._discover_typed_folders(source_acc, contacts_primary, "IPF.Contact", skip_contact_names)

            for cf_obj, cf_parts, is_default_contacts in contact_folders:
                cf_label = " / ".join(cf_parts)
                total_contacts = getattr(cf_obj, 'total_count', 0) or 0
                if total_contacts == 0:
                    try:
                        total_contacts = cf_obj.all().count()
                    except Exception:
                        total_contacts = 0
                if total_contacts == 0:
                    continue

                target_cf_id = None
                if not is_default_contacts and not dry_run:
                    try:
                        sub_parts = cf_parts[1:] if len(cf_parts) > 1 and cf_parts[0].strip().lower() == "contacts" else cf_parts
                        target_cf_id = self.contacts.get_or_create_contact_folder(target_id, sub_parts)
                    except Exception as cfe:
                        self.logger.error(f"[{display_tag}] Could not create contact folder '{cf_label}': {cfe}")
                        continue

                existing_by_key = {}
                existing_by_name = {}
                if backfill and not dry_run:
                    try:
                        for c in self.contacts.list_contacts(target_id, folder_id=target_cf_id):
                            dn = (c.get("displayName") or "").strip().lower()
                            em = ""
                            if c.get("emailAddresses"):
                                em = (c["emailAddresses"][0].get("address") or "").strip().lower()
                            existing_by_key[(dn, em)] = c
                            existing_by_name.setdefault(dn, []).append(c)
                    except Exception as lc:
                        self.logger.warning(f"[{display_tag}] Could not inspect existing contacts in '{cf_label}': {lc}")

                contact_desc = f"[{display_tag[:10]:<10}] {cf_label[:15]:<15}" if slot_position is not None else f"Contacts ({cf_label[:16]})"
                contact_pbar = tqdm(
                    total=total_contacts,
                    desc=contact_desc,
                    unit="contact",
                    colour="magenta",
                    position=slot_position,
                    leave=False if slot_position is not None else True,
                    ncols=100,
                    bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{rate_fmt}]"
                )

                migrated = 0
                skipped = 0
                batch_items = []

                def flush_contacts_batch():
                    nonlocal migrated
                    if not batch_items:
                        return
                    try:
                        results = self.contacts.create_contacts_batch(target_id, batch_items, folder_id=target_cf_id)
                        with self._get_user_db_lock(target_id):
                            for orig_id, created_id, err_msg in results:
                                if created_id and not err_msg:
                                    self.db.record_migrated_item(target_id, "contact", orig_id, target_folder_id=target_cf_id or "primary")
                                    migrated += 1
                                else:
                                    self.logger.error(f"[{target_id}] Failed contact {orig_id}: {err_msg}")
                    except Exception as b_err:
                        self.logger.error(f"[{target_id}] Contacts batch creation error: {b_err}")
                    finally:
                        contact_pbar.update(len(batch_items))
                        batch_items.clear()

                for item in self._iter_ews_folder_resilient(source_acc, cf_obj, cf_label, display_tag, chunk_size=25):
                    if not backfill:
                        with self._get_user_db_lock(target_id):
                            if self.db.is_item_migrated(target_id, item.id):
                                skipped += 1
                                contact_pbar.update(1)
                                continue

                    if dry_run:
                        migrated += 1
                        contact_pbar.update(1)
                        continue

                    try:
                        contact_data = build_contact_data_from_ews(item)
                        if backfill:
                            dn = (contact_data["display_name"] or "").strip().lower()
                            em = (contact_data["emails"][0] if contact_data["emails"] else "").strip().lower()
                            match_c = existing_by_key.get((dn, em))
                            if not match_c and len(existing_by_name.get(dn, [])) == 1:
                                match_c = existing_by_name[dn][0]
                            if match_c:
                                if contact_data["categories"] and not match_c.get("categories"):
                                    if self.contacts.update_contact(target_id, match_c["id"], {"categories": contact_data["categories"]}, folder_id=target_cf_id):
                                        migrated += 1
                                else:
                                    skipped += 1
                                contact_pbar.update(1)
                                continue

                        batch_items.append((item.id, contact_data))
                        if len(batch_items) >= 20:
                            flush_contacts_batch()
                    except Exception as e:
                        self.logger.error(f"[{target_id}] Failed contact '{getattr(item, 'display_name', getattr(item, 'subject', 'No Name'))}': {e}")
                        contact_pbar.update(1)

                flush_contacts_batch()
                contact_pbar.close()
                summary["contacts_migrated"] += migrated
                summary["contacts_skipped"] += skipped

        except Exception as e:
            self.logger.error(f"[{display_tag}] Could not access contacts: {e}")
            if slot_position is not None:
                tqdm.write(Fore.RED + f"[{display_tag}] Could not access contacts: {e}")
            else:
                print(Fore.RED + f"   [!] Could not access contacts: {e}")

    def _sync_tasks(self, source_acc, target_id: str, summary: dict, dry_run: bool, slot_position: int = None, user_label: str = None, backfill: bool = False):
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))
        try:
            tasks_primary = getattr(source_acc, 'tasks', None)
            if not tasks_primary:
                return
            skip_names = {"deleted items", "trash", "sync issues", "conflicts", "local failures", "server failures", "recoverable items"}
            task_folders = self._discover_typed_folders(source_acc, tasks_primary, "IPF.Task", skip_names)
            default_tz = getattr(getattr(source_acc, 'default_timezone', None), 'ms_id', None) or 'AUS Eastern Standard Time'
            for tf_obj, tf_parts, is_default_tasks in task_folders:
                total_tasks = getattr(tf_obj, 'total_count', 0) or 0
                if total_tasks == 0:
                    try:
                        total_tasks = tf_obj.all().count()
                    except Exception:
                        total_tasks = 0
                if total_tasks == 0:
                    continue

                list_name = None if is_default_tasks else " / ".join(tf_parts)
                list_id = "dry-run-task-list" if dry_run else self.tasks.get_or_create_task_list(target_id, list_name=list_name)

                existing_by_title = {}
                if backfill and not dry_run:
                    for tk in self.tasks.list_tasks(target_id, list_id):
                        existing_by_title[(tk.get("title") or "").strip().lower()] = tk

                for item in tf_obj.all():
                    if not backfill:
                        with self._get_user_db_lock(target_id):
                            if self.db.is_item_migrated(target_id, item.id):
                                summary["tasks_skipped"] += 1
                                continue
                    if dry_run:
                        summary["tasks_migrated"] += 1
                        continue
                    try:
                        task_data = build_task_data_from_ews(item, default_tz=default_tz)
                        if backfill:
                            tkey = (task_data["title"] or "").strip().lower()
                            match_tk = existing_by_title.get(tkey)
                            if match_tk:
                                if task_data["categories"] and not match_tk.get("categories"):
                                    if self.tasks.update_task(target_id, list_id, match_tk["id"], {"categories": task_data["categories"]}):
                                        summary["tasks_migrated"] += 1
                                else:
                                    summary["tasks_skipped"] += 1
                                continue

                        created_id = self.tasks.create_task(target_id, list_id, task_data)
                        with self._get_user_db_lock(target_id):
                            self.db.record_migrated_item(target_id, "task", item.id, target_folder_id=list_id)
                        summary["tasks_migrated"] += 1
                        existing_by_title[(task_data["title"] or "").strip().lower()] = {"id": created_id, "categories": task_data["categories"]}
                    except MissingTasksPermissionError:
                        raise
                    except Exception as tex:
                        self.logger.error(f"[{display_tag}] Failed task '{getattr(item, 'subject', 'Untitled')}': {tex}")
        except MissingTasksPermissionError:
            warn_msg = (
                f"[{display_tag}] [WARN] Skipping Tasks migration: Entra ID app lacks 'Tasks.ReadWrite.All' admin consent. "
                f"Re-run setup or grant 'Tasks.ReadWrite.All' in Entra Admin Center to enable Tasks."
            )
            if slot_position is not None:
                tqdm.write(Fore.YELLOW + warn_msg)
            else:
                print(Fore.YELLOW + f"   {warn_msg}")
            self.logger.warning(warn_msg)
        except Exception as e:
            self.logger.warning(f"[{display_tag}] Could not access tasks: {e}")

    def _sync_notes(self, source_acc, target_id: str, summary: dict, dry_run: bool, slot_position: int = None, user_label: str = None, backfill: bool = False):
        display_tag = user_label or (target_id.split('@')[0] if '@' in str(target_id) else str(target_id))
        try:
            notes_primary = getattr(source_acc, 'notes', None)
            if not notes_primary:
                return
            skip_names = {"deleted items", "trash", "sync issues", "conflicts", "local failures", "server failures", "recoverable items"}
            note_folders = self._discover_typed_folders(source_acc, notes_primary, "IPF.StickyNote", skip_names)
            for nf_obj, nf_parts, is_default_notes in note_folders:
                total_notes = getattr(nf_obj, 'total_count', 0) or 0
                if total_notes == 0:
                    try:
                        total_notes = nf_obj.all().count()
                    except Exception:
                        total_notes = 0
                if total_notes == 0:
                    continue

                target_parts = ["Notes"] if is_default_notes else (
                    nf_parts if nf_parts[0].strip().lower() == "notes" else ["Notes"] + nf_parts
                )
                target_notes_id = "dry-run-notes-folder" if dry_run else self.folders.get_or_create_folder(target_id, target_parts)

                existing_by_subj = set()
                if backfill and not dry_run:
                    try:
                        for nm in self.messages.list_folder_messages_summary(target_id, target_notes_id):
                            existing_by_subj.add((nm.get("subject") or "").strip().lower())
                    except Exception:
                        pass

                for item in nf_obj.all():
                    if not backfill:
                        with self._get_user_db_lock(target_id):
                            if self.db.is_item_migrated(target_id, item.id):
                                summary["notes_skipped"] += 1
                                continue
                    if dry_run:
                        summary["notes_migrated"] += 1
                        continue
                    try:
                        subj = (getattr(item, 'subject', None) or "Untitled Note").strip()
                        if backfill and subj.lower() in existing_by_subj:
                            summary["notes_skipped"] += 1
                            continue
                        dt_cr = getattr(item, 'datetime_created', None) or getattr(item, 'datetime_received', None)
                        note_data = {
                            "subject": subj,
                            "body": getattr(item, 'body', None) or getattr(item, 'text_body', None) or "",
                            "categories": list(getattr(item, 'categories', None) or []),
                            "created_iso": dt_cr.isoformat() if dt_cr and hasattr(dt_cr, 'isoformat') else None,
                        }
                        self.messages.create_sticky_note(target_id, target_notes_id, note_data)
                        with self._get_user_db_lock(target_id):
                            self.db.record_migrated_item(target_id, "note", item.id, target_folder_id=target_notes_id)
                        summary["notes_migrated"] += 1
                        existing_by_subj.add(subj.lower())
                    except Exception as nex:
                        self.logger.error(f"[{display_tag}] Failed note '{getattr(item, 'subject', 'Untitled')}': {nex}")
        except Exception as e:
            self.logger.warning(f"[{display_tag}] Could not access notes: {e}")

    def _sync_mailbox_settings(self, source_acc, target_id: str, target_email: str, summary: dict, dry_run: bool, ews_id_to_parts: dict = None, backfill: bool = False):
        print(Fore.CYAN + f"\n--- [4/4] Scanning Dynamic Settings, Perms, Forwarding, Rules & Aliases ---")
        try:
            # 1. DYNAMIC Working Hours & TimeZone from On-Prem EWS
            try:
                tz_name = getattr(getattr(source_acc, 'default_timezone', None), 'ms_id', 'AUS Eastern Standard Time')
                cal_user_config = None
                try:
                    cal_user_config = source_acc.calendar.get_user_configuration('WorkingHours')
                except Exception:
                    cal_user_config = getattr(source_acc.calendar, 'user_configuration', None)

                start_h = "08:30:00.0000000"
                end_h = "17:00:00.0000000"
                work_days = ["monday", "tuesday", "wednesday", "thursday", "friday"]

                if cal_user_config and hasattr(cal_user_config, 'dictionary') and cal_user_config.dictionary:
                    d = cal_user_config.dictionary
                    if "WorkingHours" in d:
                        wh_data = d["WorkingHours"]
                        start_h = f"{wh_data.get('StartTime', '08:30:00')}.0000000"
                        end_h = f"{wh_data.get('EndTime', '17:00:00')}.0000000"
                        if "DaysOfWeek" in wh_data:
                            work_days = [day.lower() for day in wh_data["DaysOfWeek"]]

                wh_payload = {
                    "days_of_week": work_days,
                    "start_time": start_h,
                    "end_time": end_h,
                    "time_zone": tz_name
                }
                if not dry_run:
                    self.settings.configure_mailbox_regional_settings(target_id, timezone=tz_name)
                    if self.settings.sync_working_hours(target_id, wh_payload):
                        days_abbr = f"{work_days[0][:3].capitalize()}-{work_days[-1][:3].capitalize()}"
                        start_clean = start_h.split('.')[0][:5]
                        end_clean = end_h.split('.')[0][:5]
                        summary["working_hours_details"] = f"{days_abbr} {start_clean}-{end_clean} ({tz_name})"
            except Exception as ex:
                print(Fore.YELLOW + f"   [Notice] Dynamic working hours lookup fallback: {ex}")

            # 2. Out of Office (OOF) via Pure Graph REST
            oof = getattr(source_acc, 'oof_settings', None)
            if oof and str(oof.state).lower() in ("enabled", "scheduled"):
                print("   [INFO] Active Out-of-Office detected. Syncing automatic reply...")
                if not dry_run:
                    oof_payload = {
                        "status": "scheduled" if str(oof.state).lower() == "scheduled" else "enabled",
                        "external_audience": "all",
                        "internal_reply": oof.internal_reply or "",
                        "external_reply": oof.external_reply or ""
                    }
                    self.settings.sync_automatic_replies(target_id, oof_payload)
                    summary["oof_synced"] = True
            else:
                print("   No active Out-of-Office set.")

            # 3. Server-Side Inbox Rules via Pure Graph REST (full conditions, exceptions, actions)
            inbox_rules = None
            try:
                inbox_rules = list(getattr(source_acc, 'rules', None) or [])
            except Exception:
                try:
                    inbox_rules = list(getattr(source_acc.inbox, 'rules', None) or [])
                except Exception:
                    inbox_rules = []

            if inbox_rules:
                print(f"   [INFO] Discovered {len(inbox_rules)} custom inbox rule(s)...")
                folder_id_map = {}
                wk_folder_cache = {}
                well_known_display = {
                    "inbox": ["Inbox"],
                    "sentitems": ["Sent Items"],
                    "drafts": ["Drafts"],
                    "deleteditems": ["Deleted Items"],
                    "junkemail": ["Junk Email"],
                    "archive": ["Archive"],
                }

                def _resolve_wk(dist_name: str):
                    if dist_name in wk_folder_cache:
                        return wk_folder_cache[dist_name]
                    parts = well_known_display.get(dist_name)
                    if not parts or dry_run:
                        return f"dry-run-{dist_name}" if dry_run else None
                    try:
                        fid = self.folders.get_or_create_folder(target_id, parts)
                        wk_folder_cache[dist_name] = fid
                        return fid
                    except Exception:
                        return None

                if ews_id_to_parts and not dry_run:
                    for ews_fid, parts in ews_id_to_parts.items():
                        cached_fid = self.db.get_folder_mapping(target_id, "/".join(parts), is_archive=False)
                        if cached_fid:
                            folder_id_map[ews_fid] = cached_fid
                elif ews_id_to_parts and dry_run:
                    for ews_fid, parts in ews_id_to_parts.items():
                        folder_id_map[ews_fid] = f"dry-run-{'/'.join(parts)}"

                # Resolve any rule move/copy target folders that weren't created yet (e.g., all items spilled or backfill)
                if ews_id_to_parts and not dry_run:
                    for r in inbox_rules:
                        act = getattr(r, 'actions', None)
                        if not act:
                            continue
                        for attr in ('move_to_folder', 'copy_to_folder'):
                            tf = getattr(act, attr, None)
                            tf_id = getattr(getattr(tf, 'folder_id', None), 'id', None) if tf else None
                            if tf_id and tf_id not in folder_id_map and tf_id in ews_id_to_parts:
                                try:
                                    folder_id_map[tf_id] = self.folders.get_or_create_folder(target_id, ews_id_to_parts[tf_id])
                                except Exception:
                                    pass

                existing_rules_by_name = {}
                if not dry_run:
                    try:
                        for er in self.settings.list_inbox_rules(target_id):
                            dn = (er.get("displayName") or "").strip().lower()
                            if dn:
                                existing_rules_by_name[dn] = er
                    except Exception:
                        pass

                for r in inbox_rules:
                    translated = ews_rule_to_graph(r, folder_id_map=folder_id_map, resolve_well_known_fn=_resolve_wk)
                    if not translated:
                        rname = getattr(r, 'display_name', None) or getattr(r, 'name', 'Unnamed')
                        self.logger.info(f"[{target_id}] Skipped rule '{rname}' (unsupported or missing target folder/action).")
                        continue

                    if dry_run:
                        summary["rules_migrated"] += 1
                        continue

                    rkey = translated["displayName"].strip().lower()
                    existing_r = existing_rules_by_name.get(rkey)
                    if existing_r:
                        # Replace older empty-shell rules from pre-upgrade runs
                        if not existing_r.get("conditions") and not existing_r.get("actions"):
                            self.settings.delete_inbox_rule(target_id, existing_r["id"])
                        else:
                            continue

                    if self.settings.create_inbox_rule(target_id, translated["displayName"], translated):
                        summary["rules_migrated"] += 1
                        existing_rules_by_name[rkey] = translated
                    else:
                        self.logger.warning(f"[{target_id}] Failed creating rule '{translated['displayName']}': {self.settings.last_error}")
            else:
                print("   No custom inbox rules found.")

            # 4. Exact Permissions via Pure Graph REST & SendAs Logger
            delegates = getattr(source_acc, 'delegates', [])
            if delegates:
                print(f"   [INFO] Discovered {len(delegates)} configured delegates. Mirroring rights...")
                for d in delegates:
                    del_email = getattr(d, 'email_address', None) or getattr(d, 'primary_smtp_address', None)
                    if not del_email:
                        continue
                    clean_delegate = str(del_email).strip().lower()
                    if "@" in clean_delegate:
                        domain = target_email.split("@")[1] if "@" in str(target_email) else "contoso.com"
                        clean_delegate = clean_delegate.split("@")[0] + f"@{domain}"

                    has_full_access = getattr(d, 'inbox_folder_permission_level', None) is not None
                    has_send_on_behalf = getattr(d, 'can_send_on_behalf', False)
                    has_send_as = getattr(d, 'can_send_as', False)

                    if not dry_run:
                        if has_full_access:
                            if self.settings.assign_full_access(target_id, clean_delegate):
                                summary["full_access_synced"] += 1
                                print(f"      -> Replicated FullAccess: {clean_delegate}")

                        if has_send_on_behalf:
                            if self.settings.assign_send_on_behalf(target_id, clean_delegate):
                                summary["send_on_behalf_synced"] += 1
                                print(f"      -> Replicated SendOnBehalf: {clean_delegate}")

                        if has_send_as:
                            self.log_send_as_permission(target_email, clean_delegate)
                            summary["send_as_logged"] += 1
                            print(f"      -> Logged SendAs for post-migration: {clean_delegate}")
            else:
                print("   No specific delegates or permissions found.")

            # 5. Email Forwarding via Pure Graph REST
            fwd = getattr(source_acc, 'forwarding_address', None)
            if fwd:
                clean_fwd = str(fwd).strip().lower()
                print(f"   [INFO] Server Forwarding detected -> {clean_fwd}. Replicating via REST...")
                if not dry_run:
                    deliver_and_forward = getattr(source_acc, 'deliver_to_mailbox_and_forward', True)
                    self.settings.sync_email_forwarding(target_id, clean_fwd, deliver_and_forward)
                    summary["forwarding_to"] = clean_fwd
            else:
                print("   No server-level email forwarding configured.")

            # 6. Secondary SMTP Aliases via Pure Graph REST
            source_email_list = getattr(source_acc, 'email_addresses', [])
            if source_email_list:
                aliases_to_sync = []
                for entry in source_email_list:
                    addr = getattr(entry, 'email', str(entry)).strip().lower()
                    if addr and addr != str(source_acc.primary_smtp_address).strip().lower():
                        aliases_to_sync.append(addr)

                if aliases_to_sync:
                    print(f"   [INFO] Found {len(aliases_to_sync)} secondary aliases. Syncing via REST...")
                    if not dry_run:
                        success = self.settings.sync_proxy_addresses(target_id, aliases_to_sync)
                        if success:
                            summary["aliases_synced"] = len(aliases_to_sync)
                else:
                    print("   No secondary aliases found.")

        except Exception as e:
            print(f"   [Notice] Mailbox settings/permissions sync skipped: {e}")

    def _repair_sent_dates(
        self,
        source_acc,
        target_id: str,
        summary: dict,
        dry_run: bool = False,
        out_fn=print,
        user_label: str = "",
    ):
        """
        Repairs Sent Items timestamps on already-migrated M365 messages (Primary + Online Archive)
        where Graph importMime stamped migration time instead of the original EWS sent date.
        Matches by normalized internetMessageId first, then subject fallback.
        """
        tag = f"[{user_label}] " if user_label else ""
        sent_folder = getattr(source_acc, "sent", None)
        if not sent_folder:
            return

        out_fn(f"{tag}[*] Scanning Exchange 'Sent Items' (including subfolders) for date repair...")
        ews_by_msgid: dict[str, str] = {}
        ews_by_subj: dict[str, str] = {}
        try:
            sent_folders = [sent_folder]
            if hasattr(sent_folder, "walk"):
                try:
                    sent_folders.extend(list(sent_folder.walk()))
                except Exception:
                    pass
            for sf in sent_folders:
                for item in sf.all().only("id", "message_id", "subject", "datetime_sent", "datetime_received"):
                    dt = getattr(item, "datetime_sent", None) or getattr(item, "datetime_received", None)
                    if not dt:
                        continue
                    iso_dt = self.messages._to_utc_iso(dt)
                    mid = str(getattr(item, "message_id", "") or "").strip().lower().strip("<>")
                    if mid and mid not in ews_by_msgid:
                        ews_by_msgid[mid] = iso_dt
                    subj = str(getattr(item, "subject", "") or "").strip().lower()
                    if subj and subj not in ews_by_subj:
                        ews_by_subj[subj] = iso_dt
        except Exception as e:
            out_fn(Fore.YELLOW + f"{tag}[WARN] Could not scan Exchange Sent Items: {e}")
            return

        if not ews_by_msgid and not ews_by_subj:
            return

        targets_to_scan = []
        if hasattr(self.messages, "list_folder_tree_ids"):
            for fid, lbl in self.messages.list_folder_tree_ids(target_id, "sentitems", "Primary Sent Items"):
                targets_to_scan.append((target_id, fid, lbl))
        else:
            targets_to_scan.append((target_id, "sentitems", "Primary Sent Items"))
        try:
            arch_guid = self.archive.get_archive_mailbox_guid(target_id)
            if arch_guid:
                arch_user = f"MBX:{arch_guid}"
                self.folders.preload_user_folders(arch_user)
                arch_sent_id = self.folders.get_folder_id(arch_user, ["Sent Items"])
                if arch_sent_id:
                    if hasattr(self.messages, "list_folder_tree_ids"):
                        for fid, lbl in self.messages.list_folder_tree_ids(arch_user, arch_sent_id, "Online Archive Sent Items"):
                            targets_to_scan.append((arch_user, fid, lbl))
                    else:
                        targets_to_scan.append((arch_user, arch_sent_id, "Online Archive Sent Items"))
        except Exception:
            pass

        to_patch: list[tuple[str, str, str]] = []
        scanned = 0
        for m365_user, folder_id, label in targets_to_scan:
            try:
                msgs = self.messages.list_folder_messages_with_dates(m365_user, folder_id)
            except Exception as e:
                out_fn(Fore.YELLOW + f"{tag}[WARN] Failed listing {label}: {e}")
                continue

            for m in msgs:
                scanned += 1
                msg_id = m.get("id")
                if not msg_id:
                    continue
                mid = str(m.get("internetMessageId") or "").strip().lower().strip("<>")
                subj = str(m.get("subject") or "").strip().lower()
                ews_iso = ews_by_msgid.get(mid) or ews_by_subj.get(subj)
                if not ews_iso:
                    continue
                if (
                    self.messages._dates_differ(m.get("sentDateTime"), ews_iso)
                    or self.messages._dates_differ(m.get("receivedDateTime"), ews_iso)
                ):
                    to_patch.append((m365_user, msg_id, ews_iso))

        summary["sent_dates_scanned"] = scanned
        summary["sent_dates_fixed"] = 0
        summary["sent_dates_errors"] = 0

        if not to_patch:
            out_fn(f"{tag}[OK] Sent Items timestamps already accurate ({scanned:,} checked).")
            return

        if dry_run:
            summary["sent_dates_fixed"] = len(to_patch)
            out_fn(Fore.YELLOW + f"{tag}[DRY RUN] Would repair {len(to_patch):,} / {scanned:,} Sent Items timestamps.")
            return

        out_fn(f"{tag}[*] Repairing {len(to_patch):,} / {scanned:,} Sent Items timestamps in M365...")
        from concurrent.futures import ThreadPoolExecutor, as_completed
        with ThreadPoolExecutor(max_workers=min(4, max(1, Config.WORKERS_PER_MAILBOX))) as pool:
            futs = [pool.submit(self.messages.patch_message_dates, u, mid, iso_dt) for u, mid, iso_dt in to_patch]
            for f in as_completed(futs):
                try:
                    f.result()
                    summary["sent_dates_fixed"] += 1
                except Exception:
                    summary["sent_dates_errors"] += 1

        out_fn(Fore.GREEN + f"{tag}[OK] Sent Items timestamps repaired: {summary['sent_dates_fixed']:,} fixed, {summary['sent_dates_errors']:,} errors.")

    def backfill_extras(
        self,
        source_email: str,
        target_email: str,
        target_guid: str = None,
        display_name: str = None,
        dry_run: bool = False,
        slot_position: int = None,
        use_impersonation: bool = False,
        sent_dates_only: bool = False,
    ):
        """
        Backfills Master Category colors, Calendar/Contact categories + recurrence + sub-folders,
        Tasks, Notes, and full Inbox Rules onto an already-migrated mailbox without touching emails.
        """
        target_id = target_guid if target_guid else target_email
        self.db.register_mailbox_identity(email=source_email or target_email, target_guid=target_guid)
        start_time = time.time()
        user_tag = target_email.split('@')[0] if target_email else (source_email.split('@')[0] if source_email else str(target_id)[:10])

        def out(msg=""):
            if slot_position is not None:
                tqdm.write(str(msg))
            else:
                print(msg)

        out("\n" + "=" * 70)
        out(f"=== BACKFILL EXTRAS (NO EMAIL RE-UPLOAD): {display_name or source_email} ===")
        out(f"[*] Source: {source_email} -> Target: {target_email} ({target_id})")
        if use_impersonation:
            out(Fore.YELLOW + f"[*] EWS Access: ApplicationImpersonation")
        out("=" * 70 + "\n")

        try:
            source_acc, use_impersonation = self._open_source_account(
                source_email,
                has_archive=False,
                use_impersonation=use_impersonation,
                display_tag=user_tag,
                out_fn=out,
            )
        except Exception as e:
            out(Fore.RED + f"[!] Failed to connect to source mailbox for {source_email}: {e}")
            return

        summary = {
            "emails_migrated": 0,
            "emails_skipped": 0,
            "emails_errors": 0,
            "bytes_migrated": 0,
            "calendar_migrated": 0,
            "calendar_skipped": 0,
            "contacts_migrated": 0,
            "contacts_skipped": 0,
            "tasks_migrated": 0,
            "tasks_skipped": 0,
            "notes_migrated": 0,
            "notes_skipped": 0,
            "master_categories_synced": 0,
            "working_hours_details": None,
            "oof_synced": False,
            "rules_migrated": 0,
            "full_access_synced": 0,
            "send_as_logged": 0,
            "send_on_behalf_synced": 0,
            "aliases_synced": 0,
            "forwarding_to": None,
            "sent_dates_scanned": 0,
            "sent_dates_fixed": 0,
            "sent_dates_errors": 0,
        }

        if not dry_run:
            self.folders.preload_user_folders(target_id)

        self._repair_sent_dates(source_acc, target_id, summary, dry_run=dry_run, out_fn=out, user_label=user_tag)
        if not sent_dates_only:
            ews_id_to_parts = self._collect_ews_folder_map(source_acc)
            self._sync_master_categories(source_acc, target_id, summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag)
            if Config.MIGRATE_CALENDARS:
                self._sync_calendar(source_acc, target_id, summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag, backfill=True)
            if Config.MIGRATE_CONTACTS:
                self._sync_contacts(source_acc, target_id, summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag, backfill=True)
            if Config.MIGRATE_TASKS:
                self._sync_tasks(source_acc, target_id, summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag, backfill=True)
            if Config.MIGRATE_NOTES:
                self._sync_notes(source_acc, target_id, summary, dry_run=dry_run, slot_position=slot_position, user_label=user_tag, backfill=True)
            self._sync_mailbox_settings(source_acc, target_id, target_email, summary=summary, dry_run=dry_run, ews_id_to_parts=ews_id_to_parts, backfill=True)

        elapsed_sec = int(time.time() - start_time)
        out(f"\n[OK] Backfill complete for {display_name or source_email} in {elapsed_sec}s:")
        out(f"     Sent Dates Fixed  : {summary['sent_dates_fixed']:,} (Scanned: {summary['sent_dates_scanned']:,}, Errors: {summary['sent_dates_errors']:,})")
        if not sent_dates_only:
            out(f"     Master Categories : {summary['master_categories_synced']:,}")
            out(f"     Calendar Patched  : {summary['calendar_migrated']:,} (Unchanged: {summary['calendar_skipped']:,})")
            out(f"     Contacts Patched  : {summary['contacts_migrated']:,} (Unchanged: {summary['contacts_skipped']:,})")
            out(f"     Tasks Synced      : {summary['tasks_migrated']:,} (Unchanged: {summary['tasks_skipped']:,})")
            out(f"     Notes Synced      : {summary['notes_migrated']:,} (Unchanged: {summary['notes_skipped']:,})")
            out(f"     Rules Synced      : {summary['rules_migrated']:,}")
        if hasattr(self.db, "close_connections"):
            try:
                db_p = self.db.get_db_path(target_id, create_if_missing=False)
                if db_p:
                    self.db.close_connections(db_p, checkpoint=True)
            except Exception:
                pass

