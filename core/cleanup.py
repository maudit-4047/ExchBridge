import gc
import shutil
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from config import Config
from auth.m365_auth import M365Auth
from db.state_db import MigrationStateDB
from graph.archive import ArchiveManager
from graph.http import build_graph_session, execute_graph_request, paginate_graph_get


class MailboxCleanupManager:
    """
    Safely purges migrated items/folders in a target M365 mailbox (Primary + Online Archive)
    and resets local SQLite tracking (archiving a timestamped backup first) so a mailbox can be cleanly rerun.
    """

    def __init__(self, m365_auth: M365Auth, state_db: MigrationStateDB):
        self.auth = m365_auth
        self.db = state_db
        self.archive = ArchiveManager(m365_auth, state_db)
        self.session = build_graph_session(pool_connections=16, pool_maxsize=64)

    def _delete_url(self, session, url: str) -> bool:
        headers = self.auth.get_headers()
        res = execute_graph_request(
            self.auth,
            lambda: session.delete(url, headers=headers, timeout=30),
            headers=headers,
        )
        return res.status_code in (200, 202, 204, 404)

    def _permanent_delete_url(self, session, url: str) -> bool:
        """
        Permanently deletes a Graph mailFolder or message via POST .../permanentDelete
        so purged items/folders do not pile up in Deleted Items. Falls back to DELETE if unsupported.
        """
        perm_url = f"{url}/permanentDelete"
        headers = self.auth.get_headers(content_type=None)
        res = execute_graph_request(
            self.auth,
            lambda: session.post(perm_url, headers=headers, timeout=30),
            headers=headers,
        )
        if res.status_code in (200, 202, 204):
            return True
        if res.status_code == 404:
            body_l = (res.text or "").lower()
            if "erroritemnotfound" in body_l or "errorfoldernotfound" in body_l:
                return True
        if res.status_code in (400, 404, 405, 501):
            return self._delete_url(session, url)
        return False

    def _purge_folder_messages(self, session, base_user_url: str, folder_id: str, folder_label: str = "", workers: int = None) -> int:
        list_url = f"{base_user_url}/mailFolders/{folder_id}/messages?$select=id&$top=200"
        next_url = list_url
        msg_ids = []
        while next_url:
            headers = self.auth.get_headers()
            res = execute_graph_request(
                self.auth,
                lambda u=next_url, h=headers: session.get(u, headers=h, timeout=20),
                headers=headers,
            )
            if res.status_code != 200:
                break
            data = res.json() if res.content else {}
            msg_ids.extend(m["id"] for m in data.get("value", []) if m.get("id"))
            next_url = data.get("@odata.nextLink")

        if not msg_ids:
            return 0

        if workers is None:
            pool_sz = getattr(self.auth, "pool_size", 1) or 1
            workers = 4 if pool_sz <= 1 else min(6, pool_sz * 2)

        label = folder_label or folder_id[:16]
        print(f"    [*] Permanently deleting {len(msg_ids):,} message(s) in '{label}'...")
        deleted = 0
        with ThreadPoolExecutor(max_workers=workers) as pool:
            futs = [pool.submit(self._permanent_delete_url, session, f"{base_user_url}/messages/{mid}") for mid in msg_ids]
            for idx, f in enumerate(as_completed(futs), 1):
                try:
                    if f.result():
                        deleted += 1
                except Exception:
                    pass
                if idx % 500 == 0:
                    print(f"        ... {idx:,}/{len(msg_ids):,} processed in '{label}'")
        return deleted

    def _purge_child_folders(self, session, base_user_url: str, parent_fid: str, stats: dict, parent_label: str = ""):
        try:
            children = paginate_graph_get(
                session,
                self.auth,
                f"{base_user_url}/mailFolders/{parent_fid}/childFolders?includeHiddenFolders=true&$top=200",
            )
        except Exception:
            return

        for child in children:
            cid = child.get("id")
            if not cid:
                continue
            cdisp = (child.get("displayName") or "").strip() or cid[:16]
            full_label = f"{parent_label}/{cdisp}" if parent_label else cdisp
            print(f"    [*] Permanently deleting subfolder '{full_label}'...")
            if self._permanent_delete_url(session, f"{base_user_url}/mailFolders/{cid}"):
                stats["folders_deleted"] += 1
            else:
                self._purge_child_folders(session, base_user_url, cid, stats, parent_label=full_label)
                stats["messages_deleted"] += self._purge_folder_messages(session, base_user_url, cid, folder_label=full_label)
                if self._permanent_delete_url(session, f"{base_user_url}/mailFolders/{cid}"):
                    stats["folders_deleted"] += 1

    def _purge_mail_store(self, session, api_base: str, user_context: str, protected_well_known: set[str], store_label: str = "Mailbox") -> dict:
        base_user_url = f"{api_base}/users/{user_context}"
        stats = {"folders_deleted": 0, "messages_deleted": 0}

        protected_ids = set()
        deleted_items_ids = set()
        for wk in protected_well_known:
            headers = self.auth.get_headers()
            res = execute_graph_request(
                self.auth,
                lambda w=wk, h=headers: session.get(f"{base_user_url}/mailFolders/{w}?includeHiddenFolders=true", headers=h, timeout=15),
                headers=headers,
            )
            if res.status_code == 200 and res.json().get("id"):
                fid = res.json()["id"]
                protected_ids.add(fid)
                if wk.lower() == "deleteditems":
                    deleted_items_ids.add(fid)

        try:
            top_folders = paginate_graph_get(
                session,
                self.auth,
                f"{base_user_url}/mailFolders?includeHiddenFolders=true&$top=250",
            )
        except Exception:
            top_folders = []

        skip_system_hidden = {
            "recoverable items", "sync issues", "conflicts", "local failures",
            "server failures", "audits", "calendar logging", "externalcontacts",
            "personmetadata", "scheduled", "snoozed",
        }
        protected_names = {
            "inbox", "sent items", "drafts", "deleted items", "junk email",
            "junk e-mail", "outbox", "notes", "archive",
        }

        custom_folders = []
        system_folders = []
        deleted_items_folders = []
        for folder in top_folders:
            fid = folder.get("id")
            if not fid:
                continue
            disp = (folder.get("displayName") or "").strip().lower()
            if disp in skip_system_hidden:
                continue
            if fid in deleted_items_ids or disp == "deleted items":
                deleted_items_folders.append(folder)
            elif fid in protected_ids or disp in protected_names:
                system_folders.append(folder)
            else:
                custom_folders.append(folder)

        # Delete custom folders first, then system folder contents, then Deleted Items last
        print(f"[*] Purging {store_label}: {len(custom_folders)} custom folder(s), {len(system_folders)} system folder(s)...")
        for folder in custom_folders:
            fid = folder["id"]
            disp_raw = (folder.get("displayName") or "").strip() or fid[:16]
            print(f"    [*] Permanently deleting folder '{disp_raw}'...")
            if self._permanent_delete_url(session, f"{base_user_url}/mailFolders/{fid}"):
                stats["folders_deleted"] += 1
            else:
                self._purge_child_folders(session, base_user_url, fid, stats, parent_label=disp_raw)
                stats["messages_deleted"] += self._purge_folder_messages(session, base_user_url, fid, folder_label=disp_raw)
                if self._permanent_delete_url(session, f"{base_user_url}/mailFolders/{fid}"):
                    stats["folders_deleted"] += 1

        for folder in system_folders + deleted_items_folders:
            fid = folder["id"]
            disp_raw = (folder.get("displayName") or "").strip() or fid[:16]
            self._purge_child_folders(session, base_user_url, fid, stats, parent_label=disp_raw)
            stats["messages_deleted"] += self._purge_folder_messages(session, base_user_url, fid, folder_label=disp_raw)

        return stats

    def _purge_calendars_and_contacts(self, target_id: str) -> dict:
        stats = {"events_deleted": 0, "calendars_deleted": 0, "contacts_deleted": 0, "contact_folders_deleted": 0}

        try:
            calendars = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/calendars?$top=200")
            for cal in calendars:
                cid = cal.get("id")
                if not cid:
                    continue
                if cal.get("isDefaultCalendar"):
                    events = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/events?$select=id&$top=200")
                    for ev in events:
                        if ev.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/events/{ev['id']}"):
                            stats["events_deleted"] += 1
                else:
                    if self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/calendars/{cid}"):
                        stats["calendars_deleted"] += 1
        except Exception:
            pass

        try:
            contacts = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/contacts?$select=id&$top=200")
            for ct in contacts:
                if ct.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/contacts/{ct['id']}"):
                    stats["contacts_deleted"] += 1
            cfolders = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/contactFolders?$top=200")
            for cf in cfolders:
                if (cf.get("displayName") or "").strip().lower() == "contacts":
                    continue
                if cf.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/contactFolders/{cf['id']}"):
                    stats["contact_folders_deleted"] += 1
        except Exception:
            pass

        return stats

    def _purge_rules_categories_tasks(self, target_id: str) -> dict:
        stats = {"rules_deleted": 0, "categories_deleted": 0, "tasks_deleted": 0}
        try:
            rules = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/mailFolders/inbox/messageRules?$top=200")
            for r in rules:
                if r.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/mailFolders/inbox/messageRules/{r['id']}"):
                    stats["rules_deleted"] += 1
        except Exception:
            pass

        try:
            cats = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/outlook/masterCategories?$top=200")
            for c in cats:
                if c.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/outlook/masterCategories/{c['id']}"):
                    stats["categories_deleted"] += 1
        except Exception:
            pass

        try:
            lists = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/todo/lists?$top=200")
            for lst in lists:
                lid = lst.get("id")
                if not lid:
                    continue
                if lst.get("wellknownListName") == "defaultList":
                    tasks = paginate_graph_get(self.session, self.auth, f"{Config.GRAPH_API_BASE}/users/{target_id}/todo/lists/{lid}/tasks?$select=id&$top=200")
                    for tk in tasks:
                        if tk.get("id") and self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/todo/lists/{lid}/tasks/{tk['id']}"):
                            stats["tasks_deleted"] += 1
                else:
                    if self._delete_url(self.session, f"{Config.GRAPH_API_BASE}/users/{target_id}/todo/lists/{lid}"):
                        stats["tasks_deleted"] += 1
        except Exception:
            pass

        return stats

    def _find_candidate_dbs(self, identifiers: list[str]) -> list[Path]:
        candidates = set()
        for ident in identifiers:
            if not ident:
                continue
            ident_clean = str(ident).strip()
            ident_l = ident_clean.lower()
            if ident_l.endswith(".db"):
                direct = Path(ident_clean)
                if direct.exists():
                    candidates.add(direct)
                in_db_dir = Config.DB_DIR / direct.name
                if in_db_dir.exists():
                    candidates.add(in_db_dir)
                ident_clean = direct.stem
                ident_l = ident_clean.lower()

            p = self.db.get_db_path(ident_clean, create_if_missing=False)
            if p and p.exists():
                candidates.add(p)
            alias = ident_l.split("@")[0].strip() if "@" in ident_l else ident_l
            for f in Config.DB_DIR.glob("*.db"):
                stem_l = f.stem.lower()
                if stem_l == ident_l or (alias and stem_l.startswith(f"{alias}@")):
                    candidates.add(f)
        return sorted(candidates)

    def _collect_live_archive_folder_ids(self, archive_mbx_id: str) -> set[str]:
        """Collects all folder IDs currently inside the M365 Online Archive before deletion."""
        found_ids = set()
        if not archive_mbx_id:
            return found_ids
        base = f"{Config.GRAPH_API_BETA}/users/{archive_mbx_id}/mailFolders"

        def _walk_nodes(nodes: list[dict]):
            for n in nodes:
                fid = n.get("id")
                if fid:
                    found_ids.add(fid)
                if n.get("childFolders"):
                    _walk_nodes(n["childFolders"])

        try:
            expanded = paginate_graph_get(
                self.archive.session,
                self.auth,
                f"{base}?$expand=childFolders($levels=max)&includeHiddenFolders=true&$top=250",
            )
            _walk_nodes(expanded)
            if found_ids:
                return found_ids
        except Exception:
            pass

        try:
            top = paginate_graph_get(self.archive.session, self.auth, f"{base}?includeHiddenFolders=true&$top=250")
            _walk_nodes(top)
            for node in list(top):
                fid = node.get("id")
                if not fid:
                    continue
                try:
                    children = paginate_graph_get(
                        self.archive.session,
                        self.auth,
                        f"{base}/{fid}/childFolders?includeHiddenFolders=true&$top=200",
                    )
                    _walk_nodes(children)
                except Exception:
                    pass
        except Exception:
            pass

        return found_ids

    def reset_archive_tracking_in_local_db(self, identifiers: list[str], extra_archive_folder_ids: set[str] = None) -> dict:
        """
        Backs up local SQLite DB(s), then deletes ONLY Archive email rows and target_is_archive=1 folder mappings
        so Primary emails stay marked migrated while purged Archive emails cleanly re-sync.
        """
        candidates = self._find_candidate_dbs(identifiers)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = Config.DB_DIR.parent / "backups" / f"{ts}_archive_purge"
        result = {"archive_rows_cleared": 0, "primary_rows_kept": 0, "archive_folders_cleared": 0, "backups": []}

        if candidates:
            gc.collect()
            backup_dir.mkdir(parents=True, exist_ok=True)

        for db_path in candidates:
            if hasattr(self.db, "close_connections"):
                self.db.close_connections(db_path, checkpoint=True)
            conn = None
            try:
                conn = sqlite3.connect(db_path, timeout=2.0)
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()

            for suffix in ("", "-wal", "-shm"):
                src = Path(f"{db_path}{suffix}")
                if src.exists():
                    dst = backup_dir / src.name
                    shutil.copy2(str(src), str(dst))
                    result["backups"].append(str(dst))

            conn = None
            try:
                conn = sqlite3.connect(db_path, timeout=2.0)
                cur = conn.cursor()

                archive_fids = set(extra_archive_folder_ids or set())
                try:
                    rows = cur.execute("SELECT target_folder_id FROM folder_mappings WHERE target_is_archive = 1").fetchall()
                    for (fid,) in rows:
                        if fid:
                            archive_fids.add(fid)
                except Exception:
                    pass

                deleted_items = 0
                fids_list = [f for f in archive_fids if f]
                for i in range(0, len(fids_list), 400):
                    chunk = fids_list[i:i + 400]
                    placeholders = ",".join("?" for _ in chunk)
                    cur.execute(
                        f"DELETE FROM migrated_items WHERE item_type = 'mail' AND target_folder_id IN ({placeholders})",
                        chunk,
                    )
                    deleted_items += cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0

                cur.execute("DELETE FROM folder_mappings WHERE target_is_archive = 1")
                deleted_folders = cur.rowcount if cur.rowcount and cur.rowcount > 0 else 0
                cur.execute("DELETE FROM failed_items WHERE item_type = 'mail'")
                cur.execute("DELETE FROM sync_metadata WHERE key IN ('last_sync_time', 'last_sync_type')")
                kept_row = cur.execute("SELECT COUNT(*) FROM migrated_items").fetchone()
                conn.commit()

                result["archive_rows_cleared"] += deleted_items
                result["archive_folders_cleared"] += deleted_folders
                result["primary_rows_kept"] += int(kept_row[0] if kept_row else 0)
            finally:
                if conn is not None:
                    conn.close()

        self.db._guid_cache.clear()
        self.db._email_cache.clear()
        return result

    def backup_and_reset_local_db(self, identifiers: list[str]) -> list[str]:
        """Moves matching local SQLite DB files to db/backups/<timestamp>/ so fresh migration starts clean."""
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = Config.DB_DIR.parent / "backups" / ts
        moved = []

        candidates = self._find_candidate_dbs(identifiers)

        if candidates:
            gc.collect()
            backup_dir.mkdir(parents=True, exist_ok=True)
        for db_path in candidates:
            if hasattr(self.db, "close_connections"):
                self.db.close_connections(db_path, checkpoint=True)
            conn = None
            try:
                conn = sqlite3.connect(db_path, timeout=1.0)
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()
            for suffix in ("", "-wal", "-shm"):
                src = Path(f"{db_path}{suffix}")
                if src.exists():
                    dst = backup_dir / src.name
                    shutil.move(str(src), str(dst))
                    moved.append(str(src))

        self.db._guid_cache.clear()
        self.db._email_cache.clear()
        return moved

    def purge_archive_only(self, target_id: str, source_email: str = None, target_email: str = None) -> dict:
        """
        Purges ONLY the M365 Online Archive store and resets Archive-only rows in local SQLite DB,
        preserving all Primary emails, Primary folder mappings, Calendars, Contacts, Rules, and Categories.
        """
        archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
        if not archive_mbx_id:
            return {
                "archive_active": False,
                "archive": {"folders_deleted": 0, "messages_deleted": 0},
                "db": {"archive_rows_cleared": 0, "primary_rows_kept": 0, "archive_folders_cleared": 0, "backups": []},
            }

        live_archive_fids = self._collect_live_archive_folder_ids(archive_mbx_id)
        archive_stats = self._purge_mail_store(
            self.archive.session,
            Config.GRAPH_API_BETA,
            archive_mbx_id,
            {"deleteditems", "archive", "inbox", "sentitems"},
            store_label="Online Archive",
        )
        db_stats = self.reset_archive_tracking_in_local_db(
            [target_id, source_email, target_email],
            extra_archive_folder_ids=live_archive_fids,
        )
        return {
            "archive_active": True,
            "archive": archive_stats,
            "db": db_stats,
        }

    def purge_mailbox(self, target_id: str, source_email: str = None, target_email: str = None) -> dict:
        """Executes full Primary + Online Archive + Extras + Local DB cleanup for a mailbox."""
        primary_stats = self._purge_mail_store(
            self.session,
            Config.GRAPH_API_BASE,
            target_id,
            {"inbox", "sentitems", "drafts", "deleteditems", "junkemail", "outbox", "archive", "notes"},
            store_label="Primary Mailbox",
        )

        archive_stats = {"folders_deleted": 0, "messages_deleted": 0}
        archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
        if archive_mbx_id:
            archive_stats = self._purge_mail_store(
                self.archive.session,
                Config.GRAPH_API_BETA,
                archive_mbx_id,
                {"deleteditems", "archive", "inbox", "sentitems"},
                store_label="Online Archive",
            )

        cal_con_stats = self._purge_calendars_and_contacts(target_id)
        extra_stats = self._purge_rules_categories_tasks(target_id)
        db_moved = self.backup_and_reset_local_db([target_id, source_email, target_email])

        return {
            "primary": primary_stats,
            "archive": archive_stats,
            "cal_contacts": cal_con_stats,
            "extras": extra_stats,
            "db_backed_up": db_moved,
        }

    _DRAFT_PURGE_SYSTEM_EXCLUDED_FOLDERS = frozenset({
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

    def _fetch_all_pages(self, session, first_url: str) -> tuple[bool, list, int]:
        """Paginates an authenticated Graph GET endpoint; returns (succeeded, items, last_status)."""
        items = []
        url = first_url
        while url:
            headers = self.auth.get_headers()
            resp = execute_graph_request(
                self.auth,
                lambda u=url, h=headers: session.get(u, headers=h, timeout=30),
                headers=headers,
                retry_404=False,
            )
            if resp is None:
                return (False, items, 0)
            if resp.status_code != 200:
                if resp.status_code in (401, 403):
                    raise RuntimeError(f"Graph GET rejected ({resp.status_code}) on {url}: {resp.text}")
                return (False, items, resp.status_code)
            data = resp.json() or {}
            items.extend(data.get("value") or [])
            url = data.get("@odata.nextLink")
        return (True, items, 200)

    def _fetch_folder_messages_by_draft_flag(
        self, session, api_base: str, ctx: str, fid: str, is_draft_target: bool
    ) -> list[dict]:
        """Fetches messages in a folder matching isDraft == is_draft_target, with unfiltered fallback."""
        flag_literal = "true" if is_draft_target else "false"
        select = "id,subject,parentFolderId,isDraft,internetMessageId,receivedDateTime"
        filtered_url = (
            f"{api_base}/users/{ctx}/mailFolders/{fid}/messages"
            f"?$filter=isDraft%20eq%20{flag_literal}&$select={select}&$top=200"
        )
        ok, raw_items, status_code = self._fetch_all_pages(session, filtered_url)
        if not ok:
            if status_code not in (400, 501):
                raise RuntimeError(f"Failed scanning folder {fid} for drafts (HTTP {status_code}).")
            fallback_url = (
                f"{api_base}/users/{ctx}/mailFolders/{fid}/messages"
                f"?$select={select}&$top=200"
            )
            ok_fb, raw_items, fb_status = self._fetch_all_pages(session, fallback_url)
            if not ok_fb:
                raise RuntimeError(f"Failed fallback folder scan {fid} (HTTP {fb_status}).")
        return [m for m in raw_items if m.get("isDraft") is is_draft_target]

    def _collect_store_folders_and_stray_drafts(
        self, session, api_base: str, ctx: str, store_label: str
    ) -> list[dict]:
        """
        Walks a mail store excluding Drafts (and its subfolders) plus hidden system folders,
        then scans non-empty folders in parallel for messages with isDraft == True.
        """
        from concurrent.futures import ThreadPoolExecutor, as_completed

        print(f"    [*] Scanning {store_label} for stray drafts (excluding Drafts folder)...")

        drafts_root_id = None
        try:
            draft_headers = self.auth.get_headers()
            resp = execute_graph_request(
                self.auth,
                lambda h=draft_headers: session.get(
                    f"{api_base}/users/{ctx}/mailFolders/drafts?$select=id,displayName",
                    headers=h,
                    timeout=15,
                ),
                headers=draft_headers,
                retry_404=False,
            )
            if resp is not None and resp.status_code == 200:
                drafts_root_id = (resp.json() or {}).get("id")
        except Exception:
            pass

        folder_paths: dict[str, str] = {}
        non_empty_fids: list[str] = []
        excluded_folder_ids: set[str] = set()
        if drafts_root_id:
            excluded_folder_ids.add(drafts_root_id)

        def walk(folders: list[dict], parent_path: str = "", depth: int = 0) -> None:
            for f in folders:
                fid = f.get("id")
                if not fid:
                    continue
                name = (f.get("displayName") or "").strip()
                name_lower = name.lower()
                is_drafts = (fid == drafts_root_id) or (depth == 0 and name_lower == "drafts")
                is_system = name_lower in self._DRAFT_PURGE_SYSTEM_EXCLUDED_FOLDERS
                if is_drafts or is_system:
                    excluded_folder_ids.add(fid)
                    continue

                full_path = f"{parent_path} / {name}" if parent_path else name
                folder_paths[fid] = full_path
                if f.get("totalItemCount", 1) > 0:
                    non_empty_fids.append(fid)

                if "childFolderCount" in f and f["childFolderCount"] == 0:
                    continue
                children = paginate_graph_get(
                    session,
                    self.auth,
                    f"{api_base}/users/{ctx}/mailFolders/{fid}/childFolders?$top=100",
                    timeout=20,
                )
                if children:
                    walk(children, parent_path=full_path, depth=depth + 1)

        top_folders = paginate_graph_get(
            session,
            self.auth,
            f"{api_base}/users/{ctx}/mailFolders?$top=100",
            timeout=20,
        )
        if top_folders:
            walk(top_folders)

        if not non_empty_fids:
            return []

        raw_candidates: list[tuple[dict, str]] = []
        with ThreadPoolExecutor(max_workers=4) as pool:
            futs = {
                pool.submit(self._fetch_folder_messages_by_draft_flag, session, api_base, ctx, fid, True): fid
                for fid in non_empty_fids
            }
            for fut in as_completed(futs):
                fid = futs[fut]
                for m in fut.result():
                    pid = m.get("parentFolderId") or fid
                    if pid in folder_paths and pid not in excluded_folder_ids:
                        raw_candidates.append((m, pid))

        stray_drafts = []
        seen_ids = set()
        for m, pid in raw_candidates:
            mid = m.get("id")
            if not mid or mid in seen_ids:
                continue
            seen_ids.add(mid)
            stray_drafts.append({
                "id": mid,
                "subject": (m.get("subject") or "(No Subject)").strip(),
                "parent_folder_id": pid,
                "folder_path": folder_paths[pid],
                "internet_message_id": (m.get("internetMessageId") or "").strip(),
                "received": (m.get("receivedDateTime") or "").strip(),
                "store_label": store_label,
                "api_base": api_base,
                "ctx": ctx,
                "session": session,
            })
        return stray_drafts

    def _reconcile_deleted_drafts_in_db(
        self, identifiers: list[str], deleted_drafts: list[dict]
    ) -> dict:
        """
        Clears migrated_items rows ONLY for deleted stray drafts whose internet_message_id
        does NOT already have a healthy non-draft (isDraft == False) copy in that folder.
        Creates a DB backup under db/backups/<ts>_drafts_purge/ before modifying any DB.
        """
        from datetime import datetime
        import shutil
        import sqlite3

        db_files = self._find_candidate_dbs(identifiers)
        removed_with_msgid = [d for d in deleted_drafts if d.get("internet_message_id")]
        if not db_files or not removed_with_msgid:
            return {"db_rows_cleared": 0, "db_rows_kept_healthy": 0, "db_backups": []}

        draft_folders_by_msgid: dict[str, list[dict]] = {}
        for d in removed_with_msgid:
            key = d["internet_message_id"].strip().lower()
            draft_folders_by_msgid.setdefault(key, []).append(d)

        all_msgids = list(draft_folders_by_msgid.keys())

        # Check read-only whether any deleted draft internet_message_id exists in migrated_items.
        matched_rows_by_db: dict = {}
        matched_msgids: set[str] = set()
        for db_path in db_files:
            conn = None
            try:
                conn = sqlite3.connect(db_path)
                db_matches = []
                for idx in range(0, len(all_msgids), 400):
                    chunk = all_msgids[idx:idx + 400]
                    placeholders = ",".join("?" for _ in chunk)
                    rows = conn.execute(
                        f"SELECT id, LOWER(TRIM(COALESCE(internet_message_id, ''))), target_folder_id "
                        f"FROM migrated_items WHERE LOWER(TRIM(COALESCE(internet_message_id, ''))) IN ({placeholders})",
                        chunk,
                    ).fetchall()
                    db_matches.extend(rows)
                if db_matches:
                    matched_rows_by_db[db_path] = db_matches
                    for _, mid_l, _ in db_matches:
                        matched_msgids.add(mid_l)
            finally:
                if conn is not None:
                    conn.close()

        if not matched_rows_by_db:
            return {"db_rows_cleared": 0, "db_rows_kept_healthy": 0, "db_backups": []}

        # Inspect only affected folders containing DB-matched deleted drafts for healthy non-drafts.
        healthy_by_folder: dict[tuple[str, str, str], set[str]] = {}
        folders_to_check: dict[tuple[str, str, str], object] = {}
        for msgid_l in matched_msgids:
            for d in draft_folders_by_msgid.get(msgid_l, []):
                fkey = (d["api_base"], str(d["ctx"]), str(d["parent_folder_id"]))
                folders_to_check[fkey] = d["session"]

        for fkey, sess in folders_to_check.items():
            api_base, ctx, fid = fkey
            non_drafts = self._fetch_folder_messages_by_draft_flag(
                sess, api_base, ctx, fid, is_draft_target=False
            )
            healthy_by_folder[fkey] = {
                (m.get("internetMessageId") or "").strip().lower()
                for m in non_drafts
                if (m.get("internetMessageId") or "").strip()
            }

        rows_cleared = 0
        rows_kept = 0
        backups: list[str] = []
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = Config.DB_DIR / "backups" / f"{ts}_drafts_purge"

        for db_path, db_matches in matched_rows_by_db.items():
            ids_to_delete = []
            for row_id, msgid_l, row_fid in db_matches:
                candidates = draft_folders_by_msgid.get(msgid_l, [])
                matching_folder_drafts = [
                    d for d in candidates
                    if row_fid and str(d["parent_folder_id"]) == str(row_fid)
                ]
                check_list = matching_folder_drafts if matching_folder_drafts else candidates
                has_healthy_copy = any(
                    msgid_l in healthy_by_folder.get(
                        (d["api_base"], str(d["ctx"]), str(d["parent_folder_id"])),
                        set(),
                    )
                    for d in check_list
                )
                if has_healthy_copy:
                    rows_kept += 1
                else:
                    ids_to_delete.append(row_id)

            if not ids_to_delete:
                continue

            if hasattr(self.db, "close_connections"):
                self.db.close_connections(db_path, checkpoint=True)
            conn = None
            try:
                conn = sqlite3.connect(db_path)
                try:
                    conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
                except Exception:
                    pass
                conn.close()
                conn = None

                backup_dir.mkdir(parents=True, exist_ok=True)
                backup_target = backup_dir / db_path.name
                shutil.copy2(db_path, backup_target)
                backups.append(str(backup_target))

                conn = sqlite3.connect(db_path)
                for idx in range(0, len(ids_to_delete), 400):
                    chunk = ids_to_delete[idx:idx + 400]
                    placeholders = ",".join("?" for _ in chunk)
                    conn.execute(
                        f"DELETE FROM migrated_items WHERE id IN ({placeholders})",
                        chunk,
                    )
                conn.commit()
                rows_cleared += len(ids_to_delete)
            finally:
                if conn is not None:
                    conn.close()

        return {
            "db_rows_cleared": rows_cleared,
            "db_rows_kept_healthy": rows_kept,
            "db_backups": backups,
        }

    def purge_stray_drafts(
        self,
        target_id: str,
        source_email: str = None,
        target_email: str = None,
        include_primary: bool = True,
        include_archive: bool = True,
        dry_run: bool = False,
    ) -> dict:
        """
        Finds and permanently deletes stray/duplicate isDraft == True messages outside the
        real Drafts folder (never touching real Drafts, system dumpsters, or non-draft mail).
        """
        from concurrent.futures import ThreadPoolExecutor, as_completed

        all_drafts: list[dict] = []
        archive_mbx_id = None

        if include_primary:
            all_drafts.extend(
                self._collect_store_folders_and_stray_drafts(
                    self.session, Config.GRAPH_API_BASE, target_id, "Primary Mailbox"
                )
            )

        if include_archive:
            archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
            if archive_mbx_id:
                all_drafts.extend(
                    self._collect_store_folders_and_stray_drafts(
                        self.archive.session, Config.GRAPH_API_BETA, archive_mbx_id, "Online Archive"
                    )
                )

        by_folder: dict[str, dict] = {}
        for d in all_drafts:
            key = f"[{d['store_label']}] {d['folder_path']}"
            entry = by_folder.setdefault(
                key,
                {
                    "store": d["store_label"],
                    "folder_path": d["folder_path"],
                    "count": 0,
                    "samples": [],
                },
            )
            entry["count"] += 1
            if len(entry["samples"]) < 3 and d["subject"] not in entry["samples"]:
                entry["samples"].append(d["subject"])

        if dry_run or not all_drafts:
            return {
                "dry_run": bool(dry_run),
                "primary_scanned": bool(include_primary),
                "archive_scanned": bool(include_archive and archive_mbx_id),
                "found": len(all_drafts),
                "deleted": 0,
                "failed": 0,
                "by_folder": by_folder,
                "db": {"db_rows_cleared": 0, "db_rows_kept_healthy": 0, "db_backups": []},
            }

        deleted_drafts: list[dict] = []
        failed_count = 0
        total = len(all_drafts)
        print(f"    [*] Permanently deleting {total} stray draft item(s) across 4 workers...")

        def delete_one(draft: dict) -> tuple[dict, bool]:
            msg_url = f"{draft['api_base']}/users/{draft['ctx']}/messages/{draft['id']}"
            return draft, self._permanent_delete_url(draft["session"], msg_url)

        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = [pool.submit(delete_one, d) for d in all_drafts]
            completed = 0
            for fut in as_completed(futures):
                completed += 1
                try:
                    draft_obj, ok = fut.result()
                    if ok:
                        deleted_drafts.append(draft_obj)
                    else:
                        failed_count += 1
                except Exception:
                    failed_count += 1
                if completed % 100 == 0 or completed == total:
                    print(f"        Progress: {completed}/{total} processed ({len(deleted_drafts)} deleted, {failed_count} failed)")

        db_stats = self._reconcile_deleted_drafts_in_db(
            [target_id, source_email, target_email], deleted_drafts
        )

        return {
            "dry_run": False,
            "primary_scanned": bool(include_primary),
            "archive_scanned": bool(include_archive and archive_mbx_id),
            "found": total,
            "deleted": len(deleted_drafts),
            "failed": failed_count,
            "by_folder": by_folder,
            "db": db_stats,
        }

    _RECENT_ARCHIVE_EXCLUDED_ROOT_FOLDERS = frozenset({
        "deleted items",
        "junk email",
        "junk e-mail",
        "drafts",
    })

    @staticmethod
    def _is_recent_message_dict(msg: dict, now_local: datetime, min_year: int, recent_days: int) -> bool:
        """Returns True if message received/sent date is in min_year+ or within recent_days."""
        for field in ("receivedDateTime", "sentDateTime"):
            raw = (msg.get(field) or "").strip()
            if not raw:
                continue
            try:
                norm = raw[:-1] + "+00:00" if raw.endswith("Z") else raw
                dt = datetime.fromisoformat(norm)
                local_dt = dt.astimezone(now_local.tzinfo) if dt.tzinfo else dt.replace(tzinfo=now_local.tzinfo)
                if local_dt.year >= min_year:
                    return True
                if recent_days > 0 and (now_local - local_dt) <= timedelta(days=recent_days):
                    return True
            except Exception:
                continue
        return False

    def _reconcile_recent_archive_in_db(
        self,
        identifiers: list[str],
        deleted_items: list[dict],
        live_archive_fids: set[str],
        cutoff_iso: str,
    ) -> dict:
        """
        Clears migrated_items rows in Archive folders matching purged recent emails,
        backing up each modified SQLite DB to db/backups/<ts>_recent_archive_purge/ first.
        Primary Mailbox rows and older (< min_year) Archive rows stay completely intact.
        """
        db_files = self._find_candidate_dbs(identifiers)
        if not db_files or not deleted_items:
            return {"db_rows_cleared": 0, "db_backups": []}

        deleted_msgids = {
            (it.get("internet_message_id") or "").strip().lower()
            for it in deleted_items
            if (it.get("internet_message_id") or "").strip()
        }

        rows_cleared = 0
        backups: list[str] = []
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = Config.DB_DIR / "backups" / f"{ts}_recent_archive_purge"

        for db_path in db_files:
            if hasattr(self.db, "close_connections"):
                self.db.close_connections(db_path, checkpoint=True)

            conn = None
            try:
                conn = sqlite3.connect(db_path)
                archive_fids = set(live_archive_fids or ())
                for row in conn.execute(
                    "SELECT target_folder_id FROM folder_mappings WHERE target_is_archive = 1 AND target_folder_id IS NOT NULL"
                ).fetchall():
                    if row[0]:
                        archive_fids.add(str(row[0]))

                if not archive_fids:
                    continue

                ids_to_delete: list[int] = []
                arch_list = list(archive_fids)
                for a_idx in range(0, len(arch_list), 400):
                    a_chunk = arch_list[a_idx:a_idx + 400]
                    a_ph = ",".join("?" for _ in a_chunk)
                    if deleted_msgids:
                        msg_list = list(deleted_msgids)
                        for m_idx in range(0, len(msg_list), 400):
                            m_chunk = msg_list[m_idx:m_idx + 400]
                            m_ph = ",".join("?" for _ in m_chunk)
                            rows = conn.execute(
                                f"SELECT id FROM migrated_items "
                                f"WHERE target_folder_id IN ({a_ph}) "
                                f"AND LOWER(TRIM(COALESCE(internet_message_id, ''))) IN ({m_ph})",
                                a_chunk + m_chunk,
                            ).fetchall()
                            ids_to_delete.extend(r[0] for r in rows)

                    fallback_rows = conn.execute(
                        f"SELECT id FROM migrated_items "
                        f"WHERE target_folder_id IN ({a_ph}) "
                        f"AND COALESCE(TRIM(internet_message_id), '') = '' "
                        f"AND datetime_received >= ?",
                        a_chunk + [cutoff_iso],
                    ).fetchall()
                    ids_to_delete.extend(r[0] for r in fallback_rows)

                ids_to_delete = list(dict.fromkeys(ids_to_delete))
                if not ids_to_delete:
                    continue

                try:
                    conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
                except Exception:
                    pass
                conn.close()
                conn = None

                backup_dir.mkdir(parents=True, exist_ok=True)
                backup_target = backup_dir / db_path.name
                shutil.copy2(db_path, backup_target)
                backups.append(str(backup_target))

                conn = sqlite3.connect(db_path)
                for idx in range(0, len(ids_to_delete), 400):
                    chunk = ids_to_delete[idx:idx + 400]
                    ph = ",".join("?" for _ in chunk)
                    conn.execute(f"DELETE FROM migrated_items WHERE id IN ({ph})", chunk)
                conn.commit()
                rows_cleared += len(ids_to_delete)
            finally:
                if conn is not None:
                    conn.close()

        return {"db_rows_cleared": rows_cleared, "db_backups": backups}

    def purge_recent_from_archive(
        self,
        target_id: str,
        source_email: str = None,
        target_email: str = None,
        dry_run: bool = False,
        recent_days: int = None,
        min_year: int = None,
    ) -> dict:
        """
        Finds and permanently deletes recent/current-year (e.g. 2026 / <= 90d) emails placed inside
        Online Archive active folders (skipping Deleted Items, Junk Email, Drafts, and system folders)
        and reconciles matching Archive rows in local SQLite DB so --verify-missing restores them to Primary.
        """
        now_local = datetime.now().astimezone()
        eff_year = int(min_year) if min_year is not None else now_local.year
        eff_days = int(recent_days) if recent_days is not None else int(Config.ARCHIVE_PROTECT_RECENT_DAYS)
        cutoff_dt = min(
            datetime(eff_year, 1, 1, tzinfo=now_local.tzinfo),
            now_local - timedelta(days=eff_days),
        )

        archive_mbx_id = self.archive.get_archive_mailbox_id(target_id)
        if not archive_mbx_id:
            return {
                "dry_run": bool(dry_run),
                "archive_active": False,
                "min_year": eff_year,
                "recent_days": eff_days,
                "found": 0,
                "deleted": 0,
                "failed": 0,
                "by_folder": {},
                "db": {"db_rows_cleared": 0, "db_backups": []},
            }

        print(f"    [*] Scanning Online Archive for misplaced recent items (>={eff_year} or <={eff_days}d)...")
        api_base = Config.GRAPH_API_BETA
        sess = self.archive.session

        folder_paths: dict[str, str] = {}
        non_empty_fids: list[str] = []
        excluded_fids: set[str] = set()

        def walk(folders: list[dict], parent_path: str = "", depth: int = 0) -> None:
            for f in folders:
                fid = f.get("id")
                if not fid:
                    continue
                name = (f.get("displayName") or "").strip()
                name_l = name.lower()
                if name_l in self._DRAFT_PURGE_SYSTEM_EXCLUDED_FOLDERS:
                    excluded_fids.add(fid)
                    continue
                if depth == 0 and name_l in self._RECENT_ARCHIVE_EXCLUDED_ROOT_FOLDERS:
                    excluded_fids.add(fid)
                    continue

                full_path = f"{parent_path} / {name}" if parent_path else name
                folder_paths[fid] = full_path
                if f.get("totalItemCount", 1) > 0:
                    non_empty_fids.append(fid)

                if "childFolderCount" in f and f["childFolderCount"] == 0:
                    continue
                children = paginate_graph_get(
                    sess,
                    self.auth,
                    f"{api_base}/users/{archive_mbx_id}/mailFolders/{fid}/childFolders?$top=100",
                    timeout=20,
                )
                if children:
                    walk(children, parent_path=full_path, depth=depth + 1)

        top = paginate_graph_get(
            sess,
            self.auth,
            f"{api_base}/users/{archive_mbx_id}/mailFolders?$top=100",
            timeout=20,
        )
        if top:
            walk(top)

        all_recent: list[dict] = []
        seen_ids: set[str] = set()
        if non_empty_fids:
            select_cols = "id,subject,receivedDateTime,sentDateTime,internetMessageId,parentFolderId"
            with ThreadPoolExecutor(max_workers=4) as pool:
                futs = {
                    pool.submit(
                        self._fetch_all_pages,
                        sess,
                        f"{api_base}/users/{archive_mbx_id}/mailFolders/{fid}/messages?$select={select_cols}&$top=500",
                    ): fid
                    for fid in non_empty_fids
                }
                for fut in as_completed(futs):
                    fid = futs[fut]
                    ok, msgs, status_code = fut.result()
                    if not ok:
                        raise RuntimeError(f"Failed scanning Online Archive folder {fid} (HTTP {status_code}).")
                    for m in msgs:
                        mid = m.get("id")
                        if not mid or mid in seen_ids:
                            continue
                        pid = m.get("parentFolderId") or fid
                        if pid in excluded_fids or pid not in folder_paths:
                            continue
                        if not self._is_recent_message_dict(m, now_local, eff_year, eff_days):
                            continue
                        seen_ids.add(mid)
                        all_recent.append({
                            "id": mid,
                            "subject": (m.get("subject") or "(No Subject)").strip(),
                            "parent_folder_id": pid,
                            "folder_path": folder_paths[pid],
                            "internet_message_id": (m.get("internetMessageId") or "").strip(),
                            "received": (m.get("receivedDateTime") or m.get("sentDateTime") or "").strip(),
                        })

        by_folder: dict[str, dict] = {}
        for item in all_recent:
            key = f"[Online Archive] {item['folder_path']}"
            entry = by_folder.setdefault(
                key,
                {
                    "store": "Online Archive",
                    "folder_path": item["folder_path"],
                    "count": 0,
                    "samples": [],
                },
            )
            entry["count"] += 1
            if len(entry["samples"]) < 3:
                date_tag = item["received"][:10] if item["received"] else ""
                label = f"{date_tag} {item['subject']}".strip()
                if label not in entry["samples"]:
                    entry["samples"].append(label)

        if dry_run or not all_recent:
            return {
                "dry_run": bool(dry_run),
                "archive_active": True,
                "min_year": eff_year,
                "recent_days": eff_days,
                "found": len(all_recent),
                "deleted": 0,
                "failed": 0,
                "by_folder": by_folder,
                "db": {"db_rows_cleared": 0, "db_backups": []},
            }

        deleted_items: list[dict] = []
        failed_count = 0
        total = len(all_recent)
        print(f"    [*] Permanently deleting {total} misplaced recent item(s) from Online Archive across 4 workers...")

        def delete_one(rec: dict) -> tuple[dict, bool]:
            msg_url = f"{api_base}/users/{archive_mbx_id}/messages/{rec['id']}"
            return rec, self._permanent_delete_url(sess, msg_url)

        with ThreadPoolExecutor(max_workers=4) as pool:
            futures = [pool.submit(delete_one, r) for r in all_recent]
            completed = 0
            for fut in as_completed(futures):
                completed += 1
                try:
                    rec_obj, ok = fut.result()
                    if ok:
                        deleted_items.append(rec_obj)
                    else:
                        failed_count += 1
                except Exception:
                    failed_count += 1
                if completed % 100 == 0 or completed == total:
                    print(f"        Progress: {completed}/{total} processed ({len(deleted_items)} deleted, {failed_count} failed)")

        db_stats = self._reconcile_recent_archive_in_db(
            [target_id, source_email, target_email],
            deleted_items,
            set(folder_paths.keys()),
            cutoff_dt.isoformat(),
        )

        return {
            "dry_run": False,
            "archive_active": True,
            "min_year": eff_year,
            "recent_days": eff_days,
            "found": total,
            "deleted": len(deleted_items),
            "failed": failed_count,
            "by_folder": by_folder,
            "db": db_stats,
        }
