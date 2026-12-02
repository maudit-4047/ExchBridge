import csv
import json
import sqlite3
import re
import threading
from pathlib import Path
from config import Config


class RobustStatsDict(dict):
    """Specialized dictionary with graceful numeric/string fallbacks for callers expecting legacy keys."""

    def __missing__(self, key):
        k = str(key).lower()
        if "list" in k or "detail" in k or "rows" in k:
            return []
        if "gb" in k:
            return self.get("total_gb", 0.0)
        if "mb" in k:
            return self.get("total_mb", 0.0)
        if "kb" in k:
            return self.get("total_kb", 0.0)
        if "byte" in k:
            return self.get("total_bytes", 0)
        if "formatted" in k or "vol" in k or "str" in k:
            return self.get("data_volume", "0 bytes")
        if "size" in k:
            return self.get("total_bytes", 0)
        if "folder" in k:
            return self.get("folders", 0)
        if "err" in k or "fail" in k:
            return self.get("errors", 0)
        if "last" in k or "time" in k or "date" in k or "sync" in k:
            return self.get("last_sync", "Never")
        if "db" in k or "file" in k or "path" in k:
            return self.get("db_file", "")
        if "smtp" in k or "user" in k or "mailbox" in k:
            return self.get("display_email", "")
        if "item" in k or "migrat" in k or "count" in k or k == "emails" or "event" in k or "contact" in k:
            return self.get("migrated_items", 0)
        return 0


class MigrationStateDB:
    def __init__(self):
        Config.DB_DIR.mkdir(parents=True, exist_ok=True)
        self._guid_cache = {}
        self._email_cache = {}
        self._discovery_attempted = False
        self._local = threading.local()
        self._locks_guard = threading.Lock()
        self._db_locks = {}
        self._path_epochs = {}
        self._all_conns = {}

    @staticmethod
    def _norm_db_key(db_path: Path) -> str:
        try:
            return str(Path(db_path).resolve()).lower()
        except Exception:
            return str(db_path).lower()

    def lock_for_db(self, db_path: Path) -> threading.RLock:
        """Returns a dedicated reentrant lock for a single mailbox DB file."""
        key = self._norm_db_key(db_path)
        with self._locks_guard:
            lock = self._db_locks.get(key)
            if lock is None:
                lock = threading.RLock()
                self._db_locks[key] = lock
            return lock

    def lock_for_user(self, user_identifier: str) -> threading.RLock:
        """Returns a per-mailbox lock so concurrent mailboxes never serialize on one global lock."""
        db_path = self.get_db_path(user_identifier)
        return self.lock_for_db(db_path)

    def _get_conn(self, db_path: Path) -> sqlite3.Connection:
        """Returns a persistent thread-local WAL connection for db_path."""
        key = self._norm_db_key(db_path)
        conns = getattr(self._local, "conns", None)
        if conns is None:
            conns = {}
            self._local.conns = conns

        with self._locks_guard:
            cur_epoch = self._path_epochs.get(key, 0)

        cached = conns.get(key)
        if cached is not None:
            stored_epoch, conn = cached
            if stored_epoch == cur_epoch:
                try:
                    # Verify underlying file wasn't unlinked/replaced out-of-band
                    if Path(db_path).exists():
                        return conn
                except Exception:
                    pass
            try:
                conn.close()
            except Exception:
                pass
            conns.pop(key, None)

        Path(db_path).parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(db_path, timeout=30.0, check_same_thread=False)
        conn.execute("PRAGMA busy_timeout = 30000")
        conn.execute("PRAGMA journal_mode = WAL")
        conn.execute("PRAGMA synchronous = NORMAL")
        conn.execute("PRAGMA temp_store = MEMORY")
        conn.execute("PRAGMA cache_size = -64000")

        tid = threading.get_ident()
        with self._locks_guard:
            latest_epoch = self._path_epochs.get(key, 0)
            self._all_conns[(tid, key)] = conn
        conns[key] = (latest_epoch, conn)
        return conn

    def close_connections(self, db_path: Path = None, checkpoint: bool = True):
        """Closes cached SQLite connections (optionally only for db_path) before file moves/backups."""
        target_key = self._norm_db_key(db_path) if db_path is not None else None
        conns_to_close = []
        with self._locks_guard:
            if target_key is not None:
                self._path_epochs[target_key] = self._path_epochs.get(target_key, 0) + 1
            else:
                for k in list(self._path_epochs.keys()) + [k for (_, k) in self._all_conns.keys()]:
                    self._path_epochs[k] = self._path_epochs.get(k, 0) + 1

            for (tid, k) in list(self._all_conns.keys()):
                if target_key is None or k == target_key:
                    conns_to_close.append((k, self._all_conns.pop((tid, k))))

        for k, conn in conns_to_close:
            try:
                if checkpoint:
                    try:
                        conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
                    except Exception:
                        pass
                conn.close()
            except Exception:
                pass

    def __del__(self):
        try:
            self.close_connections(checkpoint=False)
        except Exception:
            pass

    def _sanitize(self, val: str) -> str:
        return re.sub(r'[^a-zA-Z0-9_\-\.@]', '_', str(val).strip().lower())

    @staticmethod
    def _is_guid(val: str) -> bool:
        return bool(re.fullmatch(r'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}', str(val).strip().lower()))

    def _get_m365_directory(self, force_refresh: bool = False) -> list:
        """Loads M365 tenant directory from C:\\temp\\M365_Tenant_Mailboxes.json or queries Graph API once."""
        json_path = Path("C:\\temp\\M365_Tenant_Mailboxes.json")
        if not force_refresh and json_path.exists():
            try:
                data = json.loads(json_path.read_text(encoding="utf-8"))
                if isinstance(data, list) and len(data) > 0:
                    return data
            except Exception:
                pass

        if self._discovery_attempted:
            return []
        self._discovery_attempted = True

        if not (Config.M365_TENANT_ID and Config.M365_CLIENT_ID and Config.M365_CLIENT_SECRET):
            return []

        try:
            from auth.m365_auth import M365Auth
            from core.discovery import CloudDiscovery
            discovery = CloudDiscovery(M365Auth())
            m365_data = discovery.get_all_target_mailboxes()
            users = list(m365_data.get("by_guid", {}).values())
            if users:
                json_path.parent.mkdir(parents=True, exist_ok=True)
                json_path.write_text(json.dumps(users, indent=2), encoding="utf-8")
                return users
        except Exception:
            pass
        return []

    def _get_onprem_directory(self) -> dict:
        """Loads on-prem PrimarySmtpAddress lookup by local alias and ExchangeGuid from C:\\temp caches."""
        by_alias = {}
        json_path = Path("C:\\temp\\OnPrem_Exchange_Mailboxes.json")
        if json_path.exists():
            try:
                rows = json.loads(json_path.read_text(encoding="utf-8"))
                for r in rows:
                    em = (r.get("PrimarySmtpAddress") or "").strip().lower()
                    if "@" in em:
                        by_alias[em.split("@")[0]] = em
            except Exception:
                pass

        csv_path = Path("C:\\temp\\OnPrem_GUIDs.csv")
        if not by_alias and csv_path.exists():
            try:
                with open(csv_path, mode="r", encoding="utf-8-sig") as f:
                    for r in csv.DictReader(f):
                        em = (r.get("PrimarySmtpAddress") or "").strip().lower()
                        if "@" in em:
                            by_alias[em.split("@")[0]] = em
            except Exception:
                pass
        return by_alias

    def _match_email_in_directory(self, users: list, email_clean: str, alias: str):
        """Matches email_clean (exact match first, then local alias) against M365 directory records."""
        for u in users:
            psmtp = (u.get("primary_smtp") or "").strip().lower()
            upn = (u.get("upn") or "").strip().lower()
            guid = (u.get("target_guid") or "").strip().lower()
            if guid and (psmtp == email_clean or upn == email_clean):
                guid_db = Config.DB_DIR / f"{guid}.db"
                if guid_db.exists():
                    return guid_db

        if alias:
            for u in users:
                psmtp = (u.get("primary_smtp") or "").strip().lower()
                upn = (u.get("upn") or "").strip().lower()
                guid = (u.get("target_guid") or "").strip().lower()
                if guid and (psmtp.split("@")[0] == alias or upn.split("@")[0] == alias):
                    guid_db = Config.DB_DIR / f"{guid}.db"
                    if guid_db.exists():
                        return guid_db
        return None

    def _scan_logs_for_guid_db(self, email_clean: str, alias: str):
        """Scans session log files in C:\\temp\\logs and local logs/ to map email -> <guid>.db."""
        log_dirs = [Path("C:\\temp\\logs"), Config.DB_DIR.parent.parent / "logs"]
        banner_re = re.compile(
            r"\[\*\]\s*Source:\s*([^\s(]+)[^\r\n]*\r?\n[^\r\n]*\[\*\]\s*Target:\s*([^\s(]+)\s*\(Target ID:\s*([0-9a-fA-F\-]{36})\)",
            re.IGNORECASE,
        )
        ews_pair_re = re.compile(
            r"\[([0-9a-fA-F\-]{36})\][^\r\n]*(?:Online Archive|Target Primary Mailbox)[^\r\n]*\r?\n[^\r\n]*Connecting to EWS root container for\s+([^\s]+@[^\s]+)",
            re.IGNORECASE,
        )
        for logs_dir in log_dirs:
            if not logs_dir.exists():
                continue
            for log_file in sorted(logs_dir.glob("*.log"), reverse=True):
                try:
                    text = log_file.read_text(encoding="utf-8", errors="ignore")
                    for m in banner_re.finditer(text):
                        src_em = m.group(1).strip().lower().rstrip(".")
                        tgt_em = m.group(2).strip().lower().rstrip(".")
                        tgt_guid = m.group(3).strip().lower()
                        if src_em == email_clean or tgt_em == email_clean or (
                            alias and (src_em.split("@")[0] == alias or tgt_em.split("@")[0] == alias)
                        ):
                            guid_db = Config.DB_DIR / f"{tgt_guid}.db"
                            if guid_db.exists():
                                return guid_db
                    for m in ews_pair_re.finditer(text):
                        tgt_guid = m.group(1).strip().lower()
                        src_em = m.group(2).strip().lower().rstrip(".")
                        if src_em == email_clean or (alias and src_em.split("@")[0] == alias):
                            guid_db = Config.DB_DIR / f"{tgt_guid}.db"
                            if guid_db.exists():
                                return guid_db
                except Exception:
                    pass
        return None

    def _resolve_email_to_existing_db(self, email_clean: str):
        """
        Resolves an email identifier to an existing mailbox .db file, checking:
        1. Exact <email>.db (preferring non-empty databases)
        2. Matching sync_metadata.mailbox_email across existing .db files
        3. Cached M365_Tenant_Mailboxes.json directory mapping
        4. Session logs (mapping Source/Target email -> Target ID .db)
        5. Live M365 Graph directory auto-discovery (cached to C:\\temp\\M365_Tenant_Mailboxes.json)
        """
        if email_clean in self._email_cache and self._email_cache[email_clean].exists():
            return self._email_cache[email_clean]

        exact_file = Config.DB_DIR / f"{email_clean}.db"
        if exact_file.exists():
            conn = None
            try:
                conn = sqlite3.connect(exact_file)
                cnt = conn.execute("SELECT COUNT(*) FROM migrated_items").fetchone()[0]
                if cnt > 0:
                    self._email_cache[email_clean] = exact_file
                    return exact_file
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()

        alias = email_clean.split("@")[0] if "@" in email_clean else email_clean

        # 2. Check sync_metadata inside existing non-empty mailbox DBs
        for f in Config.DB_DIR.glob("*.db"):
            conn = None
            try:
                conn = sqlite3.connect(f)
                row = conn.execute("SELECT value FROM sync_metadata WHERE key = 'mailbox_email'").fetchone()
                has_data = 0
                if row and row[0]:
                    has_data = conn.execute(
                        "SELECT (SELECT COUNT(*) FROM migrated_items) + "
                        "(SELECT COUNT(*) FROM folder_mappings) + "
                        "(SELECT COUNT(*) FROM failed_items)"
                    ).fetchone()[0]
                if row and row[0] and has_data > 0:
                    stored = row[0].strip().lower()
                    if stored == email_clean or (alias and stored.split("@")[0] == alias):
                        self._email_cache[email_clean] = f
                        return f
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()

        # 3. Check cached M365 directory JSON
        dir_match = self._match_email_in_directory(self._get_m365_directory(force_refresh=False), email_clean, alias)
        if dir_match:
            self._email_cache[email_clean] = dir_match
            return dir_match

        # 4. Check session logs
        log_match = self._scan_logs_for_guid_db(email_clean, alias)
        if log_match:
            self._email_cache[email_clean] = log_match
            return log_match

        # 5. Refresh M365 directory live from Graph API if not yet attempted
        if not self._discovery_attempted:
            dir_match = self._match_email_in_directory(self._get_m365_directory(force_refresh=True), email_clean, alias)
            if dir_match:
                self._email_cache[email_clean] = dir_match
                return dir_match

        if exact_file.exists():
            self._email_cache[email_clean] = exact_file
            return exact_file
        return None

    def resolve_display_email(self, user_identifier: str) -> str:
        """Resolves a GUID or DB filename stem back to its preferred primary SMTP email if available."""
        clean = self._sanitize(user_identifier)
        if "@" in clean:
            return clean

        db_path = Config.DB_DIR / f"{clean}.db"
        if db_path.exists():
            try:
                conn = sqlite3.connect(db_path)
                row = conn.execute("SELECT value FROM sync_metadata WHERE key = 'mailbox_email'").fetchone()
                conn.close()
                if row and "@" in row[0]:
                    return row[0].strip().lower()
            except Exception:
                pass

        onprem_by_alias = self._get_onprem_directory()

        # Check session logs first for exact on-prem SMTP (e.g. user@contoso.com)
        log_dirs = [Path("C:\\temp\\logs"), Config.DB_DIR.parent.parent / "logs"]
        guid_re = re.compile(
            r"\[" + re.escape(clean) + r"\][^\r\n]*(?:Online Archive|Target Primary Mailbox)[^\r\n]*\r?\n[^\r\n]*Connecting to EWS root container for\s+([^\s]+@[^\s]+)",
            re.IGNORECASE,
        )
        banner_re = re.compile(
            r"\[\*\]\s*Source:\s*([^\s(]+)[^\r\n]*\r?\n[^\r\n]*\[\*\]\s*Target:\s*[^\s(]+\s*\(Target ID:\s*" + re.escape(clean) + r"\)",
            re.IGNORECASE,
        )
        for logs_dir in log_dirs:
            if not logs_dir.exists():
                continue
            for log_file in sorted(logs_dir.glob("*.log"), reverse=True):
                try:
                    text = log_file.read_text(encoding="utf-8", errors="ignore")
                    m = banner_re.search(text) or guid_re.search(text)
                    if m:
                        found = m.group(1).strip().lower().rstrip(".")
                        if "@" in found:
                            return found
                except Exception:
                    pass

        for refresh in (False, True):
            if refresh and self._discovery_attempted:
                break
            for u in self._get_m365_directory(force_refresh=refresh):
                if (u.get("target_guid") or "").strip().lower() == clean:
                    email = (u.get("primary_smtp") or u.get("upn") or "").strip().lower()
                    if email and "@" in email:
                        alias = email.split("@")[0]
                        if email.endswith(".onmicrosoft.com"):
                            if alias in onprem_by_alias:
                                return onprem_by_alias[alias]
                            # Check if an existing custom-domain DB file matches this alias
                            for cand in Config.DB_DIR.glob(f"{alias}@*.db"):
                                if not cand.stem.endswith(".onmicrosoft.com"):
                                    return cand.stem.lower()
                            # Infer tenant's custom domain if existing email DBs share one non-onmicrosoft domain
                            custom_domains = {
                                f.stem.split("@")[1].lower()
                                for f in Config.DB_DIR.glob("*@*.db")
                                if "@" in f.stem and not f.stem.lower().endswith(".onmicrosoft.com")
                            }
                            if len(custom_domains) == 1:
                                return f"{alias}@{next(iter(custom_domains))}"
                        return email

        return user_identifier

    def _safe_consolidate_guid_to_email(self, guid_db: Path, email_db: Path, email_clean: str, guid_clean: str = None) -> Path:
        """
        Safely checkpoints and renames a <guid>.db file to <email>.db when the destination either
        does not exist or is an empty placeholder database.
        """
        if not guid_db.exists():
            return email_db

        if email_db.exists():
            try:
                conn = sqlite3.connect(email_db, timeout=1.0)
                cnt = conn.execute(
                    "SELECT (SELECT COUNT(*) FROM migrated_items) + "
                    "(SELECT COUNT(*) FROM folder_mappings) + "
                    "(SELECT COUNT(*) FROM failed_items)"
                ).fetchone()[0]
                conn.close()
                if cnt > 0:
                    # Both databases contain active rows; keep existing populated DBs untouched
                    return guid_db
            except Exception:
                return guid_db

        # Checkpoint WAL on guid_db and close cached handles before renaming
        self.close_connections(guid_db, checkpoint=True)
        self.close_connections(email_db, checkpoint=True)
        try:
            conn = sqlite3.connect(guid_db, timeout=1.0)
            conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            conn.close()
        except Exception:
            return guid_db

        # Clean empty placeholder email_db if present
        if email_db.exists():
            for suffix in ("", "-wal", "-shm"):
                p = Path(f"{email_db}{suffix}")
                if p.exists():
                    try:
                        p.unlink()
                    except Exception:
                        return guid_db

        try:
            guid_db.rename(email_db)
            for suffix in ("-wal", "-shm"):
                sidecar = Path(f"{guid_db}{suffix}")
                if sidecar.exists():
                    try:
                        sidecar.unlink()
                    except Exception:
                        pass
        except Exception:
            return guid_db

        # Record both email and target GUID inside sync_metadata
        self._ensure_schema(email_db, mailbox_email=email_clean, target_guid=guid_clean)
        conn = sqlite3.connect(email_db, timeout=1.0)
        try:
            conn.execute("INSERT OR REPLACE INTO sync_metadata (key, value) VALUES ('mailbox_email', ?)", (email_clean,))
            if guid_clean:
                conn.execute("INSERT OR REPLACE INTO sync_metadata (key, value) VALUES ('target_guid', ?)", (guid_clean,))
            conn.commit()
        finally:
            conn.close()
        return email_db

    def register_mailbox_identity(self, email: str, target_guid: str = None) -> Path:
        """
        Binds a mailbox's human email address to its target GUID so all migration DB files
        are cleanly named <email>.db and seamlessly consolidate any prior <guid>.db.
        """
        email_clean = self._sanitize(email)
        guid_clean = self._sanitize(target_guid) if target_guid and "@" not in str(target_guid) else None
        email_db = Config.DB_DIR / f"{email_clean}.db"

        if guid_clean:
            guid_db = Config.DB_DIR / f"{guid_clean}.db"
            if guid_db.exists():
                resolved = self._safe_consolidate_guid_to_email(guid_db, email_db, email_clean, guid_clean)
                self._guid_cache[guid_clean] = resolved
                self._email_cache[email_clean] = resolved
                return resolved

        self._ensure_schema(email_db, mailbox_email=email_clean, target_guid=guid_clean)
        self._email_cache[email_clean] = email_db
        if guid_clean:
            self._guid_cache[guid_clean] = email_db
        return email_db

    def rename_guid_dbs_to_emails(self) -> list:
        """
        Utility to convert existing <guid>.db files in db/mailboxes/ to clean <email>.db files.
        Skips locked databases that are actively open in another process.
        """
        results = []
        for f in sorted(Config.DB_DIR.glob("*.db")):
            stem = f.stem.lower()
            if not self._is_guid(stem):
                continue

            resolved_email = self.resolve_display_email(stem)
            if "@" not in resolved_email:
                results.append((f.name, None, "Skipped (Email unknown - run --export-json or check logs)"))
                continue

            email_clean = self._sanitize(resolved_email)
            target_db = Config.DB_DIR / f"{email_clean}.db"
            final_path = self._safe_consolidate_guid_to_email(f, target_db, email_clean, stem)
            if final_path == target_db and not f.exists():
                self._guid_cache[stem] = target_db
                self._email_cache[email_clean] = target_db
                results.append((f.name, target_db.name, "Renamed"))
            else:
                results.append((f.name, target_db.name, "Skipped (In use or non-empty target exists)"))
        return results

    def normalize_onmicrosoft_dbs(self, custom_domain: str = "") -> list:
        """
        Converts <user>@*.onmicrosoft.com.db files to <user>@<custom_domain>.db, removing
        any 0-row placeholder target files while preserving target_guid inside sync_metadata.
        """
        results = []
        domain_clean = custom_domain.strip().lower().lstrip("@")
        for f in sorted(Config.DB_DIR.glob("*.onmicrosoft.com.db")):
            alias = f.stem.split("@")[0].lower()
            email_clean = self._sanitize(f"{alias}@{domain_clean}")
            target_db = Config.DB_DIR / f"{email_clean}.db"

            guid_clean = None
            try:
                conn = sqlite3.connect(f, timeout=1.0)
                row = conn.execute("SELECT value FROM sync_metadata WHERE key = 'target_guid'").fetchone()
                conn.close()
                if row and row[0]:
                    guid_clean = row[0].strip().lower()
            except Exception:
                pass

            final_path = self._safe_consolidate_guid_to_email(f, target_db, email_clean, guid_clean)
            if final_path == target_db and not f.exists():
                self._email_cache[email_clean] = target_db
                if guid_clean:
                    self._guid_cache[guid_clean] = target_db
                results.append((f.name, target_db.name, "Normalized"))
            else:
                results.append((f.name, target_db.name, "Skipped (In use or non-empty target exists)"))
        return results

    def get_db_path(self, user_identifier: str, create_if_missing: bool = True):
        """
        Resolves the dedicated SQLite database file for a given user (email or GUID).
        Prefers <email>.db naming so mailbox files remain human-readable.
        """
        user_clean = self._sanitize(user_identifier)

        # 1. If it's an email address
        if "@" in user_clean:
            existing = self._resolve_email_to_existing_db(user_clean)
            if existing is not None:
                return existing
            if not create_if_missing:
                return None
            db_file = Config.DB_DIR / f"{user_clean}.db"
            self._ensure_schema(db_file, mailbox_email=user_clean)
            return db_file

        # 2. Check in-memory GUID cache
        if user_clean in self._guid_cache:
            return self._guid_cache[user_clean]

        # 3. Check if any existing <email>.db already holds this target_guid
        for f in Config.DB_DIR.glob("*@*.db"):
            conn = None
            try:
                conn = sqlite3.connect(f)
                row = conn.execute("SELECT value FROM sync_metadata WHERE key = 'target_guid'").fetchone()
                if row and row[0].lower() == user_clean:
                    self._guid_cache[user_clean] = f
                    return f
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()

        # 4. Existing direct GUID filename match (backward compatibility for in-flight GUID DBs)
        direct_db = Config.DB_DIR / f"{user_clean}.db"
        if direct_db.exists():
            self._guid_cache[user_clean] = direct_db
            return direct_db

        # 5. Check remaining *.db files for target_guid metadata
        for f in Config.DB_DIR.glob("*.db"):
            conn = None
            try:
                conn = sqlite3.connect(f)
                row = conn.execute("SELECT value FROM sync_metadata WHERE key = 'target_guid'").fetchone()
                if row and row[0].lower() == user_clean:
                    self._guid_cache[user_clean] = f
                    return f
            except Exception:
                pass
            finally:
                if conn is not None:
                    conn.close()

        if not create_if_missing:
            return None

        # 6. New mailbox: resolve GUID to email so DB file is created as <email>.db
        resolved_email = self.resolve_display_email(user_clean)
        if "@" in resolved_email:
            email_clean = self._sanitize(resolved_email)
            db_file = Config.DB_DIR / f"{email_clean}.db"
            self._ensure_schema(db_file, mailbox_email=email_clean, target_guid=user_clean)
            self._guid_cache[user_clean] = db_file
            self._email_cache[email_clean] = db_file
            return db_file

        # 7. Ultimate fallback if email could not be resolved
        db_file = Config.DB_DIR / f"{user_clean}.db"
        self._ensure_schema(db_file, target_guid=user_clean)
        self._guid_cache[user_clean] = db_file
        return db_file

    def _ensure_schema(self, db_path: Path, mailbox_email: str = None, target_guid: str = None):
        """Creates the per-mailbox SQLite schema with WAL mode enabled for maximum speed."""
        if not db_path.exists():
            db_path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(db_path)
        cur = conn.cursor()
        cur.executescript("""
            PRAGMA journal_mode = WAL;
            PRAGMA synchronous = NORMAL;

            CREATE TABLE IF NOT EXISTS migrated_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_email TEXT,
                item_type TEXT NOT NULL,
                source_item_id TEXT NOT NULL,
                internet_message_id TEXT,
                target_folder_id TEXT,
                size_bytes INTEGER DEFAULT 0,
                datetime_received TIMESTAMP,
                migrated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(source_item_id)
            );
            CREATE INDEX IF NOT EXISTS idx_migrated_source_id ON migrated_items(source_item_id);

            CREATE TABLE IF NOT EXISTS folder_mappings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                folder_path TEXT NOT NULL,
                target_folder_id TEXT NOT NULL,
                target_is_archive BOOLEAN DEFAULT 0,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(folder_path, target_is_archive)
            );

            CREATE TABLE IF NOT EXISTS failed_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_item_id TEXT NOT NULL,
                item_type TEXT NOT NULL,
                subject TEXT,
                error_message TEXT,
                last_attempted TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(source_item_id)
            );

            CREATE TABLE IF NOT EXISTS sync_metadata (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL,
                updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        """)
        if mailbox_email:
            cur.execute("INSERT OR IGNORE INTO sync_metadata (key, value) VALUES ('mailbox_email', ?)", (mailbox_email,))
        if target_guid:
            cur.execute("INSERT OR IGNORE INTO sync_metadata (key, value) VALUES ('target_guid', ?)", (target_guid,))

        # Auto-migration: ensure size_bytes column exists on upgraded databases
        cur.execute("PRAGMA table_info(migrated_items)")
        cols = [col[1] for col in cur.fetchall()]
        if "size_bytes" not in cols:
            cur.execute("ALTER TABLE migrated_items ADD COLUMN size_bytes INTEGER DEFAULT 0")

        conn.commit()
        conn.close()

    def is_item_migrated(self, user_identifier: str = None, source_item_id: str = None, user_email: str = None) -> bool:
        """Returns True if the item has already been successfully migrated for this mailbox."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT 1 FROM migrated_items WHERE source_item_id = ?", (source_item_id,))
            row = cur.fetchone()
            return row is not None

    def get_migrated_id_set(self, user_identifier: str = None, user_email: str = None) -> set[str]:
        """Pre-loads all migrated source_item_id values into an in-memory set for instant O(1) skip checks."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid, create_if_missing=False)
        if not db_path or not db_path.exists():
            return set()
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            return {row[0] for row in conn.execute("SELECT source_item_id FROM migrated_items") if row[0]}

    def get_migrated_count(self, user_identifier: str = None, user_email: str = None) -> int:
        """Returns the total number of items migrated for this mailbox."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid, create_if_missing=False)
        if not db_path or not db_path.exists():
            return 0
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM migrated_items")
            row = cur.fetchone()
            return row[0] if row else 0

    def record_migrated_item(self, user_identifier: str = None, item_type: str = "mail", source_item_id: str = None,
                             internet_message_id: str = None, target_folder_id: str = None,
                             size_bytes: int = 0, datetime_received: str = None, user_email: str = None):
        """Records a successfully migrated item with byte size and clears it from any previous failure log."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("""
                INSERT OR REPLACE INTO migrated_items
                (user_email, item_type, source_item_id, internet_message_id, target_folder_id, size_bytes, datetime_received)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (str(uid).lower(), item_type, source_item_id, internet_message_id, target_folder_id, int(size_bytes or 0), datetime_received))
            cur.execute("DELETE FROM failed_items WHERE source_item_id = ?", (source_item_id,))
            conn.commit()

    def record_failed_item(self, user_identifier: str = None, item_type: str = "mail", source_item_id: str = None,
                           subject: str = "", error_message: str = "", user_email: str = None):
        """Logs an item failure so Delta Sync and Error-Fix runs can specifically retry it."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("""
                INSERT OR REPLACE INTO failed_items
                (source_item_id, item_type, subject, error_message, last_attempted)
                VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
            """, (source_item_id, item_type, (subject or "")[:250], str(error_message)[:500]))
            conn.commit()

    def get_failed_items(self, user_identifier: str = None, user_email: str = None):
        """Retrieves all failed items recorded for this mailbox."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid, create_if_missing=False)
        if not db_path or not db_path.exists():
            return []
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT source_item_id, item_type, subject, error_message, last_attempted FROM failed_items ORDER BY last_attempted DESC")
            return cur.fetchall()

    def prune_resolved_failed_items(self, user_identifier: str = None, user_email: str = None) -> int:
        """Removes failed_items entries whose source_item_id is already recorded in migrated_items."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid, create_if_missing=False)
        if not db_path or not db_path.exists():
            return 0
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute(
                "DELETE FROM failed_items WHERE source_item_id IN (SELECT source_item_id FROM migrated_items)"
            )
            removed = cur.rowcount or 0
            if removed:
                conn.commit()
            return removed

    def get_folder_mapping(self, user_identifier: str = None, folder_path: str = None, is_archive: bool = False, user_email: str = None):
        """Retrieves cached target Graph folder ID for a source folder path."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("""
                SELECT target_folder_id FROM folder_mappings
                WHERE folder_path = ? AND target_is_archive = ?
            """, (folder_path, 1 if is_archive else 0))
            row = cur.fetchone()
            return row[0] if row else None

    def save_folder_mapping(self, user_identifier: str = None, folder_path: str = None, target_folder_id: str = None, is_archive: bool = False, user_email: str = None):
        """Caches target Graph folder ID mapping in the mailbox database."""
        uid = user_identifier or user_email
        db_path = self.get_db_path(uid)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("""
                INSERT OR REPLACE INTO folder_mappings (folder_path, target_folder_id, target_is_archive)
                VALUES (?, ?, ?)
            """, (folder_path, target_folder_id, 1 if is_archive else 0))
            conn.commit()

    def get_last_sync_time(self, user_identifier: str) -> str:
        """Returns the ISO timestamp of the last completed migration/delta sync."""
        db_path = self.get_db_path(user_identifier, create_if_missing=False)
        if not db_path or not db_path.exists():
            return None
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT value FROM sync_metadata WHERE key = 'last_sync_time'")
            row = cur.fetchone()
            return row[0] if row else None

    def get_watermark_sync_time(self, user_identifier: str) -> str:
        """
        Returns the last recorded sync time, or the maximum migrated_at timestamp
        from migrated_items as an initial baseline watermark.
        """
        sync_time = self.get_last_sync_time(user_identifier)
        if sync_time:
            return sync_time

        db_path = self.get_db_path(user_identifier, create_if_missing=False)
        if not db_path or not db_path.exists():
            return None
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT MAX(migrated_at) FROM migrated_items")
            row = cur.fetchone()
            return row[0] if row and row[0] else None

    def set_last_sync_time(self, user_identifier: str, sync_time_iso: str, sync_type: str = "delta"):
        """Updates the last sync timestamp and run type in the mailbox database."""
        db_path = self.get_db_path(user_identifier)
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("""
                INSERT OR REPLACE INTO sync_metadata (key, value, updated_at)
                VALUES ('last_sync_time', ?, CURRENT_TIMESTAMP)
            """, (sync_time_iso,))
            cur.execute("""
                INSERT OR REPLACE INTO sync_metadata (key, value, updated_at)
                VALUES ('last_sync_type', ?, CURRENT_TIMESTAMP)
            """, (sync_type,))
            conn.commit()

    @staticmethod
    def format_bytes(total_bytes: int) -> str:
        """Helper to format raw bytes into human-friendly string (e.g. 22.93 GB (24,620,192,481 bytes))."""
        if total_bytes >= 1024 * 1024 * 1024:
            return f"{total_bytes / (1024**3):.2f} GB ({total_bytes:,} bytes)"
        elif total_bytes >= 1024 * 1024:
            return f"{total_bytes / (1024**2):.2f} MB ({total_bytes:,} bytes)"
        elif total_bytes >= 1024:
            return f"{total_bytes / 1024:.2f} KB ({total_bytes:,} bytes)"
        return f"{total_bytes:,} bytes"

    def _build_stats_payload(self, db_name: str, display_email: str, emails: int, events: int, contacts: int,
                             folders: int, errors: int, total_bytes: int, last_sync_val: str) -> RobustStatsDict:
        total_items = emails + events + contacts
        formatted_bytes = self.format_bytes(total_bytes)
        total_gb = total_bytes / (1024 ** 3)
        total_mb = total_bytes / (1024 ** 2)
        total_kb = total_bytes / 1024.0
        return RobustStatsDict({
            "db_file": db_name,
            "display_email": display_email,
            "mailbox_email": display_email,
            "primary_smtp": display_email,
            "user_email": display_email,
            "migrated_items": total_items,
            "items_migrated": total_items,
            "total_items": total_items,
            "items": total_items,
            "emails_migrated": emails,
            "emails": emails,
            "events_migrated": events,
            "events": events,
            "contacts_migrated": contacts,
            "contacts": contacts,
            "folders_mapped": folders,
            "folders": folders,
            "folder_count": folders,
            "mapped_folders": folders,
            "active_errors": errors,
            "errors": errors,
            "error_count": errors,
            "failed_items": errors,
            "failed_count": errors,
            "total_errors": errors,
            "total_bytes": total_bytes,
            "bytes_migrated": total_bytes,
            "total_gb": total_gb,
            "gb": total_gb,
            "total_mb": total_mb,
            "mb": total_mb,
            "total_kb": total_kb,
            "kb": total_kb,
            "total_size_formatted": formatted_bytes,
            "data_volume": formatted_bytes,
            "size_formatted": formatted_bytes,
            "last_sync": last_sync_val,
            "last_sync_time": last_sync_val,
        })

    def get_mailbox_stats(self, user_identifier: str) -> dict:
        """Returns a health & statistics summary for the mailbox database including total byte volume."""
        db_path = self.get_db_path(user_identifier, create_if_missing=False)
        if not db_path or not db_path.exists():
            return self._build_stats_payload(
                f"{self._sanitize(user_identifier)}.db (Not Found)",
                str(user_identifier), 0, 0, 0, 0, 0, 0, "Never"
            )

        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM migrated_items WHERE item_type = 'mail'")
            emails = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM migrated_items WHERE item_type = 'calendar'")
            events = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM migrated_items WHERE item_type = 'contact'")
            contacts = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM folder_mappings")
            folders = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM failed_items")
            errors = cur.fetchone()[0]
            cur.execute("SELECT COALESCE(SUM(size_bytes), 0) FROM migrated_items")
            total_bytes = cur.fetchone()[0]
            cur.execute("SELECT value FROM sync_metadata WHERE key = 'last_sync_time'")
            last_sync = cur.fetchone()

        display_email = user_identifier if "@" in str(user_identifier) else self.resolve_display_email(db_path.stem)
        return self._build_stats_payload(
            db_path.name, display_email, emails, events, contacts, folders, errors, total_bytes,
            last_sync[0] if last_sync else "Never"
        )

    def get_primary_mail_bytes(self, user_identifier: str) -> int:
        """Sums migrated mail size_bytes targeting Primary Mailbox only (excluding Online Archive)."""
        db_path = self.get_db_path(user_identifier, create_if_missing=False)
        if not db_path or not db_path.exists():
            return 0
        with self.lock_for_db(db_path):
            conn = self._get_conn(db_path)
            row = conn.execute(
                """
                SELECT COALESCE(SUM(size_bytes), 0)
                FROM migrated_items
                WHERE item_type = 'mail'
                  AND (
                      target_folder_id IS NULL
                      OR target_folder_id NOT IN (
                          SELECT DISTINCT target_folder_id
                          FROM folder_mappings
                          WHERE target_is_archive = 1 AND target_folder_id IS NOT NULL
                      )
                  )
                """
            ).fetchone()
        return int(row[0] or 0) if row else 0

    # Alias for compatibility with callers referencing legacy method name
    get_migration_stats = get_mailbox_stats
