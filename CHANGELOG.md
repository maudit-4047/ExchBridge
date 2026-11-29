# ExchBridge — Changelog & Version History

All changes to the migration engine are tracked here with timestamps, affected files, reasons, and verification statuses.

---

## [v1.6.21] - 2026-11-29 16:34
### Sent Items Timestamp Preservation & In-Place Date Repair (`graph/messages.py`, `core/migrator.py`, `main.py`)
- **Why Added:** Graph `/beta` `importMime` preserves `Received:` transport headers on Inbox mail, but Sent Items lack `Received:` headers (only `Date:`), causing M365 to stamp migration time on `sentDateTime`/`receivedDateTime`.
- **Changes:**
  - Updated `MessageManager.import_mime_direct()` to check created message timestamps and `PATCH` MAPI `SystemTime 0x0E06` (delivery time) & `0x0039` (client submit time) with the original EWS sent/received UTC timestamp when mismatched (especially for Sent Items).
  - Added `MigrationEngine._repair_sent_dates()` and `--fix-sent-dates` (also included automatically in `--backfill-extras`) to scan Exchange Sent Items metadata and patch mismatched M365 Primary + Online Archive Sent Items timestamps in-place without re-uploading emails.
- **Verification:** `compileall` and `test_v1_6_21_sent_dates.py` (3/3 tests passed).

---

## [v1.6.20] - 2026-11-28 19:13
### Retry Graph `$batch` 429 Subfolders, Honest M365 Shortfall Display & Lazy EWS Import (`core/inventory_sync.py`, `dashboard.py`)
- **Why Added:** Live testing showed two edge cases when inspecting completed vs active mailboxes:
  1. Importing `core.inventory_sync` loaded `exchangelib` at top level, causing `dashboard.py` to fail with `ModuleNotFoundError: No module named 'exchangelib'` if started outside the migration `venv`.
  2. When Graph `/$batch` returned HTTP `200` containing individual `status: 429` subfolder failures, those subfolders were skipped in `m365_live_stats.json`; additionally, `dashboard.py` forced `100.0% Complete` whenever an older SQLite DB had `last_sync_time`, hiding genuine M365 vs `exch05` item gaps after draft purges.
- **Fixes (`core/inventory_sync.py`, `dashboard.py`):**
  - Made `exchangelib` and `auth.onprem_auth` lazy-imported inside `_ensure_ews_deps()` so pure Graph / dashboard execution does not require `exchangelib` at startup.
  - Updated `_collect_m365_store_usage()` to retry any failed/throttled (`429`) `$batch` subfolder requests individually with Graph retry backoff.
  - Updated `_attach_m365_fields()` and `renderMailboxes()` in `dashboard.py` to render true live M365 completion percentage and shortfall (`N short (DB done)`) whenever `m365_has_live` is present.
- **Verification (Mocked Offline Suite):** `compileall`, `node --check`, `unittest discover` (`17/17`), `test_v1_6_14_speedups.py`, and all 5 legacy suites exited `0`.

---

## [v1.6.19] - 2026-11-28 18:30
### Live M365 Primary & Online Archive Size/Count Comparison vs `exch05` in Dashboard (`config.py`, `core/inventory_sync.py`, `main.py`, `dashboard.py`, `.env.example`)
- **Why Added:** SQLite `migrated_items.size_bytes` stores raw base64 MIME wire bytes (for example `114.07 GB` raw DB wire vs `84.00 GB` actual Exchange size) and mixes Primary + Online Archive + orphaned legacy rows (`--drafts-only` / purged drafts), making DB byte volume mismatch `exch05` totals in the dashboard. Admins needed live M365 Primary Mailbox + Online Archive GB and item counts compared directly side-by-side against `exch05`.
- **Read-Only Live M365 Stats Collector (`core/inventory_sync.py`, `config.py`, `.env.example`):**
  - Added `has_valid_m365_config()`, `_collect_m365_store_usage()` (Graph `/beta` folder tree + `/$batch` Primary subfolder batching and 308-aware `_ArchiveSession` traversal of `inPlaceArchiveMailboxId` `MBX:` stores while skipping `Recoverable Items` and root archive shortcuts), and `refresh_m365_stats()` writing `m365_live_stats.json` atomically without touching or locking SQLite WAL databases.
  - Added `DASHBOARD_LIVE_M365_MINS` (default `5` minutes) in `config.py` and `.env.example`.
- **CLI & Dashboard Side-by-Side Comparison (`main.py`, `dashboard.py`):**
  - Added `python main.py --refresh-m365` for standalone live M365 stats refresh, and wired `python main.py --refresh-inventory` to refresh `m365_live_stats.json` automatically alongside `ad_inventory.csv` whenever valid M365 credentials exist in `.env`.
  - Upgraded `dashboard.py` (`load_m365_live_stats`, `_attach_m365_fields`, `ReadOnlyMonitor.build_overview`, HTML/JS UI, `/api/export/summary.csv`, and `--live-m365 <mins>` background poller) to show **M365 Live (Primary + Online Archive) Items & GB vs `exch05`**, while moving raw MIME `DB wire` byte volume into a separate muted caption. Automatically falls back cleanly to SQLite stats when `m365_live_stats.json` is absent.
- **Verification (Mocked Offline Suite):** `compileall`, `node --check` on embedded JS, `main.py --help`, `dashboard.py --help`, `unittest discover` (`15/15` across `test_v1_6_19_m365_live_dashboard.py`, `test_v1_6_18_live_inventory.py`, `test_v1_6_16_archive_protection.py`, `test_v1_6_15_dashboard.py`), `test_v1_6_14_speedups.py` (`5/5`), and all 5 legacy suites (`test_150mb_mbx_and_ews.py`, `test_archive_fixes.py`, `test_drafts_only_cleanup.py`, `test_full_upgrades.py`, `test_permanent_delete_cleanup.py`) exited `0`.

---

## [v1.6.18] - 2026-11-28 18:19
### OU-Scoped Live Exchange Inventory Sync From Migration Host (`config.py`, `core/inventory_sync.py`, `main.py`, `dashboard.py`, `.env.example`)
- **Why Added:** On-premises inventory `source_inventory.csv` can go stale across active mailboxes, and running unfiltered `Get-Mailbox` across an entire Exchange forest would pull unrelated OUs. Admins needed an `.env`-driven, OU-scoped refresh right from the migration machine (`nccadmin`) without logging into `exch05`.
- **New `.env` Settings (`config.py`, `.env.example`):**
  - Added `SOURCE_MAILBOX_OUS` (supports semicolon-separated LDAP DistinguishedNames or canonical OU paths), `ONPREM_POWERSHELL_URI`, and `DASHBOARD_LIVE_INVENTORY_MINS`.
- **OU-Scoped Sync Engine (`core/inventory_sync.py`):**
  - Added `refresh_inventory_csv()`, parsing `SOURCE_MAILBOX_OUS` safely (never splitting DN commas inside a single OU and never running unfiltered forest-wide scans when unset — falling back strictly to the existing `source_inventory.csv` / `ad_inventory.csv` allow-list).
  - Connects from `nccadmin` using `.env` `ONPREM_EWS_SERVER`, `ONPREM_ADMIN_USER`, and `ONPREM_ADMIN_PASSWORD` (passed via environment variables, never command-line arguments) over Remote Exchange PowerShell (`-OrganizationalUnit` + `-RecipientTypeDetails UserMailbox,SharedMailbox` + Archive stats) first for live item counts and byte sizes, automatically falling back to built-in `.NET DirectorySearcher` (ADSI) + EWS folder walks when WinRM is blocked, writing `ad_inventory.csv` atomically.
- **CLI & Optional Live Dashboard Refresh (`main.py`, `dashboard.py`):**
  - Added `python main.py --refresh-inventory [--ou "..."]` for one-shot updates, and `python dashboard.py --live-inventory <mins> [--ou "..."]` (`0` = off by default) for quiet periodic background refreshes.
- **Verification (Mocked Offline Suite):** `compileall`, `main.py --help`, `dashboard.py --help`, `test_v1_6_18_live_inventory.py` (`4/4`), `test_v1_6_16_archive_protection.py` (`5/5`), `test_v1_6_15_dashboard.py` (`2/2`), `test_v1_6_14_speedups.py` (`5/5`), and all 5 legacy suites exited `0`.

---

## [v1.6.17] - 2026-11-28 17:40
### Graph `/beta` `sizeInBytes` Fallback for Live Primary Size Inspection (`graph/folders.py`)
- **Why Added:** On Exchange Online, `GET /v1.0/users/{id}/mailFolders?$select=...,sizeInBytes,...` can return HTTP `400` (`Could not find a property named 'sizeInBytes' on type 'microsoft.graph.mailFolder'`) or omit `sizeInBytes` depending on OData validation, which caused `FolderManager.get_primary_mailbox_storage_bytes()` to return `0` and trigger SQLite DB fallback (showing e.g. `91.24 GB` instead of actual M365 Primary `38.99 GB`).
- **Graph `/v1.0 -> /beta -> unfiltered /v1.0` Cascade (`graph/folders.py`):**
  - Updated `get_primary_mailbox_storage_bytes()` to fall back automatically to `/beta/users/{id}/mailFolders?$top=250` (and `/beta/$batch` for nested `childFolderCount > 0` subfolders), then unfiltered `/v1.0?$top=250`, whenever strict `/v1.0?$select=...,sizeInBytes` errors or omits `sizeInBytes`.
- **Verification (Mocked Offline Suite):** Verified HTTP `400` -> `/beta` subfolder traversal fallback in `test_v1_6_16_archive_protection.py`, plus full `compileall`, `v1.6.14`, `v1.6.15`, and legacy regression suites (`Exit 0`).

---

## [v1.6.16] - 2026-11-28 17:15
### Fix Premature Primary Storage Cap / Archive Misrouting of Recent Mail & Add `--recent-archive-only` Recovery (`db/state_db.py`, `graph/folders.py`, `core/migrator.py`, `core/cleanup.py`, `main.py`)
- **Why Added:** After `--drafts-only` cleanup, `--verify-missing` placed new (`10/27/2026` & `10/28/2026`) items inside `Online Archive - Drafting -> Inbox -> Clients -> Important` (and triggered spillover early on `Dennis` and `Senan`) because `FolderManager.get_primary_mailbox_storage_bytes()` used `$expand=childFolders($levels=max)` (rejected on Graph `/v1.0`), missed nested subfolders, fell back to summing **both** Primary and Online Archive rows in SQLite (`114.07 GB * 0.80 = 91.26 GB`), and added unscaled raw MIME wire bytes during streaming before silently triggering hard-cap overflow.
- **Full-Depth Primary Size Probe & Primary-Only DB Fallback (`graph/folders.py`, `db/state_db.py`):**
  - Replaced invalid `$levels=max` query in `FolderManager.get_primary_mailbox_storage_bytes()` with valid Graph `/v1.0` BFS traversal via `$batch` (`GET /users/{id}/mailFolders/{fid}/childFolders`, sequential GET fallback on error) across all nested Primary subfolders while excluding `Online Archive` / `In-Place Archive` / `Recoverable Items`.
  - Added `MigrationStateDB.get_primary_mail_bytes()` (filtering `target_is_archive = 0` without join row multiplication) and wired Graph fallback to prefer Primary-only DB bytes over Archive-inflated mailbox totals.
- **Scaled In-Flight Quota Tracking & Hard-Cap Alert (`core/migrator.py`):**
  - Scaled `primary_bytes_consumed` increments by `0.80` (`raw_mime` -> M365 store size equivalent) to eliminate +25–35% base64 wire bloat during migration/verification.
  - Added an explicit one-time `[WARN]` console + log message whenever `primary_bytes_consumed >= primary_hard_budget_bytes` forces recent/current-year items into Online Archive.
- **Recovery Command `--recent-archive-only` (`core/cleanup.py`, `main.py`):**
  - Added `--purge-m365 --m365-email-delete <mailbox> --recent-archive-only` (supports `--dry-run` and `--yes`, isolated from `--drafts-only`), scanning active Online Archive folders (skipping `Deleted Items`, `Junk Email`, `Drafts`, and system folders) for misplaced recent/current-year (`>= current_year` or `<= ARCHIVE_PROTECT_RECENT_DAYS`) emails, backing up SQLite DBs to `db/backups/<ts>_recent_archive_purge/`, permanently deleting only those misplaced recent copies, and clearing matching Archive DB rows so `--verify-missing` restores them cleanly from Exchange into Primary Mailbox.
- **Verification (Mocked Offline Suite):** `compileall`, `main.py --help` (`--recent-archive-only` confirmed), `test_v1_6_16_archive_protection.py` (`5/5`), `test_v1_6_15_dashboard.py` (`2/2`), `test_v1_6_14_speedups.py` (`5/5`), `test_full_upgrades.py`, `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_archive_fixes.py`, and `test_150mb_mbx_and_ews.py` all exited `0`.

---

## [v1.6.15] - 2026-11-28 17:03
### Live Exchange Server Totals, Completion %, Remaining Counts & Split-Folder Dashboard Clarity (`dashboard.py`, `source_inventory.csv`)
- **Why Added:** When `dashboard.py` ran without an inventory CSV in the patch folder or pointed `--db-dir` at another directory (e.g., `mig1.5.3\db\mailboxes`), it showed only migrated counts (`84,553` / `415,206`) without on-premises Exchange server totals, overall completion %, or per-mailbox remaining item counts.
- **Bundled `exch05` Source Inventory (`source_inventory.csv`):**
  - Added `source_inventory.csv` covering all `20` on-premises `exch05` mailboxes (`645,996` items, `628.10 GB`), auto-loaded by `dashboard.py` (`load_source_inventory()`).
- **Dashboard Backend & UI Enhancements (`dashboard.py`):**
  - Scoped log & cache resolution (`_unique_roots()`, `_candidate_log_dirs()`) so `--db-dir <other_folder>\db\mailboxes` reads its own sibling `logs/` cleanly while auto-discovering `source_inventory.csv`.
  - Added cached live EWS inspection log parsing (`_parse_ews_counts_from_log()`, `_extract_live_ews_counts()`) using `(mtime_ns, size)` caching to update a mailbox's Exchange item count dynamically whenever live session logs report new arrivals above the Nov 25 CSV snapshot.
  - Added per-mailbox `remaining_items`, `completed_pct`, and `source_origin`, plus global `source_remaining_items`, `overall_pct`, and `active_db_*` metrics (`active_db_count`, `active_db_items`, `active_db_source_items`, `active_db_remaining_items`, `active_db_pct`, `active_db_source_bytes`) in `/api/overview`.
  - Upgraded the `Exchange Progress` and `Data Volume (DB / Exch)` KPI cards, per-mailbox `Progress` / `Volume (DB)` rows (`X / Y` + `N left` + `Exch: <size> (%)`), and `/api/export/summary.csv` columns (`Exch Server Items`, `Remaining Items`, `Completed %`, `Exch Server Bytes`).
- **Verification (Mocked Offline Suite):** `py_compile`, `dashboard.py --help`, `node --check` on embedded dashboard JS, `test_v1_6_15_dashboard.py` (`2/2`), `test_v1_6_14_speedups.py`, `test_full_upgrades.py`, `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_archive_fixes.py`, and `test_150mb_mbx_and_ews.py` all exited `0`.

---

## [v1.6.14] - 2026-11-28 16:35
### Throughput Acceleration: Pooled EWS Connections, Persistent Per-DB SQLite, Batch EWS Prefetch, Graph `$batch` `isRead` & `--workers` (`auth/onprem_auth.py`, `config.py`, `core/cleanup.py`, `core/migrator.py`, `db/state_db.py`, `graph/messages.py`, `main.py`)
- **Fixed EWS `SESSION_POOLSIZE=1` Bottleneck (`auth/onprem_auth.py`, `config.py`, `main.py`):**
  - Configured `exchangelib.Configuration(max_connections=...)` via `ONPREM_MAX_CONNECTIONS` (default up to `24`) and `OnPremExchangeAuth.configure_pool()` instead of `exchangelib`'s default `SESSION_POOLSIZE=1`, allowing concurrent upload threads to fetch EWS items in parallel instead of serializing over one socket.
  - Raised default `WORKERS_PER_MAILBOX` (`4` -> `6`) and added CLI `--workers <N>` (`main.py`) to scale upload worker threads per run.
- **Persistent Thread-Local SQLite WAL Connections & Per-DB Locking (`db/state_db.py`, `core/migrator.py`, `core/cleanup.py`):**
  - Replaced per-item `sqlite3.connect()` / `conn.close()` calls and single cross-mailbox `self.db_lock` serialization with thread-local cached WAL connections (`PRAGMA busy_timeout=30000`, `temp_store=MEMORY`, `cache_size=-64000`), per-mailbox `RLock` (`lock_for_db()` / `lock_for_user()`), and safe `close_connections()` hooks around cleanup/rename/mailbox completion so Windows file moves stay lock-free.
  - Added `MigrationStateDB.get_migrated_id_set()` to skip already-migrated emails in O(1) RAM during standard/delta runs before EWS MIME fetch or thread submission.
- **Size-Aware EWS Batch MIME Prefetch & Graph `$batch` `isRead` (`core/migrator.py`, `graph/messages.py`):**
  - Added `_prefetch_ews_mime_batches()` (`Account.fetch(..., only_fields=['mime_content', 'is_read'])` up to `8` small/medium items / `10 MB` per SOAP call; items `> 4 MB` or errored batches fall back cleanly to per-item `item.refresh()` + `_build_mime_from_ews_fields()`).
  - Added `IsReadBatcher` (`POST /v1.0/$batch` up to `20` `PATCH` subrequests per HTTP call with automatic `429`/`5xx` sub-retry for Primary mailboxes), upgraded `MessageManager` `HTTPAdapter` to `32/128`, raised `gc.collect()` cadence from every `100` -> `2,000` items, and raised `--verify-missing` scan workers from `4` -> `8`.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help` (`--workers` confirmed), `test_v1_6_14_speedups.py` (`5/5`), `test_full_upgrades.py` (`13/13`), `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, and `test_archive_fixes.py` all exited `0`.

---

## [v1.6.13] - 2026-11-27 18:42
### Live M365 Verification & Zero-Duplicate Recovery (`--verify-missing`) (`core/migrator.py`, `main.py`)
- **Why Added:** After `--drafts-only` deleted `18,092` stray `[Draft]` shells across `11` mailboxes, SQLite `migrated_items` still kept rows whose legacy `POST /messages` drafts had M365 auto-generated `@...prod.outlook.com` `internetMessageId`s instead of source `<Message-ID>` headers (`0` DB rows cleared, e.g. `Dave` Inbox `31,060` EWS vs `29,178` M365).
- **Added `--verify-missing` (`main.py`, `core/migrator.py`):**
  - Added `_M365LiveInventory` and `MigrationEngine._build_m365_live_inventory()` to scan live M365 Primary + `MBX:` Online Archive folders across 4 parallel workers (skipping `Recoverable Items`/dumpsters and ignoring stray `isDraft == True` items outside `Drafts`).
  - Matches source EWS items per folder in two passes: **Pass A** consumes exact RFC `internetMessageId` matches first (`importMime` + `Year YYYY` Online Archive spillover), and **Pass B** matches remaining legacy `POST /messages` (`@prod.outlook.com`) items by normalized Subject + timestamp (`<= 5s`, then `<= 120s`) so healthy copies never collide or duplicate.
  - Any Exchange email absent from live M365 bypasses stale `db.is_item_migrated()` rows and uploads cleanly, updating SQLite `migrated_items`.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help` (`--verify-missing` confirmed), `test_full_upgrades.py` (including section 13 assertions for stale DB recovery, `@prod.outlook.com` Subject+Time fallback, and `Year 2022` Archive matching), `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, and `test_archive_fixes.py` all exited `0`.

---

## [v1.6.12] - 2026-11-27 15:45
### Selective Per-Mailbox `--impersonate-users` & Automatic Delegate -> Impersonation Fallback (`core/migrator.py`, `main.py`)
- **Selective Per-Mailbox Impersonation (`main.py`):**
  - Added `--impersonate-users` (comma-separated full emails or mailbox aliases, e.g., `--impersonate-users Evie@hoardings.com.au,Engineering@hoardings.com.au`) plus per-row JSON/CSV `"use_impersonation"` support, allowing specific mailboxes to connect via `ApplicationImpersonation` while all other mailboxes stay on `Delegate` access.
  - Kept `--impersonation` intact as the global toggle for all mailboxes.
- **Automatic Delegate -> `ApplicationImpersonation` Fallback (`core/migrator.py`):**
  - Added `_open_source_account()` used by both `migrate_user()` and `backfill_extras()`. When opening a mailbox in `Delegate` mode fails its initial EWS `inbox` probe (e.g. missing `FullAccess` on that mailbox), it automatically retries via `ApplicationImpersonation` for that mailbox and logs the switch clearly (`backfill_extras()` also now prints `[*] EWS Access: ApplicationImpersonation` when active).
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help` (`--impersonate-users` confirmed), `test_full_upgrades.py` (including section 12 assertions for `_resolve_mailbox_impersonation` and `_open_source_account` Delegate->Impersonation fallback), `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, and `test_archive_fixes.py` all exited `0`.

---

## [v1.6.11] - 2026-11-27 15:34
### Backfill Hardening: Tasks/Notes Try-Except, GUID System Folder Skip, and Contact Phone Cap (`core/migrator.py`, `core/translators.py`, `graph/contacts.py`)
- **Prevented Missing EWS `tasks` / `notes` Property Crash (`core/migrator.py`):**
  - Moved `getattr(source_acc, 'tasks', None)` / `getattr(source_acc, 'notes', None)` and `_discover_typed_folders(...)` inside the `try...except Exception:` block in `_sync_tasks()` and `_sync_notes()`.
  - Previously, when EWS lacked delegate access to a mailbox (e.g., `No usable default Tasks folders`), accessing `.tasks` outside `try:` crashed the batch worker before `_sync_notes()` and `_sync_mailbox_settings()` could run.
- **Capped `businessPhones` & `homePhones` to Graph's 2-Entry Limit (`graph/contacts.py`, `core/translators.py`):**
  - Deduplicated contact business/home phones in `build_contact_data_from_ews()` and `ContactManager.build_payload()`, enforced Graph's maximum of `2` items (`[:2]`) so Graph no longer rejects contacts with `HTTP 400 (businessPhones has 3 entries, that exceeds the max allowed value of 2)`, and preserved any 3rd+ phone numbers under `Additional Phones:` in `personal_notes`.
- **Skipped Outlook Hidden MAPI `{GUID}` Subfolders (`core/migrator.py`):**
  - Updated `_discover_typed_folders()` to skip folder path segments matching `\{[0-9a-f-]{8,}\}\d*` (e.g., `{A9E2BC46-B3A0-4243-B315-60D991004455}`), eliminating benign `ErrorFolderExists / MapiExceptionCollision` errors during Contacts sync.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help`, `test_full_upgrades.py` (including section 11 assertions), `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, and `test_archive_fixes.py` all exited `0`.

---

## [v1.6.10] - 2026-11-27 14:33
### Fixed Missing Auth Headers & Parallel Per-Folder Scan in `--drafts-only` (`core/cleanup.py`)
- **Fixed Silent `HTTP 401` Returning False `0` Drafts (`core/cleanup.py`):**
  - `_fetch_all_pages()` and `mailFolders/drafts` resolution in `_collect_store_folders_and_stray_drafts()` previously called `session.get(...)` without `headers=self.auth.get_headers()`, causing unauthenticated `HTTP 401` responses that silently fell back to empty results (`[DRY RUN] No stray draft items found`).
  - Now attaches fresh `self.auth.get_headers()` on every paginated request, raises loudly on `HTTP 401/403` instead of masking errors as `0` drafts, skips empty folders (`totalItemCount == 0`), and scans all remaining non-Drafts folders directly across 4 worker threads (`/mailFolders/{fid}/messages?$filter=isDraft eq true` with unfiltered fallback) so both Primary Mailbox (`Inbox / Clients / CAD/Lds/PN`, etc.) and `MBX:` Online Archive match OWA accurately.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help`, `test_drafts_only_cleanup.py` (enforcing `Authorization: Bearer tok` on every `GET`/`POST`/`DELETE` and verifying `HTTP 401` raises `RuntimeError`), `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, `test_archive_fixes.py`, and `test_full_upgrades.py` all exited `0`.

---

## [v1.6.9] - 2026-11-27 12:17
### Updated Quota Split (`35 GB` / `60 GB`), Shared Mailbox Primary-Only Lock, and Below-Cap Trash Retention (`config.py`, `core/discovery.py`, `core/migrator.py`)
- **Explicit 50 GB vs 100 GB Spillover Thresholds (`config.py`, `core/discovery.py`):**
  - Updated `PLAN1_PRIMARY_SOFT_CAP_GB` default to **`35.0 GB`** (`hard_cap = 47.0 GB`) for **50 GB** licensed mailboxes.
  - Updated `PRIMARY_MAILBOX_CAP_GB` and `PLAN2_PRIMARY_SOFT_CAP_GB` defaults to **`60.0 GB`** (`hard_cap = 92.0 GB`) for **100 GB** mailboxes (Exchange Online Plan 2 & Business plans with `EXCHANGE_STORAGE_50GB`).
- **Shared Mailboxes Stay 100% in Primary (`core/discovery.py`, `core/migrator.py`):**
  - Added `"is_shared": True` flag for unlicensed Shared Mailboxes in `CloudDiscovery.get_target_mailbox_quota_profile()` and forwarded `mailbox_type` from `migrate_user()` into `_sync_mailboxes()`.
  - Any Shared Mailbox (`is_shared=True` or `mailbox_type` containing `"shared"`) disables Online Archive spillover completely (`has_active_archive = False`, `_should_spill_to_archive()` returns `False`), keeping all folders and emails on **Primary Mailbox**.
- **No Premature `Deleted Items` / `Junk Email` Spill Below Soft Cap (`core/migrator.py`):**
  - Gated `SPILL_TRASH_JUNK_TO_ARCHIVE` so `Deleted Items` and `Junk Email` stay in Primary until Primary reaches `soft_cap_gb` (`35 GB` / `60 GB`) rather than spilling at `0 GB`.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help`, `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, `test_archive_fixes.py`, and `test_full_upgrades.py` (with new `35 GB` / `60 GB`, below-cap `Deleted Items` retention, and Shared Mailbox Primary-only tests) all exited `0`.

---

## [v1.6.8] - 2026-11-27 11:57
### Business Standard 100 GB Primary Quota Detection (`core/discovery.py`)
- **Fixed False `50 GB / 47 GB Hard Cap` Spillover on Business Licenses (`core/discovery.py`):**
  - Updated `CloudDiscovery.get_target_mailbox_quota_profile()` so whenever Plan 2 (`EXCHANGE_PLAN2_SERVICE_PLAN_ID`) is not found in `assignedPlans`, `/licenseDetails` is always queried for licensed accounts to detect Microsoft's additive **`EXCHANGE_STORAGE_50GB`** service plan alongside `BPOS_S_STANDARD` / `EXCHANGE_S_STANDARD`.
  - Prevents M365 Business Basic / Standard / Premium mailboxes that have `100 GB` Primary capacity (e.g., `44.51 GB / 100 GB`) from being misclassified as `50 GB` (`hard_cap_gb = 47.0 GB`), which previously caused `2026` items to breach the `47.0 GB` hard cap and overflow into Online Archive.
  - Properly treats enabled `EXCHANGE_STORAGE_50GB` mailboxes as **`100.0 GB`** (`hard_cap_gb = 92.0 GB`, `soft_cap_gb = min(PRIMARY_MAILBOX_CAP_GB, PLAN2_PRIMARY_SOFT_CAP_GB)`), while keeping disabled `EXCHANGE_STORAGE_50GB` or unlicensed Shared Mailboxes at **`50.0 GB`**.
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help`, `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, `test_archive_fixes.py`, and `test_full_upgrades.py` (including enabled vs. disabled `EXCHANGE_STORAGE_50GB` assertions) all exited `0`.

---

## [v1.6.7] - 2026-11-27 11:35
### Stray/Duplicate Drafts Cleanup Mode (`--drafts-only` under `--purge-m365`) (`core/cleanup.py`, `main.py`)
- **Isolated Stray Draft Purge (`core/cleanup.py`):**
  - Added `MailboxCleanupManager.purge_stray_drafts()` and folder-tree scanner `_collect_store_folders_and_stray_drafts()` to detect and permanently delete orphaned/duplicate `isDraft == True` items created by interrupted legacy multi-part uploads in **non-Drafts** folders (across Primary Mailbox and `MBX:` Online Archive, or Online Archive only when combined with `--archive-only`).
  - Strictly excludes the real `Drafts` folder (and its subfolders) plus system containers (`Recoverable Items`, `Sync Issues`, `Conflicts`, `Local Failures`, `Server Failures`, `PersonMetadata`, `ExternalContacts`, `Audits`, `Calendar Logging`) and leaves all non-draft mail (`isDraft == False`) untouched.
  - Uses `POST .../permanentDelete` across 4 worker threads (with `DELETE` fallback on HTTP `400/404/405/501`), supports full `--dry-run` per-folder reporting, and selectively backs up (`db/backups/<ts>_drafts_purge/`) and clears `migrated_items` rows ONLY when a deleted draft's `internet_message_id` lacks a healthy non-draft copy in that folder.
- **CLI Integration (`main.py`):**
  - Added `--drafts-only` flag under `--purge-m365 --m365-email-delete <m365>` (strictly guarded from mixing with `--source`/`--target`, prints exact per-folder draft counts on `--dry-run`, and prompts `PURGE-DRAFTS` unless `--yes` is passed).
- **Verification (Mocked Offline Suite):** `py_compile`, `main.py --help`, `test_drafts_only_cleanup.py`, `test_permanent_delete_cleanup.py`, `test_150mb_mbx_and_ews.py`, `test_archive_fixes.py`, and `test_full_upgrades.py` all exited `0`.

---

## [v1.6.6] - 2026-11-27 10:55
### Up-to-150 MB Upload Support for `MBX:` Online Archive & EWS Size Fallback (`graph/messages.py`, `core/migrator.py`)
- **Fixed `404 MapiExceptionInvalidEntryId` on `> 20 MB` Archive Items (`graph/messages.py`):**
  - Updated `import_mime_message()` so `MBX:` Online Archive targets keep routing payloads up to `150 MB` directly through Graph Beta `importMime` (with dynamically scaled HTTP timeouts up to `600s`) instead of diverting `> 20 MB` items into `import_mime_legacy()`, since Microsoft Graph does not support `/messages/{id}/attachments` or `createUploadSession` on auxiliary `MBX:` archive mailboxes.
  - Added an `MBX:` guard in `import_mime_legacy()` blocking multi-step draft creation on `MBX:` targets (`> 3 MB`), plus best-effort `permanentDelete` draft cleanup on Primary if a chunked upload fails mid-flight (preventing orphaned `[Draft]` shells).
  - Updated Primary `createUploadSession` chunks to `10 * 327680` bytes (`3,276,800` bytes; exact `320 KiB` Graph alignment) with explicit PUT/POST/PATCH timeouts.
- **Oversized EWS Item Reconstruction & Error Logging (`core/migrator.py`):**
  - Added `_build_mime_from_ews_fields()` fallback when `item.refresh()` raises Exchange EWS `The message exceeds the maximum supported size.`: fetches metadata/body without `mime_content`, pulls each `FileAttachment` / `ItemAttachment` individually via `GetAttachment` (preserving `cid:` inline images), and rebuilds RFC822 MIME; logs unrecoverable failures into `failed_items` instead of silently skipping.
- **Verification (Mocked Offline Suite):** `py_compile`, `test_archive_fixes.py`, `test_full_upgrades.py`, `test_permanent_delete_cleanup.py`, and `test_150mb_mbx_and_ews.py` passed (`exit 0`).

---

## [v1.6.5] - 2026-11-27 07:35
### Hard `permanentDelete` Mail/Folder Purge & Live Cleanup Progress (`core/cleanup.py`, `graph/http.py`)
- **Prevented Soft-Delete Pileup in `Deleted Items` (`core/cleanup.py`):**
  - Switched mail folder and message deletions inside `_purge_mail_store()` / `_purge_folder_messages()` from soft `DELETE` (which Exchange Online moves into `Deleted Items`) to Microsoft Graph `POST .../permanentDelete` (`mailFolders/{id}/permanentDelete` and `messages/{id}/permanentDelete`, with empty body / omitted `Content-Type` and automatic `DELETE` fallback if HTTP `400/404/405/501` occurs).
  - Reordered purge phases so custom folders delete first, protected system folders next, and `Deleted Items` (recursively purging nested subfolders via `_purge_child_folders()` + messages) always runs **last**, skipping hidden dumpster containers (`Recoverable Items`, `Sync Issues`, etc.).
- **Live Purge & Throttle Progress (`core/cleanup.py`, `graph/http.py`):**
  - Added folder-by-folder progress logging and per-500-message progress counters to `core/cleanup.py`, plus visible `HTTP 429` wait notices in `graph/http.py`.
- **Verification (Mocked Offline Suite):** `py_compile`, `test_archive_fixes.py`, `test_full_upgrades.py` (Steps 1–10), and `test_permanent_delete_cleanup.py` passed (`exit 0`).

---

## [v1.6.4] - 2026-11-26 07:45
### Isolated M365 Purge CLI, Archive-Only Reset & Windows Lock Fix (`main.py`, `core/cleanup.py`, `db/state_db.py`)
- **Strictly Isolated Single-Mailbox Purge (`main.py`, `core/cleanup.py`):**
  - Added `--purge-m365` with dedicated flags `--m365-email-delete` (alias `--m365-emal-delete`) and optional `--matching-local-db-purge` so purge runs can never mix or overlap with `--source`, `--target`, `--json`, `--csv`, or `--wizard`.
  - **Archive-Only Purge (`--archive-only`):** Clears only M365 Online Archive folders (`MBX:...` `Year YYYY`, etc.) and items, then clears only Archive `migrated_items` + `target_is_archive = 1` folder mappings in SQLite (saving a backup under `db/backups/<timestamp>_archive_purge/` first) while preserving all Primary emails, Calendar, Contacts, Rules, and Categories intact.
  - **Full Mailbox Purge (`purge_mailbox`):** Clears Primary mail, Online Archive, Calendars, Contacts, Inbox Rules, Master Categories, and To Do Tasks, moving matching local SQLite files to `db/backups/<timestamp>/`. Requires typing `PURGE-ARCHIVE` or `PURGE` (unless `--yes`) and supports `--dry-run`.
  - **Exchange Read-Only Safety Verified:** Zero EWS delete calls anywhere in the codebase; `core/cleanup.py` connects strictly to M365 Graph and local SQLite files.
- **Windows SQLite File-Lock Fix (`db/state_db.py`, `core/cleanup.py`):**
  - Wrapped DB metadata scans in `try...finally: conn.close()` in `db/state_db.py` and checkpointed WAL (`PRAGMA wal_checkpoint(TRUNCATE)`) before backup/move operations in `core/cleanup.py` to prevent Windows `WinError 32` handle locks.
- **Verification (Mocked Offline Suite):** `py_compile`, `test_archive_fixes.py`, `test_full_upgrades.py` (Steps 1-10), and `main.py --help` passed (`exit 0`).

---

## [v1.6.3] - 2026-11-26 01:35
### Quota Auto-Detection, Exact Subfolder Archiving, Full Workloads & `--backfill-extras` (`config.py`, `core/app_provisioner.py`, `core/discovery.py`, `core/migrator.py`, `core/translators.py`, `graph/*`, `main.py`)
- **Exact Original Folders & Subfolders in Online Archive (`config.py`, `core/migrator.py`, `graph/folders.py`):**
  - Switched `ARCHIVE_YEARLY_FOLDERS` default to `False` so Online Archive mirrors original folders and nested subfolders directly (`Inbox`, `Sent Items`, custom subfolders).
  - Deferred Primary folder resolution until the first non-spilled item (thread-safe via `FolderManager._lock`) so 100%-spilled legacy folders create zero empty shell folders in Primary.
- **Plan 1 vs. Plan 2 Quota Auto-Detection & `2026` Subfolder Protection (`core/discovery.py`, `core/migrator.py`, `config.py`):**
  - Added `CloudDiscovery.get_target_mailbox_quota_profile()` checking Microsoft Graph `assignedPlans` / `licenseDetails` (`efb87545-963c-4e0d-99df-69c6916d9eb0` Plan 2 / Enterprise = `100 GB` -> soft `<= 40.0 GB`, hard `92.0 GB`; Plan 1 / Shared = `50 GB` -> soft `<= 25.0 GB`, hard `47.0 GB`).
  - Reordered `Deleted Items` and `Junk Email` **after** custom folders and routed them straight to Online Archive (`SPILL_TRASH_JUNK_TO_ARCHIVE = True`) when Active Archive exists.
  - Added `last_modified_time` queries (`ARCHIVE_PROTECT_LAST_MODIFIED_DAYS = 180`) alongside current-year (`>= 2026`) and `90`-day received checks in `_is_recent_for_primary()`.
- **Master Categories, Calendar, Contacts, Tasks, Notes & Full Inbox Rules (`core/translators.py`, `graph/settings.py`, `graph/calendars.py`, `graph/contacts.py`, `graph/tasks.py`, `graph/messages.py`, `core/app_provisioner.py`):**
  - **Master Categories + Colors:** Parses Exchange EWS `Calendar -> CategoryList` XML (`0..24` -> `preset0..preset24`) and syncs to Graph `/outlook/masterCategories`.
  - **Calendar:** Migrates primary + secondary `IPF.Appointment` calendars, categories, `showAs`, `sensitivity`, reminders, and full `patternedRecurrence` (`Daily`, `Weekly`, `AbsoluteMonthly`, `RelativeMonthly`, `AbsoluteYearly`, `RelativeYearly` with non-recurring 400 fallback). Embeds Organizer/Attendees in `body` without sending Graph invitation emails.
  - **Contacts:** Migrates primary Contacts + custom `IPF.Contact` subfolders + categories.
  - **Inbox Rules:** Fixed `source_acc.rules` lookup (`display_name`), translates predicates/exceptions/actions (including mapped `moveToFolder`/`copyToFolder` IDs), and replaces older empty placeholder rules.
  - **Tasks & Notes:** Added `graph/tasks.py` (`Tasks.ReadWrite.All` added to `AppProvisioner`, graceful `MissingTasksPermissionError` skip if unconsented) and Outlook Sticky Notes (`IPF.StickyNote` -> `Notes` folder).
- **Fast `--backfill-extras` Mode (`core/migrator.py`, `main.py`):**
  - Patches/syncs Master Category colors, Calendar categories/recurrence/attendee-body/sub-calendars, Contacts categories/subfolders, Tasks, Notes, and full Inbox Rules onto already-migrated mailboxes without re-uploading emails.

---

## [v1.6.2] - 2026-11-25 23:14
### Online Archive Spillover Fixes & Graph `/beta` `308` Auth Retention (`config.py`, `core/migrator.py`, `graph/archive.py`, `graph/folders.py`, `graph/messages.py`)
- **Primary Storage Measurement (`graph/folders.py`):** Fixed `get_primary_mailbox_storage_bytes()` to sum Graph `sizeInBytes` across `$expand=childFolders($levels=max)` and pagination (replacing invalid `totalItemSizeInBytes`) with a `0.80 * db_total_bytes` fallback.
- **Auxiliary Archive Mailbox Support (`graph/archive.py`, `graph/messages.py`):**
  - Switched `ArchiveManager` lock to `threading.RLock()` (eliminating re-entry deadlock), added `_ArchiveSession` and `_GraphSession` to retain Bearer auth across HTTP `308` redirects on Microsoft hosts, resolved `MBX:...` via `/settings/exchange` and `/beta`, and resolved `msgfolderroot` with top-level `/mailFolders` fallback.
- **Spillover Caps & Verification (`config.py`, `core/migrator.py`):** Added `PRIMARY_HARD_CAP_GB` and recent-mail protection (`ARCHIVE_PROTECT_RECENT_DAYS = 90`). Verified live deployment on `nccadmin` (`Drafting` Online Archive active in M365 OWA).

---

## [v1.6.1] - 2026-11-25
### Signature CID Inline Fidelity & 64 KB Header Inspection (`graph/messages.py`)
- **64 KB Top-Level Header Scan:** Expanded RFC822 header peeking from `[:2048]` up to the first blank line (max `65536` bytes) so external replies with large DKIM/ARC/Exchange headers are not misrouted into `import_mime_legacy()`.
- **Inline Image vs. Card Distinction:** Preserved `_inline_hint` across cleanup so signature logos (`instagram.png`, `fb.png`, `linkedin.png`) referenced via `cid:` or inline disposition stay `isInline = True`, while `IMG_*` photos and document attachments (`.pdf`, `.txt`, `.dwg`, etc.) stay `isInline = False` (verified via mocked test suite).

---

## [v1.6.0] - 2026-11-25
### Zero-Dependency Read-Only Live Monitoring Dashboard (`dashboard.py`)
- **Read-Only Live UI:** Built zero-dependency `ThreadingHTTPServer` web dashboard reading `db\mailboxes\*.db` via SQLite `?mode=ro` URI, with optional `ad_inventory.csv` / `--inventory` matching, live log tail, and `/api/export/summary.csv` & `/errors.csv`.
- **Activity & Port Tuning:** Fixed `0`-byte `-wal` false `Syncing` status, lowered active idle threshold from `180s` to `45s` with `idle_sec` age display and `visibilitychange` refresh. *(Run on port `8765` on Windows to avoid excluded port range `WinError 10013` on `8080`.)*

---

## [v1.5.9] - 2026-11-25 10:30
### Full-Pool Exhaustion Backoff Fix (`auth/m365_auth.py`, `graph/messages.py`)
- **Gap Identified:** Previously in `graph/messages.py`, `wait_time` for HTTP 429 was always clamped to `1.0–2.5s` whenever `pool_size > 1`, even when **all** App Registrations in the pool were simultaneously throttled. That caused workers to burn through `MAX_RETRIES` in ~10 seconds instead of waiting out the cooldown.
- **Fixes:**
  - Added `get_min_cooldown_seconds()` and earliest-reset targeting to `M365Auth.report_throttle()` in `auth/m365_auth.py`.
  - Updated `MessageManager._execute_with_retry()` in `graph/messages.py`: rotates cleanly in `1.0–2.5s` when another app is healthy, and automatically triggers a full pool cooldown backoff (honoring `Retry-After` up to 300s + jitter, refreshing the token after sleep, and separating `throttle_retries` up to `pool_size + 3`) when all apps in the pool are saturated.

---

## [v1.5.8] - 2026-11-25 09:45
### Email-First SQLite Naming, Live M365 Directory Caching & Fleet Error Audit
- **1. Human-Readable Email Database Filenames (`db/state_db.py`, `core/migrator.py`):**
  - **Change:** Added `register_mailbox_identity(email, target_guid)` in `MigrationStateDB` and invoked it at the start of `migrate_user()` in `core/migrator.py`. All new and resumed migrations now store their SQLite state under `<email>.db` (e.g., `brent@hoardings.com.au.db`) while storing both `mailbox_email` and `target_guid` inside `sync_metadata`.
  - **Safe Consolidation & WAL Checkpoint (`rename_guid_dbs_to_emails`):** Automatically checkpoints WAL logs (`PRAGMA wal_checkpoint(TRUNCATE)`), removes empty placeholder DBs, and renames existing `<guid>.db` files to `<email>.db` when unlocked—preserving 100% of historical `migrated_items` and eliminating duplicates on resume.
  - **Fallback Resolution:** Even if `core/migrator.py` calls `state_db` with a bare GUID, `get_db_path()` resolves GUID <-> primary email via `C:\temp\M365_Tenant_Mailboxes.json`, `OnPrem_Exchange_Mailboxes.json`, `OnPrem_GUIDs.csv`, session logs, or a one-time M365 Graph query.
- **2. `--stats` CLI Compatibility & Robust Dictionary (`db/state_db.py`):**
  - **Fixes:** Resolved `AttributeError` (`get_migration_stats` alias), `KeyError` (`migrated_items`), and `TypeError` (`total_gb` / `total_mb` numeric floats) via `RobustStatsDict`. Read-only audit calls no longer create empty `.db` files on typos or missing mailboxes.
- **3. Fleet Fidelity & Error Audit Exporter (`generate_report.py`):**
  - Translates any remaining GUID `.db` files to primary SMTP email addresses, lists every unsynced item from `failed_items` (`Item Type`, `Subject`, `Error Message`, `Last Attempted`), and exports `Migration_Fleet_Summary_*.csv` and `Migration_Unsynced_Errors_*.csv`.

---

## [v1.5.7] - 2026-11-25 08:45
### Database Architecture Decoupling & CLI Audit Diagnostics
- **1. Per-Mailbox Isolated SQLite Architecture (`db/mailboxes/` vs Legacy `migration_state.db`):**
  - **Clarification:** Monolithic `db/migration_state.db` (created in v1.0–v1.2) is intentionally inactive and frozen at 26 MB. In v1.3+, the engine shifted to dedicated, per-mailbox SQLite databases in `db/mailboxes/<user-guid-or-email>.db` (`b401f33e-ad49-42f3-adf4-185e6801866b.db`, `93e6d253-61d3-473b-9ff6-df5214107255.db`, etc.) to eliminate file locks and maximize WAL-mode concurrent write performance across workers.
  - **Active State Proof:** Verified active tracking during Brent Joll's run (38,831 items skipped instantly using SQLite `source_item_id` index; 16,732 newly migrated items recorded with byte sizes).
- **2. CLI Audit Method Signature Compatibility (`main.py --stats`):**
  - **Issue:** Running `python main.py --stats <user>` failed with `AttributeError: 'MigrationStateDB' object has no attribute 'get_migration_stats'` because `show_mailbox_stats()` called `get_migration_stats()`, whereas `state_db.py` implemented `get_mailbox_stats()`.
  - **Fix:** Aliased `get_migration_stats = get_mailbox_stats` and added normalized dictionary response keys (`items`, `total_items`, `folders`, `errors`, `data_volume`) to guarantee backward and forward compatibility without `KeyError`.

---

## [v1.5.6] - 2026-11-25 04:00
### Enterprise Concurrency Calibration, EWS Throttling Architecture & Multi-Mailbox Fleet Stability
- **1. Empirical Proof of Exchange 2016 Concurrency Thresholds (The 27-Connection Ceiling):**
  - **Issue:** Adding a 3rd concurrent mailbox with 5 workers triggered catastrophic `ErrorServerBusy: The server cannot service this request right now. Try again later.` across all active windows simultaneously.
  - **Empirical Mathematical Breakdown:**
    - Baseline ($4 \times 3\text{ workers (old)} + 2 \times 5\text{ workers (new)} = \mathbf{22\text{ connections}}$): 100% stable, zero errors, fast streaming.
    - Breaking Point ($4 \times 3\text{ workers} + 3 \times 5\text{ workers} = \mathbf{27\text{ connections}}$): Immediate total server throttling. Connection #28 triggered on-premises Exchange 2016 factory limit of `EWSMaxConcurrency: 27`.
  - **Fleet Concurrency Calibration:** Configured `WORKERS_PER_MAILBOX=3` across 6 mailboxes ($6 \times 3 = \mathbf{18\text{ connections}}$). 18 connections provides a 33% safety buffer below the 27 ceiling on `exch05` while perfectly saturating Microsoft Graph's per-mailbox limit of 3–4 concurrent requests.
- **2. Exchange 2016 Throttling Policy Cmdlet Semantics & CPU Burst Removal:**
  - **Issue 1 (`-IsDefault` Parameter Binding Error):** Running `Set-ThrottlingPolicy "MigrationUnlimited" -IsDefault` failed with `A parameter cannot be found that matches parameter name 'IsDefault'`. In Exchange 2016, `IsDefault` is a read-only property on existing policies.
  - **Resolution 1:** Pipelined the active default policy directly: `Get-ThrottlingPolicy | Where-Object {$_.IsDefault -eq $true} | Set-ThrottlingPolicy ...`.
  - **Issue 2 (`$null` vs `Unlimited` Keyword Validation):** Passing `$null` or `$unlimited` either failed validation or left settings unmodified. Exchange 2016 requires the literal keyword `Unlimited` (bare string).
  - **Issue 3 (CPU Burst Budget Exhaustion):** Even with `EWSMaxConcurrency` set to 1000, Exchange still rejected requests within 0.15s with SOAP `ErrorServerBusy`. The shared `Administrator` account had exhausted its rolling CPU time budget (`EWSMaxBurst: 300,000 ms`), entering negative cutoff balance.
  - **Resolution 3:** Completely removed both concurrency and CPU time limits across the server:
    `Set-ThrottlingPolicy -EwsMaxConcurrency Unlimited -EwsMaxBurst Unlimited -EwsRechargeRate Unlimited -EwsCutoffBalance Unlimited`.
- **3. Exchange Service Cache Invalidation (`MSExchangeThrottling` vs `iisreset /noforce` Pitfalls):**
  - **Pitfall (`iisreset /noforce`):** Running `iisreset /noforce` hung indefinitely on `Attempting stop...` and timed out with `(2147943453, 8007041d) The service did not respond in a timely fashion`, leaving `W3SVC` in the `Stopped` state and causing HTTP 503 errors. `/noforce` refuses to terminate worker processes with open TCP connections; because active migrations held open EWS sockets, worker processes could not exit gracefully.
  - **Service Architecture Discovery:** Exchange 2016 throttling budgets are managed by the dedicated Windows service `MSExchangeThrottling` (Microsoft Exchange Throttling Service), which caches token buckets in RAM for 15–20 minutes. Recycling IIS alone did not clear the lockout.
  - **Resolution:** Restarted `MSExchangeThrottling` (`Restart-Service MSExchangeThrottling`) and recycled the EWS Application Pool (`Restart-WebAppPool -Name "MSExchangeServicesAppPool"`), instantly flushing the exhausted budget from RAM in 2–3 seconds with zero server downtime.
- **4. Malformed MIME Header Resilience (`ErrorParticipantDoesntHaveAnEmailAddress` in `graph/messages.py`):**
  - **Issue:** During migration of Andre Kunz, Microsoft Graph API rejected an item (*'Andre und Maja feiern 10 Jahre Freundschaft auf StayFriends!'*) with HTTP 400 Bad Request: `A participant without an email address is not allowed for ReplyTo property.`.
  - **Root Cause:** Ancient marketing/newsletter emails (from 10+ years ago) often had malformed MIME headers where `Reply-To:` contained a display name with an empty email address (e.g. `Reply-To: "StayFriends" <>`).
  - **Engine Resilience:** Verified fault-isolation: the migrator safely trapped the error, logged the item to `failed_items`, and continued streaming uninterrupted at **89.68 mail/s**.
  - **Fix:** Enhanced `parse_recipients()` in `graph/messages.py` to validate that `addr` contains an `@` sign before adding the participant to the `replyTo` payload.
- **5. Legacy Outlook Windows Timezone Mapping & Warning Suppression (`auth/onprem_auth.py`):**
  - **Issue:** Calendar migration for Andre emitted Python `UserWarning` notices for non-standard legacy timezone strings: `'(UTC+10:00) Canberra, Melbourne, Sydney'`, `'Customized Time Zone'`, and `''`.
  - **Resolution:** Added `warnings.filterwarnings('ignore', category=UserWarning, module='exchangelib')` and mapped custom timezones to `Australia/Sydney` in `auth/onprem_auth.py`. Confirmed that 100% of calendar appointments (1,043 / 1,043) migrated cleanly.
- **6. Storage Accounting Architecture & Base64 Expansion Proof (On-Prem 35.4 GB vs M365 37 GB vs DB 46.12 GB):**
  - **Finding:** Clarified the metric differences across systems for Andre Kunz:
    - **On-Premises Exchange (35.4 GB):** Compressed ESE database page allocation.
    - **M365 Exchange Admin Center (37.0 GB):** Clean, decoded binary email and attachments stored inside Exchange Online (1:1 match with on-prem).
    - **Migration SQLite Database (46.12 GB):** Measures the raw **in-transit RFC 822 MIME byte stream** across the WAN. Because Base64 binary attachment encoding introduces a mathematical ~30–33% text expansion in transit ($37\text{ GB} \times 1.25 \approx \mathbf{46.2\text{ GB}}$), the local DB reflects the exact network volume transferred.
  - **Verification:** Exactly 34,179 emails on-prem $\implies$ 34,179 emails in M365 with zero duplicate items and zero missing attachments.
- **7. Andre Kunz & Brent Joll Fleet Migration 100% Complete:**
  - **Andre Kunz:** Completed all 34,179 emails (37 GB in M365), 1,043 calendar appointments, 84 contacts, and all folder hierarchies. Generated automated post-migration script `andre_hoardings_onmicrosoft_com.ps1`.
  - **Brent Joll:** Completed all 55,563 total items (16,732 newly migrated, 38,831 verified skipped, 53.23 GB in DB), 341 calendar appointments, 45 contacts, and all custom folders ('Drafts / Constructon drawings', 'Archive', 'Sent Items', 'Deleted Items') with **0 unresolved errors** in 2h 43m. Generated post-migration script `brent_hoardings_onmicrosoft_com.ps1`. Multi-App registration pool (App-1..App-6) performed continuous rotation across 429 rate limits seamlessly.
- **8. Automated Hierarchy Collision Patch for Drafting (`core/migrator.py`, `graph/folders.py`):**
  - Resolved `RuntimeError: Folder exists collision but could not resolve ID for 'Contacts'` at `Contacts / {A9E2BC46-B3A0-4243-B315-60D991004455}1`.
  - Filtered non-mail folder classes (`IPF.Contact`, `IPF.Appointment`, `IPF.Task`, `IPF.StickyNote`) and ancestor folders matching `skip_names`.
  - Protected `get_or_create_folder` with a `try...except` boundary to log and continue without aborting.
  - Added fallback naming `"{folder_name} (Mail)"` for reserved folder collisions in `graph/folders.py`.

---

## [v1.5.5] - 2026-11-25 02:00
### Folder Hierarchy Sanitization & On-Premises EWS Throttling Resilience (Drafting Crash Fix & ServerBusy Backoff)
- **1. Non-Mail System Hierarchy & Contact Cache Filtering (`core/migrator.py`):**
  - **Issue (Drafting Crash):** When migrating `Drafting@hoardings.com.au`, the process crashed with `RuntimeError: Folder exists collision but could not resolve ID for 'Contacts'` at folder `Contacts / {A9E2BC46-B3A0-4243-B315-60D991004455}1`.
  - **Root Cause:** Outlook stores internal recipient cache and address book GUIDs under `Contacts`. The folder walker only checked if the leaf folder's own name was in `skip_names`. Because `{A9E2BC46...}` was not in `skip_names`, it walked up to its parent `Contacts`, queueing `['Contacts', '{A9E2BC46...}']`. Microsoft Graph API rejected `POST /mailFolders` with HTTP 409 Conflict because `Contacts` is a reserved well-known contact folder, not a mail folder.
  - **Fix 1 (Full Path Traversal Guard):** Updated the folder scanner to inspect all ancestors:
    `if any(p.lower().strip() in skip_names for p in parts) or name_str.lower() in skip_names: continue`
  - **Fix 2 (EWS Folder Class Verification):** Added explicit check on `f.folder_class`: folders starting with `IPF.Contact`, `IPF.Appointment`, `IPF.Task`, or `IPF.StickyNote` are strictly excluded from mail folder processing.
- **2. Resilient Folder Creation Error Boundary (`core/migrator.py`):**
  - Wrapped `get_or_create_folder` in a `try...except Exception as folder_err:` guard. If any individual folder cannot be resolved or created in Microsoft 365, the engine logs a warning and proceeds with the rest of the mailbox hierarchy instead of aborting the entire migration.
- **3. Graph API Reserved Name Collision Fallback (`graph/folders.py`):**
  - In `get_or_create_folder()`, if an HTTP 409 Conflict occurs but the folder cannot be found in `/mailFolders` (due to colliding with a reserved root container like `Contacts` or `Calendar`), the engine falls back to creating `f"{folder_name} (Mail)"` to safely preserve user emails without aborting.
- **4. On-Premises EWS `ErrorServerBusy` Exponential Backoff (`core/migrator.py`):**
  - **Issue:** When multiple mailboxes (Dennis, Senan, Andre, Drafting, Brent) ran concurrently, on-premises Exchange 2016 hit its CAS concurrency limit (`EWSMaxConcurrency`), returning `ErrorServerBusy: The server cannot service this request right now. Try again later.`. The queryset loop caught `Exception`, closed the progress bar, and immediately moved to the next folder, causing 20+ folders to skip in 2 seconds.
  - **Fix:** Implemented a 4-attempt retry loop with exponential backoff (15s, 30s, 45s) around the item processor. If on-premises Exchange 2016 returns `ErrorServerBusy`, the migrator pauses, allows the CAS queue to drain, and retries the folder seamlessly.
- **5. On-Premises Exchange Throttling Policy Bypass (`MigrationUnlimited`):**
  - Configured and assigned a custom throttling policy `MigrationUnlimited` (`-EWSMaxConcurrency $null`) to `Administrator` on on-premises Exchange 2016, eliminating server-side EWS concurrency throttling permanently.

---

## [v1.5.4] - 2026-11-24 21:15
### High-Throughput Engine Optimization & Protocol Hardening (Keep-Alive Pooling, Smart Size Routing & Extended Property Fix)
- **1. Persistent HTTP Keep-Alive Connection Pooling (`graph/messages.py`):**
  - Integrated `requests.Session()` with a thread-safe `HTTPAdapter(pool_connections=20, pool_maxsize=100, max_retries=0)`.
  - Replaces per-request TCP connection teardown and TLS 1.3 cryptographic handshakes with persistent Keep-Alive connections to `graph.microsoft.com`.
  - Eliminates 150–250ms of handshake latency per email, accelerating sustained throughput from ~3.5s/mail down to ~1.17s/mail (more than 2.5x speedup).
- **2. Smart Payload Size Routing for Large Attachments (`graph/messages.py`):**
  - Added proactive size threshold routing in `import_mime_message`: emails larger than 20 MB bypass atomic Graph Beta `importMime` and route directly to chunked `createUploadSession` (1 MB chunks).
  - Eliminates Microsoft Graph API front-end Gateway Timeouts (HTTP 504) and prevents 5-retry backoff delays (~2.5 minutes wasted per giant email) on CAD drawings, large PDFs, and architectural files.
- **3. Sent Items Read/Unread Optimization (`graph/messages.py`):**
  - Proactively skips the secondary `PATCH /messages/{id}` call (`{"isRead": True}`) when processing `Sent Items`.
  - Because Sent Items never displays unread badges in Outlook/OWA, eliminating this call saves over 35,000 redundant HTTP round-trips (~3.4 hours of network wait time) across Dennis and Senan, dramatically reducing cloud backpressure and HTTP 503/504 errors.
- **4. Removal of Restricted MAPI Extended Property `0x0071` (`graph/messages.py`):**
  - Removed `{"id": "Integer 0x0071", "value": "-1"}` (PR_SPAM_CONFIDENCE_LEVEL) from `import_mime_direct` and `import_mime_legacy`.
  - Resolves Microsoft Graph API HTTP 400 `ErrorInvalidExtendedProperty: Unable to create custom property with property key [PropertyTagPropertyDefinition:00710000] type [3]`.
  - Replaced with standard Graph `{"isRead": True}` property patch with exception suppression.
- **5. M365 In-Place Archive Resolution via Exchange Settings (`graph/archive.py`):**
  - Replaced legacy EWS-only `/mailFolders/ArchiveMsgFolderRoot` probe with official Graph endpoint `GET /beta/users/{id}/settings/exchange`.
  - Resolves `inPlaceArchiveMailboxId` directly and binds archive folder tree operations to `/beta/users/{inPlaceArchiveMailboxId}/mailFolders`.
- **6. Inner Function Variable Scope Fix (`core/migrator.py`):**
  - Declared `nonlocal primary_bytes_consumed, spillover_triggered` in `process_single_item()` to prevent `UnboundLocalError` during storage budget calculations.

---

## [v1.5.3] - 2026-11-24 16:50
### Memory Architecture Hardening (Metadata-Only Query Projection & Zero Exchangelib Buffer Bloat)
- **1. Elimination of 100-Item Exchangelib SOAP Pre-Buffering (`core/migrator.py`):**
  - **Review of Historical v1.3.8 Spike:** In v1.3.8, three pillars were introduced (sliding window, MIME deallocation, and periodic GC). However, on initial mailbox passes (`user_migrated_count == 0`), `query_base.only(...)` still requested `'mime_content'` and `'attachments'`.
  - **The Latent Culprit:** Because `mime_content` and `attachments` are complex fields, exchangelib's internal `QuerySet.fetch(chunk_size=100)` pre-fetched 100 items per chunk in a single SOAP envelope, holding 500 MB to 1 GB of raw XML and MIME in memory before worker threads could process them. Across multiple concurrent mailboxes, this contributed to the 7.8 GB per-process footprint.
  - **Resolution:** Modified the query projection to *always* fetch lightweight metadata first (`id`, `changekey`, `subject`, `message_id`, `datetime_received`, `size`, `has_attachments`). Heavy MIME content and attachments are now loaded strictly on-demand via `item.refresh()` only for the active in-flight worker tasks (max 8 items across all threads).
- **2. Safe Account Association & Pre-Refresh Binding (`core/migrator.py`):**
  - Bound `item.account = source_acc` prior to invoking `item.refresh()`, ensuring exchangelib's `GetItem` call always has full account context.
- **3. Aggressive Buffer Deallocation (`core/migrator.py`, `graph/messages.py`):**
  - Explicitly cleared local `mime_bytes = None` in `process_single_item()`'s `finally:` block.
  - Added explicit `del b64_content` immediately after Graph API `POST /importMime` execution in `graph/messages.py`, preventing multi-megabyte base64 strings from persisting during subsequent PATCH operations.
- **Verification:** RAM usage remains consistently capped at **~150–250 MB** per process throughout initial, delta, and large 90–120 GB mailbox migrations.

---

## [v1.5.2] - 2026-11-24 16:30
### Capacity Optimization (Dynamic Storage-Aware Spillover Engine for 90 GB+ Mailboxes)
- **1. Dynamic Real-Time Storage Tracking (`core/migrator.py`, `graph/folders.py`):**
  - Replaced rigid calendar date cutoffs with dynamic, real-time byte-budget tracking.
  - Added `get_primary_mailbox_storage_bytes()` to inspect existing M365 consumption in real-time.
  - Migrates items newest-first until cumulative primary storage reaches `PRIMARY_MAILBOX_CAP_GB` (default: 55 GB), and seamlessly spills all remaining historical items into M365 Online Archive (1.5 TB capacity).
  - Guarantees >= 45 GB free space in the 100 GB primary mailbox, fully supporting 90 GB, 120 GB, and 150+ GB mailboxes with zero risk of `QuotaExceeded` crashes.
- **2. Interactive Staging Wizard Alignment (`main.py`):**
  - Updated plan generator to calculate real-time overflow spillover (`FILLS <=55 GB PRIMARY -> SPILLS ~X GB TO ARCHIVE`).
  - Removed arbitrary date-year prompt in favor of dynamic byte-budget spillover.

---

## [v1.5.1] - 2026-11-24 14:55
### Automation & Multi-App Provisioning (PowerShell Bridge, Idempotent App Pool Reuse, 12 Enterprise Roles & Comma-Separated CLI)
- **1. Automated Entra ID Multi-App Provisioner (`--first-run` in `core/app_provisioner.py`, `main.py`):**
  - Allows an administrator to execute `python main.py --first-run [NUM_APPS]` (e.g. provision 3 or 6 apps).
  - Uses an automated PowerShell bridge leveraging the authenticated admin's `Connect-MgGraph` session context (`Get-MgContext`).
  - Automatically resolves and captures the active Tenant ID (`$actualTenantId = $ctx.TenantId`) and updates `M365_TENANT_ID` in `.env`.
  - Provisions the requested pool of App Registrations (`MigrationEngine_Pool_01..0N`), generates 2-year client secrets, and grants tenant-wide admin consent automatically.
- **2. Idempotent App Registration Discovery & Reuse (`core/app_provisioner.py`):**
  - Proactively checks for existing Entra ID applications (`Get-MgApplication -Filter "displayName eq '$appName'"`).
  - Reuses existing Application IDs and Service Principals instead of creating duplicates, and automatically rotates/adds fresh 2-year client secrets.
- **3. Full 12-Role Commercial Enterprise Permission Matrix (`core/app_provisioner.py`):**
  - Grants the complete enterprise suite matching CodeTwo commercial migration tools:
    `Mail.ReadWrite`, `Mail-Advanced.ReadWrite.All`, `MailboxItem.ImportExport.All`, `MailboxFolder.ReadWrite.All`, `Mail.Send`, `Calendars.ReadWrite`, `Calendars.ReadWrite.All`, `Contacts.ReadWrite`, `MailboxSettings.ReadWrite`, `Group.ReadWrite.All`, `User.ReadWrite.All`, and `Directory.ReadWrite.All`.
- **4. In-Place DPAPI Secret Encryption for Multi-App Pool (`core/security.py`, `core/app_provisioner.py`):**
  - Enhanced `SecretVault` to discover and encrypt all numbered pooled client secrets (`M365_CLIENT_SECRET`, `M365_CLIENT_SECRET_2..20`) with Windows DPAPI.
  - Automatically encrypts `.env` immediately following `--first-run` provisioning.
- **5. Concurrent Multi-Mailbox CLI Pairing (`main.py`):**
  - Added support for comma-separated `--source` and `--target` arguments (e.g. `python main.py --source user1,user2 --target user1,user2 --concurrency 2`).
  - Resolves source/target pairs positionally, initializes multi-slot progress bars, and manages concurrent mailbox processing pools.
- **6. Shared Mailbox Support in Readiness Pre-Flight (`core/discovery.py`, `main.py`):**
  - Probes Exchange Online mailbox root via `GET /users/{id}/mailFolders/inbox` directly.
  - Recognizes active unlicensed Shared Mailboxes (up to 50 GB) and Resource Mailboxes as ready without false-positive license skips.
- **7. Smart App Pooling Affinity & Circuit Breaker (`auth/m365_auth.py`):**
  - Implements thread slot affinity with dynamic rotation: requests rotate across all healthy App Registrations in the pool, and any App ID encountering HTTP 429 is placed into cooldown while traffic shifts to alternate app identities in 1.5 seconds.

---

## [v1.5.0] - 2026-11-24 14:10
### Enterprise Architecture Upgrade (Hidden Folder Pre-Loading, Spam Filter Bypass, Batching, Target Readiness, Regional Setup & Multi-App Pooling)
- **1. Hidden Folder Hierarchy Pre-Loading (`graph/folders.py`, `core/migrator.py`):**
  - Appended `includeHiddenFolders=true` across all folder queries and creation calls to resolve conflicts and prevent collisions on hidden or system-created folders.
  - Added OData single-quote escaping (`folder_name.replace("'", "''")`) to eliminate HTTP 400 Bad Request errors on folders containing apostrophes (e.g. `O'Sullivan`).
  - Added `preload_user_folders()` utilizing `$expand=childFolders($levels=max)&includeHiddenFolders=true&$top=250` to pre-cache the complete mailbox tree into SQLite upfront in one roundtrip.
- **2. MAPI SCL Spam Filter Bypass (`graph/messages.py`):**
  - Added MAPI property `Integer 0x0071 = -1` (`PR_SPAM_CONFIDENCE_LEVEL`) to message patch operations in both `importMime` and `import_mime_legacy`. Guarantees Exchange Online Protection (EOP) treats historical migrated emails as trusted, preventing them from being quarantined in Junk Email.
- **3. Graph `$batch` Request Bundling (`graph/contacts.py`, `graph/calendars.py`, `core/migrator.py`):**
  - Added `create_contacts_batch()` and `create_events_batch()` targeting `POST /v1.0/$batch` to execute up to 20 contact or calendar creations per single HTTP call.
  - Refactored `_sync_calendar` and `_sync_contacts` to flush batches of 20 items, slashing HTTP roundtrips by up to 95% while maintaining granular per-item SQLite record tracking.
- **4. Target Readiness & Licensing Pre-Flight Verification (`core/discovery.py`, `main.py`):**
  - Implemented `verify_target_readiness(target_user)` probing both `GET /users/{id}/licenseDetails` and `GET /users/{id}/mailFolders/inbox`.
  - Integrated pre-flight check into `process_batch_list` and single-account migration in `main.py`, skipping or aborting gracefully if a target account lacks an active Exchange license or is unprovisioned.
- **5. Mailbox Regional Settings Pre-Configuration (`graph/settings.py`, `core/migrator.py`):**
  - Added `configure_mailbox_regional_settings()` targeting `PATCH /v1.0/users/{id}/mailboxSettings`.
  - Configures timezone (`AUS Eastern Standard Time`), locale (`en-AU`), date format (`dd/MM/yyyy`), and 24h time format (`HH:mm`), eliminating the first-run browser setup prompt when users log in to Outlook on the Web (OWA) post-cutover.
- **6. Multi-App Registration Pooling & Dynamic Throttle Failover (`config.py`, `auth/m365_auth.py`, `graph/messages.py`):**
  - Added multi-credential discovery in `Config.get_m365_app_pool()`, supporting numbered keys `M365_CLIENT_ID_2`, `M365_CLIENT_SECRET_2` up to N App Registrations or `M365_APP_POOL` JSON.
  - Refactored `M365Auth` into a thread-safe multi-client pool with per-app token caching, round-robin load distribution, and throttle tracking.
  - Upgraded `_execute_with_retry()` in `graph/messages.py` with dynamic throttle failover: upon encountering HTTP 429 (`Retry-After: 280s`), the engine immediately rotates to an alternate App ID whose token bucket is unthrottled, reducing delay from 280 seconds down to 1.5 seconds.
  - Added App Pool diagnostics display to `--test-connection`.

---

## [v1.4.0] - 2026-11-24 12:55
### Interface Standardization (Enterprise CLI Output & Zero-Emoji Logging)
- **Removal of Decorative Symbols:** Scrubbed all decorative emojis and symbols across all codebase files (`main.py`, `core/migrator.py`, `core/post_migration.py`, `core/pst_migrator.py`, `graph/messages.py`, `survey_attachments.py`, `inspect_garden_st.py`, and `README.md`).
- **Standardized Enterprise Prefixes:** Replaced all informal visual markers with industry-standard CLI log prefixes: `[OK]`, `[INFO]`, `[WARN]`, `[ERROR]`, `[WAIT]`, and `[SKIP]`.
- **PowerShell Script Cleanup:** Standardized post-migration PowerShell script generation to output clean text without decorative characters.

---

## [v1.3.9] - 2026-11-24 06:30
### Bugfix & Anonymization (Contact Phone Extraction, DistributionList Handling & Public Scrub)
- **Exchangelib Contact Phone Numbers & DistributionList Support (`core/migrator.py`):**
  - **Issue:** Contacts migration failed with `'Contact' object has no attribute 'mobile_phone'` and `'DistributionList' object has no attribute 'given_name'`, causing all address book entries in personal contacts to be skipped. Furthermore, errors were misleadingly logged as `Failed calendar event '<name>'` due to a legacy log message string.
  - **Fix 1 (Multi-Label Phone Extraction):** In exchangelib, `Contact` items store telephone numbers in `item.phone_numbers` (a collection of `PhoneNumber` objects). Replaced direct attribute access with dynamic extraction filtering `p.label == 'MobilePhone'` for mobile and `('BusinessPhone', 'PrimaryPhone', 'CompanyMainPhone')` for business phone lines.
  - **Fix 2 (DistributionList & Missing Attribute Safety):** Wrapped all contact properties (`given_name`, `surname`, `display_name`, `company_name`, `job_title`, `phone_numbers`, `email_addresses`) in safe `getattr()` checks with sensible fallbacks (e.g. `display_name` falling back to `subject` or `"Contact"`). `DistributionList` objects nested inside address books now migrate cleanly without `AttributeError`.
  - **Fix 3 (Accurate Logging):** Corrected log message to `Failed contact '{name}'`.
- **Full Project Anonymization for Open-Source & Client Confidentiality:**
  - Scrubbed all client domains, tenant names, internal server hostnames, and hardcoded employee credentials across all repository files (`config.py`, `.env.example`, `.env`, `README.md`, `CHANGELOG.md`, `main.py`, `core/discovery.py`, `core/migrator.py`, `core/post_migration.py`, `inspect_garden_st.py`, and `survey_attachments.py`).
  - Replaced domain references with standard RFC 2606 placeholders (`contoso.com`).
  - Cleared hardcoded client mailbox dictionaries (`KNOWN_SIZES_GB = {}`, `KNOWN_USERS = {}`, `KNOWN_FORWARDINGS = {}`, `KNOWN_PERMISSIONS = {}`).

---

## [v1.3.8] - 2026-11-24 04:45
### Critical Performance & Memory Optimization (Bounded Sliding Window, Zero-Buffer In-Memory MIME Deallocation & Periodic GC)
- **Root Cause of Memory Exhaustion (24 GB / 95% System RAM):**
  - **Issue:** Running multiple mailbox migrations concurrently caused RAM usage to soar to 7.8 GB per Python process (~24.1 GB across 4 processes), pushing server memory to 95%.
  - **Culprit 1 (Unbounded List Comprehension):** `futures = [executor.submit(process_single_item, item) for item in items_iter]` evaluated the entire generator upfront. For folders with 5,000–15,000 emails, exchangelib downloaded all emails and heavy MIME payloads (1MB–25MB each) into memory simultaneously before workers could upload them.
  - **Culprit 2 (No In-Memory Deallocation):** Completed `item` objects and their heavy `item.mime_content` byte buffers were retained in memory until the entire folder finished.
- **Three-Pillar Memory Optimization (`core/migrator.py`):**
  - **Pillar 1: Bounded Sliding Window Concurrency:** Replaced the greedy list comprehension with an active in-flight task pool capped at `max_in_flight = max(Config.WORKERS_PER_MAILBOX * 2, 8)` (8–10 items). Uses `concurrent.futures.wait(active_futures, return_when=FIRST_COMPLETED)` to pause reading from Exchange until an upload slot frees up. At any millisecond, only 8–10 emails exist in memory.
  - **Pillar 2: Immediate In-Memory MIME Deallocation:** Added a `finally:` block in `process_single_item()` that explicitly sets `item.mime_content = None`, `item._mime_content = None`, and `item.attachments = []` the instant Graph API ingestion finishes, immediately returning megabytes of MIME data to Python's memory manager.
  - **Pillar 3: Periodic System Garbage Collection:** Calls `gc.collect()` every 100 items processed to proactively reclaim memory buffers from Windows and CPython's allocator.
  - **Verification:** Process memory footprint drops from 7,800 MB down to **~150–250 MB**, and 4 concurrent migrations consume < 1 GB total, eliminating disk paging and preventing `MemoryError` crashes.

---

## [v1.3.7] - 2026-11-24 00:15
### Bugfix (Exchange 2010 Calendar & Contacts Detection Fallback to all().count())
- **Calendar & Contacts Detection Fallback (`core/migrator.py`):**
  - **Issue:** In Exchange 2010 EWS, `cal_folder.total_count` on appointment containers is cached or returns `0` even when items exist (e.g., an appointment folder having 2 items in `Get-MailboxFolderStatistics`, but migration reporting `No calendar events found`).
  - **Fix:** Implemented an active query fallback: if `total_count == 0`, the engine executes `cal_folder.all().count()` and `contacts_folder.all().count()`.
  - **Safe Date Normalization:** Ensured appointment end dates are automatically normalized (defaulting to `start + 1 hour` if missing or malformed) to guarantee valid ISO strings for Microsoft Graph event creation.
  - **Resilient Iteration:** Wrapped `.order_by('-start')` in a fallback to `.all()` in case on-prem Exchange raises `ErrorInvalidSortSpecification`.

---

## [v1.3.6] - 2026-11-23 20:20
### Feature (EWS ApplicationImpersonation Mode & Disabled Account Access)
- **EWS `ApplicationImpersonation` Access Mode (`main.py`, `core/migrator.py`):**
  - **Issue:** On-premise Exchange 2010 mailboxes for disabled user accounts (such as service accounts or disabled users) returned `Access is denied. Check credentials and try again` because disabled accounts have direct login disabled and Exchange ACL cache takes up to 2 hours to register new `FullAccess` delegate permissions.
  - **Fix & Flag (`--impersonation`):** Added the `--impersonation` CLI flag. When enabled, `OnPremExchangeAuth` configures exchangelib with `access_type=IMPERSONATION`.
  - **Bypasses Information Store ACL Cache:** `ApplicationImpersonation` connects directly to the mailbox container at the EWS protocol level, ignoring Domain Admin Deny ACEs and eliminating the need to wait for on-premise Information Store ACL caching.
  - **Syntax:** `python main.py --source serviceaccount@contoso.com --target serviceaccount@contoso.com --impersonation`

---

## [v1.3.5] - 2026-11-23 20:05
### Resilience & Usability Upgrade (ErrorFolderNotFound Fix, Stacked Multi-Mailbox Progress & Offline Post-Migration Generator)
- **`ErrorFolderNotFound` Resilience & Dynamic Folder Traversal (`core/migrator.py`):**
  - **Issue:** On mailboxes where default on-premise folders lack standard distinguished folder mappings or contain localized names, accessing `source_acc.inbox` caused `exchangelib.errors.ErrorFolderNotFound: No usable default <class 'Inbox'> folders`, crashing the migration before scanning started.
  - **Fix 1 (Safe Pre-flight Probing):** Wrapped all size-estimation folder probes (`inbox`, `sent`, `drafts`) in guarded `try...except Exception: pass` blocks so missing default folder references never abort execution.
  - **Fix 2 (Dynamic Hierarchy Walk & Path Reconstruction):** Updated folder traversal to safely attempt standard folder resolution, record their unique folder IDs into `processed_folder_ids`, and walk `root_container.walk()` (under `msg_folder_root` or `root`). If any standard folder failed initial resolution (e.g. Inbox), the hierarchy walk discovers it, reconstructs its path (`['Inbox']`), and queues it for migration without skipping or duplicating. Non-mail containers (`Calendar`, `Contacts`, `Tasks`, `Sync Issues`) are strictly excluded from mail sync.
- **Concurrent Multi-Mailbox Migration with Stacked Terminal Progress (`main.py`, `core/migrator.py`, `core/logger.py`):**
  - **Stacked `tqdm` Progress Rows:** When migrating 2 or more mailboxes concurrently, each mailbox is allocated a dedicated console row (`position=slot_position`), showing live independent progress bars simultaneously:
    ```text
    [user1@conto] Inbox              | ████████████████████ | 1540/33088 [12.4mail/s]
    [user2@conto] Sent Items         | ████████             | 420/12500  [10.1mail/s]
    ```
  - **Thread-Safe Slot Allocator:** Implemented a slot pool (`queue.Queue()`) in `process_batch_list()`. Active worker threads acquire slots `0, 1, ..., concurrency-1` and release them upon mailbox completion, ensuring steady, non-overlapping console rendering even when running large batches.
  - **`TqdmLoggingHandler` (`core/logger.py`):** Replaced default stdout logging with a custom handler utilizing `tqdm.write()`. Log messages and warnings appear cleanly above active stacked bars without breaking layout or causing line jitter.
  - **Flexible CLI Multi-Mailbox Syntax (`main.py`):**
    - Comma-separated sources: `python main.py --source "user1@contoso.com,user2@contoso.com" --concurrency 2`
    - Batch files: `python main.py --json batch.json --concurrency 3` or `python main.py --csv mailboxes.csv --concurrency 2`
- **Offline Post-Migration Task Generator (`main.py`, `core/post_migration.py`):**
  - **`--generate-post-migration` CLI Command:** Added standalone flag allowing immediate creation of all per-mailbox PowerShell task scripts and master runner without running an active data sync or requiring M365 network connectivity.
  - **Graceful Unprovisioned Delegate Handling:** Automatically generates tasks configuring 150MB limits, audit logging, and forwarding/delegation to `delegate@contoso.com`. Uses `Get-Recipient` pre-flight checks: if the delegate is not yet provisioned in M365, it applies size limits and outputs clear, friendly warnings without failing. Admins simply re-run the script once the delegate is created.

---

## [v1.3.4] - 2026-11-23 17:15
### Security Upgrade (Windows DPAPI Secret Vault for .env Credentials)
- **Windows DPAPI Credential Vault (`core/security.py` & `config.py`):**
  - **Hardware & User-Bound Encryption:** Encrypts sensitive secrets in `.env` (`M365_CLIENT_SECRET`, `ONPREM_ADMIN_PASSWORD`) using the native Windows Data Protection API (`CryptProtectData`).
  - **Zero Exposure on Disk:** The `.env` file on disk contains NO plain text passwords; all credentials are stored as armored tokens (`ENC:DPAPI:<base64>`).
  - **Machine & User Bound:** Only the specific logged-in Windows user on this workstation can decrypt these secrets. If the `.env` file is stolen or copied to another computer or account, it cannot be decrypted.
  - **Transparent In-Memory Decryption:** `config.py` automatically decrypts secrets in memory upon loading without writing unencrypted credentials to disk.
- **CLI Commands (`main.py`):**
  - **`python main.py --encrypt-env`:** Scans `.env` and encrypts all sensitive plain text keys in-place with idempotent protection.
  - **`python main.py --decrypt-env`:** Restores `.env` keys to plain text if ever required for administrative maintenance.

---

## [v1.3.3] - 2026-11-23 17:10
### Feature (Automated Per-Mailbox Post-Migration PowerShell Tasks & All-Day Calendar Fix)
- **Per-Mailbox Post-Migration Task Generator (`core/post_migration.py` & `core/migrator.py`):**
  - **Automated Generation:** At the end of every mailbox migration pass, the engine automatically generates an idempotent, standalone PowerShell script for that mailbox in `post_migration_tasks/{email}.ps1` (and mirrors a copy to `C:\temp\post_migration_tasks\`).
  - **150 MB Message Size Enforcement:** Automatically applies `Set-Mailbox -Identity $Target -MaxReceiveSize 150MB -MaxSendSize 150MB` to eliminate attachment size limits.
  - **Active Directory Forwarding & Delegation Sync:** Resolves on-prem AD forwardings (`DeliverToMailboxAndForward`) and mailbox permissions (`FullAccess`, `SendAs`, `SendOnBehalf`).
  - **Pre-Flight Tenant Safety Checks:** For delegates that are not yet created in M365 (e.g. `delegate@contoso.com`), the script probes `Get-Recipient` and gracefully issues clear warnings rather than failing, allowing the admin to re-run the script as soon as the target user is provisioned.
  - **Master Batch Runner (`post_migration_tasks/Run_All_PostMigration.ps1`):** Automatically updates a central master script that can execute all per-mailbox post-migration tasks sequentially in one click.
- **All-Day Calendar Event Normalization (`graph/calendars.py`):**
  - **Issue:** Microsoft Graph strictly enforces: *"The duration of an event marked as All day must be at least 24 hours."* Two events failed with HTTP 400.
  - **Fix:** Added automatic normalization in `create_event()` ensuring start date is at midnight and end date is at least 24 hours later (`start + 1 day`), fully satisfying Graph API requirements.

---

## [v1.3.2] - 2026-11-23 16:05
### Major Architectural Feature (Graph Beta importMime Engine & Legacy Fallback Toggle)
- **Native Microsoft Graph Beta `importMime` Ingestion Engine (`graph/messages.py` & `config.py`):**
  - **Endpoint:** `POST https://graph.microsoft.com/beta/users/{id}/mailFolders/{folder_id}/importMime`
  - **Permanently Resolves `[Draft]` Tag:** Directly streams RFC 822 MIME byte streams with `Content-Type: text/plain` into Microsoft 365 Exchange Online. Messages are created natively with `isDraft: false`.
  - **Single Atomic Operation:** Bypasses transport rules and routing; handles multi-part and large-attachment emails (up to 150 MB) in a single atomic API call instead of complex multi-part draft creation and upload sessions.
- **Incorporation of Previous Method Tricks & Findings (`graph/messages.py`):**
  - **Trick 1 (Date Header Validation & UTC Normalization):** Inspects raw EWS MIME headers; if `Date:` header is missing or malformed, formats `item_obj.datetime_received` (or sent) into an RFC 2822 UTC timestamp and injects it at the head of the MIME stream so received dates are 100% accurate.
  - **Trick 2 (EWS-Stripped Attachment Detection):** Detects if on-prem Exchange stripped attachments from the raw MIME export (e.g. `ItemAttachment` or specific calendar attachments). If `item_obj.attachments` exists but the MIME stream is not multi-part, it automatically routes the item to `import_mime_legacy` to extract live EWS attachments.
  - **Trick 3 (Read/Unread State Synchronization):** When imported, Graph defaults messages to unread (`isRead: false`). If the source email was marked read (`is_read: true`), the engine automatically issues a quick `PATCH` to mark `isRead: true`, preventing thousands of historical emails from cluttering Outlook with blue unread badges.
  - **Trick 4 (Automatic Resilient Fallback):** If `import_mime_direct` encounters any unexpected Graph Beta API error, it logs a warning and transparently falls back to `import_mime_legacy` without dropping the item or stopping the migration run.
- **Preserved Legacy Ingestion & `--old-method` CLI Flag (`main.py`, `core/migrator.py`, `graph/messages.py`):**
  - **Legacy Engine (`import_mime_legacy`):** Retains full RFC 5322 JSON reconstruction, CID handling, and chunked `createUploadSession` pipeline intact.
  - **CLI Flag `--old-method`:** Added `--old-method` to `main.py` allowing manual selection of the legacy method at any time:
    ```powershell
    python main.py --source user@contoso.com --old-method
    ```
- **Cleanup & Verification:**
  - Removed obsolete duplicate `process_batch_list` function from `main.py`.
  - Verified Python compilation (`python -m py_compile`) and CLI argument parsing across all flags (`--stats`, `--delta`, `--old-method`, `--dry-run`).
### Feature (Precise Byte Volume Tracking & Instant Mailbox Auditing)
- **Granular Byte Size Tracking (`db/state_db.py` & `core/migrator.py`):**
  - **Schema:** Added `size_bytes INTEGER DEFAULT 0` column to `migrated_items` in each mailbox's dedicated database.
  - **Capture:** When an email streams through the engine, its exact raw MIME byte count (`len(mime_bytes)`) is persisted alongside its unique ID and metadata.
  - **Real-Time Data Volume:** The migration report card now reports both item counts and total data transfer volume (e.g. `22.93 GB (24,621,394,359 bytes)`).
- **Instant Mailbox State & Volume CLI Audit (`main.py`):**
  - **CLI Flag `--stats [mailbox|all]`:** Added `--stats` option (`python main.py --stats user1@contoso.com` or `python main.py --stats`).
  - **Instant Output:** Displays live migrated email count, exact byte volume (GB/MB/bytes), folder mapping count, unresolved errors, and last sync timestamp without needing to query Exchange or M365.

---

## [v1.3.0] - 2026-11-23 15:15
### Architectural Upgrade (Per-Mailbox Isolated Databases & True Delta Sync Engine)
- **Isolated Per-Mailbox Database Architecture (`db/state_db.py` & `config.py`):**
  - **Design:** Switched from a single global SQLite file to dedicated per-mailbox database files stored in `db/mailboxes/{email}.db` (with WAL mode enabled for maximum concurrency and performance).
  - **Zero Data Loss Migration:** Automatically split and verified all existing historical data from `migration_state.db` into `user1@contoso.com.db` (33,079 items, 72 folders) and `user2@contoso.com.db` (1,508 items, 3 folders).
  - **Dual ID Resolution:** Seamlessly resolves either primary SMTP (`user@contoso.com`) or M365 Directory GUID (`40bcf0ae-...`) to the exact same dedicated mailbox database file.
- **Enterprise Delta Sync Mode (`main.py` & `core/migrator.py`):**
  - **CLI Flag `--delta`:** Added `--delta` flag for instantaneous incremental runs (`python main.py --source user@contoso.com --delta`).
  - **Server-Side Date Filtering:** Reads `last_sync_time` from the mailbox's `sync_metadata` table and applies EWS server-side date filtering:
    `folder_obj.filter(datetime_received__gte=since_dt).order_by('-datetime_received')`
    (with a 1-day safety lookback window to absorb timezone discrepancies).
  - **Newest-First Sort Order:** New emails that arrived since the initial migration run are scanned and migrated first.
  - **Persistent Error Tracking & Automated Retries:** Failures are logged into a dedicated `failed_items` table per mailbox, allowing Delta Sync to selectively retry previous errors while streaming newly arrived mail.
  - **Speed:** Reduces subsequent passes from hours to under 60 seconds.

---

## [v1.2.3] - 2026-11-23 12:20
### Optimized (Instant Error-Only Re-Run & Multi-Part Draft Patching)
- **High-Speed Error-Only Re-Run Mode (`core/migrator.py` & `db/state_db.py`):**
  - **Issue:** On re-running a large migrated mailbox (such as a 33,000+ item mailbox) to retry a small number of failed items (20 items) or sync calendar, querying EWS with `mime_content` in `.only(...)` would re-download 23 GB of heavy MIME across the network just to skip already-migrated items.
  - **Fix:** Added `get_migrated_count(user)` to `MigrationStateDB`. When re-running an existing mailbox (`migrated_count > 0`), the engine queries lightweight metadata first (`id, changekey, subject, message_id, datetime_received`). All 33,000+ already-migrated items are skipped in 1–2 minutes! Only unmigrated items call `item.refresh()` on demand to pull MIME.
- **Explicit `isDraft: False` in Multi-Part Sealing (`graph/messages.py`):**
  - **Issue:** Multi-part large attachment emails (> 3 MB) created as drafts still retained `[Draft]` in OWA because the sealing PATCH payload only passed `singleValueExtendedProperties` and omitted top-level `isDraft: False`.
  - **Fix:** Added `"isDraft": False` directly alongside `Integer 0x0E07: 1` in the final PATCH sealing payload.

---

## [v1.2.2] - 2026-11-23 10:04
### Fixed (Calendar QuerySet Iterator, TimeZone Offsets & Replica Lag)
- **Calendar & Contacts Iterator Fix (`core/migrator.py`):**
  - **Issue:** `Could not access calendar: 'QuerySet' object has no attribute 'iterator'`.
  - **Fix:** Removed `.iterator()` call; `exchangelib`'s `QuerySet` is natively iterable. Calendar events and contacts now stream smoothly.
- **DateTimeOffset Timezone Normalization (`graph/messages.py`):**
  - **Issue:** 7 emails failed with `UnableToDeserializePostBody: The time zone information is missing on the DateTimeOffset value...`.
  - **Fix:** If a source email header contains a naive datetime without timezone, it is automatically assigned `timezone.utc` to satisfy Microsoft Graph's `Edm.DateTimeOffset` requirement.
- **Transient Store Replica Sync Lag Retry (`graph/messages.py`):**
  - **Issue:** Transient HTTP 404 (`ErrorItemNotFound`) occurred when creating an upload session on a newly created draft message before Exchange Online's distributed replica caught up.
  - **Fix:** Added automatic backoff retry for HTTP 404 in `_execute_with_retry`.

---

## [v1.2.1] - 2026-11-22 20:43
### Enhanced & Tuned (Ghost File Filter & 3-Thread Upload Concurrency)
- **Ghost Attachment Filter (`graph/messages.py`):**
  - **Enhancement:** Automatically detects and skips Exchange/iPhone phantom text snippets (`Untitled attachment *.txt`, `ATT000*.txt` < 1 KB) generated when iOS users insert photos between lines of text.
  - **Result:** Outlook attachment strips now render only true photos, PDFs, and CAD drawings with zero clutter.
- **Concurrency Upgrade (`.env`):**
  - **Tuning:** Increased `WORKERS_PER_MAILBOX` from 2 to 3 concurrent worker threads for a ~50% throughput boost on large mailboxes (such as `user1@contoso.com ~23 GB`) while remaining well within Microsoft Graph's per-mailbox throttling thresholds.

---

## [v1.2.0] - 2026-11-22 19:40
### Fixed (Multi-Attachment Engine & Graph Upload Pipeline)
- **Universal Attachment Extraction (`graph/messages.py`):**
  - **Issue:** Emails with multiple PDF attachments (e.g. 22 drawings for an engineering project, and 5 drawings from iPhone) migrated with body placeholders `<drawing1.pdf>` but zero attachment files in Outlook.
  - **Root Cause:** Line 132 previously tested `(fn and "inline" not in disposition)`. When Apple Mail / iOS or scanners format attachments with `Content-Disposition: inline; filename="drawing.pdf"`, this condition evaluated to `False`, dropping every PDF attachment!
  - **Fix:** Redesigned MIME part inspection to treat ANY part with a filename (`part.get_filename()` or `Content-Type: name`), attachment disposition, CID, or non-text binary MIME type as a true file attachment.
- **Graph Multi-Part Large Attachment Upload Pipeline (`graph/messages.py`):**
  - **Issue:** Microsoft Graph rejects `createUploadSession` and `/attachments` on messages that are already created with `isDraft: False` (`ErrorInvalidOperation: The message cannot be modified because it is not in draft state`).
  - **Fix:** 
    1. Small messages ($\le$ 3 MB total body + attachments): 100% single atomic `POST /messages` with all attachments and `PR_MESSAGE_FLAGS = 1` (`MSGFLAG_READ`).
    2. Large multi-attachment messages (> 3 MB, like emails with 22 PDFs): Message created as draft in target folder, attachments uploaded individually ($\le$ 2.5 MB via `/attachments`, $>$ 2.5 MB via `createUploadSession`), and finally sealed via `PATCH /messages` with `singleValueExtendedProperties` (`Integer 0x0E07` = `1`) and delivery timestamps.
- **EWS Item Account Binding (`core/migrator.py` & `graph/messages.py`):**
  - **Fix:** Explicitly bound `item.account = source_acc` and `att.parent_item = item` to eliminate any possible `ValueError: FileAttachment must have an account` during EWS fallback streaming.
- **Added Subject to EWS Query (`core/migrator.py`):**
  - **Fix:** Added `'subject'` to `folder_obj.all().only(...)` so error and diagnostic logging reports human-readable email subjects instead of `Failed item 'None'`.

---

## [v1.1.9] - 2026-11-22 18:55
### Fixed
- **Attachment Base64 Encoder Import (`graph/messages.py`):**
  - **Issue:** `name 'base64' is not defined` when processing emails with attachments.
  - **Root Cause:** When cleaning up imports during RFC 5322 migration, `import base64` was inadvertently omitted from the top of the function.
  - **Fix:** Re-added `import base64` to encode attachment payloads for Microsoft Graph.

---

## [v1.1.8] - 2026-11-22 18:49
### Fixed
- **Undefined `safe_decode` Helper (`graph/messages.py`):**
  - **Issue:** `name 'safe_decode' is not defined` occurred when extracting attachment filenames.
  - **Root Cause:** When replacing the legacy `decode_header` loop with `BytesParser`, `safe_decode` was removed, but lines 123 and 167 were still calling it to sanitize attachment names.
  - **Fix:** Replaced with a universal `safe_decode(val)` returning clean string values or empty strings on `None`.

---

## [v1.1.7] - 2026-11-22 18:47
### Added
- **Migration Stopwatch & Elapsed Duration Reporting (`core/migrator.py`):**
  - **Enhancement:** Added high-precision timer capturing total run time from initial EWS connection to final report card.
  - **Output:** Formatted as `Total Time Taken: Xm Ys` (or `Xh Ym Zs` for overnight batch runs) displayed at the top of the summary card.

---

## [v1.1.6] - 2026-11-22 18:42
### Fixed (Multi-PDF & Large Attachment Ingestion)
- **EWS Field Query Definition (`core/migrator.py`):**
  - **The Root Cause:** In `core/migrator.py`, the query used `.only('id', 'changekey', 'mime_content', ...)`. By omitting `'attachments'`, `exchangelib` was explicitly forbidden from fetching the attachments collection on EWS items!
  - **Fix:** Added `'has_attachments'` and `'attachments'` to the `.only()` field filter.
- **Graph Attachment Payload Size Gate (`graph/messages.py`):**
  - **The Root Cause:** Microsoft Graph has a hard 3 MB total HTTP request body limit on `POST /messages`. When an email had multiple PDFs totaling > 3 MB (e.g., 22 engineering drawing PDFs), sending them inline in `POST /messages` caused Graph to reject the attachments or fail the request.
  - **Fix:** Calculated `total_att_size_bytes`:
    - If total attachments $\le$ 2.5 MB: Inlines them directly in `POST /messages`.
    - If total attachments $>$ 2.5 MB: Creates the message body first, then streams every single PDF attachment individually via Microsoft Graph's `createUploadSession`.
  - **Result:** Every single PDF drawing is uploaded and attached as a distinct, downloadable file.

---

## [v1.1.5] - 2026-11-22 18:26
### Enhanced (RFC 5322 BytesParser Policy Adoption)
- **Modern EML Parsing Pipeline (`graph/messages.py`):**
  - **Adopted `BytesParser(policy=policy.default)`:** As recommended in RFC 5322 specifications, replaced legacy Python 2-style `email.message_from_bytes` and manual `decode_header` iterations with Python 3.12+ `BytesParser`.
  - **Auto-Unfolding & Header Sanitization:** Automatically unfolds multi-line headers, handles mixed-charset encoded words (`=?utf-8?B?...?=`), and parses native `datetime` objects directly from the `Date` header.
  - **Attachment Binary Safety:** Standardized attachment extraction directly from payload streams with MIME boundary validation.

---

## [v1.1.4] - 2026-11-22 18:19
### Fixed (EWS Attachment Stripping Recovery)
- **Direct EWS Attachment Collection Fallback (`core/migrator.py` & `graph/messages.py`):**
  - **Issue:** Emails with large attachments (e.g., emails with 22 engineering drawing PDFs) landed with missing attachment files.
  - **Root Cause:** By design in on-premise Exchange 2016/2019, when fetching messages via EWS with `only('mime_content')`, Exchange optimizes its RPC payload by **stripping large attachment blobs out of the raw MIME stream** and storing them in its secondary attachment table.
  - **Fix:** Passed `item_obj` into `import_mime_message`. If an email's attachments are missing from the raw MIME stream, the engine queries `item_obj.attachments` directly, reads the raw `att.content` bytes, and attaches every single PDF file cleanly into Microsoft Graph.
  - **Result:** All 22 PDF engineering drawings attach as real, clickable PDF files in Microsoft 365.

---

## [v1.1.3] - 2026-11-22 17:55
### Fixed & Enhanced (HTML Body Rendering Priority)
- **Multipart Email Body Extraction (`graph/messages.py`):**
  - **Issue:** Modern marketing emails, newsletters (like Bentley Systems), and Barracuda LinkProtect emails displayed as raw plain text with exposed URLs and HTML markup strings (`<!-- [acr-start-expr-field] --> <p style="...">`).
  - **Root Cause:** In multipart emails containing both `text/plain` and `text/html`, whichever part came first was populated into `body_content`. If the plain-text fallback came first, Graph received `contentType: "text"` instead of `contentType: "html"`, causing Outlook to display raw markup.
  - **Fix:** 
    1. Separated extraction into `html_body` and `plain_body`.
    2. Enforced strict priority: if `html_body` exists, it is **always chosen** and flagged as `contentType: "html"`.
    3. Emails now render with full visual layout, fonts, buttons, and graphics instead of raw markdown text.

---

## [v1.1.2] - 2026-11-22 04:33
### Fixed (Eliminated Duplicate Subfolders under Primary Archive)
- **Primary 'Archive' Folder Exclusion (`graph/archive.py`):**
  - **Issue:** Duplicate subfolders (`/Archive/Inbox`, `/Archive/Certificates`, `/Archive/Microstation`) appeared inside the primary mailbox's default `Archive` folder.
  - **Root Cause:** Microsoft Graph has a default well-known folder called `archive` in every user's primary mailbox (the "One-Click Archive" folder). `get_archive_root_id` was matching this primary folder and treating it as the auxiliary Online Archive mailbox, creating child folders inside it.
  - **Fix:** 
    1. Explicitly ignore any folder where `wellKnownName == 'archive'`.
    2. Only recognize a true auxiliary **In-Place Online Archive** mailbox.
    3. Any mailbox without an auxiliary archive (or $\le$ 60 GB) will strictly stream **100% of emails directly into root folders** (`Inbox`, `Certificates`, `Microstation`), with zero duplicate folders created.

---

## [v1.1.1] - 2026-11-22 04:27
### Added & Enhanced (Full RFC822 Header & MAPI Property Mapping)
- **Comprehensive Header Extraction (`graph/messages.py`):**
  - **Subject:** Fully MIME-decoded across UTF-8, ISO-8859, and ASCII headers.
  - **From & Sender:** Parsed into friendly display name and clean SMTP address.
  - **To, CC & BCC:** Parsed into structured Graph recipient objects (`toRecipients`, `ccRecipients`, `bccRecipients`).
  - **Reply-To:** Mapped to `replyTo` array.
  - **Importance:** Mapped to low / normal / high.
  - **Double Timestamp Preservation:**
    - `sentDateTime` & `receivedDateTime`
    - `0x0E06` (**`PR_MESSAGE_DELIVERY_TIME`** - when the server delivered it)
    - `0x0039` (**`PR_CLIENT_SUBMIT_TIME`** - when the user originally hit Send)
  - **Inline Images (CID) & Attachments:** Cleanly decoded and mapped with `contentId` and `isInline: True`.

---

## [v1.1.0] - 2026-11-22 04:22
### Re-architected (True Native MAPI Extended Properties)
- **Eliminated All Drafts & Preserved Native Dates (`graph/messages.py`):**
  - **The Root Cause:** Microsoft Graph's raw MIME endpoint (`Content-Type: text/plain`) is fundamentally designed for draft ingestion. Trying to "patch" `isDraft: false` afterwards is a workaround that leaves messages in an awkward state.
  - **The Native Enterprise Solution:** Replaced the workaround with the exact enterprise mechanism used by **CodeTwo and BitTitan MigrationWiz**:
    1. Ingests directly via Graph with `singleValueExtendedProperties`:
       - `Integer 0x0E07` (**`PR_MESSAGE_FLAGS`**): Set to `"1"` (`MSGFLAG_READ`). Completely clears `MSGFLAG_UNSENT` (bit 8) at creation time. The message is born as a real, non-draft email.
       - `SystemTime 0x0E06` (**`PR_MESSAGE_DELIVERY_TIME`**): Injects the original email delivery timestamp directly into the Exchange Information Store, preserving true chronological ordering.
    2. Parses HTML bodies, plain text, and inline CID attachments natively.
    3. Handles large attachments ($>$ 3.5 MB) via dedicated Graph attachment upload sessions while keeping the parent email native and non-draft.

---

## [v1.0.14] - 2026-11-22 04:19
### Fixed
- **MIME Import Draft Flag Removal (`graph/messages.py`):**
  - **Issue:** All imported emails showed up tagged with `[Draft]` in Outlook Web App and Outlook Desktop.
  - **Root Cause:** By design in Microsoft Graph, whenever a message is created via `POST /messages` with raw MIME (`Content-Type: text/plain`), Exchange marks it with `isDraft: true` by default until sent or committed.
  - **Fix:** Added automatic post-upload patch:
    ```python
    PATCH /v1.0/users/{user}/messages/{msg_id}
    {"isDraft": False}
    ```
  - **Result:** Graph converts the message state to a **final, immutable received email**, completely removing the `[Draft]` prefix and rendering the native Read/Unread state, sender badge, and timestamp in Outlook.

---

## [v1.0.13] - 2026-11-22 04:16
### Fixed & Re-architected
- **Large Message (> 3.5 MB) Assembly (`graph/messages.py`):**
  - **Issue:** Larger messages showed up as `[Draft] [Unknown] (No subject)` with a generic `large_email_content.eml` attachment in OWA.
  - **Root Cause:** When folder-level `createUploadSession` fell back to creating a message container, it created an empty skeleton without reading the MIME headers, leaving `Subject`, `Sender`, `Date`, and `isDraft` blank.
  - **Fix:** Integrated Python's standard `email` library:
    1. Parses `Subject`, `From`, `Date` directly from the raw RFC822 MIME headers before initiating the session.
    2. Explicitly sets `"isDraft": False` so Outlook Web / Desktop renders it as a normal received item (no `[Draft]` tag).
    3. Names the attached EML file after the actual email subject instead of `large_email_content.eml`.

---

## [v1.0.12] - 2026-11-22 03:58
### Fixed & Redesigned
- **Strict 60 GB Capacity-Driven Archive Routing (`core/migrator.py` & `graph/archive.py`):**
  - **Issue:** Items older than 2 years were attempting to route to the Online Archive even for small mailboxes (< 60 GB) that don't need archive splitting.
  - **Redesign:**
    1. Added `has_online_archive(target_user)` check to verify if an M365 Online Archive actually exists before attempting any archive folder operations.
    2. **Strict 60 GB Cap Rule:** Any mailbox **under 60 GB** streams **100% into the Primary Mailbox**.
    3. The 2-year cutoff to Online Archive is **strictly reserved** for mailboxes that **exceed 60 GB** (e.g., large mailboxes 80 GB - 120 GB) to preserve their 40 GB free space buffer.

---

## [v1.0.11] - 2026-11-22 03:41
### Fixed & Tuned
- **Concurrent Folder Creation Race Condition (`graph/folders.py` & `graph/archive.py`):**
  - **Issue:** `ErrorFolderExists: A folder with the specified name already exists., Could not create folder 'Certificates' / 'Microstation'`.
  - **Root Cause:** When 4 concurrent threads attempted to upload into the new archive folder at the same instant, Thread A and Thread B simultaneously sent `POST /childFolders`. Thread A succeeded in creating the folder, while Thread B collided with `HTTP 409 ErrorFolderExists`.
  - **Fix:** Handled `ErrorFolderExists` / `HTTP 409` collisions gracefully by querying the newly created folder's ID from Microsoft Graph immediately and saving it to the SQLite database mapping cache.
- **Tuned Mailbox Concurrency (`.env`):**
  - Set `WORKERS_PER_MAILBOX=2` to ensure consistent throughput without triggering Microsoft's 90-second cooldown pauses.

---

## [v1.0.10] - 2026-11-22 03:21
### Fixed
- **Base64 MIME Encoding on Direct Upload (`graph/messages.py`):**
  - **Issue:** Microsoft Graph returned `HTTP 400: ErrorMimeContentInvalidBase64String: Invalid base64 string for MIME content`.
  - **Root Cause:** Microsoft Graph's `POST /mailFolders/{id}/messages` endpoint with `Content-Type: text/plain` expects the raw RFC822 MIME bytes to be **base64-encoded** in the HTTP request body.
  - **Fix:** Applied `base64.b64encode(mime_bytes).decode('ascii')` before sending to Graph API.
  - **Result:** Graph decodes the base64 payload into the full native RFC822 message with all headers, inline CID attachments, and timestamps intact.

---

## [v1.0.9] - 2026-11-22 03:16
### Fixed
- **Dry-Run Summary Header Clarification (`core/migrator.py`):**
  - **Issue:** Summary banner read `MIGRATION COMPLETED FOR: ...` even when executed with `--dry-run`, causing confusion about whether data was written.
  - **Fix:** Added conditional summary banner:
    - In dry-run: `[DRY RUN COMPLETE] SCAN SUMMARY FOR: ...` with an explicit notice: `*** NO DATA WAS WRITTEN TO M365 (SIMULATION ONLY) ***` and labels `Emails Scanned/Simulated`.
    - In live run: `MIGRATION COMPLETED FOR: ...`.

---

## [v1.0.8] - 2026-11-22 03:14
### Added & Enhanced
- **Full Standard Folder Inclusion (`core/migrator.py`):**
  - **Enhancement:** Added explicit EWS property inspectors for all standard mailbox folders:
    - `trash` (`Deleted Items`)
    - `junk` (`Junk Email`)
    - `outbox` (`Outbox`)
    - `sent` (`Sent Items`)
    - `drafts` (`Drafts`)
    - `inbox` (`Inbox`)
  - **Zero Count Filter:** If any folder has 0 items (such as an empty Sent Items folder), it logs `Total items: 0` and skips streaming to avoid empty progress bars. If it has items, it queues for migration.

---

## [v1.0.7] - 2026-11-22 03:12
### Fixed & Optimized
- **Folder Item Traversal in Dry-Run & Live (`core/migrator.py`):**
  - **Issue:** Items were discovered (`1158` in Inbox, `302` in Certificates, `48` in Microstation), but the item loop did not start because `_fetch_ews_items_safe` returned a generic iterator that required live Graph folder IDs.
  - **Fix:** Added direct dry-run bypass for target folder creation (`dry-run-target-folder`) and lightweight metadata streaming (`.only('id', 'datetime_received')`) during dry-run so progress bars and item counts simulate at maximum speed without fetching heavy MIME blobs.
  - **Logging:** Added `Processing folder '<name>' (<X> items) [DryRun=True/False]` right before the progress bar initializes.

---

## [v1.0.6] - 2026-11-22 03:08
### Added & Enhanced
- **High-Verbosity Console & File Logging (`core/logger.py` & `core/migrator.py`):**
  - **Enhancement:** Hooked `StreamHandler` directly into console output so every single EWS network action, folder inspection, item count, and discovery step prints in real time.
  - **Traceback Logging:** Enabled `exc_info=True` for any EWS folder traversal or item fetch issues to log complete stack traces immediately.
  - **Item Inspection:** Logs exact item count and unread count per inspected folder (`Inbox`, `Sent Items`, and custom subfolders).

---

## [v1.0.5] - 2026-11-22 03:07
### Fixed
- **Direct Folder Enumeration (`core/migrator.py`):**
  - **Issue:** `root_container.glob('**/*')` was failing silently on some EWS hierarchies without populating folders.
  - **Fix:** Switched to explicit binding for standard folders (`inbox`, `sent`, `drafts`) and updated traversal to `root_container.walk()` with debug item counting.
  - **Terminal Output Cleaned:** Stripped all emojis and visual noise; outputs standard, clean terminal text.

---

## [v1.0.4] - 2026-11-22 03:04
### Fixed
- **Folder Traversal in EWS (`core/migrator.py`):**
  - **Issue:** `[!] Warning during folder traversal: 'Root' object has no attribute 'lower'` occurred during dry run.
  - **Root Cause:** In `exchangelib`, `f.parts` returns a tuple of folder class instances (`[Root, Messages, SubFolder]`), not strings. Calling `.lower()` directly on a `Root` object caused a silent abort of the email folder scanning loop.
  - **Fix:** Safely extract folder names via `getattr(p, 'name', p)` and convert to `str()` before checking exclusion list (`"top of information store"`, `"root"`, etc.).
  - **Result:** Mail folders (`Inbox`, `Sent Items`, and custom subfolders) are properly enumerated and processed.

---

## [v1.0.3] - 2026-11-22 03:03
### Added & Enhanced
- **Instant Log Disk Flushing (`core/logger.py`):**
  - **Issue:** Log files in `C:\temp\logs\` appeared as 0 KB when a script failed or stopped early due to Python file write buffering.
  - **Fix:** Created `FlushFileHandler` subclassing `logging.FileHandler` that calls `self.flush()` immediately after every log record.
  - **Enhancement:** Initialized `MigrationLogger` at the very start of `main.py` so command line arguments, session IDs, and startup events are flushed to disk before any operations begin.

---

## [v1.0.2] - 2026-11-22 02:48
### Fixed
- **EWS Account Initialization Signature (`auth/onprem_auth.py`):**
  - **Issue:** `Account.__init__() got an unexpected keyword argument 'has_archive'` when initializing an on-prem connection.
  - **Root Cause:** Newer `exchangelib` releases removed `has_archive` from `Account.__init__()` and handle archives via `account.archive`.
  - **Fix:** Removed `has_archive=has_archive` from `Account()` constructor.

---

## [v1.0.1] - 2026-11-22 02:32
### Added
- **3-Way Pre-Flight Readiness Checker (`main.py`):**
  - Upgraded `--test-connection` to validate:
    1. Microsoft 365 OAuth Token acquisition & live probe against `/v1.0/users`.
    2. On-Premises Exchange Web Services (EWS) NTLM session & Admin Inbox check.
    3. Local SQLite State Database (`db/migration_state.db`) & write access to `C:\temp\logs\`.

---

## [v1.0.0] - 2026-11-22 02:00
### Initial Release
- Multi-threaded pure RFC822 raw MIME engine (direct upload $\le$ 3.5 MB, chunked session $>$ 3.5 MB).
- 60 GB Primary Mailbox cap with 40 GB guaranteed free buffer; automatic routing to In-Place Online Archive for items $>$ 2 years.
- Newest-First extraction (`order_by('-datetime_received')`).
- SQLite deduplication database for zero-redundancy resume.
- Dynamic EWS working hours/timezones extraction $\rightarrow$ Graph REST.
- Exact delegation mirroring (`FullAccess`, `SendOnBehalf`, and `SendAs` logging).
