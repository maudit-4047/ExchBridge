# ExchBridge — Exchange to Microsoft 365 Migration Engine

**ExchBridge** is a high-performance, fault-tolerant Python migration engine for migrating mailboxes, folder hierarchies, Online Archives, calendars, contacts, tasks, notes, categories, inbox rules, and permissions from **on-premises Exchange Server** (`exchangelib` / EWS) to **Microsoft 365 Exchange Online** (Microsoft Graph API).

Includes a **live read-only web dashboard** (`dashboard.py`) with real-time M365 Primary + Online Archive comparison, per-mailbox WAL SQLite tracking, automated Entra ID multi-app provisioning (`--first-run`), and Windows DPAPI secret encryption.

---

## Architecture & APIs Used

| Layer | Technology / API | Purpose |
|---|---|---|
| **Source (On-Prem Exchange)** | **EWS** (`exchangelib`, NTLM / Basic) | Exports raw RFC 822 MIME streams, folders, Calendar, Contacts, Tasks, Notes, Inbox Rules, OOF, Master Categories, and permissions. Supports both Delegate access and `ApplicationImpersonation` (with automatic fallback). |
| **Source Inventory (Optional)** | **Remote Exchange PowerShell** (WinRM) + **EWS Fallback** | Discovers mailboxes, item counts, and sizes (`ad_inventory.csv`). Automatically falls back to EWS if WinRM is blocked. |
| **Target Ingestion** | **Microsoft Graph `/beta` (`importMime`)** | Direct RFC 822 MIME upload (`isDraft: false`, zero `[Draft]` labels), preserving headers, inline CID images, read/unread state, and timestamps. Supports chunked upload sessions for large messages and `--old-method` JSON fallback. |
| **Target Online Archive** | **Microsoft Graph `/beta` + `308` Redirect Session** | Routes spilled/archived emails directly into the target's Exchange Online Archive mailbox. |
| **Target Extras & Management** | **Microsoft Graph `/v1.0`** | Creates folders, Calendar events, Contacts, Master Categories (names & colors), Inbox Rules, Distribution Groups, and runs `/$batch` folder stats & `--verify-missing` checks. |
| **Authentication & Pooling** | **MSAL** (`ConfidentialClientApplication`) + **Windows DPAPI** | OAuth 2.0 Client Credentials flow across up to **20 Entra ID App Registrations** with automatic HTTP `429` round-robin rotation. Secrets encrypted on disk via `CryptProtectData`. |
| **State Tracking** | **SQLite (WAL mode)** | Per-mailbox state database (`db/mailboxes/<email>.db`) for instant resume, deduplication, and error logging. |

---

## Key Features

- **Zero-Draft MIME Ingestion**: Uses Graph Beta `importMime` so migrated emails never get stuck with `[Draft]` flags.
- **Automated Multi-App Provisioning (`--first-run`)**: Signs in once as Global Admin via browser, creates up to 10 Entra ID App Registrations, grants all required Graph Application permissions, writes `.env`, and encrypts secrets with Windows DPAPI.
- **Dynamic Quota & Online Archive Spillover**: Auto-detects target M365 mailbox quota (50 GB Plan 1 / Shared vs. 100 GB Plan 2), protects recent emails (configurable `ARCHIVE_PROTECT_RECENT_DAYS`), and spills older/excess data to Online Archive once the soft cap is reached.
- **Verify-Missing Recovery (`--verify-missing`)**: Scans live M365 Primary + Online Archive non-draft emails and re-uploads any items missing from M365 even if marked `done` in SQLite.
- **Safe Targeted Purge (`--purge-m365`)**: Supports `--dry-run`, `--drafts-only`, `--archive-only`, and `--recent-archive-only` to clean up stray drafts or misplaced archive items and reset matching SQLite rows.
- **Live Read-Only Web Dashboard (`dashboard.py`)**: Watches SQLite WAL databases in read-only mode (`?mode=ro`) and refreshes live M365 Primary + Online Archive counts via Graph `/$batch`.
- **Post-Migration Task Generator**: Outputs per-mailbox Exchange Online PowerShell scripts (`post_migration_tasks/*.ps1`) for 150 MB send/receive limits, audit logging, forwarding, and delegation.

---

## Quick Start

### 1. Python Environment Setup

**Windows (PowerShell):**
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

**Linux / macOS:**
```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

> **Linux Compatibility:** The migration engine (`main.py`) and read-only dashboard (`dashboard.py`) run natively on Linux (Python 3.10+).
> - Secret encryption in `--first-run` automatically uses **Windows DPAPI** (`ENC:DPAPI:`) on Windows and **Fernet** (`ENC:FERNET:` with a `0600` key at `~/.exchange_migrator_key`) on Linux/macOS. Note that `ENC:DPAPI:` tokens encrypted on Windows cannot be decrypted on Linux.
> - PowerShell-backed features (`--first-run`, `--sync-groups`, and Remote PowerShell inventory) require **PowerShell 7 (`pwsh`)** with `Microsoft.Graph` / `ExchangeOnlineManagement` modules on Linux, or you can provision App Registrations in Entra ID and use EWS fallback.

### 2. Configure `.env`

Copy `.env.example` to `.env` and fill in your on-premises Exchange details:

```env
ONPREM_EWS_SERVER=mail.contoso.com
ONPREM_ADMIN_USER=Administrator@contoso.com
ONPREM_ADMIN_PASSWORD=your_onprem_admin_password
ONPREM_AUTH_TYPE=NTLM
```

### 3. Automated Entra ID App Setup (`--first-run`)

Instead of manually creating App Registrations in Azure Portal, run `--first-run` (default: 3 apps, recommended: 4–10 apps for multi-mailbox migrations):

```powershell
python main.py --first-run 10
```

**What `--first-run` does:**
1. Opens a Microsoft Graph PowerShell browser sign-in prompt for a **Global Administrator**.
2. Creates (or reuses) `MigrationEngine_Pool_01` through `MigrationEngine_Pool_N` in Entra ID (capped at 10 apps by `--first-run`; up to 20 supported manually in `.env`).
3. Assigns and grants admin consent for required **Microsoft Graph Application permissions**:
   - `Mail.ReadWrite`
   - `Mail-Advanced.ReadWrite.All`
   - `Calendars.ReadWrite`
   - `Contacts.ReadWrite`
   - `Tasks.ReadWrite.All`
   - `MailboxSettings.ReadWrite`
   - `Group.ReadWrite.All`
   - `User.Read.All`
4. Saves `M365_TENANT_ID`, `M365_CLIENT_ID*`, and `M365_CLIENT_SECRET*` into `.env` and automatically encrypts secrets (`ENC:DPAPI:` on Windows, `ENC:FERNET:` on Linux/macOS).

### 4. Pre-Flight Connection Test

```powershell
python main.py --test-connection
```

---

## CLI Parameters Reference (`main.py`)

### Setup, Diagnostics & Inventory

| Flag | Description |
|---|---|
| `--first-run [N]` | Automated Entra ID setup: Global Admin signs in once via browser, provisions `N` App Registrations (default: `3`, max `10`), grants consent, writes `.env`, and encrypts secrets with Windows DPAPI. |
| `--test-connection` | Tests Microsoft Graph (M365) and EWS (On-Prem Exchange) connectivity. |
| `--refresh-inventory` | Refreshes live on-prem Exchange item counts and sizes into `ad_inventory.csv` (and refreshes `m365_live_stats.json` if M365 is configured). |
| `--refresh-m365` | Refreshes live M365 Primary + Online Archive sizes and item counts into `m365_live_stats.json`. |
| `--ou "<OU>"` | Optional Exchange OU filter override for `--refresh-inventory` (defaults to `SOURCE_MAILBOX_OUS` in `.env`). |
| `--export-json` | Dumps M365 tenant and on-prem mailbox metadata to `C:\temp\*.json`. |
| `--stats [email \| all]` | Prints SQLite migration statistics and byte volume for a mailbox or `all`. |

### Migration Modes & Sources

| Flag | Description |
|---|---|
| `--source <emails>` | Comma-separated source email(s) on on-premises Exchange (e.g. `user1@contoso.com,user2@contoso.com`). |
| `--target <email \| guid>` | Target M365 mailbox email or Object ID GUID (defaults to `--source` when omitted). |
| `--json <file>` | Batch migration from a JSON config file (e.g. `batch.json`). |
| `--csv <file>` | Batch migration from a CSV file. |
| `--pst <file>` | Migrates a single local `.pst` file into M365. |
| `--target-archive` | *(Default with `--pst`)* Routes PST items to M365 Online Archive. |
| `--target-primary` | Routes `--pst` items to M365 Primary Mailbox instead of Online Archive. |
| `--include-onprem-archive` | Also migrates the user's on-premises Exchange In-Place Archive. |
| `--wizard` / `--auto-match` | Interactive menu to review mailbox sizes, primary caps, and archive split settings. |

### Execution, Sync & Recovery Options

| Flag | Description |
|---|---|
| `--concurrency <N>` | Number of mailboxes to migrate in parallel with stacked progress bars (default: `2`). |
| `--workers <N>` | Parallel upload worker threads per mailbox (overrides `WORKERS_PER_MAILBOX` in `.env`). |
| `--delta` | Delta Sync: only syncs items received since the last run and retries failed items. |
| `--verify-missing` | Scans live M365 Primary + Online Archive non-draft emails first and re-uploads any Exchange emails missing from M365, even if marked `done` in SQLite. |
| `--backfill-extras` | Backfills Master Category colors, Calendar/Contact categories, recurrence, subfolders, Tasks, Notes, Inbox Rules, and Sent Items timestamps without re-uploading emails. |
| `--fix-sent-dates` | Repairs Sent Items timestamps (`SystemTime 0x0E06`/`0x0039`) on already-migrated M365 mailboxes (Primary + Online Archive) without re-uploading emails. |
| `--old-method` | Forces legacy Graph JSON message reconstruction instead of Graph Beta `importMime`. |
| `--dry-run` | Simulates the operation without writing or deleting in M365. |
| `--impersonation` | Connects to on-premises Exchange via EWS `ApplicationImpersonation` instead of Delegate access. |
| `--impersonate-users <list>` | Comma-separated emails/aliases to use `ApplicationImpersonation` (all others try Delegate with automatic fallback). |
| `--check-licensing` | Enforces M365 license check during pre-flight (Shared Mailboxes do not require licenses). |
| `--sync-groups` | Auto-creates Distribution Lists and syncs members in M365. |
| `--generate-post-migration` | Generates post-migration Exchange Online PowerShell scripts (`.ps1`) for all mailboxes without syncing. |

### M365 Purge & Cleanup (`--purge-m365`)

> Always run with `--dry-run` first to preview what will be deleted.

| Flag | Description |
|---|---|
| `--purge-m365` | Permanently purges items from a single M365 mailbox and resets matching rows in SQLite. |
| `--m365-email-delete <email \| guid>` | Target M365 mailbox to purge (exclusive to `--purge-m365`). |
| `--matching-local-db-purge <email \| path>` | Local SQLite DB email or file path to match and reset alongside `--purge-m365`. |
| `--archive-only` | Purges **only** Online Archive folders/emails and resets Archive DB rows (Primary stays intact). |
| `--drafts-only` | Permanently deletes **only** stray `[Draft]` items outside the real `Drafts` folder. |
| `--recent-archive-only` | Permanently deletes **only** recent/current-year items misplaced inside Online Archive active folders so `--verify-missing` restores them to Primary. |
| `--yes` | Skips interactive confirmation prompt for `--purge-m365`. |

---

## Live Read-Only Web Dashboard (`dashboard.py`)

`dashboard.py` runs a local web UI that reads per-mailbox SQLite WAL databases in strict read-only mode (`?mode=ro`) and compares them against live M365 Primary + Online Archive stats (`m365_live_stats.json`) and on-prem inventory (`ad_inventory.csv`).

### Starting the Dashboard

```powershell
python dashboard.py --port 18080
```

If your migration databases live in another folder (for example, running the dashboard from a separate directory):

```powershell
python dashboard.py --db-dir C:\path\to\mig\db\mailboxes --port 18080
```

Then open **`http://127.0.0.1:18080`** in your browser.

### Dashboard CLI Flags

| Flag | Default | Description |
|---|---|---|
| `--port <N>` | `8080` | HTTP port for the local web server (use e.g. `18080` if `8080` is reserved on Windows). |
| `--host <ip>` | `127.0.0.1` | Bind address. |
| `--db-dir <path>` | `db/mailboxes` | Path to the folder containing per-mailbox `.db` files. |
| `--live-inventory-mins <N>` | `0` (`.env`: `DASHBOARD_LIVE_INVENTORY_MINS`) | Auto-refresh interval in minutes for `ad_inventory.csv` (`0` = disabled). |
| `--live-m365-mins <N>` | `5` (`.env`: `DASHBOARD_LIVE_M365_MINS`) | Auto-refresh interval in minutes for `m365_live_stats.json` via Graph `/$batch` (`0` = disabled). |

### Dashboard Features
- **Live M365 vs. Exchange Comparison**: Shows Primary + Online Archive item counts and GB alongside on-prem totals and DB progress.
- **Throughput & ETA**: Calculates live items/min and MB/min across active WAL databases.
- **Error Filtering & CSV Export**: Click any mailbox error badge to inspect error details or export all errors / summary to CSV.

---

## Environment Configuration (`.env`)

See [`.env.example`](.env.example) for the full template:

- **M365 Auth & Pool**: `M365_TENANT_ID`, `M365_CLIENT_ID`, `M365_CLIENT_SECRET`, `M365_CLIENT_ID_2`..`_20`, `M365_CLIENT_SECRET_2`..`_20`, `M365_APP_POOL`
- **On-Prem Exchange**: `ONPREM_EWS_SERVER`, `ONPREM_ADMIN_USER`, `ONPREM_ADMIN_PASSWORD`, `ONPREM_AUTH_TYPE`, `ONPREM_POWERSHELL_URI`, `SOURCE_MAILBOX_OUS`, `ONPREM_MAX_CONNECTIONS`
- **Dashboard**: `DASHBOARD_LIVE_INVENTORY_MINS`, `DASHBOARD_LIVE_M365_MINS`
- **Performance**: `MAX_CONCURRENT_USERS`, `WORKERS_PER_MAILBOX`, `BATCH_SIZE`, `MAX_RETRIES`, `RETRY_BACKOFF_FACTOR`
- **Quota & Archive Spillover**: `AUTO_DETECT_PRIMARY_QUOTA`, `PRIMARY_MAILBOX_CAP_GB`, `PRIMARY_HARD_CAP_GB`, `PLAN1_PRIMARY_SOFT_CAP_GB`, `PLAN1_PRIMARY_HARD_CAP_GB`, `PLAN2_PRIMARY_SOFT_CAP_GB`, `PLAN2_PRIMARY_HARD_CAP_GB`, `MIGRATE_ARCHIVE_SEPARATION`, `USE_DYNAMIC_STORAGE_SPILLOVER`, `ARCHIVE_CUTOFF_YEARS`, `ARCHIVE_YEARLY_FOLDERS`, `ARCHIVE_PROTECT_RECENT_DAYS`, `ARCHIVE_PROTECT_LAST_MODIFIED_DAYS`, `SPILL_TRASH_JUNK_TO_ARCHIVE`
- **Toggles**: `MIGRATE_EMAILS`, `MIGRATE_CALENDARS`, `MIGRATE_CONTACTS`, `MIGRATE_TASKS`, `MIGRATE_NOTES`

---

## Typical Migration Workflow

```powershell
# 1. Provision Entra ID apps & encrypt secrets
python main.py --first-run 10

# 2. Verify connections & build inventory
python main.py --test-connection
python main.py --refresh-inventory

# 3. Start the live dashboard in a second terminal
python dashboard.py --port 18080

# 4. Run initial mailbox migrations (balanced concurrency to avoid Graph 429 / EWS limits)
python main.py --source user1@contoso.com,user2@contoso.com --concurrency 2 --workers 3

# 5. Retry any transient throttle/EWS errors (fast, skips completed items)
python main.py --source user1@contoso.com,user2@contoso.com --concurrency 2 --workers 2

# 6. Sync Distribution Groups & backfill extras if needed
python main.py --sync-groups
python main.py --source user1@contoso.com --backfill-extras

# 7. Final cutover delta sync after MX switch
python main.py --source user1@contoso.com,user2@contoso.com --delta --concurrency 3
```

---

## License

Licensed under the **PolyForm Strict License 1.0.0** — source-available for non-commercial personal use and evaluation; commercial use, distribution, and resale are not permitted without a separate commercial license. See [LICENSE](LICENSE) or <https://polyformproject.org/licenses/strict/1.0.0>.

For commercial licensing or inquiries, contact **NetNuke** at **az@netnuke.com.au**.
