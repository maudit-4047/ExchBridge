import os
from pathlib import Path
from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

def _get_secret(key: str, default: str = "") -> str:
    val = os.getenv(key, default)
    if val and (val.startswith("ENC:DPAPI:") or val.startswith("ENC:FERNET:")):
        try:
            from core.security import SecretVault
            return SecretVault.decrypt_string(val)
        except Exception as e:
            print(f"[!] Warning: Failed to decrypt {key}: {e}")
            return val
    return val

class Config:
    # M365 Auth & Multi-App Pool
    M365_TENANT_ID = os.getenv("M365_TENANT_ID", "")
    M365_CLIENT_ID = os.getenv("M365_CLIENT_ID", "")
    M365_CLIENT_SECRET = _get_secret("M365_CLIENT_SECRET", "")
    GRAPH_API_BASE = "https://graph.microsoft.com/v1.0"
    GRAPH_API_BETA = "https://graph.microsoft.com/beta"

    @classmethod
    def get_m365_app_pool(cls) -> list[dict]:
        """
        Discovers all configured M365 App Registrations for rate-limit distribution.
        Checks base M365_CLIENT_ID, numbered keys M365_CLIENT_ID_2 .. M365_CLIENT_ID_10,
        and optional M365_APP_POOL JSON array.
        Returns a list of dicts: [{"client_id": str, "client_secret": str, "name": str}, ...]
        """
        pool = []
        seen = set()

        # 1. Base / Primary App Registration
        if cls.M365_CLIENT_ID and cls.M365_CLIENT_SECRET:
            pool.append({
                "client_id": cls.M365_CLIENT_ID,
                "client_secret": cls.M365_CLIENT_SECRET,
                "name": "App-1 (Primary)"
            })
            seen.add(cls.M365_CLIENT_ID)

        # 2. Numbered App Registrations: M365_CLIENT_ID_2, M365_CLIENT_ID_3 ...
        for idx in range(2, 21):
            c_id = os.getenv(f"M365_CLIENT_ID_{idx}", "").strip()
            c_sec = _get_secret(f"M365_CLIENT_SECRET_{idx}", "").strip()
            if c_id and c_sec and c_id not in seen:
                pool.append({
                    "client_id": c_id,
                    "client_secret": c_sec,
                    "name": f"App-{idx}"
                })
                seen.add(c_id)

        # 3. Optional JSON array in M365_APP_POOL
        raw_pool = os.getenv("M365_APP_POOL", "").strip()
        if raw_pool:
            try:
                import json
                parsed = json.loads(raw_pool)
                if isinstance(parsed, list):
                    for i, item in enumerate(parsed):
                        cid = item.get("client_id", "").strip()
                        csec = item.get("client_secret", "").strip()
                        if cid and csec and cid not in seen:
                            pool.append({
                                "client_id": cid,
                                "client_secret": csec,
                                "name": item.get("name", f"App-Pool-{i+1}")
                            })
                            seen.add(cid)
            except Exception:
                pass

        return pool
    
    # On-Prem Exchange Auth & Inventory Scoping
    ONPREM_EWS_SERVER = os.getenv("ONPREM_EWS_SERVER", "mail.contoso.com")
    ONPREM_ADMIN_USER = os.getenv("ONPREM_ADMIN_USER", "Administrator@contoso.com")
    ONPREM_ADMIN_PASSWORD = _get_secret("ONPREM_ADMIN_PASSWORD", "")
    ONPREM_AUTH_TYPE = os.getenv("ONPREM_AUTH_TYPE", "NTLM")
    SOURCE_MAILBOX_OUS = os.getenv("SOURCE_MAILBOX_OUS", "").strip()
    ONPREM_POWERSHELL_URI = os.getenv("ONPREM_POWERSHELL_URI", "").strip()
    DASHBOARD_LIVE_INVENTORY_MINS = int(os.getenv("DASHBOARD_LIVE_INVENTORY_MINS", "0") or 0)
    DASHBOARD_LIVE_M365_MINS = int(os.getenv("DASHBOARD_LIVE_M365_MINS", "5") or 0)
    
    # Concurrency & Speed Tuning
    MAX_CONCURRENT_USERS = int(os.getenv("MAX_CONCURRENT_USERS", "3"))
    WORKERS_PER_MAILBOX = int(os.getenv("WORKERS_PER_MAILBOX", "6"))
    ONPREM_MAX_CONNECTIONS = int(os.getenv(
        "ONPREM_MAX_CONNECTIONS",
        str(max(16, min(24, WORKERS_PER_MAILBOX * MAX_CONCURRENT_USERS + 4)))
    ))
    
    # Retry & Throttling
    BATCH_SIZE = int(os.getenv("BATCH_SIZE", "50"))
    MAX_RETRIES = int(os.getenv("MAX_RETRIES", "5"))
    RETRY_BACKOFF_FACTOR = float(os.getenv("RETRY_BACKOFF_FACTOR", "2.0"))
    
    # Migration Toggles
    MIGRATE_EMAILS = os.getenv("MIGRATE_EMAILS", "True").lower() in ("true", "1")
    MIGRATE_CALENDARS = os.getenv("MIGRATE_CALENDARS", "True").lower() in ("true", "1")
    MIGRATE_CONTACTS = os.getenv("MIGRATE_CONTACTS", "True").lower() in ("true", "1")
    MIGRATE_TASKS = os.getenv("MIGRATE_TASKS", "True").lower() in ("true", "1")
    MIGRATE_NOTES = os.getenv("MIGRATE_NOTES", "True").lower() in ("true", "1")
    
    # Dynamic Storage Rules: Cap Primary Mailbox to guarantee free space buffer
    PRIMARY_MAILBOX_CAP_GB = float(os.getenv("PRIMARY_MAILBOX_CAP_GB", "60.0")) # Target 60 GB in Primary (100 GB plans)
    GUARANTEED_FREE_SPACE_GB = 100.0 - PRIMARY_MAILBOX_CAP_GB # e.g. 100 GB cap - 60 GB = 40 GB free buffer
    
    # In-Place Cloud Archive Dynamic Spillover (Spills excess data to Online Archive)
    MIGRATE_ARCHIVE_SEPARATION = os.getenv("MIGRATE_ARCHIVE_SEPARATION", "True").lower() in ("true", "1")
    USE_DYNAMIC_STORAGE_SPILLOVER = os.getenv("USE_DYNAMIC_STORAGE_SPILLOVER", "True").lower() in ("true", "1")
    ARCHIVE_CUTOFF_YEARS = int(os.getenv("ARCHIVE_CUTOFF_YEARS", "2"))
    ARCHIVE_YEARLY_FOLDERS = os.getenv("ARCHIVE_YEARLY_FOLDERS", "False").lower() in ("true", "1")
    ARCHIVE_PROTECT_RECENT_DAYS = int(os.getenv("ARCHIVE_PROTECT_RECENT_DAYS", "90"))
    ARCHIVE_PROTECT_LAST_MODIFIED_DAYS = int(os.getenv("ARCHIVE_PROTECT_LAST_MODIFIED_DAYS", "180"))
    SPILL_TRASH_JUNK_TO_ARCHIVE = os.getenv("SPILL_TRASH_JUNK_TO_ARCHIVE", "True").lower() in ("true", "1")
    AUTO_DETECT_PRIMARY_QUOTA = os.getenv("AUTO_DETECT_PRIMARY_QUOTA", "True").lower() in ("true", "1")
    PLAN1_PRIMARY_SOFT_CAP_GB = float(os.getenv("PLAN1_PRIMARY_SOFT_CAP_GB", "35.0"))
    PLAN1_PRIMARY_HARD_CAP_GB = float(os.getenv("PLAN1_PRIMARY_HARD_CAP_GB", "47.0"))
    PLAN2_PRIMARY_SOFT_CAP_GB = float(os.getenv("PLAN2_PRIMARY_SOFT_CAP_GB", "60.0"))
    PLAN2_PRIMARY_HARD_CAP_GB = float(os.getenv("PLAN2_PRIMARY_HARD_CAP_GB", "92.0"))
    PRIMARY_HARD_CAP_GB = float(os.getenv(
        "PRIMARY_HARD_CAP_GB",
        "47.0" if PRIMARY_MAILBOX_CAP_GB < 50.0 else "92.0"
    ))
    
    # Database
    DB_PATH = BASE_DIR / "db" / "migration_state.db"
    DB_DIR = BASE_DIR / "db" / "mailboxes"
