import argparse
import sys
import json
import csv
from datetime import datetime
from pathlib import Path
from colorama import init, Fore, Style
from config import Config
from auth.m365_auth import M365Auth
from auth.onprem_auth import OnPremExchangeAuth
from core.migrator import MigrationEngine
from core.pst_migrator import PSTMigrator
from core.discovery import CloudDiscovery
from graph.groups import GroupManager

init(autoreset=True)

def test_connections():
    print("\n" + "=" * 80)
    print("=== PRE-FLIGHT CONNECTION & READINESS DIAGNOSTICS ===")
    print("=" * 80)
    
    # -------------------------------------------------------------
    # Test 1: Microsoft 365 OAuth Token & Graph API Capabilities
    # -------------------------------------------------------------
    print("\n[1/3] Testing Microsoft 365 Entra ID OAuth & Graph Permissions...")
    m365_ok = False
    try:
        m365 = M365Auth()
        pool_status = m365.get_pool_status()
        print(f"    [OK] Entra ID App Pool: {len(pool_status)} registered application(s) detected.")
        for p in pool_status:
            print(f"         * {p['name']} (Client ID: {p['client_id'][:8]}...)")
        token = m365.get_access_token()
        print("    [OK] OAuth Token Acquired successfully (expires in ~60m).")
        
        # Test probing Graph API users endpoint with the token
        import requests
        res = requests.get(
            f"{Config.GRAPH_API_BASE}/users?$top=1&$select=id,displayName,userPrincipalName",
            headers={"Authorization": f"Bearer {token}"},
            timeout=10
        )
        if res.status_code == 200:
            sample_user = res.json().get("value", [{}])[0].get("userPrincipalName", "Tenant User")
            print(f"    [OK] Microsoft Graph REST is ACTIVE! (Verified probe user: {sample_user})")
            m365_ok = True
        else:
            print(f"    [ERROR] Microsoft Graph responded with error HTTP {res.status_code}: {res.text}")
    except Exception as e:
        print(f"    [ERROR] Microsoft 365 Connection FAILED: {e}")

    # -------------------------------------------------------------
    # Test 2: On-Premises Exchange Web Services (EWS) & Admin Access
    # -------------------------------------------------------------
    print(f"\n[2/3] Testing On-Premises Exchange Server ({Config.ONPREM_EWS_SERVER})...")
    onprem_ok = False
    try:
        onprem = OnPremExchangeAuth()
        print(f"    Connecting via {Config.ONPREM_AUTH_TYPE} as '{Config.ONPREM_ADMIN_USER}'...")
        
        # Probe on-premise admin account and check primary folder availability
        account = onprem.get_account(Config.ONPREM_ADMIN_USER)
        inbox_count = account.inbox.total_count if account.inbox else 0
        print(f"    [OK] EWS Session Established! Server '{Config.ONPREM_EWS_SERVER}' responded.")
        print(f"    [OK] Mailbox store accessible (Admin Inbox Items: {inbox_count}).")
        onprem_ok = True
    except Exception as e:
        print(f"    [ERROR] On-Premises Exchange Connection FAILED: {e}")
        print(f"    Tip: Verify ONPREM_ADMIN_PASSWORD in .env and ensure {Config.ONPREM_EWS_SERVER} is reachable on port 443.")

    # -------------------------------------------------------------
    # Test 3: Local SQLite State DB & Logging System
    # -------------------------------------------------------------
    print("\n[3/3] Testing Local State DB & Logging Storage...")
    local_ok = False
    try:
        from core.logger import MigrationLogger
        from db.state_db import MigrationStateDB
        logger = MigrationLogger.get_logger()
        db = MigrationStateDB()
        logger.info("Pre-flight connection test executed successfully.")
        print("    [OK] State Database (db/migration_state.db) is ready for resume tracking.")
        print("    [OK] Log directory (C:\\temp\\logs\\) is writable.")
        local_ok = True
    except Exception as e:
        print(f"    [ERROR] Local State System Error: {e}")

    # -------------------------------------------------------------
    # Final Readiness Summary
    # -------------------------------------------------------------
    print("\n" + "-" * 80)
    if m365_ok and onprem_ok and local_ok:
        print("[SUCCESS] All systems operational. Ready to migrate.")
        print("-" * 80 + "\n")
        return True
    else:
        print("[ERROR] Pre-flight checks failed. Resolve the issues above.")
        print("-" * 80 + "\n")
        return False

def sync_distribution_lists(groups_mgr, onprem_auth):
    """Discovers and migrates Distribution Groups and their members to M365."""
    print("\n==================================================")
    print("SYNCING DISTRIBUTION LISTS")
    print("==================================================")

    groups_json = Path("C:\\temp\\OnPrem_Distribution_Lists.json")
    groups_csv = Path("C:\\temp\\OnPrem_Distribution_Lists.csv")

    groups_list = []
    if groups_json.exists():
        with open(groups_json, mode="r", encoding="utf-8") as f:
            groups_list = json.load(f)
    elif groups_csv.exists():
        with open(groups_csv, mode="r", encoding="utf-8-sig") as f:
            groups_list = list(csv.DictReader(f))
    else:
        print("[!] No Distribution Lists file found in C:\\temp\\ (OnPrem_Distribution_Lists.json or .csv).")
        print("    If the client has no distribution lists, this step is complete.")
        return

    print(f"[*] Discovered {len(groups_list)} distribution lists to sync...")
    for g in groups_list:
        display_name = (g.get("DisplayName") or g.get("name") or "").strip()
        smtp_address = (g.get("PrimarySmtpAddress") or g.get("email") or "").strip()
        members_raw = g.get("Members") or g.get("members") or []
        
        if isinstance(members_raw, str):
            member_emails = [m.strip() for m in members_raw.split(";") if "@" in m]
        else:
            member_emails = members_raw

        try:
            gid = groups_mgr.get_or_create_distribution_list(display_name, smtp_address, member_emails)
            print(f"    [OK] Synced: {display_name} ({smtp_address}) with {len(member_emails)} members -> Group ID: {gid}")
        except Exception as e:
            print(f"    [ERROR] Failed to sync group '{display_name}': {e}")

    print("\n[OK] Distribution list sync complete!\n")

def export_directories_to_json(discovery, onprem_auth):
    out_dir = Path("C:\\temp")
    out_dir.mkdir(parents=True, exist_ok=True)
    
    print("\n==================================================")
    print("EXPORTING DIRECTORY DATA TO JSON")
    print("==================================================")

    print("[1/2] Fetching Microsoft 365 Cloud Directory...")
    try:
        m365_data = discovery.get_all_target_mailboxes()
        unique_m365_users = list(m365_data["by_guid"].values())
        m365_json_path = out_dir / "M365_Tenant_Mailboxes.json"
        with open(m365_json_path, mode="w", encoding="utf-8") as f:
            json.dump(unique_m365_users, f, indent=2)
        print(f"    [OK] Exported {len(unique_m365_users)} M365 accounts -> {m365_json_path}")
    except Exception as e:
        print(f"    [ERROR] Error exporting M365 data: {e}")

    print("[2/2] Exporting On-Premises Exchange Data...")
    onprem_csv = Path("C:\\temp\\OnPrem_GUIDs.csv")
    if onprem_csv.exists():
        with open(onprem_csv, mode="r", encoding="utf-8-sig") as f:
            onprem_data = list(csv.DictReader(f))
        onprem_json_path = out_dir / "OnPrem_Exchange_Mailboxes.json"
        with open(onprem_json_path, mode="w", encoding="utf-8") as f:
            json.dump(onprem_data, f, indent=2)
        print(f"    [OK] Exported {len(onprem_data)} On-Prem accounts -> {onprem_json_path}")
    else:
        print(f"    [INFO] Notice: C:\\temp\\OnPrem_GUIDs.csv not found to convert to JSON.")

    print("\n[OK] Export complete! Both JSON files are saved in C:\\temp\\.\n")

def interactive_migration_wizard(engine, discovery, onprem_auth, dry_run=False, delta_mode=False, use_old_method=False):
    print("\n" + "=" * 105)
    print("=== INTERACTIVE MAILBOX STAGING & CAPACITY PLANNING WIZARD ===")
    print(Fore.WHITE + f"   Target Primary Limit: {Config.PRIMARY_MAILBOX_CAP_GB} GB (Guarantees >= {Config.GUARANTEED_FREE_SPACE_GB} GB FREE in M365 Primary)")
    print(Fore.WHITE + "   Rest of data routes to Online Archive (Visible in Outlook left sidebar)")
    print(Fore.CYAN + "=" * 105)

    print("\n[*] Contacting M365 tenant to verify provisioned mailboxes...")
    tenant_index = discovery.get_all_target_mailboxes()

    onprem_json = Path("C:\\temp\\OnPrem_Exchange_Mailboxes.json")
    onprem_csv = Path("C:\\temp\\OnPrem_GUIDs.csv")

    onprem_list = []
    if onprem_json.exists():
        with open(onprem_json, mode="r", encoding="utf-8") as f:
            onprem_list = json.load(f)
    elif onprem_csv.exists():
        with open(onprem_csv, mode="r", encoding="utf-8-sig") as f:
            onprem_list = list(csv.DictReader(f))
    else:
        print(Fore.RED + "[!] Neither OnPrem JSON nor CSV found in C:\\temp\\. Please export on-prem mailboxes first.")
        return

    KNOWN_SIZES_GB = {}

    staged_accounts = []
    skipped_unmatched = []

    for row in onprem_list:
        src_name = (row.get("DisplayName") or "").strip()
        src_email = (row.get("PrimarySmtpAddress") or "").strip()
        src_guid = (row.get("ExchangeGuid") or "").strip()

        target_match = discovery.match_source_to_target(
            source_email=src_email,
            source_display_name=src_name,
            tenant_index=tenant_index
        )

        size_gb = KNOWN_SIZES_GB.get(src_email.lower(), 1.0)
        exceeds_safe_limit = size_gb > Config.PRIMARY_MAILBOX_CAP_GB

        if target_match:
            overflow_gb = max(0.0, size_gb - Config.PRIMARY_MAILBOX_CAP_GB)
            plan = f"FILLS <={Config.PRIMARY_MAILBOX_CAP_GB:.0f} GB PRIMARY -> SPILLS ~{overflow_gb:.1f} GB TO ARCHIVE" if exceeds_safe_limit else f"100% TO PRIMARY (Leaves >{100-size_gb:.1f} GB Free)"
            staged_accounts.append({
                "index": len(staged_accounts) + 1,
                "display_name": src_name,
                "source_email": src_email,
                "source_guid": src_guid,
                "target_guid": target_match["target_guid"],
                "target_email": target_match["primary_smtp"],
                "size_gb": size_gb,
                "exceeds_limit": exceeds_safe_limit,
                "plan": plan
            })
        else:
            skipped_unmatched.append({
                "display_name": src_name,
                "source_email": src_email
            })

    # Display Plan Table
    print("\n" + Fore.CYAN + "=" * 115)
    print(f"{'#':<3} | {'User Display Name':<20} | {'Source Email':<26} | {'Size':<9} | {'Planned Allocation'}")
    print(Fore.CYAN + "=" * 115)

    for a in staged_accounts:
        size_str = f"{a['size_gb']:.2f} GB"
        if a["exceeds_limit"]:
            plan_str = Fore.YELLOW + Style.BRIGHT + a["plan"] + Fore.WHITE
            size_styled = Fore.YELLOW + Style.BRIGHT + size_str + Fore.WHITE
        else:
            plan_str = Fore.GREEN + a["plan"] + Fore.WHITE
            size_styled = Fore.WHITE + size_str

        print(f"{a['index']:<3} | {a['display_name'][:20]:<20} | {a['source_email'][:26]:<26} | {size_styled:<18} | {plan_str}")

    print(Fore.CYAN + "=" * 115)

    if skipped_unmatched:
        print(f"\n[INFO] {len(skipped_unmatched)} accounts exist on-prem but are NOT in M365 (Will be skipped):")
        for u in skipped_unmatched:
            print(f"   - {u['display_name']} ({u['source_email']}) -> No M365 Target GUID")

    print("\nSelect mailboxes to migrate:")
    print("   - Enter 'all' to migrate all ready mailboxes.")
    print("   - Enter specific numbers separated by commas (e.g. '1, 4, 5').")
    print("   - Enter 'q' to cancel and quit.")
    
    choice = input("\nYour selection: ").strip().lower()
    if choice in ("q", "quit", "exit"):
        print("[*] Cancelled by user.")
        return

    selected_accounts = []
    if choice == "all":
        selected_accounts = staged_accounts
    else:
        try:
            indexes = [int(x.strip()) for x in choice.split(",") if x.strip().isdigit()]
            selected_accounts = [a for a in staged_accounts if a["index"] in indexes]
        except Exception:
            print("[!] Invalid selection. Aborting.")
            return

    if not selected_accounts:
        print("[*] No accounts selected. Exiting.")
        return

    oversized_selected = [a for a in selected_accounts if a["exceeds_limit"]]

    if oversized_selected:
        print(f"\n[WARN] {len(oversized_selected)} of the selected mailboxes exceed the {Config.PRIMARY_MAILBOX_CAP_GB:.0f} GB safe primary threshold:")
        for o in oversized_selected:
            overflow_gb = max(0.0, o["size_gb"] - Config.PRIMARY_MAILBOX_CAP_GB)
            print(f"   * {o['display_name']}: {o['size_gb']:.2f} GB (~{overflow_gb:.2f} GB will spill into Online Archive)")
        
        print(f"\nStrategy: Dynamic Real-Time Storage-Aware Spillover (Newest First).")
        print(f"Result: Primary Mailbox fills to exactly {Config.PRIMARY_MAILBOX_CAP_GB:.0f} GB, guaranteeing >={Config.GUARANTEED_FREE_SPACE_GB:.0f} GB free space!")
        print(f"Excess historical items spill automatically into M365 Online Archive (1.5 TB capacity).")

    print(f"\nReady to migrate {len(selected_accounts)} selected mailboxes.")
    proceed = input("Start migration now? (y/n): ").strip().lower()
    if proceed != "y":
        print("[*] Aborted by user.")
        return

    process_batch_list(
        engine=engine,
        discovery=discovery,
        accounts_list=selected_accounts,
        include_archive_flag=True,
        dry_run=dry_run,
        delta_mode=delta_mode,
        use_old_method=use_old_method,
        concurrency=Config.MAX_CONCURRENT_USERS
    )

def _resolve_mailbox_impersonation(src_email: str, tgt_email: str, global_flag: bool, impersonate_users_arg: str = None, item: dict = None) -> bool:
    if global_flag:
        return True
    if item:
        raw_item_flag = item.get("use_impersonation")
        if raw_item_flag is True or str(raw_item_flag or "").strip().lower() in ("1", "true", "yes"):
            return True
    if impersonate_users_arg:
        tokens = {t.strip().lower() for t in impersonate_users_arg.split(",") if t.strip()}
        candidates = set()
        for addr in (src_email, tgt_email):
            if addr:
                low = addr.strip().lower()
                candidates.add(low)
                if "@" in low:
                    candidates.add(low.split("@", 1)[0])
        if tokens & candidates:
            return True
    return False

def process_batch_list(engine, discovery, accounts_list, include_archive_flag, dry_run, delta_mode=False, use_old_method=False, concurrency=1, use_impersonation=False, impersonate_users=None, check_licensing=False, backfill_mode=False, verify_missing=False, sent_dates_only=False):
    import queue
    from concurrent.futures import ThreadPoolExecutor, as_completed

    # Cache all M365 tenant users upfront in 1 single Graph call for instant O(1) matching
    tenant_index = discovery.build_tenant_index()
    resolved_tasks = []

    for item in accounts_list:
        src_email = item.get("source_user") or item.get("source_email")
        tgt_email = item.get("target_user") or item.get("target_email")
        src_guid = item.get("source_guid")
        tgt_guid_hint = item.get("target_guid")
        display_name = item.get("display_name") or src_email
        mailbox_type = item.get("mailbox_type") or "User"
        item_include_archive = item.get("include_archive", include_archive_flag)

        if not src_email:
            print("[SKIP] Missing source_user/source_email in batch item!")
            continue

        target_match = discovery.match_source_to_target_fast(
            source_email=tgt_email or src_email,
            source_display_name=display_name,
            target_guid_hint=tgt_guid_hint if tgt_guid_hint else None,
            tenant_index=tenant_index
        )

        if not target_match:
            print(f"[SKIP] {display_name} ({src_email}) -> No provisioned M365 mailbox/GUID found on tenant!")
            continue

        # Pre-flight check target readiness (mailbox store active, license check optional)
        readiness = discovery.verify_target_readiness(target_match["target_guid"], require_license=check_licensing)
        if not readiness["ready"]:
            print(f"[SKIP] {display_name} ({target_match['primary_smtp']}) -> {readiness['details']}")
            continue

        task_dict = {
            "source_email": src_email,
            "target_email": target_match["primary_smtp"],
            "target_guid": target_match["target_guid"],
            "display_name": display_name,
            "dry_run": dry_run,
            "use_impersonation": _resolve_mailbox_impersonation(
                src_email,
                target_match["primary_smtp"],
                use_impersonation,
                impersonate_users,
                item=item,
            ),
        }
        if not backfill_mode:
            task_dict.update({
                "source_guid": src_guid if src_guid else None,
                "mailbox_type": mailbox_type,
                "include_onprem_archive": item_include_archive,
                "delta_mode": delta_mode,
                "use_old_method": use_old_method,
                "verify_missing": verify_missing,
            })
        resolved_tasks.append(task_dict)

    if not resolved_tasks:
        print(Fore.YELLOW + "[*] No valid accounts ready for migration.")
        return

    actual_concurrency = min(concurrency, len(resolved_tasks))
    action_label = "backfill extras" if backfill_mode else "migration"
    imp_names = [t["display_name"] for t in resolved_tasks if t.get("use_impersonation")]
    print(Fore.CYAN + f"\n[*] Starting {action_label} for {len(resolved_tasks)} mailbox(es) (Concurrency: {actual_concurrency})...")
    if imp_names:
        print(Fore.YELLOW + f"[*] Explicit ApplicationImpersonation ({len(imp_names)}): {', '.join(imp_names)} (others: Delegate + auto-fallback)\n")
    else:
        print("")

    def _run_task(task_info, slot=None):
        if backfill_mode:
            engine.backfill_extras(**task_info, slot_position=slot, sent_dates_only=sent_dates_only)
        else:
            engine.migrate_user(**task_info, slot_position=slot)

    if actual_concurrency <= 1:
        for t in resolved_tasks:
            _run_task(t, slot=None)
    else:
        slot_queue = queue.Queue()
        for i in range(actual_concurrency):
            slot_queue.put(i)

        def worker(task_info):
            slot = slot_queue.get()
            try:
                _run_task(task_info, slot=slot)
            finally:
                slot_queue.put(slot)

        with ThreadPoolExecutor(max_workers=actual_concurrency) as executor:
            futures = [executor.submit(worker, t) for t in resolved_tasks]
            for f in as_completed(futures):
                try:
                    f.result()
                except Exception as err:
                    print(Fore.RED + f"[!] Batch worker exception: {err}")

def main():
    parser = argparse.ArgumentParser(description="Enterprise Exchange & PST to Microsoft 365 Migrator")
    parser.add_argument("--test-connection", action="store_true", help="Test M365 Graph and On-Prem EWS connections")
    parser.add_argument("--export-json", action="store_true", help="Dump M365 tenant and On-Prem mailbox data to C:\\temp\\*.json")
    parser.add_argument("--refresh-inventory", action="store_true", help="Refresh live Exchange item counts/sizes into ad_inventory.csv (plus M365 live stats if configured)")
    parser.add_argument("--refresh-m365", action="store_true", help="Refresh live M365 Primary + Online Archive sizes and item counts into m365_live_stats.json")
    parser.add_argument("--ou", type=str, default="", help="Optional OU filter override for --refresh-inventory (defaults to SOURCE_MAILBOX_OUS in .env)")
    
    # Distribution Lists Sync
    parser.add_argument("--sync-groups", action="store_true", help="Auto-create Distribution Lists and members in M365")
    
    # Interactive Staging Wizard
    parser.add_argument("--wizard", action="store_true", help="Interactive menu: 60GB primary cap, review sizes, and set archive split")
    parser.add_argument("--auto-match", action="store_true", help="Alias for interactive wizard")
    
    # Single Account Migration
    parser.add_argument("--source", type=str, help="Source user email on on-premises Exchange")
    parser.add_argument("--target", type=str, help="Target user email or M365 GUID (defaults to source)")
    parser.add_argument("--include-onprem-archive", action="store_true", help="Also migrate on-premises Exchange In-Place Archive")
    
    # Batch Files
    parser.add_argument("--json", type=str, help="Path to batch JSON configuration file (e.g. batch.json)")
    parser.add_argument("--csv", type=str, help="Path to batch CSV file")
    
    # PST Migration
    parser.add_argument("--pst", type=str, help="Path to single PST file to migrate")
    parser.add_argument("--target-archive", action="store_true", default=True, help="Route PST to M365 Online Archive (default)")
    parser.add_argument("--target-primary", action="store_false", dest="target_archive", help="Route PST to M365 Primary Mailbox")
    
    # Simulation
    parser.add_argument("--dry-run", action="store_true", help="Simulate without writing to M365")
    
    # Delta Sync
    parser.add_argument("--delta", action="store_true", help="Delta Sync: Only sync items received since last run & retry failed items")
    
    # Message Ingestion Engine Toggle
    parser.add_argument("--old-method", action="store_true", help="Force legacy JSON message reconstruction instead of Graph Beta importMime")

    # Mailbox Stats & Byte Volume Audit
    parser.add_argument("--stats", type=str, nargs="?", const="all", help="Display migration statistics and byte volume for a mailbox (or 'all')")

    # Multi-Mailbox Concurrency & Stacked Progress
    parser.add_argument("--concurrency", type=int, default=2, help="Concurrent mailboxes to migrate with stacked progress bars (default: 2)")
    parser.add_argument("--workers", type=int, help="Parallel upload worker threads per mailbox (overrides WORKERS_PER_MAILBOX in .env, e.g. 6-10)")

    # EWS Impersonation Toggle
    parser.add_argument("--impersonation", action="store_true", help="Connect to on-premises Exchange via EWS ApplicationImpersonation instead of Delegate access")
    parser.add_argument("--impersonate-users", type=str, help="Comma-separated emails or aliases to connect via EWS ApplicationImpersonation (all others use Delegate with automatic fallback)")

    # Post-Migration Tasks Generator
    parser.add_argument("--generate-post-migration", action="store_true", help="Generate post-migration PowerShell scripts for all mailboxes without syncing")

    # Automated Global Admin Provisioning
    parser.add_argument("--first-run", nargs="?", const=3, type=int, help="Automated setup: Global Admin signs in once via browser, provisions multi-app registrations (default: 3 apps), grants consent, updates .env, and encrypts secrets.")

    # Optional Strict Licensing Pre-Check
    parser.add_argument("--check-licensing", action="store_true", help="Assert user license during pre-flight (note: Shared Mailboxes do not require licenses and are ready if provisioned)")

    # Backfill Extras (No email re-upload) & Isolated Purge/Reset
    parser.add_argument("--verify-missing", action="store_true", help="Scan live M365 Primary + Online Archive non-draft emails first and re-upload any Exchange emails missing from M365 even if previously recorded in SQLite")
    parser.add_argument("--backfill-extras", action="store_true", help="Backfill Master Category colors, Calendar/Contact categories + recurrence + subfolders, Tasks, Notes, Inbox Rules, and Sent Items timestamps without re-uploading emails")
    parser.add_argument("--fix-sent-dates", action="store_true", help="Repair Sent Items timestamps (MAPI 0x0E06/0x0039) on already-migrated M365 mailboxes without re-uploading emails")
    parser.add_argument("--purge-m365", action="store_true", help="Purge M365 mailbox and reset local SQLite DB (uses --m365-email-delete and optional --matching-local-db-purge; add --archive-only to keep Primary intact)")
    parser.add_argument("--m365-email-delete", "--m365-emal-delete", dest="m365_email_delete", type=str, help="Single target M365 mailbox email or GUID to purge (exclusive to --purge-m365; never overlaps --source/--target)")
    parser.add_argument("--matching-local-db-purge", type=str, help="Optional on-prem email or local DB filename/path to match and reset in local SQLite DB alongside --purge-m365")
    parser.add_argument("--archive-only", action="store_true", help="Used with --purge-m365: purge ONLY Online Archive folders/emails and reset Archive DB rows while keeping Primary mailbox untouched")
    parser.add_argument("--drafts-only", action="store_true", help="Used with --purge-m365: permanently delete ONLY stray/duplicate [Draft] items outside the real Drafts folder (combine with --archive-only for Online Archive only)")
    parser.add_argument("--recent-archive-only", action="store_true", help="Used with --purge-m365: permanently delete ONLY recent/current-year (e.g. 2026 / <=90d) emails placed inside Online Archive active folders and clear their Archive DB rows so --verify-missing restores them to Primary")
    parser.add_argument("--yes", action="store_true", help="Confirm --purge-m365 without interactive prompt")

    args = parser.parse_args()

    # Initialize logger immediately at process entry
    from core.logger import MigrationLogger
    logger = MigrationLogger.get_logger()
    logger.info(f"Command line invoked: {' '.join(sys.argv)}")

    # Automated First-Run Setup Mode
    if args.first_run is not None:
        from core.app_provisioner import AppProvisioner
        provisioner = AppProvisioner()
        provisioner.execute_first_run(num_apps=args.first_run)
        return

    if args.test_connection:
        test_connections()
        return

    if args.refresh_inventory or args.refresh_m365:
        from core.inventory_sync import (
            format_bytes_human,
            has_valid_m365_config,
            parse_ou_list,
            refresh_inventory_csv,
            refresh_m365_stats,
        )
        if args.refresh_inventory:
            print("\n" + "=" * 70)
            print("=== LIVE ON-PREMISES EXCHANGE INVENTORY REFRESH (.env) ===")
            print("=" * 70)
            ou_override = parse_ou_list(args.ou) if args.ou else None
            try:
                res = refresh_inventory_csv(ous=ou_override)
                ous_txt = ", ".join(res["ous"]) if res["ous"] else "existing inventory allow-list"
                print(f"   [OK] Method     : {res['method']}")
                print(f"   [OK] Scope      : {ous_txt}")
                print(f"   [OK] Mailboxes  : {res['mailboxes']}")
                print(f"   [OK] Total Items: {res['total_items']:,}")
                print(f"   [OK] Total Size : {format_bytes_human(res['total_bytes'])}")
                print(f"   [OK] Saved CSV  : {res['path']}")
                if res.get("powershell_note"):
                    print(f"   [INFO] Remote PS fallback note: {res['powershell_note']}")
            except Exception as inv_err:
                print(Fore.RED + f"   [ERROR] Inventory refresh failed: {inv_err}")
                sys.exit(1)
            print("=" * 70)

        if args.refresh_m365 or (args.refresh_inventory and has_valid_m365_config()):
            print("\n" + "=" * 70)
            print("=== LIVE M365 PRIMARY & ONLINE ARCHIVE REFRESH (.env) ===")
            print("=" * 70)
            try:
                mres = refresh_m365_stats()
                print(f"   [OK] Mailboxes      : {mres['mailboxes']}")
                print(f"   [OK] M365 Primary   : {mres['primary_items']:,} items | {format_bytes_human(mres['primary_bytes'])}")
                print(f"   [OK] M365 Archive   : {mres['archive_items']:,} items | {format_bytes_human(mres['archive_bytes'])}")
                print(f"   [OK] M365 Combined  : {mres['total_items']:,} items | {format_bytes_human(mres['total_bytes'])}")
                print(f"   [OK] Saved JSON     : {mres['path']}")
            except Exception as m365_err:
                if args.refresh_m365:
                    print(Fore.RED + f"   [ERROR] M365 stats refresh failed: {m365_err}")
                    sys.exit(1)
                print(Fore.YELLOW + f"   [WARN] M365 stats refresh skipped: {m365_err}")
            print("=" * 70 + "\n")
        else:
            print()
        return

    if args.stats:
        from db.state_db import MigrationStateDB
        state_db = MigrationStateDB()
        target_input = args.stats.strip().lower()
        
        print("\n" + "=" * 70)
        print("=== MAILBOX MIGRATION STATE & BYTE VOLUME AUDIT ===")
        print("=" * 70)

        if target_input == "all":
            db_files = list(Config.DB_DIR.glob("*.db"))
            if not db_files:
                print("No mailbox databases found in db/mailboxes/.")
            for f in db_files:
                st = state_db.get_mailbox_stats(f.stem)
                print(f"\nMailbox Database  : {st['db_file']}")
                print(f"Emails Migrated   : {st['emails_migrated']:,}")
                print(f"Data Volume       : {st['total_size_formatted']}")
                print(f"Folders Mapped    : {st['folders_mapped']}")
                print(f"Unresolved Errors : {st['active_errors']}")
                print(f"Last Sync Recorded: {st['last_sync']}")
        else:
            st = state_db.get_mailbox_stats(target_input)
            print(f"\nTarget Mailbox    : {target_input}")
            print(f"Mailbox Database  : {st['db_file']}")
            print(f"Emails Migrated   : {st['emails_migrated']:,}")
            print(f"Data Volume       : {st['total_size_formatted']}")
            print(f"Folders Mapped    : {st['folders_mapped']}")
            print(f"Unresolved Errors : {st['active_errors']}")
            print(f"Last Sync Recorded: {st['last_sync']}")
        print("\n" + "=" * 70 + "\n")
        return

    # Generate Post-Migration Tasks on demand (Offline capable)
    if args.generate_post_migration:
        from core.post_migration import PostMigrationManager
        pm = PostMigrationManager()
        print("\n" + "=" * 70)
        print("=== GENERATING POST-MIGRATION POWERSHELL TASKS ===")
        print("=" * 70)
        if args.source:
            targets = [s.strip() for s in args.source.split(",") if s.strip()]
            for t in targets:
                p = pm.generate_task(t)
                print(f"   [OK] Generated task: {p}")
        else:
            generated = pm.generate_all_known()
            for p in generated:
                print(f"   [OK] Generated: {p.name}")
            print(f"\nMaster Runner: {pm.output_dir / 'Run_All_PostMigration.ps1'}")
            print(f"Also mirrored to C:\\temp\\post_migration_tasks\\")
        print("=" * 70 + "\n")
        return

    if args.workers is not None:
        Config.WORKERS_PER_MAILBOX = max(1, min(16, int(args.workers)))
    Config.ONPREM_MAX_CONNECTIONS = max(
        getattr(Config, "ONPREM_MAX_CONNECTIONS", 16),
        min(24, Config.WORKERS_PER_MAILBOX * max(1, int(args.concurrency or 1)) + 4),
    )

    m365_auth = M365Auth()
    onprem_auth = OnPremExchangeAuth()
    onprem_auth.configure_pool(Config.WORKERS_PER_MAILBOX, max(1, int(args.concurrency or 1)))
    discovery = CloudDiscovery(m365_auth)
    engine = MigrationEngine()
    if hasattr(engine, "onprem_auth") and hasattr(engine.onprem_auth, "configure_pool"):
        engine.onprem_auth.configure_pool(Config.WORKERS_PER_MAILBOX, max(1, int(args.concurrency or 1)))
    groups_mgr = GroupManager(m365_auth)

    if args.export_json:
        export_directories_to_json(discovery, onprem_auth)
        return

    # Distribution Lists Sync Mode
    if args.sync_groups:
        sync_distribution_lists(groups_mgr, onprem_auth)
        return

    # Interactive Wizard Mode
    if args.wizard or args.auto_match:
        interactive_migration_wizard(engine, discovery, onprem_auth, dry_run=args.dry_run, delta_mode=args.delta, use_old_method=args.old_method)
        return

    # PST File Migration
    if args.pst:
        if not args.target:
            print("[!] Error: --target <user@example.com> is required when migrating a PST file.")
            sys.exit(1)
        pst_engine = PSTMigrator()
        pst_engine.migrate_pst(args.pst, args.target, target_archive=args.target_archive, dry_run=args.dry_run)
        return

    # Strict isolation: purge flags must not mix with migration --source/--target flags
    if (args.m365_email_delete or args.matching_local_db_purge or args.drafts_only or args.archive_only or args.recent_archive_only) and not args.purge_m365:
        print(Fore.RED + "[ERROR] --m365-email-delete / --matching-local-db-purge / --drafts-only / --archive-only / --recent-archive-only require --purge-m365.")
        sys.exit(1)

    # Clean single-mailbox M365 Purge & DB Reset (strictly isolated from --source/--target)
    if args.purge_m365:
        from core.cleanup import MailboxCleanupManager
        if args.source or args.target or args.json or args.csv or args.wizard or args.auto_match:
            print(Fore.RED + "[ERROR] --purge-m365 cannot be combined with --source, --target, --json, --csv, or --wizard.")
            print("        Use --m365-email-delete <m365-email> (and optional --matching-local-db-purge <onprem-email-or-db>) instead.")
            sys.exit(1)
        if args.drafts_only and args.recent_archive_only:
            print(Fore.RED + "[ERROR] --drafts-only and --recent-archive-only cannot be combined. Run one cleanup mode at a time.")
            sys.exit(1)

        purge_ident = (args.m365_email_delete or "").strip()
        if not purge_ident or "," in purge_ident:
            print(Fore.RED + "[ERROR] --purge-m365 is strictly single-mailbox only. Specify one M365 mailbox via --m365-email-delete <email>.")
            sys.exit(1)

        match = discovery.match_source_to_target(purge_ident, purge_ident, target_guid_hint=purge_ident)
        if not match:
            print(f"\n[ERROR] M365 mailbox for '{purge_ident}' does NOT exist or has no GUID in M365 tenant!")
            sys.exit(1)

        local_match_hint = (args.matching_local_db_purge or "").strip() or None
        cleanup = MailboxCleanupManager(m365_auth, engine.db)
        matched_dbs = cleanup._find_candidate_dbs([match["target_guid"], match["primary_smtp"], local_match_hint])

        archive_only = bool(args.archive_only)
        drafts_only = bool(args.drafts_only)
        recent_archive_only = bool(args.recent_archive_only)
        print("\n" + "=" * 75)
        if drafts_only:
            print("=== STRAY / DUPLICATE DRAFTS PURGE (NON-DRAFTS FOLDERS ONLY) ===")
        elif recent_archive_only:
            print("=== ONLINE ARCHIVE RECENT-MAIL PURGE (TO RESTORE TO PRIMARY) ===")
        elif archive_only:
            print("=== ONLINE ARCHIVE-ONLY PURGE & ARCHIVE DB RESET ===")
        else:
            print("=== DANGER: CLEAN M365 MAILBOX PURGE & LOCAL DB RESET ===")
        print("=" * 75)
        print(f"M365 Display : {match['display_name']}")
        print(f"M365 Delete  : {match['primary_smtp']} (GUID: {match['target_guid']})")
        print(f"Local DB(s)  : {', '.join(p.name for p in matched_dbs) if matched_dbs else '(none matched)'}")
        if drafts_only:
            scope_stores = "Online Archive ONLY" if archive_only else "Primary Mailbox + Online Archive"
            print(f"Scope        : {scope_stores} -- permanently delete ONLY stray [Draft] items")
            print("               outside the real Drafts folder. Real Drafts, non-draft mail,")
            print("               Calendar, Contacts, Rules & Categories STAY INTACT.")
        elif recent_archive_only:
            print("Scope        : Online Archive active folders ONLY -- permanently delete recent/current-year")
            print(f"               (>={datetime.now().year} or <={Config.ARCHIVE_PROTECT_RECENT_DAYS}d) items so --verify-missing restores them into Primary.")
            print("               Primary Mailbox, older Archive items, Deleted Items & Junk STAY INTACT.")
        elif archive_only:
            print("Scope        : ONLY Online Archive folders/emails and Archive tracking in DB.")
            print("               Primary Mail, Calendar, Contacts, Rules & Categories STAY INTACT.")
        else:
            print("Scope        : All Primary Mail, Online Archive, Calendar Events, Contacts,")
            print("               Rules, Master Categories, Tasks, and Local DB (backed up first).")
        print("=" * 75)
        if args.dry_run:
            if drafts_only:
                dry_res = cleanup.purge_stray_drafts(
                    match["target_guid"],
                    include_primary=not archive_only,
                    include_archive=True,
                    dry_run=True,
                )
                if dry_res["found"] == 0:
                    print("\n[DRY RUN] No stray draft items found outside the Drafts folder.")
                else:
                    print(f"\n[DRY RUN] Found {dry_res['found']:,} stray draft item(s) outside the Drafts folder:")
                    for folder_key, info in sorted(dry_res["by_folder"].items()):
                        samples_str = " | ".join(info["samples"][:2])
                        suffix = f"  e.g. {samples_str}" if samples_str else ""
                        print(f"          - {folder_key}: {info['count']:,} draft(s){suffix}")
            elif recent_archive_only:
                dry_res = cleanup.purge_recent_from_archive(
                    match["target_guid"],
                    dry_run=True,
                )
                if dry_res["found"] == 0:
                    print("\n[DRY RUN] No recent/current-year items found in Online Archive active folders.")
                else:
                    print(f"\n[DRY RUN] Found {dry_res['found']:,} recent item(s) in Online Archive:")
                    for folder_key, info in sorted(dry_res["by_folder"].items()):
                        samples_str = " | ".join(info["samples"][:2])
                        suffix = f"  e.g. {samples_str}" if samples_str else ""
                        print(f"          - {folder_key}: {info['count']:,} item(s){suffix}")
            print("[DRY RUN] No data deleted.")
            return
        if not args.yes:
            if drafts_only:
                prompt_word = "PURGE-DRAFTS"
            elif recent_archive_only:
                prompt_word = "PURGE-RECENT-ARCHIVE"
            elif archive_only:
                prompt_word = "PURGE-ARCHIVE"
            else:
                prompt_word = "PURGE"
            confirm = input(f"Type {prompt_word} to proceed (backup will be saved first): ").strip()
            if confirm != prompt_word:
                print("[*] Purge cancelled by user.")
                return

        resolved_src = local_match_hint or engine.db.resolve_display_email(match["target_guid"])
        if not local_match_hint and (not ("@" in str(resolved_src)) or str(resolved_src).lower().endswith(".onmicrosoft.com")):
            alias = match["primary_smtp"].split("@")[0].lower()
            resolved_src = engine.db._get_onprem_directory().get(alias) or resolved_src
        clean_src_arg = local_match_hint or (resolved_src if "@" in str(resolved_src) else None)
        src_hint = resolved_src if "@" in str(resolved_src) and not str(resolved_src).lower().endswith(".onmicrosoft.com") else f"{match['primary_smtp'].split('@')[0]}@<onprem-domain>"

        if drafts_only:
            purge_res = cleanup.purge_stray_drafts(
                match["target_guid"],
                source_email=clean_src_arg,
                target_email=match["primary_smtp"],
                include_primary=not archive_only,
                include_archive=True,
                dry_run=False,
            )
            print("\n[OK] Stray Drafts Purge Completed:")
            print(f"     Stray Drafts Found      : {purge_res['found']:,}")
            print(f"     Stray Drafts Deleted    : {purge_res['deleted']:,}")
            print(f"     Delete Failures         : {purge_res['failed']:,}")
            for folder_key, info in sorted(purge_res["by_folder"].items()):
                print(f"       - {folder_key}: {info['count']:,} draft(s)")
            print(f"     DB Orphan Rows Cleared  : {purge_res['db']['db_rows_cleared']:,}")
            print(f"     DB Healthy Rows Kept    : {purge_res['db']['db_rows_kept_healthy']:,}")
            print(f"     DB Backups Saved        : {len(purge_res['db']['db_backups'])} file(s)")
            print("\nNext step (do NOT pass --delta so previously failed/missing items are retried):")
            print(f"  python main.py --source {src_hint} --target {match['primary_smtp']}")
        elif recent_archive_only:
            purge_res = cleanup.purge_recent_from_archive(
                match["target_guid"],
                source_email=clean_src_arg,
                target_email=match["primary_smtp"],
                dry_run=False,
            )
            print("\n[OK] Online Archive Recent-Mail Purge Completed:")
            print(f"     Recent Items Found      : {purge_res['found']:,}")
            print(f"     Recent Items Deleted    : {purge_res['deleted']:,}")
            print(f"     Delete Failures         : {purge_res['failed']:,}")
            for folder_key, info in sorted(purge_res["by_folder"].items()):
                print(f"       - {folder_key}: {info['count']:,} item(s)")
            print(f"     DB Archive Rows Cleared : {purge_res['db']['db_rows_cleared']:,}")
            print(f"     DB Backups Saved        : {len(purge_res['db']['db_backups'])} file(s)")
            print("\nNext step to restore those recent emails from Exchange into Primary Mailbox:")
            print(f"  python main.py --source {src_hint} --target {match['primary_smtp']} --verify-missing")
        elif archive_only:
            purge_res = cleanup.purge_archive_only(match["target_guid"], source_email=clean_src_arg, target_email=match["primary_smtp"])
            print("\n[OK] Archive-Only Purge Completed:")
            print(f"     Online Archive Active : {purge_res['archive_active']}")
            print(f"     Archive Purged        : {purge_res['archive']}")
            print(f"     Archive Rows Cleared  : {purge_res['db']['archive_rows_cleared']:,}")
            print(f"     Primary Rows Preserved: {purge_res['db']['primary_rows_kept']:,}")
            print(f"     DB Backups Saved      : {len(purge_res['db']['backups'])} file(s) copied to db/backups/")
            print(f"\nNext steps:")
            print(f"  1. Backfill extras : python main.py --source {src_hint} --target {match['primary_smtp']} --backfill-extras")
            print(f"  2. Resync archive  : python main.py --source {src_hint} --target {match['primary_smtp']}")
        else:
            purge_res = cleanup.purge_mailbox(match["target_guid"], source_email=clean_src_arg, target_email=match["primary_smtp"])
            print("\n[OK] Purge & Reset Completed:")
            print(f"     Primary Mail     : {purge_res['primary']}")
            print(f"     Online Archive   : {purge_res['archive']}")
            print(f"     Cal / Contacts   : {purge_res['cal_contacts']}")
            print(f"     Rules/Cats/Tasks : {purge_res['extras']}")
            print(f"     DB Backed Up     : {len(purge_res['db_backed_up'])} file(s) moved to db/backups/")
            print(f"\nReady for clean rerun: python main.py --source {src_hint} --target {match['primary_smtp']} --include-onprem-archive")
        return

    # Source Mailbox(es)
    if args.source:
        if "," in args.source:
            # Comma-separated list of mailboxes -> batch with stacked progress!
            sources = [s.strip() for s in args.source.split(",") if s.strip()]
            targets = [t.strip() for t in args.target.split(",") if t.strip()] if args.target else []
            if targets and len(targets) == len(sources):
                accounts_list = [{"source_email": s, "target_email": t} for s, t in zip(sources, targets)]
            elif targets:
                print(f"[ERROR] Mismatch between number of sources ({len(sources)}) and targets ({len(targets)})!")
                sys.exit(1)
            else:
                accounts_list = [{"source_email": s} for s in sources]

            process_batch_list(
                engine, discovery, accounts_list,
                args.include_onprem_archive, args.dry_run,
                delta_mode=args.delta, use_old_method=args.old_method,
                concurrency=args.concurrency,
                use_impersonation=args.impersonation,
                impersonate_users=args.impersonate_users,
                check_licensing=args.check_licensing,
                backfill_mode=bool(args.backfill_extras or args.fix_sent_dates),
                verify_missing=args.verify_missing,
                sent_dates_only=bool(args.fix_sent_dates and not args.backfill_extras),
            )
            return

        target = args.target or args.source
        match = discovery.match_source_to_target(target, target) or discovery.match_source_to_target(args.source, args.source)
        if not match:
            print(f"\n[ERROR] Target mailbox for '{target}' does NOT exist or has no GUID in M365 tenant!")
            print("   -> Migration aborted for this user to prevent orphaned data.")
            print("   -> Please create/license this mailbox in M365 Admin Center first.\n")
            sys.exit(1)

        readiness = discovery.verify_target_readiness(match["target_guid"], require_license=args.check_licensing)
        if not readiness["ready"]:
            print(f"\n[ERROR] Target account '{match['primary_smtp']}' readiness check failed: {readiness['details']}")
            print("   -> Migration aborted to prevent orphaned sync attempts.")
            sys.exit(1)

        single_imp = _resolve_mailbox_impersonation(
            args.source,
            match["primary_smtp"],
            args.impersonation,
            args.impersonate_users,
        )

        if args.backfill_extras or args.fix_sent_dates:
            engine.backfill_extras(
                source_email=args.source,
                target_email=match["primary_smtp"],
                target_guid=match["target_guid"],
                display_name=match["display_name"],
                dry_run=args.dry_run,
                slot_position=None,
                use_impersonation=single_imp,
                sent_dates_only=bool(args.fix_sent_dates and not args.backfill_extras),
            )
            return

        engine.migrate_user(
            source_email=args.source,
            target_email=match["primary_smtp"],
            target_guid=match["target_guid"],
            display_name=match["display_name"],
            include_onprem_archive=args.include_onprem_archive,
            dry_run=args.dry_run,
            delta_mode=args.delta,
            use_old_method=args.old_method,
            slot_position=None,
            use_impersonation=single_imp,
            verify_missing=args.verify_missing
        )

    # JSON Batch
    elif args.json:
        json_path = Path(args.json)
        if not json_path.exists():
            print(f"[!] JSON file not found: {json_path}")
            sys.exit(1)

        print(f"\n[*] Loading migration batch from JSON: {json_path}")
        with open(json_path, mode="r", encoding="utf-8") as f:
            accounts_list = json.load(f)

        print(f"[*] Loaded {len(accounts_list)} accounts from JSON.")
        process_batch_list(
            engine, discovery, accounts_list,
            args.include_onprem_archive, args.dry_run,
            delta_mode=args.delta, use_old_method=args.old_method,
            concurrency=args.concurrency,
            use_impersonation=args.impersonation,
            impersonate_users=args.impersonate_users,
            check_licensing=args.check_licensing,
            backfill_mode=bool(args.backfill_extras or args.fix_sent_dates),
            verify_missing=args.verify_missing,
            sent_dates_only=bool(args.fix_sent_dates and not args.backfill_extras),
        )

    # CSV Batch
    elif args.csv:
        csv_path = Path(args.csv)
        if not csv_path.exists():
            print(f"[!] CSV file not found: {csv_path}")
            sys.exit(1)

        print(f"\n[*] Loading migration batch from CSV: {csv_path}")
        with open(csv_path, mode="r", encoding="utf-8-sig") as f:
            accounts_list = list(csv.DictReader(f))

        process_batch_list(
            engine, discovery, accounts_list,
            args.include_onprem_archive, args.dry_run,
            delta_mode=args.delta, use_old_method=args.old_method,
            concurrency=args.concurrency,
            use_impersonation=args.impersonation,
            impersonate_users=args.impersonate_users,
            check_licensing=args.check_licensing,
            backfill_mode=bool(args.backfill_extras or args.fix_sent_dates),
            verify_missing=args.verify_missing,
            sent_dates_only=bool(args.fix_sent_dates and not args.backfill_extras),
        )

    else:
        parser.print_help()

if __name__ == "__main__":
    main()
