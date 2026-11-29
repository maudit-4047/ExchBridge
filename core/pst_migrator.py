import os
import sys
import threading
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from config import Config
from auth.m365_auth import M365Auth
from db.state_db import MigrationStateDB
from graph.folders import FolderManager
from graph.archive import ArchiveManager
from graph.messages import MessageManager

try:
    import pypff
except ImportError:
    pypff = None

class PSTMigrator:
    def __init__(self):
        self.m365_auth = M365Auth()
        self.db = MigrationStateDB()
        self.folders = FolderManager(self.m365_auth, self.db)
        self.archive = ArchiveManager(self.m365_auth, self.db)
        self.messages = MessageManager(self.m365_auth)
        self.db_lock = threading.Lock()

    def migrate_pst(self, pst_file_path: str, target_user: str, target_archive: bool = True, dry_run: bool = False):
        if not pypff:
            raise ImportError(
                "pypff library is not installed. Please run 'pip install pypff-python' or 'pip install libratom'."
            )

        path = Path(pst_file_path)
        if not path.exists():
            raise FileNotFoundError(f"PST file not found at: {pst_file_path}")

        print(f"\n==================================================")
        print(f"PST MIGRATION: {path.name} -> {target_user}")
        print(f"[*] Target Destination: {'ONLINE ARCHIVE (Unlimited)' if target_archive else 'PRIMARY MAILBOX'}")
        print(f"[*] File Size: {path.stat().st_size / (1024*1024):.2f} MB")
        print(f"==================================================")

        pst = pypff.file()
        pst.open(str(path))
        root_folder = pst.get_root_folder()

        self._walk_pst_folder(root_folder, target_user, [], target_archive, dry_run, path.name)
        pst.close()
        print(f"[OK] Completed PST migration: {path.name} -> {target_user}\n")

    def _walk_pst_folder(self, folder, target_user: str, current_path: list[str], target_archive: bool, dry_run: bool, pst_name: str):
        folder_name = folder.get_name()
        if folder_name and folder_name.lower() not in ["top of personal folders", "root", "search root"]:
            new_path = current_path + [folder_name]
        else:
            new_path = current_path

        num_messages = folder.get_number_of_sub_messages()
        if num_messages > 0 and new_path:
            folder_display = " / ".join(new_path)
            print(f"\nPST Folder: '{folder_display}' ({num_messages} items)")

            # Resolve target folder ID in M365
            if target_archive:
                target_folder_id = self.archive.get_or_create_archive_folder(target_user, new_path)
            else:
                target_folder_id = self.folders.get_or_create_folder(target_user, new_path)

            migrated = 0
            skipped = 0
            errors = 0
            counter_lock = threading.Lock()

            def process_pst_message(i):
                nonlocal migrated, skipped, errors
                try:
                    msg = folder.get_sub_message(i)
                    item_id = f"{pst_name}_{folder_display}_{i}_{msg.get_identifier()}"

                    with self.db_lock:
                        if self.db.is_item_migrated(target_user, item_id):
                            with counter_lock:
                                skipped += 1
                            return

                    if dry_run:
                        with counter_lock:
                            migrated += 1
                        return

                    # Extract raw transport headers / MIME stream
                    headers = msg.get_transport_headers() or ""
                    body = msg.get_html_body() or msg.get_plain_text_body() or b""
                    if isinstance(body, str):
                        body = body.encode("utf-8", errors="replace")

                    # If complete headers exist, assemble MIME byte stream
                    if headers:
                        mime_bytes = headers.encode("utf-8", errors="replace") + b"\r\n\r\n" + body
                    else:
                        subject = msg.get_subject() or "Migrated PST Message"
                        mime_bytes = (
                            f"Subject: {subject}\r\nContent-Type: text/html; charset=utf-8\r\n\r\n"
                        ).encode("utf-8") + body

                    self.messages.import_mime_message(target_user, target_folder_id, mime_bytes)

                    with self.db_lock:
                        self.db.record_migrated_item(
                            user_email=target_user,
                            item_type="pst_mail",
                            source_item_id=item_id,
                            target_folder_id=target_folder_id
                        )

                    with counter_lock:
                        migrated += 1
                        if (migrated + skipped) % 25 == 0 or migrated == num_messages:
                            sys.stdout.write(f"\r   -> Migrated: {migrated} | Skipped: {skipped} | Errors: {errors} / {num_messages}")
                            sys.stdout.flush()

                except Exception as ex:
                    with counter_lock:
                        errors += 1
                    print(f"\n   [!] Error processing PST message {i}: {ex}")

            with ThreadPoolExecutor(max_workers=Config.WORKERS_PER_MAILBOX) as executor:
                futures = [executor.submit(process_pst_message, idx) for idx in range(num_messages)]
                for _ in as_completed(futures):
                    pass

            print(f"\r   -> Finished '{folder_display}': Migrated: {migrated} | Skipped: {skipped} | Errors: {errors}")

        # Recurse into subfolders
        num_subfolders = folder.get_number_of_sub_folders()
        for s in range(num_subfolders):
            sub_folder = folder.get_sub_folder(s)
            self._walk_pst_folder(sub_folder, target_user, new_path, target_archive, dry_run, pst_name)
