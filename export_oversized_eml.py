"""
Export oversized (150 MB+) failed emails from on-premises Exchange to .eml files
so they can be uploaded to SharePoint / OneDrive.

Reads `failed_items` rows matching `exceeds the maximum supported size` from
`db/mailboxes/*.db`, fetches each item's MIME content via EWS, and writes
`<out>/<mailbox>/<date>_<subject>_<id8>.eml` plus a `manifest.csv`.
"""

import argparse
import csv
import logging
import re
import sqlite3
import sys
from pathlib import Path

from exchangelib.properties import ItemId

from auth.onprem_auth import OnPremExchangeAuth
from config import Config
from core.migrator import MigrationEngine


class _EngineStub:
    logger = logging.getLogger("export_oversized_eml")


_INVALID_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def _safe_filename(subject: str, date_prefix: str, item_id: str) -> str:
    clean = _INVALID_CHARS_RE.sub("_", (subject or "no_subject")).strip(" ._")
    if not clean:
        clean = "no_subject"
    clean = clean[:80].rstrip(" ._")
    short_id = re.sub(r"[^A-Za-z0-9]", "", item_id or "")[-8:] or "item"
    return f"{date_prefix}_{clean}_{short_id}.eml"


def _connect_mailbox(auth: OnPremExchangeAuth, email: str):
    """Connects via Delegate first, falling back to ApplicationImpersonation."""
    for use_imp in (False, True):
        try:
            acc = auth.get_account(email, use_impersonation=use_imp)
            _ = acc.inbox.total_count
            return acc
        except Exception:
            continue
    return auth.get_account(email, use_impersonation=True)


def _fetch_mime_with_fallback(acc, source_item_id: str):
    id_obj = ItemId(id=source_item_id)
    try:
        items = list(
            acc.fetch(
                ids=[id_obj],
                only_fields=["mime_content", "subject", "datetime_received"],
            )
        )
        if items and items[0] is not None and not isinstance(items[0], Exception):
            item = items[0]
            mime = getattr(item, "mime_content", None)
            if mime:
                return mime, item
    except Exception:
        pass

    # Fallback: fetch metadata/body + each attachment via GetAttachment and rebuild RFC822 MIME
    rebuilt_mime, src_item = MigrationEngine._build_mime_from_ews_fields(
        _EngineStub(), acc, id_obj
    )
    return rebuilt_mime, src_item


def main():
    parser = argparse.ArgumentParser(
        description="Export oversized (150 MB+) failed emails to .eml files for SharePoint upload."
    )
    parser.add_argument(
        "--out",
        default="oversized_emails",
        help="Output directory (default: oversized_emails)",
    )
    parser.add_argument(
        "--source",
        default="",
        help="Optional comma-separated mailbox filter (default: all DBs)",
    )
    args = parser.parse_args()

    out_root = Path(args.out)
    out_root.mkdir(parents=True, exist_ok=True)

    filter_set = {
        s.strip().lower() for s in args.source.split(",") if s.strip()
    }

    db_files = sorted(Config.DB_DIR.glob("*.db"))
    if not db_files:
        print(f"[!] No mailbox DBs found in {Config.DB_DIR}")
        sys.exit(1)

    auth = OnPremExchangeAuth()
    manifest_rows = []
    exported = 0
    errors = 0

    for db_path in db_files:
        mailbox = db_path.stem.lower()
        if filter_set and mailbox not in filter_set:
            continue

        conn = sqlite3.connect(db_path)
        rows = conn.execute(
            """
            SELECT source_item_id, subject, last_attempted
            FROM failed_items
            WHERE error_message LIKE '%exceeds the maximum supported size%'
            ORDER BY last_attempted DESC
            """
        ).fetchall()
        conn.close()

        if not rows:
            continue

        print(f"\n[*] {mailbox}: {len(rows)} oversized item(s)")
        mbx_dir = out_root / mailbox.split("@")[0]
        mbx_dir.mkdir(parents=True, exist_ok=True)

        acc = _connect_mailbox(auth, mailbox)

        for source_item_id, subject, last_attempted in rows:
            try:
                mime, item = _fetch_mime_with_fallback(acc, source_item_id)
                if not mime:
                    print(f"   [SKIP] Empty MIME for '{subject}'")
                    errors += 1
                    continue

                dt_recv = getattr(item, "datetime_received", None)
                date_prefix = (
                    dt_recv.strftime("%Y-%m-%d")
                    if dt_recv
                    else (str(last_attempted or "")[:10] or "unknown-date")
                )
                real_subj = getattr(item, "subject", None) or subject or "no_subject"
                fname = _safe_filename(real_subj, date_prefix, source_item_id)
                fpath = mbx_dir / fname
                fpath.write_bytes(mime)

                size_mb = round(len(mime) / (1024 * 1024), 2)
                print(f"   [OK] {fname} ({size_mb:.2f} MB)")
                manifest_rows.append(
                    {
                        "mailbox": mailbox,
                        "subject": real_subj,
                        "datetime_received": str(dt_recv or ""),
                        "size_mb": size_mb,
                        "file_path": str(fpath),
                        "source_item_id": source_item_id,
                    }
                )
                exported += 1
            except Exception as e:
                print(f"   [ERR] '{subject}': {e}")
                errors += 1

    manifest_path = out_root / "manifest.csv"
    with open(manifest_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "mailbox",
                "subject",
                "datetime_received",
                "size_mb",
                "file_path",
                "source_item_id",
            ],
        )
        writer.writeheader()
        writer.writerows(manifest_rows)

    print(
        f"\n[DONE] Exported: {exported} .eml file(s), Errors: {errors}, Manifest: {manifest_path}"
    )


if __name__ == "__main__":
    main()
