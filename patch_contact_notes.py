"""
One-shot contact personalNotes backfill (PATCH only — never creates duplicates).

Re-reads contacts from on-premises Exchange via EWS using the fixed
build_contact_data_from_ews() HTML-to-plain-text translator (no 4000-char cut),
matches existing contacts in Microsoft 365, and PATCHes personalNotes wherever
it differs (e.g. raw HTML, '&nbsp;' / '&nbs', or truncated notes).

Examples:
    # Safe dry-run for a single contact first
    python patch_contact_notes.py --source user@domain.com --only-name "Jane"

    # Apply the patch for one contact
    python patch_contact_notes.py --source user@domain.com --only-name "Jane" --apply

    # Dry-run / apply for an entire mailbox
    python patch_contact_notes.py --source user@domain.com
    python patch_contact_notes.py --source user@domain.com --apply
"""

import argparse
from exchangelib import Contact, DistributionList
from auth.m365_auth import M365Auth
from auth.onprem_auth import OnPremExchangeAuth
from core.translators import build_contact_data_from_ews
from graph.contacts import ContactManager


def _connect_mailbox(auth: OnPremExchangeAuth, email: str):
    for use_imp in (False, True):
        try:
            acc = auth.get_account(email, use_impersonation=use_imp)
            _ = acc.contacts.total_count
            return acc
        except Exception:
            continue
    return auth.get_account(email, use_impersonation=True)


def _walk_contact_folders(root_folder, prefix=None):
    prefix = prefix or []
    yield prefix, root_folder
    try:
        children = list(root_folder.children)
    except Exception:
        return
    for child in children:
        if getattr(child, "folder_class", "") in ("IPF.Contact", "", None):
            yield from _walk_contact_folders(child, prefix + [child.name])


def _contact_keys(display_name: str, emails: list[str], mobile: str) -> list[tuple]:
    dn = (display_name or "").strip().lower()
    em = tuple(sorted({e.strip().lower() for e in (emails or []) if e and e.strip()}))
    mob = (mobile or "").strip()
    keys = []
    if dn and em:
        keys.append(("dn_em", dn, em))
    if dn and mob:
        keys.append(("dn_mob", dn, mob))
    if em:
        keys.append(("em", em))
    if dn:
        keys.append(("dn", dn))
    return keys


def _index_m365_contacts(contacts: list[dict]) -> dict:
    index = {}
    for c in contacts:
        emails = [e.get("address", "") for e in (c.get("emailAddresses") or []) if isinstance(e, dict)]
        for k in _contact_keys(c.get("displayName", ""), emails, c.get("mobilePhone", "")):
            index.setdefault(k, []).append(c)
    return index


def _norm_ws(text: str) -> str:
    return (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()


def _looks_truncated_or_html(text: str) -> bool:
    if not text:
        return False
    low = text.lower()
    return ("<div" in low or "<p" in low or "<br" in low or "<span" in low
            or "&nbsp" in low or "&nbs" in low or "&#" in low or len(text) >= 3990)


def main():
    ap = argparse.ArgumentParser(description="Backfill untruncated plain-text personalNotes onto existing M365 contacts.")
    ap.add_argument("--source", required=True, help="On-prem Exchange mailbox SMTP address")
    ap.add_argument("--target", default="", help="Target M365 mailbox (defaults to --source)")
    ap.add_argument("--only-name", default="", help="Optional case-insensitive displayName substring filter")
    ap.add_argument("--only-note", default="", help="Optional case-insensitive personalNotes substring filter")
    ap.add_argument("--max-patches", type=int, default=0, help="Stop early after this many matches (0 = scan all)")
    ap.add_argument("--create-missing", action="store_true", help="Also CREATE contacts missing from M365 (batched 20 at a time)")
    ap.add_argument("--apply", action="store_true", help="Actually write to M365 (default is dry-run)")
    args = ap.parse_args()

    source = args.source.strip()
    target = (args.target or source).strip()
    only_sub = args.only_name.strip().lower()
    only_note = args.only_note.strip().lower()
    max_patches = args.max_patches
    create_missing = args.create_missing
    mode = "APPLY" if args.apply else "DRY-RUN"

    print(f"=== Contact personalNotes Backfill [{mode}] ===")
    print(f"Source (EWS): {source}  ->  Target (Graph): {target}")
    if only_sub:
        print(f"Filter: displayName contains '{args.only_name}'")
    if only_note:
        print(f"Filter: personalNotes contains '{args.only_note}'")

    onprem = OnPremExchangeAuth()
    acc = _connect_mailbox(onprem, source)
    m365 = M365Auth()
    cm = ContactManager(m365)

    total_scanned = 0
    total_matched = 0
    total_needs_patch = 0
    total_patched = 0
    total_created = 0
    total_unmatched = 0
    total_errors = 0

    for path_parts, ews_folder in _walk_contact_folders(acc.contacts):
        folder_label = "Contacts" if not path_parts else "Contacts/" + "/".join(path_parts)
        folder_id = None
        if path_parts:
            try:
                folder_id = cm.get_or_create_contact_folder(target, path_parts)
            except Exception as e:
                print(f"[WARN] Could not resolve M365 folder '{folder_label}': {e}")
                continue

        m365_contacts = cm.list_contacts(target, folder_id=folder_id)
        m365_index = _index_m365_contacts(m365_contacts)
        print(f"\n--- {folder_label} ({len(m365_contacts)} M365 contact(s)) ---")

        try:
            ews_items = ews_folder.all()
        except Exception as e:
            print(f"[WARN] Could not read EWS folder '{folder_label}': {e}")
            continue

        checked_in_folder = 0
        create_batch = []

        def _flush_create():
            nonlocal total_created, total_errors
            if not create_batch:
                return
            if args.apply:
                results = cm.create_contacts_batch(target, create_batch, folder_id=folder_id)
                for orig_id, created_id, err in results:
                    if created_id and not err:
                        total_created += 1
                    else:
                        total_errors += 1
                        print(f"   [ERR] Create failed ({orig_id}): {err}", flush=True)
            else:
                total_created += len(create_batch)
            create_batch.clear()

        for item in ews_items:
            if not isinstance(item, (Contact, DistributionList)):
                continue
            checked_in_folder += 1
            if checked_in_folder % 250 == 0:
                print(f"[PROGRESS] {folder_label}: {checked_in_folder} scanned | {total_patched} patched | {total_created} created | {total_errors} errors", flush=True)
            try:
                data = build_contact_data_from_ews(item)
            except Exception as e:
                total_errors += 1
                print(f"[ERR] Failed parsing EWS item: {e}")
                continue

            disp = data.get("display_name") or "Contact"
            if only_sub and only_sub not in disp.lower():
                continue

            new_notes = (data.get("personal_notes") or "").strip()
            if not new_notes and not create_missing:
                continue
            if only_note and only_note not in new_notes.lower():
                continue

            total_scanned += 1
            candidates = None
            for k in _contact_keys(disp, data.get("emails") or [], data.get("mobile_phone") or ""):
                hits = m365_index.get(k)
                if hits:
                    candidates = hits
                    break

            if not candidates:
                total_unmatched += 1
                if create_missing:
                    create_batch.append((getattr(item, "id", disp), data))
                    if len(create_batch) >= 20:
                        _flush_create()
                else:
                    print(f"[MISS] '{disp}' (notes={len(new_notes)} chars) — no matching M365 contact")
                continue

            if len(candidates) > 1:
                print(f"[SKIP-DUP] '{disp}' matched {len(candidates)} M365 contacts — skipping to be safe")
                continue

            total_matched += 1
            target_c = candidates[0]
            old_notes = (target_c.get("personalNotes") or "").strip()

            if _norm_ws(old_notes) == _norm_ws(new_notes):
                continue

            total_needs_patch += 1
            flag = " [HTML/TRUNC]" if _looks_truncated_or_html(old_notes) else ""
            print(f"[PATCH]{flag} '{disp}': {len(old_notes)} -> {len(new_notes)} chars")
            print(f"   OLD tail: {old_notes[-80:]!r}")
            print(f"   NEW tail: {new_notes[-80:]!r}")

            if args.apply:
                ok = cm.update_contact(target, target_c["id"], {"personalNotes": new_notes}, folder_id=folder_id)
                if ok:
                    total_patched += 1
                    print(f"   -> [OK] PATCHED '{disp}' ({len(new_notes)} chars)", flush=True)
                else:
                    total_errors += 1
                    print(f"   [ERR] Graph PATCH failed for '{disp}' ({target_c['id']})", flush=True)

            if max_patches and total_needs_patch >= max_patches:
                print(f"\n[DONE] Reached --max-patches {max_patches}; stopping early.", flush=True)
                break

        if max_patches and total_needs_patch >= max_patches:
            _flush_create()
            break
        _flush_create()

    print("\n=== Summary ===")
    print(f"Scanned:              {total_scanned}")
    print(f"Matched:              {total_matched}")
    print(f"Unmatched:            {total_unmatched}")
    print(f"Needs PATCH:          {total_needs_patch}")
    print(f"Patched:              {total_patched}" + (" (dry-run — re-run with --apply)" if not args.apply else ""))
    print(f"Created (missing):    {total_created}" + (" (dry-run — re-run with --apply)" if not args.apply and create_missing else ""))
    print(f"Errors:               {total_errors}")


if __name__ == "__main__":
    main()
