"""
Generate a clean, client-ready HTML (print-to-PDF) and CSV migration summary
report from the local SQLite migration databases and M365 live stats.
"""

import argparse
import csv
import html
from datetime import datetime
from pathlib import Path

from config import Config
from dashboard import ReadOnlyMonitor


def _fmt_bytes(num_bytes: int) -> str:
    b = float(num_bytes or 0)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if b < 1024.0 or unit == "TB":
            return f"{b:.2f} {unit}" if unit in ("GB", "TB") else f"{b:.1f} {unit}"
        b /= 1024.0
    return "0 B"


def _clean_status(m: dict) -> str:
    st = m.get("status", "")
    if st == "Completed (with errors)" and m.get("errors", 0) > 0:
        return "Completed (150MB+ Skips)" if m.get("m365_matches_db") else "Completed (With Errors)"
    return st


def main():
    parser = argparse.ArgumentParser(description="Generate clean HTML & CSV migration report.")
    parser.add_argument("--out-dir", default=".", help="Output directory (default: current directory)")
    parser.add_argument("--title", default="Exchange to Microsoft 365 Migration Report", help="Report title")
    parser.add_argument("--exclude", default="", help="Comma-separated mailbox emails to exclude (e.g. test accounts)")
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    exclude_set = {e.strip().lower() for e in args.exclude.split(",") if e.strip()}

    monitor = ReadOnlyMonitor(Config.DB_DIR)
    ov = monitor.build_overview()
    mailboxes = [
        m for m in ov.get("mailboxes", [])
        if str(m.get("display_email") or "").lower() not in exclude_set
    ]
    mailboxes.sort(key=lambda m: str(m.get("display_email") or "").lower())

    errors = [
        e for e in ov.get("recent_errors", [])
        if str(e.get("mailbox") or "").lower() not in exclude_set
    ]

    total_items = sum(
        (m.get("m365_effective_items") if m.get("m365_has_live") else m.get("items", 0)) or 0
        for m in mailboxes
    )
    total_prim = sum((m.get("m365_primary_items") if m.get("m365_has_live") else m.get("emails", 0)) or 0 for m in mailboxes)
    total_arch = sum((m.get("m365_archive_items") if m.get("m365_has_live") else m.get("archive_items", 0)) or 0 for m in mailboxes)
    total_cal = sum(m.get("events", 0) or 0 for m in mailboxes)
    total_con = sum(m.get("contacts", 0) or 0 for m in mailboxes)
    total_bytes = sum(
        (m.get("m365_total_bytes") if m.get("m365_has_live") else m.get("total_bytes", 0)) or 0
        for m in mailboxes
    )
    total_errors = sum(m.get("errors", 0) or 0 for m in mailboxes)
    completed_count = sum(1 for m in mailboxes if str(m.get("status", "")).startswith("Completed"))

    # Write CSV
    csv_path = out_dir / "migration_report.csv"
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow([
            "Mailbox",
            "Display Name",
            "Account Status",
            "Migration Status",
            "M365 Primary Items",
            "M365 Archive Items",
            "Calendar Events",
            "Contacts",
            "Total Items in M365",
            "M365 Volume",
            "Skipped / Errors",
        ])
        for m in mailboxes:
            has_live = bool(m.get("m365_has_live"))
            prim = m.get("m365_primary_items", 0) if has_live else m.get("emails", 0)
            arch = m.get("m365_archive_items", 0) if has_live else m.get("archive_items", 0)
            tot = m.get("m365_effective_items", 0) if has_live else m.get("items", 0)
            vol = m.get("m365_total_bytes", 0) if has_live else m.get("total_bytes", 0)
            w.writerow([
                m.get("display_email", ""),
                m.get("display_name", ""),
                m.get("account_status", ""),
                _clean_status(m),
                prim,
                arch,
                m.get("events", 0),
                m.get("contacts", 0),
                tot,
                _fmt_bytes(vol),
                m.get("errors", 0),
            ])

    # Write HTML
    rows_html = []
    for m in mailboxes:
        has_live = bool(m.get("m365_has_live"))
        prim = m.get("m365_primary_items", 0) if has_live else m.get("emails", 0)
        arch = m.get("m365_archive_items", 0) if has_live else m.get("archive_items", 0)
        tot = m.get("m365_effective_items", 0) if has_live else m.get("items", 0)
        vol = m.get("m365_total_bytes", 0) if has_live else m.get("total_bytes", 0)
        st = _clean_status(m)
        badge_cls = "ok" if st.startswith("Completed") else "warn"
        err_n = m.get("errors", 0) or 0
        rows_html.append(
            f"<tr>"
            f"<td><strong>{html.escape(str(m.get('display_email') or ''))}</strong>"
            f"<div class='sub'>{html.escape(str(m.get('display_name') or ''))}</div></td>"
            f"<td>{html.escape(str(m.get('account_status') or '-'))}</td>"
            f"<td><span class='badge {badge_cls}'>{html.escape(st)}</span></td>"
            f"<td class='num'>{tot:,}</td>"
            f"<td class='num'>{prim:,}</td>"
            f"<td class='num'>{arch:,}</td>"
            f"<td class='num'>{m.get('events', 0):,}</td>"
            f"<td class='num'>{m.get('contacts', 0):,}</td>"
            f"<td class='num'>{_fmt_bytes(vol)}</td>"
            f"<td class='num'>{err_n:,}</td>"
            f"</tr>"
        )

    err_rows_html = []
    for e in errors:
        err_msg = str(e.get("error_message") or "")
        reason = "Exceeds M365 150 MB message size limit" if "maximum supported size" in err_msg else err_msg[:120]
        err_rows_html.append(
            f"<tr>"
            f"<td>{html.escape(str(e.get('mailbox') or ''))}</td>"
            f"<td>{html.escape(str(e.get('subject') or '(No Subject)'))}</td>"
            f"<td>{html.escape(reason)}</td>"
            f"</tr>"
        )

    generated_str = datetime.now().strftime("%Y-%m-%d %H:%M")
    err_section = ""
    if err_rows_html:
        err_section = f"""
        <h2>Appendix: Skipped / Unresolved Items ({len(err_rows_html)})</h2>
        <table>
          <thead><tr><th>Mailbox</th><th>Subject</th><th>Reason</th></tr></thead>
          <tbody>{''.join(err_rows_html)}</tbody>
        </table>
        """

    html_doc = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>{html.escape(args.title)}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #1f2937; margin: 32px; background: #fff; }}
  h1 {{ font-size: 22px; margin: 0 0 4px; }}
  .meta {{ color: #6b7280; font-size: 13px; margin-bottom: 24px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin-bottom: 24px; }}
  .kpi {{ border: 1px solid #e5e7eb; border-radius: 8px; padding: 14px; background: #f9fafb; }}
  .kpi-lbl {{ font-size: 11px; text-transform: uppercase; color: #6b7280; letter-spacing: .04em; }}
  .kpi-val {{ font-size: 22px; font-weight: 700; margin-top: 4px; }}
  .kpi-sub {{ font-size: 12px; color: #6b7280; margin-top: 2px; }}
  h2 {{ font-size: 16px; margin: 24px 0 10px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; }}
  th, td {{ border-bottom: 1px solid #e5e7eb; padding: 8px 10px; text-align: left; vertical-align: top; }}
  th {{ background: #f3f4f6; font-weight: 600; color: #374151; }}
  td.num, th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  .sub {{ font-size: 11px; color: #6b7280; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; }}
  .badge.ok {{ background: #dcfce7; color: #166534; }}
  .badge.warn {{ background: #fef3c7; color: #92400e; }}
  @media print {{ body {{ margin: 16px; }} .kpi {{ break-inside: avoid; }} }}
</style>
</head>
<body>
  <h1>{html.escape(args.title)}</h1>
  <div class="meta">Generated: {generated_str}</div>
  <div class="kpis">
    <div class="kpi">
      <div class="kpi-lbl">Mailboxes</div>
      <div class="kpi-val">{completed_count} / {len(mailboxes)}</div>
      <div class="kpi-sub">Completed</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Total Items in M365</div>
      <div class="kpi-val">{total_items:,}</div>
      <div class="kpi-sub">Prim: {total_prim:,} | Arch: {total_arch:,} | Cal: {total_cal:,} | Contacts: {total_con:,}</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Total M365 Volume</div>
      <div class="kpi-val">{_fmt_bytes(total_bytes)}</div>
      <div class="kpi-sub">Primary + Online Archive</div>
    </div>
    <div class="kpi">
      <div class="kpi-lbl">Skipped / Unresolved</div>
      <div class="kpi-val">{total_errors:,}</div>
      <div class="kpi-sub">Items exceeding 150 MB limit / errors</div>
    </div>
  </div>
  <h2>Mailbox Summary</h2>
  <table>
    <thead>
      <tr>
        <th>Mailbox</th>
        <th>Account</th>
        <th>Status</th>
        <th class="num">Total Items</th>
        <th class="num">Primary</th>
        <th class="num">Archive</th>
        <th class="num">Calendar</th>
        <th class="num">Contacts</th>
        <th class="num">M365 Volume</th>
        <th class="num">Skipped</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows_html)}
    </tbody>
  </table>
  {err_section}
</body>
</html>
"""

    html_path = out_dir / "migration_report.html"
    html_path.write_text(html_doc, encoding="utf-8")
    print(f"[OK] Report generated:\n  - {html_path}\n  - {csv_path}")


if __name__ == "__main__":
    main()
