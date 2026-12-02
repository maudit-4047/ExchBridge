"""
Read-only web dashboard for Exchange -> Microsoft 365 migration monitoring.

Reads per-mailbox SQLite databases (WAL-safe `?mode=ro` URIs) and session logs
without altering or locking active migration processes.
"""

import argparse
import csv
import io
import json
import re
import sqlite3
import threading
import time
from datetime import datetime, timezone
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

try:
    from config import BASE_DIR, Config
    DEFAULT_DB_DIR = Config.DB_DIR
except Exception:
    BASE_DIR = Path(__file__).resolve().parent
    DEFAULT_DB_DIR = BASE_DIR / "db" / "mailboxes"

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Exchange to M365 Migration Monitor (Read-Only)</title>
<style>
  :root {
    --bg: #f3f5f8;
    --surface: #ffffff;
    --surface-alt: #f8fafc;
    --border: #dfe4ec;
    --text: #1b2430;
    --muted: #5c687a;
    --primary: #0f6cbd;
    --primary-soft: #e8f3fc;
    --green: #107c10;
    --green-soft: #e6f4ea;
    --amber: #b45309;
    --amber-soft: #fef3c7;
    --red: #c42b1c;
    --red-soft: #fde8e6;
    --gray-soft: #eef1f5;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 13px;
  }
  header {
    background: #132238;
    color: #fff;
    padding: 12px 22px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    border-bottom: 3px solid var(--primary);
  }
  .title-wrap { display: flex; align-items: center; gap: 10px; }
  .title-wrap h1 { margin: 0; font-size: 17px; font-weight: 600; letter-spacing: 0.2px; }
  .ro-pill {
    background: rgba(255,255,255,0.14);
    border: 1px solid rgba(255,255,255,0.28);
    color: #cfe8ff;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 600;
  }
  .controls { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  .controls select, .controls input, .controls button, .controls a.btn {
    font-size: 12px;
    padding: 6px 10px;
    border-radius: 5px;
    border: 1px solid #354c6b;
    background: #1c314e;
    color: #fff;
    text-decoration: none;
    cursor: pointer;
  }
  .controls input { min-width: 190px; cursor: text; }
  .controls button:hover, .controls a.btn:hover { background: #26436b; }
  .meta-note { color: #b7c6db; font-size: 11px; }

  main { max-width: 1480px; margin: 0 auto; padding: 16px 20px 32px; }

  .kpi-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
    gap: 12px;
    margin-bottom: 16px;
  }
  .kpi {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 12px 14px;
    box-shadow: 0 1px 2px rgba(16,24,40,0.04);
  }
  .kpi .label { color: var(--muted); font-size: 11px; text-transform: uppercase; letter-spacing: 0.5px; font-weight: 600; }
  .kpi .value { font-size: 23px; font-weight: 700; margin: 4px 0 2px; display: flex; align-items: baseline; flex-wrap: wrap; gap: 6px; }
  .kpi .subval { font-size: 12.5px; font-weight: 600; color: var(--muted); }
  .kpi .pbar { height: 6px; margin: 5px 0 5px; }
  .kpi .sub { color: var(--muted); font-size: 11.5px; }
  .kpi .sub-extra { color: var(--primary); font-size: 11px; font-weight: 600; margin-top: 3px; }

  .toolbar {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 10px;
  }
  .tabs { display: flex; gap: 6px; flex-wrap: wrap; }
  .tab {
    border: 1px solid var(--border);
    background: var(--surface);
    color: var(--text);
    padding: 5px 11px;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
  }
  .tab.active { background: var(--primary); color: #fff; border-color: var(--primary); }

  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    overflow: hidden;
    box-shadow: 0 1px 2px rgba(16,24,40,0.04);
    margin-bottom: 16px;
  }
  .card-head {
    padding: 10px 14px;
    background: var(--surface-alt);
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    justify-content: space-between;
    font-weight: 600;
  }
  .table-wrap { overflow-x: auto; }
  table { width: 100%; border-collapse: collapse; }
  th, td { padding: 8px 11px; text-align: left; border-bottom: 1px solid var(--border); white-space: nowrap; }
  th { font-size: 11px; text-transform: uppercase; letter-spacing: 0.4px; color: var(--muted); background: var(--surface-alt); }
  tr:hover td { background: #f9fbfe; }
  tr.selected-row td { background: #eef6fd; }
  td.wrap { white-space: normal; max-width: 380px; word-break: break-word; }

  .badge {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 2px 8px;
    border-radius: 999px;
    font-size: 11px;
    font-weight: 600;
  }
  .dot { width: 7px; height: 7px; border-radius: 50%; display: inline-block; }
  .b-sync { background: var(--primary-soft); color: var(--primary); }
  .b-sync .dot { background: var(--primary); animation: pulse 1.3s infinite; }
  .b-done { background: var(--green-soft); color: var(--green); }
  .b-done .dot { background: var(--green); }
  .b-part { background: var(--amber-soft); color: var(--amber); }
  .b-part .dot { background: var(--amber); }
  .b-pend { background: var(--gray-soft); color: var(--muted); }
  .b-pend .dot { background: #9aa5b5; }
  .b-err { background: var(--red-soft); color: var(--red); cursor: pointer; border: none; }
  @keyframes pulse { 0%,100% { opacity: 1; } 50% { opacity: 0.35; } }

  .pbar-wrap { display: flex; align-items: center; gap: 8px; min-width: 170px; }
  .pbar { flex: 1; height: 8px; background: #e6ebf2; border-radius: 999px; overflow: hidden; }
  .pbar-fill { height: 100%; background: var(--primary); transition: width 0.3s ease; }
  .pbar-fill.done { background: var(--green); }
  .pbar-txt { font-size: 11.5px; color: var(--muted); min-width: 44px; text-align: right; }

  .split {
    display: grid;
    grid-template-columns: 1.25fr 1fr;
    gap: 14px;
  }
  @media (max-width: 1100px) { .split { grid-template-columns: 1fr; } }

  pre.logbox {
    margin: 0;
    padding: 12px 14px;
    background: #101722;
    color: #d6e0ec;
    font-family: Consolas, "Cascadia Mono", monospace;
    font-size: 11.5px;
    line-height: 1.45;
    max-height: 360px;
    overflow: auto;
    white-space: pre-wrap;
    word-break: break-word;
  }
  .btn-link {
    background: none;
    border: none;
    color: var(--primary);
    font-weight: 600;
    cursor: pointer;
    padding: 0;
    font-size: 12.5px;
  }
  .btn-link:hover { text-decoration: underline; }
</style>
</head>
<body>
<header>
  <div class="title-wrap">
    <h1>ExchBridge — Exchange -> M365 Migration Monitor</h1>
    <span class="ro-pill">READ-ONLY</span>
    <span id="last-updated" class="meta-note">Loading...</span>
  </div>
  <div class="controls">
    <input id="search" type="search" placeholder="Filter mailbox or subject...">
    <select id="refresh-interval">
      <option value="5000" selected>Auto: 5s</option>
      <option value="10000">Auto: 10s</option>
      <option value="30000">Auto: 30s</option>
      <option value="0">Auto: Off</option>
    </select>
    <button id="refresh-btn" type="button">Refresh Now</button>
    <a class="btn" href="/api/export/summary.csv">Export Summary CSV</a>
    <a class="btn" href="/api/export/errors.csv">Export Errors CSV</a>
  </div>
</header>

<main>
  <section class="kpi-grid">
    <div class="kpi">
      <div class="label">Mailboxes</div>
      <div class="value" id="kpi-mbx">-</div>
      <div class="sub" id="kpi-mbx-sub">-</div>
    </div>
    <div class="kpi">
      <div class="label">M365 vs Exchange Progress</div>
      <div class="value" id="kpi-items">-</div>
      <div class="pbar" id="kpi-items-pbar" style="display:none;"><div class="pbar-fill" id="kpi-items-pbar-fill" style="width:0%;"></div></div>
      <div class="sub" id="kpi-items-sub">-</div>
      <div class="sub-extra" id="kpi-items-active" style="display:none;"></div>
    </div>
    <div class="kpi">
      <div class="label">Storage (M365 vs On-Prem)</div>
      <div class="value" id="kpi-gb">-</div>
      <div class="sub" id="kpi-gb-sub">-</div>
      <div class="sub-extra" id="kpi-gb-wire" style="display:none;"></div>
    </div>
    <div class="kpi">
      <div class="label">Live Throughput</div>
      <div class="value" id="kpi-rate">-</div>
      <div class="sub" id="kpi-rate-sub">Measured from WAL commits</div>
    </div>
    <div class="kpi">
      <div class="label">Unresolved Errors</div>
      <div class="value" id="kpi-err">-</div>
      <div class="sub" id="kpi-err-sub">Across all databases</div>
    </div>
  </section>

  <div class="toolbar">
    <div class="tabs" id="status-tabs">
      <button class="tab active" data-filter="all">All</button>
      <button class="tab" data-filter="Syncing">Syncing</button>
      <button class="tab" data-filter="Completed">Completed</button>
      <button class="tab" data-filter="Paused">Paused / Partial</button>
      <button class="tab" data-filter="Pending">Pending</button>
      <button class="tab" data-filter="Errors">Has Errors</button>
    </div>
    <div id="db-path-label" class="meta-note" style="color: var(--muted);"></div>
  </div>

  <div class="card">
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Mailbox</th>
            <th>Status</th>
            <th>Progress (M365 / Exch)</th>
            <th>Volume (M365 / Exch)</th>
            <th>Breakdown</th>
            <th>Archive (M365 / DB)</th>
            <th>Rate / ETA</th>
            <th>Errors</th>
            <th>Last Activity</th>
          </tr>
        </thead>
        <tbody id="mailbox-tbody">
          <tr><td colspan="9">Loading mailbox databases...</td></tr>
        </tbody>
      </table>
    </div>
  </div>

  <div class="split">
    <div class="card">
      <div class="card-head">
        <span id="err-title">Unsynced / Failed Items</span>
        <button class="btn-link" id="clear-focus-btn" style="display:none;">Show All Mailboxes</button>
      </div>
      <div class="table-wrap" style="max-height: 360px; overflow-y: auto;">
        <table>
          <thead>
            <tr>
              <th>Mailbox</th>
              <th>Type</th>
              <th>Subject</th>
              <th>Error Reason</th>
              <th>Last Attempt</th>
            </tr>
          </thead>
          <tbody id="errors-tbody">
            <tr><td colspan="5">Loading...</td></tr>
          </tbody>
        </table>
      </div>
    </div>

    <div class="card">
      <div class="card-head">
        <span id="log-title">Latest Session Log</span>
        <span id="log-file-name" style="font-size:11px; color:var(--muted); font-weight:400;"></span>
      </div>
      <pre id="log-box" class="logbox">Waiting for logs...</pre>
    </div>
  </div>
</main>

<script>
const state = {
  filter: "all",
  search: "",
  selectedMailbox: null,
  timer: null,
  data: null,
  focusedErrors: null,
};

function esc(v) {
  return String(v ?? "").replace(/[&<>"']/g, s => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", "\"": "&quot;", "'": "&#39;"
  }[s]));
}

function fmtNum(n) {
  return Number(n || 0).toLocaleString();
}

function fmtSize(bytes) {
  const b = Number(bytes || 0);
  if (b >= 1024 ** 3) return (b / (1024 ** 3)).toFixed(2) + " GB";
  if (b >= 1024 ** 2) return (b / (1024 ** 2)).toFixed(1) + " MB";
  if (b >= 1024) return (b / 1024).toFixed(0) + " KB";
  return b + " B";
}

function fmtTime(isoOrSql) {
  if (!isoOrSql) return "-";
  const d = new Date(isoOrSql.includes("T") ? isoOrSql : isoOrSql.replace(" ", "T") + "Z");
  if (isNaN(d.getTime())) return isoOrSql;
  return d.toLocaleString();
}

function fmtAge(sec) {
  if (sec === null || sec === undefined) return "";
  if (sec < 60) return `${sec}s ago`;
  if (sec < 3600) return `${Math.floor(sec / 60)}m ago`;
  if (sec < 86400) return `${Math.floor(sec / 3600)}h ago`;
  return `${Math.floor(sec / 86400)}d ago`;
}

function statusBadge(status) {
  if (status === "Syncing") return '<span class="badge b-sync"><span class="dot"></span>Syncing</span>';
  if (status === "Completed") return '<span class="badge b-done"><span class="dot"></span>Completed</span>';
  if (status === "Completed (with errors)") return '<span class="badge b-part"><span class="dot"></span>Done (Errors)</span>';
  if (status === "Paused / Partial") return '<span class="badge b-part"><span class="dot"></span>Paused / Partial</span>';
  return '<span class="badge b-pend"><span class="dot"></span>Pending</span>';
}

function renderKpis(d) {
  const t = d.totals;
  document.getElementById("kpi-mbx").textContent = `${t.mailboxes_done} Done / ${t.mailboxes_active} Syncing`;
  document.getElementById("kpi-mbx-sub").textContent = `${t.mailboxes_total} total (${t.mailboxes_idle} paused, ${t.mailboxes_pending} pending)`;

  const hasM365 = (t.m365_live_mailboxes || 0) > 0;
  const kpiItems = document.getElementById("kpi-items");
  const kpiPbar = document.getElementById("kpi-items-pbar");
  const kpiPbarFill = document.getElementById("kpi-items-pbar-fill");
  const kpiActive = document.getElementById("kpi-items-active");
  if (t.source_total_items > 0) {
    const shownItems = hasM365 ? (t.m365_effective_items ?? t.m365_total_items) : t.migrated_items;
    const shownTarget = hasM365 ? (t.m365_effective_source_items ?? t.source_total_items) : t.source_total_items;
    const shownRem = hasM365 ? t.m365_remaining_items : t.source_remaining_items;
    const overallPct = Number((hasM365 ? t.m365_overall_pct : t.overall_pct) || 0);
    kpiItems.innerHTML = `${fmtNum(shownItems)} <span class="subval">/ ${fmtNum(shownTarget)} (${overallPct.toFixed(1)}%)</span>`;
    kpiPbar.style.display = "block";
    kpiPbarFill.style.width = `${Math.min(100, overallPct).toFixed(1)}%`;
    kpiPbarFill.className = "pbar-fill" + (overallPct >= 100 && shownRem === 0 ? " done" : "");
    document.getElementById("kpi-items-sub").textContent = hasM365
      ? `Left: ${fmtNum(shownRem)} | M365 P: ${fmtNum(t.m365_primary_items)} | A: ${fmtNum(t.m365_archive_items)} | DB tracked: ${fmtNum(t.migrated_items)}`
      : `Left: ${fmtNum(t.source_remaining_items)} | Mail: ${fmtNum(t.emails)} | Cal: ${fmtNum(t.events)} | Contacts: ${fmtNum(t.contacts)}`;
    if (t.mailboxes_pending > 0 && t.active_db_source_items > 0) {
      const actPct = Number(t.active_db_pct || 0);
      kpiActive.style.display = "block";
      kpiActive.textContent = `Started DBs (${t.active_db_count}): ${fmtNum(t.active_db_items)} / ${fmtNum(t.active_db_source_items)} (${actPct.toFixed(1)}% | ${fmtNum(t.active_db_remaining_items)} left)`;
    } else {
      kpiActive.style.display = "none";
    }
  } else {
    const shownItems = hasM365 ? t.m365_total_items : t.migrated_items;
    kpiItems.textContent = fmtNum(shownItems);
    kpiPbar.style.display = "none";
    kpiActive.style.display = "none";
    document.getElementById("kpi-items-sub").textContent = hasM365
      ? `M365 Prim: ${fmtNum(t.m365_primary_items)} | Arch: ${fmtNum(t.m365_archive_items)} | DB tracked: ${fmtNum(t.migrated_items)}`
      : `Mail: ${fmtNum(t.emails)} | Cal: ${fmtNum(t.events)} | Contacts: ${fmtNum(t.contacts)}`;
  }

  const kpiGb = document.getElementById("kpi-gb");
  const kpiGbWire = document.getElementById("kpi-gb-wire");
  if (hasM365) {
    if (t.source_total_bytes > 0) {
      const mVolPct = Number(t.m365_volume_pct || 0).toFixed(1);
      kpiGb.innerHTML = `${fmtSize(t.m365_total_bytes)} <span class="subval">/ ${fmtSize(t.source_total_bytes)} (${mVolPct}%)</span>`;
    } else {
      kpiGb.textContent = fmtSize(t.m365_total_bytes);
    }
    document.getElementById("kpi-gb-sub").textContent = `Primary: ${fmtSize(t.m365_primary_bytes)} | Archive: ${fmtSize(t.m365_archive_bytes)}`;
    kpiGbWire.style.display = "block";
    kpiGbWire.textContent = `DB wire (raw MIME): ${fmtSize(t.total_bytes)}` + (t.mailboxes_pending > 0 && t.active_db_source_bytes > 0 ? ` | Started Exch: ${fmtSize(t.active_db_source_bytes)}` : "");
  } else if (t.source_total_bytes > 0) {
    const gbPct = Math.min(100, (t.total_bytes / t.source_total_bytes) * 100);
    kpiGb.innerHTML = `${fmtSize(t.total_bytes)} <span class="subval">/ ${fmtSize(t.source_total_bytes)}</span>`;
    let gbSub = `${gbPct.toFixed(1)}% of Exchange size | Archive: ${fmtNum(t.archive_items)}`;
    if (t.mailboxes_pending > 0 && t.active_db_source_bytes > 0) {
      gbSub += ` | Started DBs Exch: ${fmtSize(t.active_db_source_bytes)}`;
    }
    document.getElementById("kpi-gb-sub").textContent = gbSub;
    kpiGbWire.style.display = "none";
  } else {
    kpiGb.textContent = fmtSize(t.total_bytes);
    document.getElementById("kpi-gb-sub").textContent = `Archive items: ${fmtNum(t.archive_items)}`;
    kpiGbWire.style.display = "none";
  }

  document.getElementById("kpi-rate").textContent = `${t.live_items_per_min.toFixed(1)} items/min`;
  document.getElementById("kpi-rate-sub").textContent = `${t.live_mb_per_min.toFixed(1)} MB/min across active DBs`;

  const errEl = document.getElementById("kpi-err");
  errEl.textContent = fmtNum(t.errors);
  errEl.style.color = t.errors > 0 ? "var(--red)" : "var(--green)";
  document.getElementById("kpi-err-sub").textContent = t.errors > 0 ? "Click an error badge to filter details" : "Zero failed items recorded";
  let dbPathTxt = `Source DBs: ${d.db_dir}`;
  if (hasM365 && t.m365_updated_at) {
    dbPathTxt += ` | M365 Live: ${fmtTime(t.m365_updated_at)} (${t.m365_live_mailboxes} mbx)`;
  }
  document.getElementById("db-path-label").textContent = dbPathTxt;
}

function renderMailboxes(d) {
  const q = state.search.toLowerCase();
  const rows = d.mailboxes.filter(m => {
    if (state.filter === "Syncing" && m.status !== "Syncing") return false;
    if (state.filter === "Completed" && !m.status.startsWith("Completed")) return false;
    if (state.filter === "Paused" && m.status !== "Paused / Partial") return false;
    if (state.filter === "Pending" && m.status !== "Pending") return false;
    if (state.filter === "Errors" && m.errors === 0) return false;
    if (q && !m.display_email.toLowerCase().includes(q) && !(m.db_file || "").toLowerCase().includes(q)) return false;
    return true;
  });

  const tbody = document.getElementById("mailbox-tbody");
  if (!rows.length) {
    tbody.innerHTML = '<tr><td colspan="9" style="color:var(--muted);">No mailboxes match current filter.</td></tr>';
    return;
  }

  tbody.innerHTML = rows.map(m => {
    const progCount = m.m365_has_live ? (m.m365_total_items + (m.events || 0) + (m.contacts || 0)) : m.items;
    const remCount = m.m365_has_live ? m.m365_remaining_items : m.remaining_items;
    let progHtml = m.m365_has_live
      ? `<strong>${fmtNum(m.m365_total_items)}</strong> M365<div style="font-size:10.5px; color:var(--muted);">P:${fmtNum(m.m365_primary_items)} A:${fmtNum(m.m365_archive_items)} | DB:${fmtNum(m.items)}</div>`
      : `${fmtNum(m.items)} items`;
    if (m.source_items > 0) {
      const hasM365 = Boolean(m.m365_has_live);
      const isDone = m.status.startsWith("Completed");
      const m365MatchesDb = hasM365 && isDone && m.items > 0 && (progCount + (m.errors || 0) >= m.items * 0.995);
      const pct = hasM365
        ? (m365MatchesDb ? 100.0 : Math.min(100, (progCount / m.source_items) * 100))
        : (isDone ? 100.0 : Math.min(100, (progCount / m.source_items) * 100));
      const barDone = hasM365 ? (remCount === 0 || m365MatchesDb) : isDone;
      const doneCls = barDone ? "done" : "";
      let remPart = "";
      if (hasM365) {
        if (remCount === 0) {
          const extra = progCount > m.source_items ? ` (+${fmtNum(progCount - m.source_items)} new)` : "";
          remPart = `<span style="color:var(--green); font-weight:600;">Complete${extra}</span>`;
        } else if (m365MatchesDb) {
          remPart = `<span style="color:var(--green); font-weight:600;">Complete</span> <span style="color:var(--muted);">(${fmtNum(remCount)} Exch system/recoverable)</span>`;
        } else if (isDone) {
          remPart = `<span style="color:var(--amber); font-weight:600;">${fmtNum(remCount)} short (DB done)</span>`;
        } else {
          remPart = `<span style="color:var(--amber); font-weight:600;">${fmtNum(remCount)} left</span>`;
        }
      } else if (isDone) {
        const extra = progCount > m.source_items ? ` (+${fmtNum(progCount - m.source_items)} new)` : "";
        remPart = `<span style="color:var(--green); font-weight:600;">Complete${extra}</span>`;
      } else if (remCount > 0) {
        remPart = `<span style="color:var(--amber); font-weight:600;">${fmtNum(remCount)} left</span>`;
      } else {
        const over = Math.max(0, progCount - m.source_items);
        remPart = over > 0 ? `+${fmtNum(over)} over snapshot` : `0 left`;
      }
      const srcSuffix = m.source_origin === "ews_live" ? " (Exch live)" : "";
      const splitLine = m.m365_has_live
        ? `<div style="font-size:10.5px; color:var(--muted);">P:${fmtNum(m.m365_primary_items)} A:${fmtNum(m.m365_archive_items)} | DB:${fmtNum(m.items)}</div>`
        : "";
      progHtml = `
        <div class="pbar-wrap" title="${fmtNum(progCount)} / ${fmtNum(m.source_items)} items${srcSuffix}">
          <div class="pbar"><div class="pbar-fill ${doneCls}" style="width:${pct.toFixed(1)}%"></div></div>
          <div class="pbar-txt">${pct.toFixed(1)}%</div>
        </div>
        <div style="font-size:11px; color:var(--muted);">${fmtNum(progCount)} / ${fmtNum(m.source_items)} | ${remPart}</div>
        ${splitLine}
      `;
    }
    const rateTxt = m.items_per_min > 0 ? `${m.items_per_min.toFixed(1)}/m` + (m.eta_text ? ` (${m.eta_text})` : "") : "-";
    const errBtn = m.errors > 0
      ? `<button class="badge b-err" onclick="selectMailbox('${esc(m.db_stem || m.display_email)}', '${esc(m.display_email)}')">${m.errors} errors</button>`
      : `<span style="color:var(--green); font-weight:600;">0</span>`;
    const isSel = state.selectedMailbox && (state.selectedMailbox === m.db_stem || state.selectedMailbox === m.display_email);
    let volHtml = "";
    if (m.m365_has_live) {
      const mVolPct = m.source_bytes > 0 ? ` (${Math.min(100, (m.m365_total_bytes / m.source_bytes) * 100).toFixed(1)}%)` : "";
      const archPart = (m.m365_archive_active || m.m365_archive_bytes > 0 || m.m365_archive_items > 0)
        ? fmtSize(m.m365_archive_bytes)
        : "none";
      volHtml = `
        <strong>M365: ${fmtSize(m.m365_total_bytes)}</strong>${m.source_bytes > 0 ? `<div style="font-size:11px; color:var(--muted);">Exch: ${fmtSize(m.source_bytes)}${mVolPct}</div>` : ""}
        <div style="font-size:10.5px; color:var(--muted);">Prim: ${fmtSize(m.m365_primary_bytes)} | Arch: ${archPart}</div>
        <div style="font-size:10.5px; color:var(--muted);">DB wire: ${fmtSize(m.total_bytes)}</div>
      `;
    } else {
      const volPct = m.source_bytes > 0 ? ` (${Math.min(100, (m.total_bytes / m.source_bytes) * 100).toFixed(1)}%)` : "";
      volHtml = `<strong>${fmtSize(m.total_bytes)}</strong>${m.source_bytes > 0 ? `<div style="font-size:11px; color:var(--muted);">Exch: ${fmtSize(m.source_bytes)}${volPct}</div>` : ""}`;
    }
    const archHtml = m.m365_has_live
      ? `<strong>${fmtNum(m.m365_archive_items)}</strong><div style="font-size:10.5px; color:var(--muted);">${fmtSize(m.m365_archive_bytes)} | DB:${fmtNum(m.archive_items)}</div>`
      : `${fmtNum(m.archive_items)}`;
    return `
      <tr class="${isSel ? 'selected-row' : ''}">
        <td>
          <button class="btn-link" onclick="selectMailbox('${esc(m.db_stem || m.display_email)}', '${esc(m.display_email)}')">${esc(m.display_email)}</button>
          <div style="font-size:11px; color:var(--muted);">${esc(m.folders)} folders${m.account_status ? ' | ' + esc(m.account_status) : ''}</div>
        </td>
        <td>${statusBadge(m.status)}</td>
        <td>${progHtml}</td>
        <td>${volHtml}</td>
        <td style="font-size:11.5px; color:var(--muted);">M:${fmtNum(m.emails)} C:${fmtNum(m.events)} P:${fmtNum(m.contacts)}</td>
        <td>${archHtml}</td>
        <td>${esc(rateTxt)}</td>
        <td>${errBtn}</td>
        <td style="font-size:11.5px; color:var(--muted);">${esc(fmtTime(m.last_activity))}${m.idle_sec !== null && m.idle_sec !== undefined ? `<div style="font-size:10.5px;">(${esc(fmtAge(m.idle_sec))})</div>` : ''}</td>
      </tr>
    `;
  }).join("");
}

function renderErrors() {
  const q = state.search.toLowerCase();
  const list = state.focusedErrors !== null ? state.focusedErrors : (state.data?.recent_errors || []);
  const filtered = list.filter(e =>
    !q || e.email.toLowerCase().includes(q) || (e.subject || "").toLowerCase().includes(q) || (e.error_message || "").toLowerCase().includes(q)
  );
  const tbody = document.getElementById("errors-tbody");
  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="5" style="color:var(--green); font-weight:600;">No unresolved errors matching filter.</td></tr>';
    return;
  }
  tbody.innerHTML = filtered.slice(0, 200).map(e => `
    <tr>
      <td>${esc(e.email)}</td>
      <td>${esc(e.item_type)}</td>
      <td class="wrap">${esc(e.subject)}</td>
      <td class="wrap" style="color:var(--red); font-size:11.5px;">${esc((e.error_message || "").slice(0, 220))}</td>
      <td style="font-size:11px; color:var(--muted);">${esc(fmtTime(e.last_attempted))}</td>
    </tr>
  `).join("");
}

async function selectMailbox(ident, label) {
  state.selectedMailbox = ident;
  document.getElementById("clear-focus-btn").style.display = "inline";
  document.getElementById("err-title").textContent = `Errors for ${label}`;
  try {
    const res = await fetch("/api/mailbox?id=" + encodeURIComponent(ident));
    if (res.ok) {
      const detail = await res.json();
      state.focusedErrors = detail.failed_items || [];
      renderErrors();
    }
  } catch (e) {}
  if (state.data) renderMailboxes(state.data);
}

function clearFocus() {
  state.selectedMailbox = null;
  state.focusedErrors = null;
  document.getElementById("clear-focus-btn").style.display = "none";
  document.getElementById("err-title").textContent = "Unsynced / Failed Items";
  if (state.data) {
    renderMailboxes(state.data);
    renderErrors();
  }
}

async function refresh() {
  try {
    const res = await fetch("/api/overview");
    if (!res.ok) throw new Error("HTTP " + res.status);
    const data = await res.json();
    state.data = data;
    renderKpis(data);
    renderMailboxes(data);
    if (!state.selectedMailbox) renderErrors();
    document.getElementById("log-file-name").textContent = data.log_file || "None found";
    document.getElementById("log-box").textContent = (data.log_tail && data.log_tail.length) ? data.log_tail.join("\n") : "No session log files found in C:\\temp\\logs or ./logs.";
    document.getElementById("last-updated").textContent = "Updated " + new Date().toLocaleTimeString();
  } catch (err) {
    document.getElementById("last-updated").textContent = "Disconnected (" + err.message + ")";
  }
}

function resetTimer() {
  if (state.timer) clearInterval(state.timer);
  const ms = Number(document.getElementById("refresh-interval").value);
  if (ms > 0) state.timer = setInterval(refresh, ms);
}

document.getElementById("status-tabs").addEventListener("click", (ev) => {
  const btn = ev.target.closest(".tab");
  if (!btn) return;
  document.querySelectorAll(".tab").forEach(t => t.classList.remove("active"));
  btn.classList.add("active");
  state.filter = btn.dataset.filter;
  if (state.data) renderMailboxes(state.data);
});
document.getElementById("search").addEventListener("input", (ev) => {
  state.search = ev.target.value.trim();
  if (state.data) {
    renderMailboxes(state.data);
    renderErrors();
  }
});
document.getElementById("refresh-interval").addEventListener("change", resetTimer);
document.getElementById("refresh-btn").addEventListener("click", refresh);
document.getElementById("clear-focus-btn").addEventListener("click", clearFocus);
document.addEventListener("visibilitychange", () => { if (!document.hidden) refresh(); });

refresh();
resetTimer();
</script>
</body>
</html>
"""


def _parse_size_to_bytes(val: str) -> int:
    """Parses human sizes like '35.40 GB', '395.70 MB', '941.30 KB', or raw integer bytes."""
    if not val:
        return 0
    s = str(val).strip()
    if s.isdigit():
        return int(s)
    parts = s.replace(",", "").split()
    try:
        num = float(parts[0])
    except Exception:
        return 0
    unit = parts[1].upper() if len(parts) > 1 else "B"
    scale = {"B": 1, "KB": 1024, "MB": 1024 ** 2, "GB": 1024 ** 3, "TB": 1024 ** 4}.get(unit, 1)
    return int(num * scale)


def _parse_ts_epoch(val: str) -> float:
    """Converts SQLite UTC timestamp or ISO-8601 string to Unix epoch seconds."""
    if not val:
        return 0.0
    s = str(val).strip()
    try:
        if "T" in s:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
        else:
            dt = datetime.strptime(s[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.timestamp()
    except Exception:
        return 0.0


def _unique_roots(db_dir: Path | None = None) -> list[Path]:
    """Returns deduplicated candidate installation roots for inventory, logs, and GUID caches."""
    raw = [BASE_DIR]
    if db_dir:
        resolved = db_dir.resolve()
        raw.extend([resolved.parent.parent, resolved.parent, resolved])
    raw.append(Path("C:/temp"))
    seen: set[Path] = set()
    roots: list[Path] = []
    for p in raw:
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            roots.append(rp)
    return roots


def _candidate_log_dirs(db_dir: Path | None = None) -> list[Path]:
    """Returns deduplicated log directories scoped to --db-dir when possible, with BASE_DIR/C:/temp fallback."""
    dirs: list[Path] = []
    seen: set[Path] = set()

    def _add(p: Path) -> None:
        rp = p.resolve()
        if rp not in seen:
            seen.add(rp)
            dirs.append(rp)

    if db_dir:
        resolved = db_dir.resolve()
        sibling_logs = resolved.parent.parent / "logs"
        if sibling_logs.exists():
            _add(sibling_logs)
            if resolved.parent.parent != BASE_DIR.resolve():
                _add(Path("C:/temp/logs"))
                return dirs

    _add(BASE_DIR / "logs")
    _add(Path("C:/temp/logs"))
    return dirs


def load_source_inventory(inventory_path: Path = None, db_dir: Path = None) -> dict[str, dict]:
    """Loads optional AD/source mailbox inventory CSV (email -> source items, bytes, status)."""
    candidates = []
    if inventory_path:
        candidates.append(inventory_path)
    for root in _unique_roots(db_dir):
        candidates.extend([root / "ad_inventory.csv", root / "source_inventory.csv"])
    candidates.append(Path("C:/temp/OnPrem_Mailbox_Stats.csv"))

    inv: dict[str, dict] = {}
    for p in candidates:
        if not p or not p.exists():
            continue
        try:
            with open(p, mode="r", encoding="utf-8-sig") as f:
                sample = f.read(2048)
                f.seek(0)
                delimiter = "\t" if "\t" in sample and "," not in sample.splitlines()[0] else ","
                reader = csv.DictReader(f, delimiter=delimiter)
                for row in reader:
                    email = (
                        row.get("Primary SMTP Address")
                        or row.get("PrimarySmtpAddress")
                        or row.get("Email")
                        or row.get("email")
                        or ""
                    ).strip().lower()
                    if "@" not in email:
                        continue
                    items_raw = (row.get("Item Count") or row.get("ItemCount") or row.get("Items") or "0").replace(",", "").strip()
                    size_raw = row.get("Total Size") or row.get("TotalItemSize") or row.get("TotalSizeGB") or row.get("Size") or "0"
                    if "TotalSizeGB" in row and size_raw and size_raw.replace(".", "", 1).isdigit():
                        size_bytes = int(float(size_raw) * (1024 ** 3))
                    else:
                        size_bytes = _parse_size_to_bytes(size_raw)
                    inv[email] = {
                        "display_name": (row.get("Display Name") or row.get("DisplayName") or "").strip(),
                        "account_status": (row.get("Account Status") or row.get("AccountStatus") or "").strip(),
                        "source_items": int(items_raw) if items_raw.isdigit() else 0,
                        "source_bytes": size_bytes,
                    }
            if inv:
                break
        except Exception:
            continue
    return inv


def load_guid_email_cache(db_dir: Path = None) -> dict[str, str]:
    """Reads optional tenant mailbox JSON cache read-only to map GUID filenames to emails."""
    mapping: dict[str, str] = {}
    for root in _unique_roots(db_dir):
        p = root / "M365_Tenant_Mailboxes.json"
        if not p.exists():
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            for item in data if isinstance(data, list) else data.get("value", []):
                gid = str(item.get("id") or "").strip().lower()
                mail = str(item.get("mail") or item.get("userPrincipalName") or "").strip().lower()
                if gid and "@" in mail:
                    mapping[gid] = mail
        except Exception:
            pass
    return mapping


def load_m365_live_stats(db_dir: Path = None) -> tuple[str, dict[str, dict]]:
    """Loads optional live M365 Primary & Online Archive sizes/counts snapshot (m365_live_stats.json)."""
    for root in _unique_roots(db_dir):
        p = root / "m365_live_stats.json"
        if not p.exists():
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            updated_at = str(data.get("updated_at") or "").strip()
            raw_mbx = data.get("mailboxes") or {}
            if not isinstance(raw_mbx, dict) or not raw_mbx:
                continue
            mapping: dict[str, dict] = {}
            for k, rec in raw_mbx.items():
                if not isinstance(rec, dict):
                    continue
                for alias in (k, rec.get("source_email"), rec.get("m365_email"), rec.get("m365_guid")):
                    ak = str(alias or "").strip().lower()
                    if ak and ak not in mapping:
                        mapping[ak] = rec
            if mapping:
                return updated_at, mapping
        except Exception:
            continue
    return "", {}


def _attach_m365_fields(row: dict, m365_rec: dict | None) -> None:
    """Attaches live M365 Primary & Online Archive counts/sizes and comparison metrics to a mailbox row."""
    src_items = int(row.get("source_items", 0) or 0)
    is_done = str(row.get("status", "")).startswith("Completed")
    if not m365_rec:
        row["m365_has_live"] = False
        row["m365_email"] = ""
        row["m365_primary_bytes"] = 0
        row["m365_primary_items"] = 0
        row["m365_archive_active"] = False
        row["m365_archive_bytes"] = 0
        row["m365_archive_items"] = 0
        row["m365_total_bytes"] = 0
        row["m365_total_items"] = 0
        row["m365_remaining_items"] = 0 if is_done else int(row.get("remaining_items", 0) or 0)
        row["m365_completed_pct"] = 100.0 if is_done else 0.0
        return

    prim_bytes = int(m365_rec.get("primary_bytes", 0) or 0)
    prim_items = int(m365_rec.get("primary_items", 0) or 0)
    arch_bytes = int(m365_rec.get("archive_bytes", 0) or 0)
    arch_items = int(m365_rec.get("archive_items", 0) or 0)
    tot_bytes = int(m365_rec.get("total_bytes", prim_bytes + arch_bytes) or 0)
    tot_items = int(m365_rec.get("total_items", prim_items + arch_items) or 0)
    non_mail_done = int(row.get("events", 0) or 0) + int(row.get("contacts", 0) or 0)
    effective_items = tot_items + non_mail_done
    db_items = int(row.get("items", 0) or 0)
    err_count = int(row.get("errors", 0) or 0)
    m365_matches_db = is_done and db_items > 0 and (effective_items + err_count >= db_items * 0.995)
    rem = 0 if m365_matches_db else (max(0, src_items - effective_items) if src_items > 0 else 0)
    pct = 100.0 if m365_matches_db else (round(min(100.0, (effective_items / src_items) * 100.0), 1) if src_items > 0 else 0.0)
    row["m365_has_live"] = True
    row["m365_email"] = str(m365_rec.get("m365_email") or "")
    row["m365_primary_bytes"] = prim_bytes
    row["m365_primary_items"] = prim_items
    row["m365_archive_active"] = bool(m365_rec.get("archive_active", False))
    row["m365_archive_bytes"] = arch_bytes
    row["m365_archive_items"] = arch_items
    row["m365_total_bytes"] = tot_bytes
    row["m365_total_items"] = tot_items
    row["m365_effective_items"] = effective_items
    row["m365_matches_db"] = m365_matches_db
    row["m365_remaining_items"] = rem
    row["m365_completed_pct"] = pct


_LOG_THREAD_RE = re.compile(r"^\[[^\]]+\]\s+\[[^\]]+\]\s+\[([^\]]+)\]\s+(.*)$")
_LOG_SOURCE_RE = re.compile(r"\[\*\]\s+Source:\s*([^\s(]+@[^\s(]+)", re.IGNORECASE)
_LOG_EWS_COUNT_RE = re.compile(
    r"(?:EWS Folder inspected:\s*'.+?'\s*\|\s*Total items:|Queueing folder for migration:\s*'.+?'\s*\|\s*Items:)\s*(\d+)",
    re.IGNORECASE,
)
_EWS_LOG_PARSE_CACHE: dict[str, tuple[int, int, dict[str, int]]] = {}
_EWS_LOG_CACHE_LOCK = threading.Lock()


def _parse_ews_counts_from_log(log_path: Path) -> dict[str, int]:
    """Extracts per-mailbox EWS inspected/queued mail item sums from one session log with mtime+size caching."""
    try:
        st = log_path.stat()
    except OSError:
        return {}

    key = str(log_path)
    with _EWS_LOG_CACHE_LOCK:
        cached = _EWS_LOG_PARSE_CACHE.get(key)
        if cached and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return dict(cached[2])

    counts: dict[str, int] = {}
    thread_email: dict[str, str] = {}
    run_totals: dict[tuple[str, str], int] = {}
    try:
        with open(log_path, mode="r", encoding="utf-8", errors="replace") as f:
            for line in f:
                tm = _LOG_THREAD_RE.match(line)
                if tm:
                    thread_name = tm.group(1).strip()
                    msg = tm.group(2)
                else:
                    thread_name = "MainThread"
                    msg = line

                sm = _LOG_SOURCE_RE.search(msg)
                if sm:
                    prev = thread_email.get(thread_name)
                    if prev:
                        prev_total = run_totals.get((thread_name, prev), 0)
                        if prev_total > 0:
                            counts[prev] = prev_total
                    email = sm.group(1).strip().lower()
                    thread_email[thread_name] = email
                    run_totals[(thread_name, email)] = 0
                    continue

                cm = _LOG_EWS_COUNT_RE.search(msg)
                if cm:
                    email = thread_email.get(thread_name)
                    if email:
                        run_totals[(thread_name, email)] = run_totals.get((thread_name, email), 0) + int(cm.group(1))
    except Exception:
        return {}

    for (_, email), total in run_totals.items():
        if total > 0:
            counts[email] = max(counts.get(email, 0), total)

    with _EWS_LOG_CACHE_LOCK:
        _EWS_LOG_PARSE_CACHE[key] = (st.st_mtime_ns, st.st_size, dict(counts))
    return counts


def _extract_live_ews_counts(db_dir: Path | None = None, max_logs: int = 12) -> dict[str, int]:
    """Aggregates latest live EWS folder inspection totals per mailbox across recent session logs."""
    candidates: list[Path] = []
    for d in _candidate_log_dirs(db_dir):
        if d.exists():
            candidates.extend(d.glob("migration_session_*.log"))
    if not candidates:
        return {}

    candidates.sort(key=lambda p: p.stat().st_mtime)
    merged: dict[str, int] = {}
    for p in candidates[-max_logs:]:
        for email, total in _parse_ews_counts_from_log(p).items():
            if total > 0:
                merged[email] = total
    return merged


def _connect_ro(db_path: Path) -> sqlite3.Connection:
    """Opens SQLite database strictly read-only so active WAL writers are never blocked."""
    uri = db_path.resolve().as_uri() + "?mode=ro"
    conn = sqlite3.connect(uri, uri=True, timeout=3.0)
    conn.row_factory = sqlite3.Row
    return conn


def _latest_log_tail(max_lines: int = 80, db_dir: Path = None) -> tuple[str, list[str]]:
    """Reads trailing lines from the newest session log file without locking."""
    candidates = []
    for d in _candidate_log_dirs(db_dir):
        if d.exists():
            candidates.extend(d.glob("migration_session_*.log"))
    if not candidates:
        return "", []
    newest = max(candidates, key=lambda p: p.stat().st_mtime)
    try:
        lines = newest.read_text(encoding="utf-8", errors="replace").splitlines()
        return newest.name, lines[-max_lines:]
    except Exception:
        return newest.name, []


class ReadOnlyMonitor:
    """Aggregates live WAL SQLite migration stats and rolling throughput rates."""

    def __init__(self, db_dir: Path, inventory_path: Path = None):
        self.db_dir = db_dir
        self.inventory_path = inventory_path
        self._lock = threading.Lock()
        self._last_snapshot: dict[str, dict] = {}

    def _read_db_summary(self, db_path: Path, guid_map: dict[str, str]) -> dict | None:
        stem = db_path.stem.lower()
        wal_path = db_path.with_name(db_path.name + "-wal")
        file_mtime = db_path.stat().st_mtime
        if wal_path.exists() and wal_path.stat().st_size > 0:
            file_mtime = max(file_mtime, wal_path.stat().st_mtime)

        try:
            conn = _connect_ro(db_path)
        except sqlite3.Error:
            return self._last_snapshot.get(stem)

        try:
            tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            if "migrated_items" not in tables:
                return None

            meta = {}
            if "sync_metadata" in tables:
                for row in conn.execute("SELECT key, value FROM sync_metadata").fetchall():
                    meta[row["key"]] = row["value"]

            counts = conn.execute(
                """
                SELECT
                    COUNT(*) AS total_items,
                    SUM(CASE WHEN item_type='mail' THEN 1 ELSE 0 END) AS emails,
                    SUM(CASE WHEN item_type='calendar' THEN 1 ELSE 0 END) AS events,
                    SUM(CASE WHEN item_type='contact' THEN 1 ELSE 0 END) AS contacts,
                    COALESCE(SUM(size_bytes), 0) AS total_bytes,
                    MAX(migrated_at) AS max_migrated_at,
                    SUM(CASE WHEN migrated_at >= datetime('now', '-5 minutes') THEN 1 ELSE 0 END) AS recent_5m_items,
                    COALESCE(SUM(CASE WHEN migrated_at >= datetime('now', '-5 minutes') THEN size_bytes ELSE 0 END), 0) AS recent_5m_bytes
                FROM migrated_items
                """
            ).fetchone()

            total_items = int(counts["total_items"] or 0)
            errors = 0
            recent_errors = []
            if "failed_items" in tables:
                errors = int(conn.execute("SELECT COUNT(*) FROM failed_items").fetchone()[0] or 0)
                for er in conn.execute(
                    "SELECT source_item_id, item_type, subject, error_message, last_attempted "
                    "FROM failed_items ORDER BY last_attempted DESC LIMIT 50"
                ).fetchall():
                    recent_errors.append(dict(er))

            # Skip empty 0-item, 0-error placeholder DBs
            if total_items == 0 and errors == 0 and "@" in stem:
                return None

            folders = 0
            archive_items = 0
            if "folder_mappings" in tables:
                folders = int(conn.execute("SELECT COUNT(*) FROM folder_mappings").fetchone()[0] or 0)
                arch_row = conn.execute(
                    """
                    SELECT COUNT(*) FROM migrated_items m
                    JOIN folder_mappings fm ON m.target_folder_id = fm.target_folder_id
                    WHERE fm.target_is_archive = 1
                    """
                ).fetchone()
                archive_items = int(arch_row[0] or 0)

            display_email = (meta.get("mailbox_email") or "").strip().lower()
            if "@" not in display_email:
                if "@" in stem:
                    display_email = stem
                else:
                    row_email = conn.execute("SELECT user_email FROM migrated_items WHERE user_email LIKE '%@%' LIMIT 1").fetchone()
                    display_email = (row_email[0].strip().lower() if row_email else "") or guid_map.get(stem, stem)

            last_sync_time = meta.get("last_sync_time") or ""
            max_mig_at = counts["max_migrated_at"] or ""
            last_sync_ep = _parse_ts_epoch(last_sync_time)
            max_mig_ep = _parse_ts_epoch(max_mig_at)
            now_ep = time.time()
            latest_write_ep = max(file_mtime, max_mig_ep)
            idle_sec = max(0, int(now_ep - latest_write_ep))
            recently_written = idle_sec <= 45

            if recently_written and last_sync_ep <= max_mig_ep:
                status = "Syncing"
            elif last_sync_ep > 0 and last_sync_ep >= max_mig_ep and total_items > 0:
                status = "Completed (with errors)" if errors > 0 else "Completed"
            elif total_items > 0 or errors > 0:
                status = "Paused / Partial"
            else:
                status = "Pending"

            recent_5m_items = int(counts["recent_5m_items"] or 0)
            recent_5m_bytes = int(counts["recent_5m_bytes"] or 0)
            items_per_min = (recent_5m_items / 5.0) if status == "Syncing" and recent_5m_items > 0 else 0.0
            bytes_per_min = (recent_5m_bytes / 5.0) if status == "Syncing" and recent_5m_bytes > 0 else 0.0

            last_activity = max_mig_at or last_sync_time or datetime.fromtimestamp(file_mtime, tz=timezone.utc).isoformat()

            record = {
                "db_stem": stem,
                "db_file": db_path.name,
                "display_email": display_email,
                "status": status,
                "items": total_items,
                "emails": int(counts["emails"] or 0),
                "events": int(counts["events"] or 0),
                "contacts": int(counts["contacts"] or 0),
                "archive_items": archive_items,
                "total_bytes": int(counts["total_bytes"] or 0),
                "folders": folders,
                "errors": errors,
                "items_per_min": items_per_min,
                "bytes_per_min": bytes_per_min,
                "last_sync_time": last_sync_time,
                "last_activity": last_activity,
                "idle_sec": idle_sec,
                "recent_errors": recent_errors,
            }
            self._last_snapshot[stem] = record
            return record
        except sqlite3.Error:
            return self._last_snapshot.get(stem)
        finally:
            conn.close()

    def build_overview(self) -> dict:
        inventory = load_source_inventory(self.inventory_path, db_dir=self.db_dir)
        guid_map = load_guid_email_cache(db_dir=self.db_dir)
        m365_updated_at, m365_map = load_m365_live_stats(db_dir=self.db_dir)
        live_ews = _extract_live_ews_counts(db_dir=self.db_dir)
        db_files = sorted(self.db_dir.glob("*.db")) if self.db_dir.exists() else []

        mailboxes = []
        seen_emails = set()
        all_errors = []

        with self._lock:
            for db_path in db_files:
                rec = self._read_db_summary(db_path, guid_map)
                if not rec:
                    continue
                email_key = rec["display_email"].lower()
                seen_emails.add(email_key)
                src = inventory.get(email_key, {})
                rec_copy = dict(rec)
                csv_items = int(src.get("source_items", 0) or 0)
                ews_mail_items = int(live_ews.get(email_key, 0) or 0)
                ews_total_items = (
                    ews_mail_items + int(rec_copy.get("events", 0) or 0) + int(rec_copy.get("contacts", 0) or 0)
                    if ews_mail_items > 0
                    else 0
                )
                if ews_total_items > csv_items:
                    effective_source_items = ews_total_items
                    source_origin = "ews_live"
                else:
                    effective_source_items = csv_items
                    source_origin = "inventory" if csv_items > 0 else ""

                is_done = rec_copy["status"].startswith("Completed")
                remaining_items = (
                    0
                    if is_done
                    else (max(0, effective_source_items - rec_copy["items"]) if effective_source_items > 0 else 0)
                )
                completed_pct = (
                    100.0
                    if is_done
                    else (round(min(100.0, (rec_copy["items"] / effective_source_items) * 100.0), 1) if effective_source_items > 0 else 0.0)
                )

                rec_copy["source_items"] = effective_source_items
                rec_copy["remaining_items"] = remaining_items
                rec_copy["completed_pct"] = completed_pct
                rec_copy["source_origin"] = source_origin
                rec_copy["source_bytes"] = src.get("source_bytes", 0)
                rec_copy["account_status"] = src.get("account_status", "")
                _attach_m365_fields(rec_copy, m365_map.get(email_key) or m365_map.get(rec_copy.get("db_stem", "").lower()))
                if rec_copy["items_per_min"] > 0 and rec_copy["source_items"] > rec_copy["items"]:
                    rem_min = (rec_copy["source_items"] - rec_copy["items"]) / rec_copy["items_per_min"]
                    rec_copy["eta_text"] = f"~{int(rem_min)}m left" if rem_min < 120 else f"~{rem_min / 60:.1f}h left"
                else:
                    rec_copy["eta_text"] = ""
                for err in rec_copy.pop("recent_errors", []):
                    err_row = dict(err)
                    err_row["email"] = rec_copy["display_email"]
                    all_errors.append(err_row)
                mailboxes.append(rec_copy)

        for email_key, src in sorted(inventory.items()):
            if email_key in seen_emails:
                continue
            csv_items = int(src.get("source_items", 0) or 0)
            row = {
                "db_stem": "",
                "db_file": "",
                "display_email": email_key,
                "status": "Pending",
                "items": 0,
                "emails": 0,
                "events": 0,
                "contacts": 0,
                "archive_items": 0,
                "total_bytes": 0,
                "folders": 0,
                "errors": 0,
                "items_per_min": 0.0,
                "bytes_per_min": 0.0,
                "eta_text": "",
                "last_sync_time": "",
                "last_activity": "",
                "idle_sec": None,
                "source_items": csv_items,
                "remaining_items": csv_items,
                "completed_pct": 0.0,
                "source_origin": "inventory" if csv_items > 0 else "",
                "source_bytes": src.get("source_bytes", 0),
                "account_status": src.get("account_status", ""),
            }
            _attach_m365_fields(row, m365_map.get(email_key))
            mailboxes.append(row)

        status_rank = {"Syncing": 0, "Paused / Partial": 1, "Completed (with errors)": 2, "Completed": 3, "Pending": 4}
        mailboxes.sort(key=lambda m: (status_rank.get(m["status"], 9), m["display_email"]))
        all_errors.sort(key=lambda e: e.get("last_attempted") or "", reverse=True)

        migrated_items = sum(m["items"] for m in mailboxes)
        source_total_items = sum(m["source_items"] for m in mailboxes)
        source_remaining_items = sum(m["remaining_items"] for m in mailboxes)
        overall_pct = round(min(100.0, (migrated_items / source_total_items) * 100.0), 1) if source_total_items > 0 else 0.0

        started_mbx = [m for m in mailboxes if m["status"] != "Pending"]
        active_db_items = sum(m["items"] for m in started_mbx)
        active_db_source_items = sum(m["source_items"] for m in started_mbx)
        active_db_remaining_items = sum(m["remaining_items"] for m in started_mbx)
        active_db_pct = round(min(100.0, (active_db_items / active_db_source_items) * 100.0), 1) if active_db_source_items > 0 else 0.0

        m365_live_count = sum(1 for m in mailboxes if m["m365_has_live"])
        m365_primary_items = sum(m["m365_primary_items"] for m in mailboxes)
        m365_archive_items = sum(m["m365_archive_items"] for m in mailboxes)
        m365_total_items = sum(m["m365_total_items"] for m in mailboxes)
        m365_effective_items = sum(m.get("m365_effective_items", m["m365_total_items"]) for m in mailboxes)
        m365_primary_bytes = sum(m["m365_primary_bytes"] for m in mailboxes)
        m365_archive_bytes = sum(m["m365_archive_bytes"] for m in mailboxes)
        m365_total_bytes = sum(m["m365_total_bytes"] for m in mailboxes)
        m365_remaining_items = sum(m["m365_remaining_items"] for m in mailboxes)
        source_total_bytes = sum(m["source_bytes"] for m in mailboxes)
        m365_effective_source_items = sum(
            (m.get("m365_effective_items", m["m365_total_items"]) if m.get("m365_matches_db") else m["source_items"])
            for m in mailboxes
        )
        m365_overall_pct = (
            round(min(100.0, (m365_effective_items / m365_effective_source_items) * 100.0), 1)
            if (m365_live_count > 0 and m365_effective_source_items > 0)
            else 0.0
        )
        m365_volume_pct = (
            round(min(100.0, (m365_total_bytes / source_total_bytes) * 100.0), 1)
            if (m365_live_count > 0 and source_total_bytes > 0)
            else 0.0
        )

        totals = {
            "mailboxes_total": len(mailboxes),
            "mailboxes_active": sum(1 for m in mailboxes if m["status"] == "Syncing"),
            "mailboxes_done": sum(1 for m in mailboxes if m["status"].startswith("Completed")),
            "mailboxes_idle": sum(1 for m in mailboxes if m["status"] == "Paused / Partial"),
            "mailboxes_pending": sum(1 for m in mailboxes if m["status"] == "Pending"),
            "migrated_items": migrated_items,
            "emails": sum(m["emails"] for m in mailboxes),
            "events": sum(m["events"] for m in mailboxes),
            "contacts": sum(m["contacts"] for m in mailboxes),
            "archive_items": sum(m["archive_items"] for m in mailboxes),
            "total_bytes": sum(m["total_bytes"] for m in mailboxes),
            "errors": sum(m["errors"] for m in mailboxes),
            "live_items_per_min": sum(m["items_per_min"] for m in mailboxes),
            "live_mb_per_min": sum(m["bytes_per_min"] for m in mailboxes) / (1024 ** 2),
            "source_total_items": source_total_items,
            "source_remaining_items": source_remaining_items,
            "overall_pct": overall_pct,
            "source_total_bytes": source_total_bytes,
            "active_db_count": len(started_mbx),
            "active_db_items": active_db_items,
            "active_db_source_items": active_db_source_items,
            "active_db_remaining_items": active_db_remaining_items,
            "active_db_pct": active_db_pct,
            "active_db_bytes": sum(m["total_bytes"] for m in started_mbx),
            "active_db_source_bytes": sum(m["source_bytes"] for m in started_mbx),
            "m365_live_mailboxes": m365_live_count,
            "m365_updated_at": m365_updated_at,
            "m365_primary_items": m365_primary_items,
            "m365_archive_items": m365_archive_items,
            "m365_total_items": m365_total_items,
            "m365_effective_items": m365_effective_items,
            "m365_effective_source_items": m365_effective_source_items,
            "m365_primary_bytes": m365_primary_bytes,
            "m365_archive_bytes": m365_archive_bytes,
            "m365_total_bytes": m365_total_bytes,
            "m365_remaining_items": m365_remaining_items,
            "m365_overall_pct": m365_overall_pct,
            "m365_volume_pct": m365_volume_pct,
        }

        log_file, log_tail = _latest_log_tail(db_dir=self.db_dir)
        return {
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "db_dir": str(self.db_dir),
            "totals": totals,
            "mailboxes": mailboxes,
            "recent_errors": all_errors[:200],
            "log_file": log_file,
            "log_tail": log_tail,
        }

    def get_mailbox_detail(self, ident: str) -> dict:
        clean = (ident or "").strip().lower()
        target_db = self.db_dir / f"{clean}.db"
        if not target_db.exists():
            for candidate in self.db_dir.glob("*.db"):
                if candidate.stem.lower() == clean:
                    target_db = candidate
                    break
        if not target_db.exists():
            return {"failed_items": [], "folders": []}

        conn = _connect_ro(target_db)
        try:
            tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            failed = []
            if "failed_items" in tables:
                for er in conn.execute(
                    "SELECT source_item_id, item_type, subject, error_message, last_attempted "
                    "FROM failed_items ORDER BY last_attempted DESC LIMIT 500"
                ).fetchall():
                    row = dict(er)
                    row["email"] = clean
                    failed.append(row)
            folders = []
            if "folder_mappings" in tables:
                for fr in conn.execute("SELECT folder_path, target_is_archive FROM folder_mappings ORDER BY folder_path").fetchall():
                    folders.append(dict(fr))
            return {"failed_items": failed, "folders": folders}
        finally:
            conn.close()


def make_handler(monitor: ReadOnlyMonitor):
    """Creates HTTP request handler bound to the shared ReadOnlyMonitor."""

    class DashboardHandler(BaseHTTPRequestHandler):
        def log_message(self, format, *args):
            return

        def _send(self, status: int, content_type: str, body: bytes, filename: str = None):
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Cache-Control", "no-store")
            if filename:
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            parsed = urlparse(self.path)
            if parsed.path in ("/", "/index.html"):
                self._send(200, "text/html; charset=utf-8", HTML_TEMPLATE.encode("utf-8"))
                return

            if parsed.path == "/api/overview":
                payload = json.dumps(monitor.build_overview()).encode("utf-8")
                self._send(200, "application/json; charset=utf-8", payload)
                return

            if parsed.path == "/api/mailbox":
                qs = parse_qs(parsed.query)
                ident = (qs.get("id") or [""])[0]
                payload = json.dumps(monitor.get_mailbox_detail(ident)).encode("utf-8")
                self._send(200, "application/json; charset=utf-8", payload)
                return

            if parsed.path == "/api/export/summary.csv":
                ov = monitor.build_overview()
                buf = io.StringIO()
                w = csv.writer(buf)
                w.writerow([
                    "Mailbox", "Status", "Items Migrated", "Exch Server Items", "Remaining Items",
                    "Completed %", "Emails", "Events", "Contacts", "Archive Items",
                    "Data Bytes", "Exch Server Bytes", "Folders", "Errors", "Last Activity",
                    "M365 Primary Items", "M365 Primary Bytes", "M365 Archive Items",
                    "M365 Archive Bytes", "M365 Total Items", "M365 Total Bytes",
                ])
                for m in ov["mailboxes"]:
                    w.writerow([
                        m["display_email"], m["status"], m["items"], m["source_items"], m["remaining_items"],
                        m["completed_pct"], m["emails"], m["events"], m["contacts"], m["archive_items"],
                        m["total_bytes"], m["source_bytes"], m["folders"], m["errors"], m["last_activity"],
                        m["m365_primary_items"], m["m365_primary_bytes"], m["m365_archive_items"],
                        m["m365_archive_bytes"], m["m365_total_items"], m["m365_total_bytes"],
                    ])
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                self._send(200, "text/csv; charset=utf-8", buf.getvalue().encode("utf-8-sig"), f"Migration_Summary_{ts}.csv")
                return

            if parsed.path == "/api/export/errors.csv":
                ov = monitor.build_overview()
                buf = io.StringIO()
                w = csv.writer(buf)
                w.writerow(["Mailbox", "Item Type", "Subject", "Error Message", "Last Attempted", "Source Item ID"])
                for e in ov["recent_errors"]:
                    w.writerow([e["email"], e["item_type"], e["subject"], e["error_message"], e["last_attempted"], e["source_item_id"]])
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                self._send(200, "text/csv; charset=utf-8", buf.getvalue().encode("utf-8-sig"), f"Migration_Errors_{ts}.csv")
                return

            self._send(404, "text/plain; charset=utf-8", b"Not Found")

    return DashboardHandler


def _start_live_inventory_worker(interval_mins: int, target_csv: Path, ous_list: list[str] = None) -> threading.Event:
    """Runs background periodic on-prem inventory refreshes using .env credentials and OU scope."""
    stop_event = threading.Event()

    def _loop():
        from core.inventory_sync import refresh_inventory_csv
        while not stop_event.is_set():
            try:
                res = refresh_inventory_csv(target_path=target_csv, ous=ous_list)
                print(
                    f"[LIVE-INV] Refreshed {res['mailboxes']} mailboxes ({res['total_items']:,} items) "
                    f"via {res['method']} -> {res['path']}"
                )
            except Exception as ex:
                print(f"[LIVE-INV] Background refresh skipped: {ex}")
            if stop_event.wait(max(60, interval_mins * 60)):
                break

    t = threading.Thread(target=_loop, daemon=True, name="live-inventory-sync")
    t.start()
    return stop_event


def _start_live_m365_worker(interval_mins: int, target_json: Path) -> threading.Event:
    """Runs background periodic M365 Primary + Online Archive stats refreshes using .env Graph creds."""
    stop_event = threading.Event()

    def _loop():
        from core.inventory_sync import format_bytes_human, refresh_m365_stats
        while not stop_event.is_set():
            try:
                res = refresh_m365_stats(target_path=target_json)
                print(
                    f"[LIVE-M365] Refreshed {res['mailboxes']} mailboxes "
                    f"(Prim: {res['primary_items']:,} / {format_bytes_human(res['primary_bytes'])}, "
                    f"Arch: {res['archive_items']:,} / {format_bytes_human(res['archive_bytes'])}) -> {res['path']}"
                )
            except Exception as ex:
                print(f"[LIVE-M365] Background refresh skipped: {ex}")
            if stop_event.wait(max(60, interval_mins * 60)):
                break

    t = threading.Thread(target=_loop, daemon=True, name="live-m365-sync")
    t.start()
    return stop_event


def main():
    parser = argparse.ArgumentParser(description="Read-Only Migration Live Web Dashboard")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8080, help="HTTP port (default 8080)")
    parser.add_argument("--db-dir", default=str(DEFAULT_DB_DIR), help="Path to db/mailboxes directory")
    parser.add_argument("--inventory", default="", help="Optional path to AD source inventory CSV")
    try:
        default_live_mins = int(getattr(Config, "DASHBOARD_LIVE_INVENTORY_MINS", 0) or 0)
    except Exception:
        default_live_mins = 0
    try:
        default_m365_mins = int(getattr(Config, "DASHBOARD_LIVE_M365_MINS", 5) or 0)
    except Exception:
        default_m365_mins = 5
    parser.add_argument("--live-inventory", type=int, default=default_live_mins, help="Auto-refresh Exchange OU/allow-list inventory every N minutes using .env (0 = off)")
    parser.add_argument("--live-m365", type=int, default=default_m365_mins, help="Auto-refresh M365 Primary + Archive live sizes/counts every N minutes using .env (0 = off)")
    parser.add_argument("--ou", default="", help="Optional OU override for --live-inventory (defaults to SOURCE_MAILBOX_OUS in .env)")
    args = parser.parse_args()

    inv_path = Path(args.inventory) if args.inventory else None
    stop_live_inv = None
    if args.live_inventory and args.live_inventory > 0:
        from core.inventory_sync import parse_ou_list
        live_csv_target = inv_path or (BASE_DIR / "ad_inventory.csv")
        if inv_path is None:
            inv_path = live_csv_target
        ou_list = parse_ou_list(args.ou) if args.ou else None
        print(f"[*] Live Exchange inventory sync enabled every {args.live_inventory} min -> {live_csv_target}")
        stop_live_inv = _start_live_inventory_worker(args.live_inventory, live_csv_target, ous_list=ou_list)

    stop_live_m365 = None
    if args.live_m365 and args.live_m365 > 0:
        from core.inventory_sync import has_valid_m365_config
        if has_valid_m365_config():
            live_m365_target = BASE_DIR / "m365_live_stats.json"
            print(f"[*] Live M365 Primary + Archive stats sync enabled every {args.live_m365} min -> {live_m365_target}")
            stop_live_m365 = _start_live_m365_worker(args.live_m365, live_m365_target)

    monitor = ReadOnlyMonitor(Path(args.db_dir), inventory_path=inv_path)
    server = ThreadingHTTPServer((args.host, args.port), make_handler(monitor))
    print(f"[*] Read-Only Migration Dashboard running at http://{args.host}:{args.port}")
    print(f"[*] Watching SQLite WAL databases in: {args.db_dir}")
    print("[*] Press Ctrl+C to stop.")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n[*] Dashboard stopped.")
    finally:
        if stop_live_inv is not None:
            stop_live_inv.set()
        if stop_live_m365 is not None:
            stop_live_m365.set()
        server.server_close()


if __name__ == "__main__":
    main()
