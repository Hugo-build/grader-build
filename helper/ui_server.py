"""Lightweight local web UI server for interactively building and exporting grading sheets."""

from __future__ import annotations

from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse
import subprocess
import sys
import webbrowser

from grading_model import (
    GradingConfig,
    build_candidate_sheet_rows,
    build_gradebook_rows,
    compute_layout,
    default_config,
    discover_candidates,
    load_config,
    sanitize_sheet_title,
    save_config,
)
from gsheet_writer import get_service_account_email, save_service_account, sync_to_google_sheet, test_google_connection
from xlsx_writer import export_xlsx


HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Build for graders</title>
<script>
  try {
    if (localStorage.getItem("grading.theme") === "dark") {
      document.documentElement.dataset.theme = "dark";
    }
  } catch { /* Use the default when browser storage is unavailable. */ }
</script>
<style>
  @font-face {
    font-family: Manrope;
    src: url("/fonts/manrope.woff2") format("woff2");
    font-weight: 200 800;
    font-display: swap;
  }
  :root {
    color-scheme: dark;
    --bg: #060e23;
    --card: rgba(13, 26, 52, .93);
    --border: rgba(177, 213, 255, .21);
    --text: #f1f7ff;
    --muted: #bbcae2;
    --primary: #90d8ff;
    --button: var(--soft);
    --button-hover: #b7daff38;
    --success: #66e4c4;
    --danger: #ffadba;
    --soft: rgba(143, 181, 241, .12);
    --inset: rgba(4, 13, 36, .32);
  }
  :root[data-theme="light"] {
    color-scheme: light;
    --bg: #e9f3ff;
    --card: #f5faffda;
    --border: #32547838;
    --text: #102644;
    --muted: #344e6a;
    --primary: #315e90;
    --button: #f7faff9c;
    --button-hover: #ffffffdb;
    --success: #20604e;
    --danger: #982945;
    --soft: #f7faff73;
    --inset: #ffffff61;
  }
  [data-theme="light"] header h1 { color: #244c79; text-shadow: 0 1px 6px #ffffff85; }
  [data-theme="light"] .pill.good { background: #d8eee5db; border-color: #74a69780; }
  [data-theme="light"] .pill.warn { background: #fff0d6e6; border-color: #b8905466; color: #754813; }
  [data-theme="light"] .card {
    border-color: #ffffffce;
    box-shadow: inset 0 1px #fff, 0 12px 36px #1b40791c;
  }
  [data-theme="light"] label { color: var(--text); }
  [data-theme="light"] option { background: white; }
  [data-theme="light"] ::placeholder { color: #546985; }
  [data-theme="light"] button.danger-ghost { border-color: #af28424d; }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font: 14px/1.45 Manrope, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    overflow-wrap: anywhere;
    accent-color: var(--primary);
  }
  /* Keep the glow behind the entire scrolling workspace. */
  .aurora {
    position: fixed;
    inset: 0;
    z-index: -1;
    overflow: hidden;
    pointer-events: none;
    background: radial-gradient(ellipse at 50% 20%, #163e77, transparent 65%), var(--bg);
  }
  [data-theme="light"] .aurora {
    background: radial-gradient(ellipse at 46% 25%, #f3fcff, transparent 62%), #c2dbff;
  }
  [data-theme="light"] .aurora::before,
  [data-theme="light"] .aurora::after { opacity: .72; }
  .aurora::before, .aurora::after {
    content: "";
    position: absolute;
    inset: -22%;
    background:
      radial-gradient(ellipse 55% 43% at 15% 0%, transparent 63%, #1be2c3aa 80%, #0e99ca66 91%, transparent),
      radial-gradient(ellipse 60% 50% at 91% 98%, transparent 54%, #7265ff99 75%, transparent);
    animation: drift 24s ease-in-out infinite alternate;
  }
  .aurora::after {
    background:
      radial-gradient(ellipse 46% 49% at 100% 0%, transparent 52%, #9662ffb3 78%, transparent),
      radial-gradient(ellipse 48% 38% at 6% 95%, transparent 43%, #1685f5aa 75%, transparent);
    animation-duration: 32s;
    animation-direction: alternate-reverse;
  }
  @keyframes drift {
    from { transform: translate(-4%, -4%) rotate(-9deg); }
    to { transform: translate(5%, 6%) rotate(10deg); }
  }
  @media (prefers-reduced-motion: reduce) {
    .aurora::before, .aurora::after { animation: none; }
  }
  header {
    background: var(--card);
    border-bottom: 1px solid var(--border);
    padding: 18px max(24px, calc((100% - 1320px) / 2));
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 12px;
    position: sticky;
    top: 0;
    z-index: 20;
  }
  header h1 {
    display: flex;
    align-items: center;
    gap: 12px;
    margin: 0;
    font-size: 25px;
    letter-spacing: -.7px;
    color: #ADD8E6;
    text-shadow: 0 0 22px #83d9ff44;
  }
  svg { flex: none; color: var(--primary); }
  .theme-toggle {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    padding: 7px 11px;
    border-radius: 999px;
  }
  [data-theme="light"] .to-light, [data-theme="dark"] .to-dark { display: none; }
  .stats-bar { margin-left: auto; display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .pill {
    background: var(--soft);
    border: 1px solid var(--border);
    padding: 5px 11px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 600;
  }
  .pill.good { background: #1fd5a41f; border-color: #54f8cb55; color: var(--success); }
  .pill.warn { background: #ffb85c1f; border-color: #ffb85c55; color: #ffda95; }

  .container {
    max-width: 1368px;
    margin: 0 auto;
    padding: 26px 24px 60px;
    display: grid;
    grid-template-columns: minmax(0, 1fr);
    gap: 18px;
  }
  .grid-2 {
    display: grid;
    grid-template-columns: minmax(0, 1.25fr) minmax(0, 1fr);
    gap: 18px;
    align-items: start;
  }
  .container > *, .grid-2 > * { min-width: 0; }
  @media (max-width: 1024px) {
    .grid-2 { grid-template-columns: minmax(0, 1fr); }
  }
  .card {
    background: linear-gradient(125deg, #b4dbff10, transparent 55%), var(--card);
    border: 1px solid var(--border);
    border-radius: 20px;
    padding: 22px;
    box-shadow: inset 0 1px #ffffff14, 0 12px 36px #000b202e;
  }
  @supports ((backdrop-filter: blur(1px)) or (-webkit-backdrop-filter: blur(1px))) {
    :root[data-theme="light"] { --card: #ffffff63; }
    [data-theme="light"] header { background: #f6faff99; }
    :root { --card: rgba(11, 24, 51, .61); }
    header, .card {
      -webkit-backdrop-filter: blur(22px);
      backdrop-filter: blur(22px);
    }
    header { background: rgba(6, 15, 36, .84); }
  }
  .card-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    margin-bottom: 16px;
    flex-wrap: wrap;
  }
  .card-header h2 {
    display: flex;
    align-items: center;
    gap: 9px;
    margin: 0;
    font-size: 17px;
    letter-spacing: -.25px;
  }
  .muted { color: var(--muted); font-size: 12px; }
  label { display: block; font-size: 12px; font-weight: 600; color: #d4e4fa; margin-bottom: 6px; }
  input, select, textarea, button { min-width: 0; max-width: 100%; font: inherit; }
  input[type="text"], input[type="number"], select, textarea {
    width: 100%;
    padding: 9px 11px;
    border: 1px solid var(--border);
    border-radius: 9px;
    font-size: 13px;
    background: var(--inset);
    color: var(--text);
  }
  option { background: #101f39; }
  ::placeholder { color: #a3b6d0; }
  :focus-visible { outline: 2px solid var(--primary); outline-offset: 2px; }
  button {
    border: 1px solid var(--border);
    border-radius: 9px;
    padding: 9px 14px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    background: var(--button);
    color: var(--text);
    transition: background .15s;
  }
  button:hover:enabled { background: var(--button-hover); }
  button.primary, button.tab-btn.active {
    background: #d5e4f6;
    border-color: #97b3d3;
    color: #24486f;
  }
  button.primary:hover:enabled, button.tab-btn.active:hover:enabled { background: #c1d7ef; }
  button.success { background: #d6ebe3; border-color: #92bbaf; color: #24594b; }
  button.success:hover:enabled { background: #bddfd2; }
  button.danger-ghost { background: transparent; color: var(--danger); border-color: #ffadba55; padding: 6px 9px; font-size: 12px; }
  button.danger-ghost:hover:enabled { background: #ff849426; }
  button.sm { padding: 6px 10px; font-size: 12px; }
  button:disabled { opacity: .5; cursor: not-allowed; }
  a { color: var(--success); }

  .row-flex { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
  .field-grid > * { min-width: 0; }
  .field-grid { display: grid; align-items: end; grid-template-columns: 1.1fr 1fr 1.4fr auto; gap: 10px 16px; }

  .bq-card, .export-panel {
    border: 1px solid var(--border);
    padding: 12px;
    margin-bottom: 10px;
    background: var(--inset);
    border-radius: 13px;
  }
  .export-panel { margin: 0; padding: 16px; align-self: stretch; display: flex; flex-direction: column; }
  .export-panel:last-child .row-flex:last-child { flex: 1; align-items: end; }
  .bq-top {
    flex-wrap: wrap;
    display: flex;
    gap: 8px;
    align-items: center;
    margin-bottom: 8px;
  }
  .bq-badge {
    font-size: 12px;
    font-weight: 700;
    padding: 3px 8px;
    border-radius: 999px;
    background: var(--soft);
    color: var(--primary);
    white-space: nowrap;
  }
  .sq-list {
    display: flex;
    flex-direction: column;
    gap: 6px;
    padding-left: 12px;
    border-left: 2px solid #80d8ff55;
    margin-bottom: 8px;
  }
  .sq-row {
    display: grid;
    grid-template-columns: minmax(0, 140px) minmax(70px, 90px) auto;
    justify-content: start;
    gap: 8px;
    align-items: center;
  }

  .grader-row {
    display: grid;
    grid-template-columns: 32px minmax(0, 260px) auto;
    justify-content: start;
    gap: 8px;
    align-items: center;
    margin-bottom: 6px;
  }
  .grader-idx {
    text-align: center;
    font-size: 12px;
    font-weight: 700;
    color: var(--muted);
  }

  .chips {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin-top: 8px;
    max-height: 150px;
    overflow-y: auto;
    padding: 4px 0;
  }
  .chip {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background: var(--soft);
    border: 1px solid var(--border);
    color: var(--primary);
    border-radius: 999px;
    padding: 3px 9px;
    font-size: 12px;
    font-weight: 600;
  }
  .chip button {
    background: none;
    border: none;
    padding: 0 2px;
    color: var(--primary);
    font-size: 13px;
    line-height: 1;
  }

  .scale-grid {
    display: grid;
    grid-template-columns: repeat(6, 1fr);
    gap: 6px;
  }
  @media (max-width: 640px) {
    .scale-grid { grid-template-columns: repeat(3, 1fr); }
  }
  .scale-box {
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 6px;
    background: var(--inset);
    text-align: center;
  }

  .scale-box input[type="number"] { padding-inline: 2px; }
  .preview-wrap {
    background: white;
    color: #0f172a;
    color-scheme: light;
    overflow-x: auto;
    border: 1px solid var(--border);
    border-radius: 8px;
    max-height: 460px;
  }
  table.sheet {
    border-collapse: collapse;
    font-size: 12px;
    width: max-content;
    min-width: 100%;
  }
  table.sheet td {
    border: 1px solid #cbd5e1;
    padding: 5px 8px;
    white-space: nowrap;
    max-width: 240px;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  table.sheet tr.r1 td { font-weight: 700; background: #e2e8f0; }
  table.sheet tr.r2 td { font-weight: 700; background: #f1f5f9; border-bottom: 2px solid #64748b; }
  table.sheet tr.final-row td { background: #dbeafe; font-weight: 700; }
  table.sheet tr.desc-row td { background: #f8fafc; color: #475569; font-style: italic; }
  table.sheet td.col-a { font-weight: 700; background: #f1f5f9; position: sticky; left: 0; }
  table.sheet td.col-final { background: #fef3c7 !important; font-weight: 700; }
  table.sheet td.formula-cell { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 11px; color: #0f766e; }

  .tab-bar { display: flex; gap: 6px; align-items: center; flex-wrap: wrap; }

  .banner {
    --edge: clamp(10px, 2vw, 24px);
    position: fixed;
    right: var(--edge);
    bottom: calc(var(--edge) + env(safe-area-inset-bottom, 0px));
    z-index: 30;
    max-width: min(420px, 100% - 2 * var(--edge));
    align-items: flex-start;
    gap: 8px;
    padding: 6px 6px 6px 14px;
    border-radius: 14px;
    box-shadow: 0 6px 24px #10264429;
    backdrop-filter: blur(16px);
    font-size: 13px;
    font-weight: 600;
    display: none;
  }
  .banner.show { display: flex; }
  #statusMessage {
    max-height: 30vh;
    overflow: auto;
    padding: 9px 0;
    white-space: pre-wrap;
  }
  .banner button {
    flex: none;
    width: 36px;
    height: 36px;
    padding: 0;
    border: 0;
    background: transparent;
    color: inherit;
    font-size: 20px;
  }
  .banner button:hover:enabled { background: #10264410; }
  .banner button:focus-visible { outline-color: currentColor; }
  .banner.ok { background: #e0f2eaf0; border: 1px solid #a1c9bb; color: #24594b; }
  .banner.err { background: #fce8ecf0; border: 1px solid #deb1ba; color: #802d43; }
  .banner.info { background: #e7effaf0; border: 1px solid #a6bfde; color: #24486f; }

  .drive-guide {
    margin-bottom: 12px;
    font-size: 12px;
    line-height: 1.6;
  }
  .drive-guide summary { cursor: pointer; color: var(--primary); font-weight: 700; }
  .drive-guide ol { margin: 6px 0 0; padding-left: 20px; }
  .drive-guide li + li { margin-top: 6px; }
  .drive-guide a { color: var(--primary); font-weight: 600; }
  .sa-box {
    background: var(--soft);
    border: 1px dashed var(--border);
    border-radius: 6px;
    padding: 8px 10px;
    font-size: 12px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }
  code { font-family: ui-monospace, SFMono-Regular, Menlo, monospace; font-size: 12px; }
  @media (max-width: 1024px) {
    .field-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  }
  @media (max-width: 960px) {
    .stats-bar { order: 1; width: 100%; }
  }
  @media (max-width: 640px) {
    header { padding: 10px 14px; gap: 6px; }
    header h1 { font-size: 21px; }
    .theme-toggle { padding: 7px; margin-left: auto; }
    .theme-toggle span { display: none; }
    .stats-bar { order: 1; margin-left: 0; width: 100%; gap: 4px; }
    .pill { font-size: 11px; padding: 3px 7px; }
    .container { padding: 14px 10px 40px; }
    .card { padding: 14px; border-radius: 16px; }
    .field-grid { grid-template-columns: minmax(0, 1fr); }
    #aggModeSelect { font-size: 12px; padding-inline: 6px; }
    .export-panel, .bq-card { padding: 10px; }
    .bq-top input { flex: 1 1 55%; }
    .sq-list { padding-left: 6px; }
    .grader-row { grid-template-columns: 20px minmax(0, 1fr) auto; }
    .tab-bar { min-width: 0; }
    button { min-height: 36px; }
    .chip button { min-height: 26px; }
  }
</style>
</head>
<body>
<div class="aurora" aria-hidden="true"></div>
<header>
  <h1><svg aria-hidden="true" width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M2 7l10-5 10 5-10 5z M2 12l10 5 10-5 M2 17l10 5 10-5"/></svg>Build for graders</h1>
  <div class="stats-bar" id="statsBar"></div>
  <button type="button" class="theme-toggle" id="themeToggle">
    <svg class="to-dark" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true">
      <path d="M21 13A9 9 0 0 1 11 3a9 9 0 1 0 10 10Z"/>
    </svg>
    <svg class="to-light" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">
      <circle cx="12" cy="12" r="4"/>
      <path d="M12 2v2m0 16v2M2 12h2m16 0h2M5 5l1.5 1.5m11 11L19 19M5 19l1.5-1.5m11-11L19 5"/>
    </svg>
    <span class="to-dark">Dark</span><span class="to-light">Light</span>
  </button>
</header>

<div id="statusBanner" class="banner">
  <div role="status" id="statusMessage"></div>
  <button type="button" aria-label="Dismiss notification" onclick="this.parentElement.classList.remove('show')">&times;</button>
</div>

<div class="container">
  <!-- Top Export / Sync Card -->
  <div class="card">
    <div class="card-header">
      <h2><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M5 3h15v18H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2 M3 17h17 M8 3v14 M12 8h4"/></svg>Workbook Settings &amp; Export / Sync</h2>
      <div class="row-flex">
        <button class="sm" onclick="saveConfigFile()">Save Config JSON</button>
        <button class="sm" onclick="resetTemplate()">Reset to OFF585 Template</button>
      </div>
    </div>
    <div class="field-grid" style="margin-bottom: 12px;">
      <div>
        <label>Workbook Title (used for .xlsx filename)</label>
        <input type="text" id="titleInput" oninput="updateTitle(this.value)" />
      </div>
      <div>
        <label>Summary Sheet Name (Sheet 1)</label>
        <input type="text" id="summaryNameInput" oninput="state.summary_sheet_name = this.value; schedulePreview();" />
      </div>
      <div>
        <label>Row 3 Final Score Calculation (Per Candidate)</label>
        <select id="aggModeSelect" onchange="state.aggregation_mode = this.value; schedulePreview();">
          <option value="max">Max of grader scores (recommended)</option>
          <option value="average">Average of grader scores</option>
          <option value="manual">Manual entry in Row 3</option>
        </select>
      </div>
      <div style="display:flex; align-items:end; padding-bottom: 6px;">
        <label style="display:flex; align-items:center; gap:6px; margin:0; font-weight:600; cursor:pointer;">
          <input type="checkbox" id="prefillZerosCheck" onchange="state.prefill_zeros = this.checked; schedulePreview();" />
          Prefill grading fields with 0
        </label>
      </div>
    </div>

    <div class="grid-2" style="gap: 12px;">
      <div class="export-panel">
        <div class="row-flex" style="justify-content: space-between; margin-bottom: 6px;">
          <strong>Google Sheets Sync</strong>
          <button class="sm" onclick="testGsheet()">Test Connection</button>
        </div>
        <div class="sa-box" style="margin-bottom: 8px;">
          <span>Share target sheet (Editor) with: <code id="saEmail">Checking credentials.json...</code></span>
          <button class="sm" onclick="copySaEmail()">Copy Email</button>
        </div>
        <div class="row-flex" style="margin-bottom:8px">
          <button class="sm" id="uploadKey" onclick="document.getElementById('keyPicker').click()">Upload credentials</button>
          <input type="file" id="keyPicker" accept=".json,application/json" hidden onchange="uploadCredentials(this)" />
          <span class="muted">Google service account JSON key · stored locally</span>
        </div>
        <details class="drive-guide">
          <summary>How to set up Google Drive and credentials.json</summary>
          <ol>
            <li><strong>If an email appears above, skip to step 3.</strong> Otherwise, select or create a project in Google Cloud,
              enable the <a href="https://console.cloud.google.com/apis/library/sheets.googleapis.com" target="_blank" rel="noopener noreferrer">Google Sheets API</a>
              and create a <a href="https://console.cloud.google.com/iam-admin/serviceaccounts" target="_blank" rel="noopener noreferrer">service account</a> in that project.</li>
            <li>Open the service account and choose <strong>Keys → Add key → Create new key → JSON</strong>.
              Click <strong>Upload credentials</strong> above and select the downloaded JSON key.
              Keep the key private. Never upload it to Drive or commit it to source control.</li>
            <li>Click <strong>Copy Email</strong> above. In <a href="https://drive.google.com/" target="_blank" rel="noopener noreferrer">Google Drive</a>,
              create a blank Google Sheet or open the target sheet. Click <strong>Share</strong>, paste the email,
              choose <strong>Editor</strong> and click <strong>Send</strong> or <strong>Share</strong>.</li>
            <li>Paste the sheet URL below and click <strong>Test Connection</strong>. Check the sheet name and the overwrite option
              before clicking <strong>Sync to Google Sheets</strong>.</li>
          </ol>
        </details>
        <label for="gsheetUrlInput">Target Google Sheet URL or Spreadsheet ID</label>
        <input type="text" id="gsheetUrlInput" placeholder="https://docs.google.com/spreadsheets/d/..." oninput="state.google_sheet_url = this.value;" />
        <div class="row-flex" style="margin-top: 8px; justify-content: space-between;">
          <label style="display:flex; align-items:center; gap:6px; margin:0; font-weight:500;">
            <input type="checkbox" id="overwriteCheck" checked /> Overwrite existing candidate tabs
          </label>
          <button class="primary" id="syncBtn" onclick="syncGsheet()">Sync to Google Sheets</button>
        </div>
      </div>

      <div class="export-panel">
        <div class="row-flex" style="justify-content: space-between; margin-bottom: 6px;">
          <strong>Local Excel (.xlsx) Export</strong>
          <span class="muted">Includes formulas + bar chart</span>
        </div>
        <label>Output File Path (relative to workspace root or absolute)</label>
        <input type="text" id="xlsxPathInput" />
        <div class="row-flex" style="margin-top: 10px; justify-content: space-between;">
          <span id="downloadLinkWrap" class="muted">Ready to export</span>
          <button class="success" id="exportBtn" onclick="exportXlsx()">Export .xlsx</button>
        </div>
      </div>
    </div>
  </div>

  <!-- Main Editors -->
  <div class="grid-2">
    <!-- Big Questions & Sub-Questions -->
    <div class="card">
      <div class="card-header">
        <div>
          <h2><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M9 6h12M9 12h12M9 18h12M3 5h2v2H3zM3 11h2v2H3zM3 17h2v2H3z"/></svg>Big Questions &amp; Sub-Questions (Columns)</h2>
          <span class="muted">Marks roll up automatically into each Big Question and Total</span>
        </div>
        <button class="primary sm" onclick="addBigQuestion()">+ Add Big Question</button>
      </div>
      <div id="questionsContainer"></div>
    </div>

    <!-- Graders, Candidates, Grade Scale -->
    <div style="display: flex; flex-direction: column; gap: 18px;">
      <div class="card">
        <div class="card-header">
          <div>
            <h2><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M2 21v-2a6 6 0 0 1 6-6h2a6 6 0 0 1 6 6v2 M13 6a4 4 0 1 1-8 0 4 4 0 1 1 8 0 M17 3q6 3 0 7 M18 14q4 1 4 6"/></svg>Graders (Rows on Each Candidate Tab)</h2>
            <span class="muted">Each grader gets a Score row + Description row below Row 3 (Final)</span>
          </div>
          <button class="primary sm" onclick="addGrader()">+ Add Grader</button>
        </div>
        <div id="gradersContainer"></div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <h2><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M2 4h20v16H2z M10 10a2 2 0 1 1-4 0 2 2 0 1 1 4 0 M5 16q3-5 6 0 M14 10h5 M14 14h4"/></svg>Candidates (Summary Rows &amp; Individual Tabs)</h2>
            <span class="muted">Scanning replaces the list with PDF filenames, excluding subfolders and the .pdf extension.</span>
          </div>
        </div>
        <div class="row-flex">
          <button class="sm" id="chooseFolder" onclick="chooseFolder()">Choose folder &amp; scan</button>
          <input type="file" id="papersPicker" webkitdirectory multiple hidden onchange="scanSelectedFolder(this)" />
          <span class="muted" id="scanSource">Only filenames are used. PDFs stay on your device.</span>
        </div>
        <label for="papersPath" style="margin-top:12px">Folder path for repeat scans</label>
        <div class="row-flex">
          <input type="text" id="papersPath" style="flex:1" placeholder="../papers" aria-describedby="papersHint"
            oninput="state.papers_dir = this.value.trim() || serverMeta.papers_dir"
            onkeydown="if(event.key==='Enter'){scanPapers();}" />
          <button class="sm" id="scanPathBtn" onclick="scanPapers()">Scan path</button>
        </div>
        <div class="muted" id="papersHint" style="margin:5px 0 12px">Choose a folder or enter a path relative to <code>helper/</code>. Click Save Config JSON to keep it.</div>
        <label for="newCandInput">Add student numbers manually</label>
        <div class="row-flex">
          <input type="text" id="newCandInput" placeholder="Add candidate ID(s), e.g. 5163 or 5163, 5164" style="flex:1; max-width:360px;" onkeydown="if(event.key==='Enter'){addCandidates();}" />
          <button class="primary sm" onclick="addCandidates()">+ Add</button>
        </div>
        <div class="chips" id="candidatesContainer"></div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <h2><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M3 20V12h4v8z M10 20V8h4v12z M17 20V3h4v17z"/></svg>Grade Scale Thresholds</h2>
            <span class="muted">Strict greater-than cutoffs (same as 2025FALL: A &gt; 89, ..., F fallback)</span>
          </div>
        </div>
        <div class="scale-grid" id="scaleContainer"></div>
      </div>
    </div>
  </div>

  <!-- Live Sheet Preview -->
  <div class="card">
    <div class="card-header">
      <div class="tab-bar">
        <h2 style="margin-right: 8px;"><svg aria-hidden="true" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M3 4h18v16H3z M3 9h18 M3 14h18 M10 9v11"/></svg>Live Sheet Preview</h2>
        <button class="tab-btn active sm" id="tabGradebook" onclick="setPreviewTab('gradebook')">GradeBook (Summary)</button>
        <button class="tab-btn sm" id="tabCandidate" onclick="setPreviewTab('candidate')">Candidate Tab</button>
        <select id="previewCandSelect" style="width: auto; padding: 4px 8px; font-size: 12px;" onchange="refreshPreview()"></select>
      </div>
      <div class="row-flex">
        <label style="display:flex; align-items:center; gap:6px; margin:0; font-weight:500;">
          <input type="checkbox" id="showFormulasCheck" checked onchange="renderPreviewTable()" /> Show raw formulas
        </label>
      </div>
    </div>
    <div class="preview-wrap" id="previewWrap"></div>
  </div>
</div>

<script>
const themeToggle = document.getElementById("themeToggle");
const root = document.documentElement;
function updateThemeLabel() {
  const target = root.dataset.theme === "light" ? "dark" : "light";
  themeToggle.title = "Switch to " + target + " mode";
  themeToggle.setAttribute("aria-label", themeToggle.title);
}
updateThemeLabel();
themeToggle.addEventListener("click", () => {
  root.dataset.theme = root.dataset.theme === "light" ? "dark" : "light";
  updateThemeLabel();
  try {
    localStorage.setItem("grading.theme", root.dataset.theme);
  } catch { /* The switch still works for this page. */ }
});

let state = null;
let serverMeta = {};
let previewData = null;
let activeTab = "gradebook";
let previewTimer = null;

function showBanner(msg, type = "info") {
  const message = document.getElementById("statusMessage");
  document.getElementById("statusBanner").className = "banner show " + type;
  message.textContent = msg;
  message.scrollTop = 0;
}

async function api(path, method = "GET", body = null) {
  const opts = { method, headers: { "Content-Type": "application/json" } };
  if (body !== null) opts.body = JSON.stringify(body);
  const resp = await fetch(path, opts);
  const data = await resp.json();
  if (!resp.ok || data.error) {
    throw new Error(data.error || "Request failed (" + resp.status + ")");
  }
  return data;
}

function fmtMarks(v) {
  const n = Number(v) || 0;
  return Number.isInteger(n) ? String(n) : String(Number(n.toFixed(4)));
}

function nextSubLabel(subs) {
  const letters = "abcdefghijklmnopqrstuvwxyz";
  if (subs.length < letters.length) return letters[subs.length] + ")";
  return "q" + (subs.length + 1) + ")";
}

function renderStats() {
  const totalMarks = state.big_questions.reduce((acc, bq) => acc + bq.sub_questions.reduce((s, sq) => s + (Number(sq.marks) || 0), 0), 0);
  const totalSubs = state.big_questions.reduce((acc, bq) => acc + bq.sub_questions.length, 0);
  const markClass = Math.abs(totalMarks - 100) < 1e-6 ? "good" : "warn";
  document.getElementById("statsBar").innerHTML = `
    <span class="pill ${markClass}">Total: ${fmtMarks(totalMarks)} mks</span>
    <span class="pill">${state.big_questions.length} Big Qs</span>
    <span class="pill">${totalSubs} Sub Qs</span>
    <span class="pill">${state.graders.length} Grader${state.graders.length === 1 ? "" : "s"}</span>
    <span class="pill">${state.candidates.length} Candidates</span>
  `;
}

function updateTitle(title) {
  const path = document.getElementById("xlsxPathInput");
  if (path.value === state.title + ".xlsx") path.value = title + ".xlsx";
  state.title = title;
  schedulePreview();
}

function renderAll() {
  document.getElementById("papersPath").value = state.papers_dir || serverMeta.papers_dir;
  document.getElementById("scanSource").textContent = "Only filenames are used. PDFs stay on your device.";
  document.getElementById("titleInput").value = state.title || "";
  document.getElementById("summaryNameInput").value = state.summary_sheet_name || "GradeBook";
  document.getElementById("aggModeSelect").value = state.aggregation_mode || "max";
  document.getElementById("prefillZerosCheck").checked = state.prefill_zeros !== false;
  document.getElementById("gsheetUrlInput").value = state.google_sheet_url || "";
  if (!document.getElementById("xlsxPathInput").value) {
    document.getElementById("xlsxPathInput").value = state.title + ".xlsx";
  }
  renderQuestions();
  renderGraders();
  renderCandidates();
  renderScale();
  renderStats();
  schedulePreview();
}

function renderQuestions() {
  const wrap = document.getElementById("questionsContainer");
  wrap.innerHTML = "";
  state.big_questions.forEach((bq, bi) => {
    const bqMarks = bq.sub_questions.reduce((s, sq) => s + (Number(sq.marks) || 0), 0);
    const card = document.createElement("div");
    card.className = "bq-card";
    card.innerHTML = `
      <div class="bq-top">
        <input type="text" value="${escapeHtml(bq.name)}" style="max-width:160px; font-weight:700;"
          onchange="state.big_questions[${bi}].name = this.value; renderStats(); schedulePreview();" />
        <span class="bq-badge">${fmtMarks(bqMarks)} mks</span>
        <div style="flex:1"></div>
        <button class="sm" title="Move up" onclick="moveBq(${bi}, -1)" ${bi === 0 ? "disabled" : ""}>&uarr;</button>
        <button class="sm" title="Move down" onclick="moveBq(${bi}, 1)" ${bi === state.big_questions.length - 1 ? "disabled" : ""}>&darr;</button>
        <button class="danger-ghost" onclick="removeBq(${bi})">Remove</button>
      </div>
      <div class="sq-list" id="sq-list-${bi}"></div>
      <button class="sm" onclick="addSubQuestion(${bi})">+ Add Sub-Question</button>
    `;
    wrap.appendChild(card);

    const sqList = card.querySelector(`#sq-list-${bi}`);
    bq.sub_questions.forEach((sq, si) => {
      const row = document.createElement("div");
      row.className = "sq-row";
      row.innerHTML = `
        <input type="text" value="${escapeHtml(sq.label)}" placeholder="e.g. a)"
          oninput="state.big_questions[${bi}].sub_questions[${si}].label = this.value; schedulePreview();" />
        <input type="number" step="0.5" min="0" value="${sq.marks}" placeholder="Marks"
          oninput="state.big_questions[${bi}].sub_questions[${si}].marks = parseFloat(this.value) || 0; renderStats(); updateBqBadge(${bi}); schedulePreview();" />
        <button class="danger-ghost" onclick="removeSubQuestion(${bi}, ${si})">&times;</button>
      `;
      sqList.appendChild(row);
    });
  });
}

function updateBqBadge(bi) {
  const cards = document.querySelectorAll(".bq-card");
  if (!cards[bi]) return;
  const bqMarks = state.big_questions[bi].sub_questions.reduce((s, sq) => s + (Number(sq.marks) || 0), 0);
  cards[bi].querySelector(".bq-badge").textContent = fmtMarks(bqMarks) + " mks";
}

function addBigQuestion() {
  const nextNum = state.big_questions.length + 1;
  state.big_questions.push({ name: "P" + nextNum, sub_questions: [{ label: "a)", marks: 10 }] });
  renderQuestions();
  renderStats();
  schedulePreview();
}

function removeBq(bi) {
  if (state.big_questions.length <= 1) {
    showBanner("At least one big question is required.", "err");
    return;
  }
  state.big_questions.splice(bi, 1);
  renderQuestions();
  renderStats();
  schedulePreview();
}

function moveBq(bi, delta) {
  const target = bi + delta;
  if (target < 0 || target >= state.big_questions.length) return;
  const tmp = state.big_questions[bi];
  state.big_questions[bi] = state.big_questions[target];
  state.big_questions[target] = tmp;
  renderQuestions();
  schedulePreview();
}

function addSubQuestion(bi) {
  const subs = state.big_questions[bi].sub_questions;
  subs.push({ label: nextSubLabel(subs), marks: 5 });
  renderQuestions();
  renderStats();
  schedulePreview();
}

function removeSubQuestion(bi, si) {
  if (state.big_questions[bi].sub_questions.length <= 1) {
    showBanner("Each big question needs at least one sub-question.", "err");
    return;
  }
  state.big_questions[bi].sub_questions.splice(si, 1);
  renderQuestions();
  renderStats();
  schedulePreview();
}

function renderGraders() {
  const wrap = document.getElementById("gradersContainer");
  wrap.innerHTML = "";
  state.graders.forEach((g, gi) => {
    const row = document.createElement("div");
    row.className = "grader-row";
    row.innerHTML = `
      <span class="grader-idx">#${gi + 1}</span>
      <input type="text" value="${escapeHtml(g)}"
        oninput="state.graders[${gi}] = this.value; schedulePreview();" />
      <button class="danger-ghost" onclick="removeGrader(${gi})">Remove</button>
    `;
    wrap.appendChild(row);
  });
}

function addGrader() {
  state.graders.push("Grader " + (state.graders.length + 1));
  renderGraders();
  renderStats();
  schedulePreview();
}

function removeGrader(gi) {
  if (state.graders.length <= 1) {
    showBanner("At least one grader is required.", "err");
    return;
  }
  state.graders.splice(gi, 1);
  renderGraders();
  renderStats();
  schedulePreview();
}

let candidateRevision = 0;
function renderCandidates() {
  candidateRevision++;
  const wrap = document.getElementById("candidatesContainer");
  wrap.innerHTML = "";
  state.candidates.forEach((c, ci) => {
    const chip = document.createElement("span");
    chip.className = "chip";
    chip.innerHTML = `${escapeHtml(c)} <button title="Remove" onclick="removeCandidate(${ci})">&times;</button>`;
    wrap.appendChild(chip);
  });

  const sel = document.getElementById("previewCandSelect");
  const prev = sel.value;
  sel.innerHTML = state.candidates.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
  if (state.candidates.includes(prev)) sel.value = prev;
}

function addCandidates() {
  const inp = document.getElementById("newCandInput");
  const raw = inp.value.trim();
  if (!raw) return;
  const parts = raw.split(/[\s,;]+/).map(s => s.trim()).filter(Boolean);
  let added = 0;
  for (const p of parts) {
    if (!state.candidates.includes(p)) {
      state.candidates.push(p);
      added++;
    }
  }
  inp.value = "";
  renderCandidates();
  renderStats();
  schedulePreview();
  if (added > 0) showBanner(`Added ${added} candidate(s).`, "ok");
}

function removeCandidate(ci) {
  state.candidates.splice(ci, 1);
  renderCandidates();
  renderStats();
  schedulePreview();
}

function applyPaperScan(candidates, folder) {
  if (!candidates.length) {
    showBanner("No PDFs found directly in " + folder + ". Candidate list unchanged.", "err");
    return;
  }
  state.candidates = candidates;
  document.getElementById("scanSource").textContent = "Last scan: " + folder;
  renderCandidates();
  renderStats();
  schedulePreview();
  showBanner(`Loaded ${candidates.length} student IDs from ${folder}.`, "ok");
}

async function chooseFolder() {
  const btn = document.getElementById("chooseFolder");
  const field = document.getElementById("papersPath");
  const previous = field.value;
  const revision = candidateRevision;
  btn.disabled = true;
  try {
    const res = await api("/api/choose-folder", "POST", { papers_dir: previous });
    if (res.browser_picker) {
      btn.onclick = () => document.getElementById("papersPicker").click();
      document.getElementById("papersPicker").click();
    } else if (res.papers_dir && revision === candidateRevision && field.value === previous) {
      field.value = state.papers_dir = res.papers_dir;
      applyPaperScan(res.candidates, res.papers_dir);
    }
  } catch (e) {
    showBanner(e.message, "err");
  } finally {
    btn.disabled = false;
  }
}

function scanSelectedFolder(input) {
  const files = Array.from(input.files);
  input.value = "";
  if (!files.length) return;
  const folder = files[0].webkitRelativePath.split("/")[0];
  // Browser-only selection hides parent directories.
  document.getElementById("papersPath").value = state.papers_dir = folder;
  document.getElementById("papersHint").textContent =
    "Browser selection shows only the folder name. Enter the full path before saving or rescanning.";
  const ids = files
    .filter(file => file.webkitRelativePath.split("/").length === 2 && /\.pdf$/i.test(file.name))
    .map(file => file.name.slice(0, -4).trim())
    .filter(Boolean);
  const order = new Intl.Collator("en", {numeric: true, sensitivity: "base"});
  applyPaperScan([...new Set(ids)].sort(order.compare), folder);
}

async function scanPapers() {
  const path = document.getElementById("papersPath").value.trim();
  if (!path) {
    showBanner("Enter a folder path or choose a folder.", "err");
    return;
  }
  const btn = document.getElementById("scanPathBtn");
  if (btn.disabled) return;
  btn.disabled = true;
  const revision = candidateRevision;
  try {
    const res = await api("/api/discover-candidates", "POST", { papers_dir: path });
    if (revision === candidateRevision && state.papers_dir === path) {
      applyPaperScan(res.candidates, res.papers_dir);
    }
  } catch (e) {
    showBanner(e.message, "err");
  } finally {
    btn.disabled = false;
  }
}

function renderScale() {
  const wrap = document.getElementById("scaleContainer");
  wrap.innerHTML = "";
  state.grade_scale.forEach((gt, idx) => {
    const isLast = idx === state.grade_scale.length - 1;
    const box = document.createElement("div");
    box.className = "scale-box";
    box.innerHTML = `
      <div style="font-weight:700; margin-bottom:4px;">${escapeHtml(gt.level)}</div>
      ${isLast
        ? `<div class="muted" style="padding:7px 0;">&le; rest</div>`
        : `<input type="number" step="1" value="${gt.min_exclusive ?? ""}" style="text-align:center;"
            oninput="state.grade_scale[${idx}].min_exclusive = parseFloat(this.value); schedulePreview();" />`
      }
    `;
    wrap.appendChild(box);
  });
}

function setPreviewTab(tab) {
  activeTab = tab;
  document.getElementById("tabGradebook").classList.toggle("active", tab === "gradebook");
  document.getElementById("tabCandidate").classList.toggle("active", tab === "candidate");
  renderPreviewTable();
}

function schedulePreview() {
  clearTimeout(previewTimer);
  previewTimer = setTimeout(refreshPreview, 180);
}

async function refreshPreview() {
  try {
    const cand = document.getElementById("previewCandSelect").value || state.candidates[0] || "5102";
    previewData = await api("/api/preview", "POST", { config: state, candidate: cand });
    renderPreviewTable();
  } catch (e) {
    document.getElementById("previewWrap").innerHTML = `<div style="padding:14px; color:#991b1b;">${escapeHtml(e.message)}</div>`;
  }
}

function renderPreviewTable() {
  const wrap = document.getElementById("previewWrap");
  if (!previewData) return;
  const rows = activeTab === "gradebook" ? previewData.gradebook_rows : previewData.candidate_rows;
  const finalColIdx = previewData.final_col - 1;
  const showFormulas = document.getElementById("showFormulasCheck").checked;
  const descRows = new Set(previewData.grader_desc_rows || []);

  let html = '<table class="sheet">';
  rows.forEach((r, ri) => {
    const rowNum = ri + 1;
    let trClass = "";
    if (rowNum === 1) trClass = "r1";
    else if (rowNum === 2) trClass = "r2";
    else if (activeTab === "candidate" && rowNum === 3) trClass = "final-row";
    else if (activeTab === "candidate" && descRows.has(rowNum)) trClass = "desc-row";

    html += `<tr class="${trClass}">`;
    r.forEach((val, ci) => {
      const s = val === null || val === undefined ? "" : String(val);
      const isFormula = s.startsWith("=");
      let display = s;
      if (isFormula && !showFormulas) {
        if (s.startsWith("=INDIRECT") || /^='(?:[^']|'')+'!/.test(s)) display = "[linked score]";
        else if (s.startsWith("=MAX(") || s.includes(",MAX(")) display = "[max graders]";
        else if (s.startsWith("=IFERROR(AVERAGE")) display = "[avg graders]";
        else if (s.startsWith("=SUM")) display = "[sum]";
        else if (s.startsWith("=COUNTIF")) display = "[count]";
        else if (s.startsWith("=IF(")) display = "[grade]";
      }
      const cls = [];
      if (ci === 0) cls.push("col-a");
      if (ci === finalColIdx) cls.push("col-final");
      if (isFormula && showFormulas) cls.push("formula-cell");
      html += `<td class="${cls.join(" ")}" title="${escapeHtml(s)}">${escapeHtml(display)}</td>`;
    });
    html += "</tr>";
  });
  html += "</table>";
  wrap.innerHTML = html;
}

async function saveConfigFile() {
  try {
    const res = await api("/api/save-config", "POST", { config: state });
    showBanner("Saved config to " + res.path, "ok");
  } catch (e) {
    showBanner(e.message, "err");
  }
}

async function resetTemplate() {
  try {
    const res = await api("/api/default-config", "GET");
    state = res.config;
    document.getElementById("xlsxPathInput").value = state.title + ".xlsx";
    renderAll();
    showBanner("Reset to default OFF585 template.", "info");
  } catch (e) {
    showBanner(e.message, "err");
  }
}

async function exportXlsx() {
  const btn = document.getElementById("exportBtn");
  btn.disabled = true;
  try {
    const outPath = document.getElementById("xlsxPathInput").value.trim() || (state.title + ".xlsx");
    const res = await api("/api/export-xlsx", "POST", { config: state, output_path: outPath });
    showBanner(`Exported Excel workbook to:\n${res.output_path} (${res.sheet_count} tabs)`, "ok");
    document.getElementById("downloadLinkWrap").innerHTML =
      `<a href="/api/download-xlsx?path=${encodeURIComponent(res.output_path)}" style="font-weight:600;">Download ${escapeHtml(res.filename)}</a>`;
  } catch (e) {
    showBanner(e.message, "err");
  } finally {
    btn.disabled = false;
  }
}

async function testGsheet() {
  try {
    const url = document.getElementById("gsheetUrlInput").value.trim();
    const res = await api("/api/test-gsheet", "POST", { spreadsheet_url: url });
    const msg = res.spreadsheet_title
      ? `Connected! Spreadsheet: "${res.spreadsheet_title}" (${res.existing_tabs.length} existing tabs).`
      : `Service account credentials valid (${res.service_account_email}). Paste a Google Sheet URL to test sheet access.`;
    showBanner(msg, "ok");
  } catch (e) {
    showBanner(e.message, "err");
  }
}

async function syncGsheet() {
  const url = document.getElementById("gsheetUrlInput").value.trim();
  if (!url) {
    showBanner("Please paste a target Google Sheet URL or ID first.", "err");
    return;
  }
  const btn = document.getElementById("syncBtn");
  btn.disabled = true;
  showBanner("Syncing GradeBook and candidate tabs to Google Sheets...", "info");
  try {
    state.google_sheet_url = url;
    const overwrite = document.getElementById("overwriteCheck").checked;
    const res = await api("/api/sync-gsheet", "POST", {
      config: state,
      spreadsheet_url: url,
      overwrite_existing: overwrite,
    });
    const skipped = res.skipped_sheets.length ? `\nSkipped existing tabs: ${res.skipped_sheets.join(", ")}` : "";
    showBanner(
      `Synced "${res.spreadsheet_title}" successfully!\nWritten tabs (${res.sheets_written.length}): ${res.sheets_written.join(", ")}${skipped}`,
      "ok"
    );
  } catch (e) {
    showBanner(e.message, "err");
  } finally {
    btn.disabled = false;
  }
}

async function uploadCredentials(input) {
  const file = input.files[0];
  input.value = "";
  if (!file) return;
  if (file.size > 65536) return showBanner("Choose a JSON key up to 64 KB.", "err");
  if (serverMeta.credentials_found && !confirm("Replace the existing local Google Sheets credentials?")) return;
  const btn = document.getElementById("uploadKey");
  btn.disabled = true;
  try {
    const info = JSON.parse(await file.text());
    const res = await api("/api/credentials", "POST", info);
    serverMeta.credentials_found = true;
    serverMeta.service_account_email = res.service_account_email;
    document.getElementById("saEmail").textContent = res.service_account_email;
    showBanner("Credentials saved. Share the sheet with the displayed email, then test the connection.", "ok");
  } catch (e) {
    showBanner(e instanceof SyntaxError ? "Choose a valid JSON key." : e.message, "err");
  } finally {
    btn.disabled = false;
  }
}

function copySaEmail() {
  const email = serverMeta.service_account_email;
  if (!email) return;
  navigator.clipboard.writeText(email).then(() => showBanner("Copied service account email: " + email, "ok"));
}

function escapeHtml(s) {
  return String(s ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

async function init() {
  try {
    const data = await api("/api/state", "GET");
    state = data.config;
    serverMeta = data;
    document.getElementById("saEmail").textContent = data.service_account_email || "credentials.json not found";
    document.getElementById("xlsxPathInput").value = data.default_xlsx_path;
    renderAll();
  } catch (e) {
    showBanner("Failed to load initial state: " + e.message, "err");
  }
}

init();
</script>
</body>
</html>
"""


class GradingUIContext:
    def __init__(
        self,
        helper_dir: Path,
        workspace_dir: Path,
        config_path: Path,
        credentials_path: Path,
        papers_dir: Path,
    ) -> None:
        self.helper_dir = helper_dir
        self.workspace_dir = workspace_dir
        self.config_path = config_path
        self.credentials_path = credentials_path
        self.papers_dir = papers_dir

    def load_initial_config(self) -> GradingConfig:
        if self.config_path.exists():
            return load_config(self.config_path)
        return default_config(self.papers_dir)

    def resolve_output_path(self, raw_path: str) -> Path:
        p = Path(raw_path.strip())
        if not p.is_absolute():
            p = (self.workspace_dir / p).resolve()
        if p.suffix.lower() != ".xlsx":
            p = p.with_suffix(".xlsx")
        return p


def make_handler(ctx: GradingUIContext):
    class Handler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            # Keep terminal output quiet unless debugging
            pass

        def _send_json(self, payload: dict[str, Any], status: int = HTTPStatus.OK) -> None:
            raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

        def _read_json(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length) if length > 0 else b"{}"
            return json.loads(raw.decode("utf-8"))

        def do_GET(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            if parsed.path == "/":
                raw = HTML_PAGE.encode("utf-8")
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
                return

            if parsed.path == "/fonts/manrope.woff2":
                font = Path(__file__).parent / "fonts" / "manrope.woff2"
                if not font.is_file():
                    self.send_error(HTTPStatus.NOT_FOUND)
                    return
                raw = font.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header("Content-Type", "font/woff2")
                self.send_header("Content-Length", str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
                return

            if parsed.path == "/api/state":
                cfg = ctx.load_initial_config()
                sa_email = get_service_account_email(ctx.credentials_path)
                self._send_json(
                    {
                        "config": cfg.to_dict(),
                        "service_account_email": sa_email,
                        "credentials_found": ctx.credentials_path.exists(),
                        "config_path": str(ctx.config_path),
                        "papers_dir": str(ctx.papers_dir),
                        "default_xlsx_path": f"{cfg.title}.xlsx",
                    }
                )
                return

            if parsed.path == "/api/default-config":
                cfg = default_config(ctx.papers_dir)
                self._send_json({"config": cfg.to_dict()})
                return

            if parsed.path == "/api/download-xlsx":
                qs = parse_qs(parsed.query)
                req_path = qs.get("path", [""])[0]
                if not req_path:
                    self._send_json({"error": "Missing path parameter."}, HTTPStatus.BAD_REQUEST)
                    return
                target = Path(req_path).resolve()
                if not target.exists() or target.suffix.lower() != ".xlsx":
                    self._send_json({"error": "File not found."}, HTTPStatus.NOT_FOUND)
                    return
                data = target.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header(
                    "Content-Type",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                self.send_header("Content-Disposition", f'attachment; filename="{target.name}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
                return

            self._send_json({"error": f"Unknown route: {parsed.path}"}, HTTPStatus.NOT_FOUND)

        def do_POST(self) -> None:  # noqa: N802
            parsed = urlparse(self.path)
            try:
                if parsed.path in ("/api/credentials", "/api/choose-folder"):
                    host = self.headers.get("Host", "")
                    origin = self.headers.get("Origin")
                    local = (self.client_address[0] == "127.0.0.1"
                             and host.split(":")[0] in ("localhost", "127.0.0.1")
                             and origin in (None, f"http://{host}"))
                    if not local or self.headers.get_content_type() != "application/json":
                        if parsed.path == "/api/choose-folder":
                            self._send_json({"browser_picker": True})
                        else:
                            self._send_json({"error": "Upload credentials from localhost."}, HTTPStatus.FORBIDDEN)
                        return
                    if int(self.headers.get("Content-Length", "0")) > 65536:
                        raise ValueError("Request exceeds 64 KB.")
                body = self._read_json()

                if parsed.path == "/api/credentials":
                    if not isinstance(body, dict):
                        raise ValueError("Choose a Google service account JSON key.")
                    email = save_service_account(ctx.credentials_path, body)
                    self._send_json({"service_account_email": email})
                    return

                if parsed.path == "/api/choose-folder":
                    start = ctx.helper_dir / Path(body.get("papers_dir") or ctx.papers_dir).expanduser()
                    if not start.is_dir():
                        start = ctx.workspace_dir
                    try:
                        result = subprocess.run(
                            [sys.executable, str(Path(__file__).with_name("folder_picker.py")), str(start)],
                            capture_output=True, check=True, text=True,
                        )
                        selected = json.loads(result.stdout)
                    except (OSError, subprocess.CalledProcessError, json.JSONDecodeError):
                        self._send_json({"browser_picker": True})
                        return
                    if not selected:
                        self._send_json({})
                        return
                    self._send_json({"papers_dir": selected, "candidates": discover_candidates(selected)})
                    return

                if parsed.path == "/api/discover-candidates":
                    p_dir = Path(body.get("papers_dir") or ctx.papers_dir).expanduser()
                    if not p_dir.is_absolute():
                        p_dir = (ctx.helper_dir / p_dir).resolve()
                    if not p_dir.is_dir():
                        raise ValueError(f"Folder not found: {p_dir}. Check the path or choose a folder.")
                    cands = discover_candidates(p_dir)
                    self._send_json({"candidates": cands, "papers_dir": str(p_dir)})
                    return

                if parsed.path == "/api/preview":
                    cfg = GradingConfig.from_dict(body.get("config", {}))
                    layout = compute_layout(cfg)
                    cand = sanitize_sheet_title(body.get("candidate") or cfg.candidates[0])
                    gb_rows = build_gradebook_rows(cfg, layout)
                    cand_rows = build_candidate_sheet_rows(cfg, cand, layout)
                    self._send_json(
                        {
                            "gradebook_rows": gb_rows,
                            "candidate_rows": cand_rows,
                            "final_col": layout.final_col,
                            "grader_score_rows": layout.grader_score_rows,
                            "grader_desc_rows": layout.grader_desc_rows,
                        }
                    )
                    return

                if parsed.path == "/api/save-config":
                    cfg = GradingConfig.from_dict(body.get("config", {}))
                    errors = cfg.validate()
                    if errors:
                        self._send_json({"error": "\n".join(errors)}, HTTPStatus.BAD_REQUEST)
                        return
                    saved = save_config(cfg, ctx.config_path)
                    self._send_json({"path": str(saved)})
                    return

                if parsed.path == "/api/export-xlsx":
                    cfg = GradingConfig.from_dict(body.get("config", {}))
                    raw_out = body.get("output_path") or f"{cfg.title}.xlsx"
                    out_path = ctx.resolve_output_path(raw_out)
                    saved = export_xlsx(cfg, out_path)
                    save_config(cfg, ctx.config_path)
                    self._send_json(
                        {
                            "output_path": str(saved),
                            "filename": saved.name,
                            "sheet_count": 1 + len(cfg.candidates),
                        }
                    )
                    return

                if parsed.path == "/api/test-gsheet":
                    url = body.get("spreadsheet_url", "")
                    res = test_google_connection(ctx.credentials_path, url)
                    self._send_json(res)
                    return

                if parsed.path == "/api/sync-gsheet":
                    cfg = GradingConfig.from_dict(body.get("config", {}))
                    url = body.get("spreadsheet_url") or cfg.google_sheet_url
                    overwrite = bool(body.get("overwrite_existing", True))
                    cfg.google_sheet_url = url
                    res = sync_to_google_sheet(
                        config=cfg,
                        spreadsheet_url=url,
                        credentials_path=ctx.credentials_path,
                        overwrite_existing=overwrite,
                    )
                    save_config(cfg, ctx.config_path)
                    self._send_json(res)
                    return

                self._send_json({"error": f"Unknown route: {parsed.path}"}, HTTPStatus.NOT_FOUND)
            except Exception as exc:
                self._send_json({"error": str(exc)}, HTTPStatus.BAD_REQUEST)

    return Handler


def create_server(
    host: str = "127.0.0.1",
    port: int = 8585,
    helper_dir: Path | None = None,
    config_path: Path | None = None,
    credentials_path: Path | None = None,
    papers_dir: Path | None = None,
) -> ThreadingHTTPServer:
    h_dir = (helper_dir or Path(__file__).resolve().parent).resolve()
    ws_dir = h_dir.parent
    ctx = GradingUIContext(
        helper_dir=h_dir,
        workspace_dir=ws_dir,
        config_path=config_path or (h_dir / "grading_config.json"),
        credentials_path=credentials_path or (h_dir / "credentials.json"),
        papers_dir=papers_dir or (ws_dir / "papers"),
    )
    return ThreadingHTTPServer((host, port), make_handler(ctx))


def run_ui_server(
    host: str = "127.0.0.1",
    port: int = 8585,
    open_browser: bool = True,
    config_path: Path | None = None,
    credentials_path: Path | None = None,
    papers_dir: Path | None = None,
) -> None:
    server = create_server(
        host=host,
        port=port,
        config_path=config_path,
        credentials_path=credentials_path,
        papers_dir=papers_dir,
    )
    url = f"http://{host}:{port}"
    print(f"Interactive Grading Sheet Builder running at {url}")
    print("Press Ctrl+C to stop.")
    if open_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down UI server.")
    finally:
        server.server_close()
