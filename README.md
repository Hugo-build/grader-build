# OFF585 Interactive Grading Sheet Helper

Interactive grading workbook builder that creates a linked `GradeBook` summary sheet and per-candidate multi-grader sheets, supporting both **Google Sheets** (via `gspread`) and local **Excel (`.xlsx`)** export with formulas and a grade distribution bar chart.

## Features
- **Interactive Browser UI (`http://127.0.0.1:8585`)**:
  - Add, rename, reorder, and delete **Big Questions** and **Sub-Questions** with automatic mark roll-ups.
  - Add, rename, and remove **Graders** (each grader gets a dedicated Score row and Description row on every candidate tab).
  - Auto-discover candidate numbers from `../papers/*.pdf` (or add/remove manually).
  - Customize the **Grade Scale** thresholds (`A`–`F`).
  - Live spreadsheet preview of both `GradeBook` and any individual candidate tab (with raw formula view).
  - Save/load `grading_config.json`, export `.xlsx`, and sync directly to Google Sheets.
- **Spreadsheet Structure**:
  - **Sheet 1 (`GradeBook`)**: Links every candidate's sub-question score directly to Row 3 of their tab via `='5102'!B3` (compatible with Excel, Google Sheets, and Apple Numbers), computes `FINAL = SUM(...)`, letter `Grade`, `Class Index`, `COUNTIF` mark distribution, and a `Mark Distribution vs. Grade Level` bar chart.
  - **Candidate Tabs** (e.g., `5102`–`5162`): Row 3 holds the aggregated/final score (`=MAX(B4,B6,...)` by default, or `AVERAGE` / manual entry), followed by two rows per grader (`<Grader>` score row prefilled with `0` by default + `<Grader> - Description` comment row).

## Setup

Using `uv` (recommended):
```bash
cd helper
uv sync
```

Or with `pip`:
```bash
cd helper
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Usage

### 1. Launch Interactive Web UI (Recommended)
```bash
cd helper
uv run python createSheets.py
```
This starts the local UI at `http://127.0.0.1:8585` and opens your browser.

To run without auto-opening a browser or on another port:
```bash
uv run python createSheets.py ui --port 8585 --no-browser
```

New workbooks use a local timestamp and one random letter or digit, for example `GradingSheet_20261218_153012_K.xlsx`. A saved custom title is retained.

In **Candidates**, click **Choose folder & scan** to fill in the folder path and load IDs from PDF filenames. Click **Save Config JSON** to keep the path for future scans. If the local Tk folder dialog is unavailable, the browser supplies only the folder name. Enter its full path before saving.

### 2. Share Target Google Sheet with Service Account
1. Create a blank Google Sheet in Google Drive.
2. In **Google Sheets Sync**, click **Upload credentials** and select your Google service account JSON key. The local UI validates and saves it to `helper/credentials.json` by default. Copy the displayed email.
3. Share the Google Sheet with that email as **Editor**.
4. Paste the Google Sheet URL into the UI and click **Sync to Google Sheets**.

### 3. Headless CLI Generation
Save a starter config or export directly from `grading_config.json`:
```bash
# Write starter grading_config.json from ../papers/*.pdf
uv run python createSheets.py init-config

# Export local .xlsx
uv run python createSheets.py generate --config grading_config.json --xlsx ../OFF585_GradingSheet_2026.xlsx

# Sync to a Google Sheet
uv run python createSheets.py generate --config grading_config.json --gsheet-url "https://docs.google.com/spreadsheets/d/<ID>/edit"
```

### 4. Read Google Sheets locally

From `helper/`, copy `.env.example` to `.env` if you don't already have one.
Set `GOOGLE_SHEET_URL` for `test_readGoogleSheet.py` and `GRADEBOOK_URL` for
`test_readGradebook.py`. Exported environment variables take precedence.
Keep `.env` and the service account key `credentials.json` in `helper/` and out of Git.

Each script prints worksheet contents to the terminal. Run only the one you need.

```bash
uv run python test_readGoogleSheet.py
uv run python test_readGradebook.py
```
