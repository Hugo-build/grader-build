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

### 1. Start the web app

From `helper/`, run the following command after setup.

```bash
uv run python createSheets.py
```

The app opens [http://127.0.0.1:8585](http://127.0.0.1:8585) in your browser. If you used pip, run `python createSheets.py` in your activated virtual environment.

To open the browser yourself or change the port, use this command and adjust `8585` as needed.

```bash
uv run python createSheets.py ui --port 8585 --no-browser
```

### 2. Set up questions and marks

1. Keep the generated workbook title or enter your own. The summary sheet defaults to `GradeBook`.
2. In **Big Questions & Sub-Questions**, edit the existing questions or click **+ Add Big Question**. Use **+ Add Sub-Question** for each part and enter its marks. For example, four parts worth 2.5 marks each give P1 a total of 10 marks.
3. Check the exam total and adjust **Grade Scale Thresholds** to match your grading scheme.

### 3. Add graders and choose how to combine scores

In **Graders**, type over the default names. Click **+ Add Grader** for each additional grader or **Remove** to delete one. Each grader gets a score row and a description row on every candidate tab.

![Graders panel with two editable names and controls to add or remove graders](assets/add_grader.png)

Under **Row 3 Final Score Calculation**, choose how to determine each sub-question’s final mark. **Max** takes the highest grader score, **Average** takes the mean, and **Manual entry** lets you enter the final mark in row 3 of the generated workbook.

### 4. Add candidates

Each candidate ID creates one summary row and one individual tab. **Scanning replaces the current list**, so scan first and make manual changes afterward.

- **Scan PDFs** by clicking **Choose folder & scan** and selecting the folder containing the papers. A file named `5102.pdf` adds candidate `5102`. The scan skips subfolders.
- **Repeat a scan** by checking **Folder path for repeat scans** and clicking **Scan path**. Paths such as `../papers` are relative to `helper/`. If the browser supplies only a folder name, enter the full path before saving.
- **Add candidates manually** by entering one ID or a comma-separated list such as `5163, 5164` and clicking **+ Add**. Click **×** beside an ID to remove it.

![Candidates panel showing the scan path, manual entry field and candidate IDs](assets/add_candidate.png)

### 5. Preview and save the setup

In **Live Sheet Preview**, select **GradeBook (Summary)** to check the candidate list and marks. Enable **Show raw formulas** to trace a score to its source. For example, `='5102'!B3` reads the first final mark from candidate 5102’s tab.

![GradeBook preview showing formulas that link each candidate to row 3 of their tab](assets/sheet_view.png)

Select **Candidate Tab** and choose an ID from the dropdown to check the grader rows. Click **Save Config JSON** to save the setup and scan path in `helper/grading_config.json`.

### 6. Generate the workbook

Choose either output below or use both with the same configuration.

#### Export to Excel

In **Local Excel (.xlsx) Export**, keep the generated filename or enter a new **Output File Path**. Relative paths start at the project root. Click **Export .xlsx**, then open the saved file or use the **Download** link.

![Excel export panel with a generated filename and the Export .xlsx button](assets/output_xlsx.png)

#### Sync to Google Sheets

1. Create a blank Google Sheet in Google Drive.
2. In **Google Sheets Sync**, click **Upload credentials** and select your Google service account JSON key. The app validates it and stores it locally in `helper/credentials.json` by default. If you need a key, expand **How to set up Google Drive and credentials.json**.
3. Click **Copy Email** and share the Google Sheet with that address as **Editor**.
4. Paste the sheet URL or spreadsheet ID into the target field. Click **Test Connection** and verify the sheet name.
5. Review **Overwrite existing candidate tabs** before clicking **Sync to Google Sheets**.

> **Overwrite is checked by default.** It clears scores and feedback on matching candidate tabs. Uncheck it to preserve those tabs. Every sync rebuilds the summary sheet, even when overwrite is off.

![Google Sheets Sync before credentials are uploaded, with the target field and overwrite option visible](assets/output_googleSheet.png)

### 7. Enter grades in the workbook

Open a candidate’s tab in Excel or Google Sheets. Enter each grader’s marks in their score row and feedback in the description row below it. If you chose manual scoring, fill in row 3 as well. Return to `GradeBook` to check the candidate’s total and letter grade.

## Command-line usage

Run these commands from `helper/`.

### Generate a workbook without the web app

Save a starter config or export directly from `grading_config.json`:
```bash
# Write starter grading_config.json from ../papers/*.pdf
uv run python createSheets.py init-config

# Export local .xlsx
uv run python createSheets.py generate --config grading_config.json --xlsx ../OFF585_GradingSheet_2026.xlsx

# Sync to a Google Sheet
uv run python createSheets.py generate --config grading_config.json --gsheet-url "https://docs.google.com/spreadsheets/d/<ID>/edit"
```

### Read Google Sheets locally

From `helper/`, copy `.env.example` to `.env` if you don't already have one.
Set `GOOGLE_SHEET_URL` for `test_readGoogleSheet.py` and `GRADEBOOK_URL` for
`test_readGradebook.py`. Exported environment variables take precedence.
Keep `.env` and the service account key `credentials.json` in `helper/` and out of Git.

Each script prints worksheet contents to the terminal. Run only the one you need.

```bash
uv run python test_readGoogleSheet.py
uv run python test_readGradebook.py
```
