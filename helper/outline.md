
The googleSheet is visited by the program.

The format of each sheet may look like:
	concept1	concept2	concept3
Innovation	5	5	5
Maturity of technology	5	5	5
Existence of practice	5	5	5
Structural stability	5	5	5
Power shortage	5	5	5
Mooring adequacy	5	5	5
Risk of co-collapse	5	5	5

The program is to visit that table and get the table of each sheet.

## Goal
Fetch every sheet (worksheet) in a Google Spreadsheet and read tables in the format shown above for downstream analysis/export.

## Assumptions
- First row contains column headers (concept names)
- First column contains row headers (criteria names)
- Cells are numeric scores; blanks are treated as nulls

## Deliverables
- Reusable function to read all sheets and return a structured object
- Optional CSV and JSON exports per sheet

## Implementation plan (Python + Google Sheets API)
- Prerequisites:
  - Create a Google Cloud project and enable Google Sheets API
  - Create a Service Account and download credentials JSON
  - Share the target spreadsheet with the Service Account email
- Dependencies: install `gspread` and `google-auth`
- Credentials handling: use `GOOGLE_APPLICATION_CREDENTIALS` or load JSON path explicitly
- Connect:
  - Open by spreadsheet ID
  - Enumerate worksheets
- For each worksheet:
  - Read all values as a 2D array
  - Parse structure:
    - `columns` = first row (excluding A1)
    - `rows` = first column (excluding A1)
    - `values` = inner matrix (rows x columns) coerced to numbers when possible, otherwise null
- Output per sheet an object with `title`, `columns`, `rows`, `values`
- Aggregate all sheets under one top-level result

## Data shape (returned object)
```json
{
  "spreadsheetId": "<id>",
  "sheets": [
    {
      "title": "<sheetTitle>",
      "columns": ["concept1", "concept2", "concept3"],
      "rows": [
        "Innovation",
        "Maturity of technology",
        "Existence of practice",
        "Structural stability",
        "Power shortage",
        "Mooring adequacy",
        "Risk of co-collapse"
      ],
      "values": [
        [5, 5, 5],
        [5, 5, 5],
        [5, 5, 5],
        [5, 5, 5],
        [5, 5, 5],
        [5, 5, 5],
        [5, 5, 5]
      ]
    }
  ]
}
```

## Edge cases and handling
- Extra header rows: allow configurable header offset (default 0)
- Non-numeric cells: coerce to `null` and log a warning
- Duplicate row/column headers: keep first occurrence and suffix duplicates (e.g., `name (2)`)
- Empty sheets or 1x1 sheets: skip with info message

## Testing
- Unit test the parser with synthetic 2D arrays covering edge cases
- Integration test against a small public test spreadsheet

## Optional exports
- CSV per sheet: write `rows x columns` matrix with headers
- JSON per sheet and one aggregated JSON for all sheets