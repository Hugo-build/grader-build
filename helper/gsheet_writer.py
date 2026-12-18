"""Sync a GradingConfig to a Google Spreadsheet using batched gspread / Sheets API calls."""

from __future__ import annotations

import json
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Any

from google.oauth2.service_account import Credentials
import gspread

from grading_model import (
    GradingConfig,
    SheetLayout,
    build_candidate_sheet_rows,
    build_gradebook_rows,
    compute_layout,
    sanitize_sheet_title,
)


SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

BIG_Q_HEX = [
    ("DCE6F1", "EDF2F8"),
    ("E2EFDA", "F1F7ED"),
    ("FFF2CC", "FFF9E6"),
    ("FCE4D6", "FDF1EA"),
    ("E4DFEC", "F2EFF6"),
    ("D9E1F2", "ECF0F9"),
]


def _hex_to_rgb(hex_color: str) -> dict[str, float]:
    h = hex_color.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255.0,
        "green": int(h[2:4], 16) / 255.0,
        "blue": int(h[4:6], 16) / 255.0,
    }


def _grid_range(sheet_id: int, start_row: int, end_row: int, start_col: int, end_col: int) -> dict[str, Any]:
    """0-based start inclusive, end exclusive GridRange."""
    return {
        "sheetId": sheet_id,
        "startRowIndex": start_row,
        "endRowIndex": end_row,
        "startColumnIndex": start_col,
        "endColumnIndex": end_col,
    }


def _repeat_cell(
    sheet_id: int,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
    *,
    bg_hex: str | None = None,
    bold: bool | None = None,
    h_align: str | None = None,
    v_align: str | None = None,
    wrap: str | None = None,
) -> dict[str, Any]:
    cell_format: dict[str, Any] = {}
    fields: list[str] = []
    if bg_hex is not None:
        cell_format["backgroundColor"] = _hex_to_rgb(bg_hex)
        fields.append("userEnteredFormat.backgroundColor")
    if bold is not None:
        cell_format["textFormat"] = {"bold": bold}
        fields.append("userEnteredFormat.textFormat.bold")
    if h_align is not None:
        cell_format["horizontalAlignment"] = h_align
        fields.append("userEnteredFormat.horizontalAlignment")
    if v_align is not None:
        cell_format["verticalAlignment"] = v_align
        fields.append("userEnteredFormat.verticalAlignment")
    if wrap is not None:
        cell_format["wrapStrategy"] = wrap
        fields.append("userEnteredFormat.wrapStrategy")
    return {
        "repeatCell": {
            "range": _grid_range(sheet_id, start_row, end_row, start_col, end_col),
            "cell": {"userEnteredFormat": cell_format},
            "fields": ",".join(fields),
        }
    }


def _col_width_req(sheet_id: int, start_col: int, end_col: int, px: int) -> dict[str, Any]:
    return {
        "updateDimensionProperties": {
            "range": {
                "sheetId": sheet_id,
                "dimension": "COLUMNS",
                "startIndex": start_col,
                "endIndex": end_col,
            },
            "properties": {"pixelSize": px},
            "fields": "pixelSize",
        }
    }


def _row_height_req(sheet_id: int, start_row: int, end_row: int, px: int) -> dict[str, Any]:
    return {
        "updateDimensionProperties": {
            "range": {
                "sheetId": sheet_id,
                "dimension": "ROWS",
                "startIndex": start_row,
                "endIndex": end_row,
            },
            "properties": {"pixelSize": px},
            "fields": "pixelSize",
        }
    }


def _cell_data(val: Any) -> dict[str, Any]:
    """Convert a Python cell value to a locale-independent Sheets API CellData dict."""
    if val is None or val == "":
        return {}
    if isinstance(val, bool):
        return {"userEnteredValue": {"boolValue": val}}
    if isinstance(val, (int, float)):
        return {"userEnteredValue": {"numberValue": float(val)}}
    text = str(val)
    if text.startswith("="):
        return {"userEnteredValue": {"formulaValue": text}}
    return {"userEnteredValue": {"stringValue": text}}


def _update_cells_req(sheet_id: int, rows: list[list[Any]]) -> dict[str, Any]:
    """Build an UpdateCellsRequest that writes values & canonical formulas regardless of sheet locale."""
    return {
        "updateCells": {
            "start": {"sheetId": sheet_id, "rowIndex": 0, "columnIndex": 0},
            "rows": [{"values": [_cell_data(v) for v in row]} for row in rows],
            "fields": "userEnteredValue",
        }
    }


def _borders_req(sheet_id: int, start_row: int, end_row: int, start_col: int, end_col: int) -> dict[str, Any]:
    border = {"style": "SOLID", "color": _hex_to_rgb("CBD5E1")}
    return {
        "updateBorders": {
            "range": _grid_range(sheet_id, start_row, end_row, start_col, end_col),
            "top": border,
            "bottom": border,
            "left": border,
            "right": border,
            "innerHorizontal": border,
            "innerVertical": border,
        }
    }


def save_service_account(path: Path, info: dict[str, Any]) -> str:
    """Validate locally before atomically replacing the private key file."""
    email = info.get("client_email")
    if (info.get("type") != "service_account"
            or not isinstance(email, str) or "@" not in email
            or info.get("token_uri") != "https://oauth2.googleapis.com/token"):
        raise ValueError("Choose a Google service account JSON key.")
    try:
        Credentials.from_service_account_info(info, scopes=SCOPES)
    except Exception:
        raise ValueError("Invalid service account key. Check the downloaded JSON file.") from None

    tmp = NamedTemporaryFile(mode="w", dir=path.parent, delete=False)
    temp_path = Path(tmp.name)
    try:
        with tmp:
            json.dump(info, tmp)
        temp_path.replace(path)
    finally:
        temp_path.unlink(missing_ok=True)
    return email


def get_service_account_email(credentials_path: str | Path) -> str | None:
    """Return the service account client_email from credentials.json, or None if unavailable."""
    path = Path(credentials_path)
    if not path.exists():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data.get("client_email")
    except Exception:
        return None


def _open_spreadsheet(gc: gspread.Client, url_or_id: str) -> gspread.Spreadsheet:
    target = url_or_id.strip()
    if not target:
        raise ValueError("Google Sheet URL or Spreadsheet ID is required.")
    if target.startswith("http://") or target.startswith("https://"):
        return gc.open_by_url(target)
    return gc.open_by_key(target)


def _header_format_requests(sheet_id: int, layout: SheetLayout, total_cols: int) -> list[dict[str, Any]]:
    reqs: list[dict[str, Any]] = [
        # Freeze first 2 header rows and column A
        {
            "updateSheetProperties": {
                "properties": {
                    "sheetId": sheet_id,
                    "gridProperties": {"frozenRowCount": 2, "frozenColumnCount": 1},
                },
                "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount",
            }
        },
        _row_height_req(sheet_id, 0, 1, 28),
        _row_height_req(sheet_id, 1, 2, 38),
        # Col A header
        _repeat_cell(sheet_id, 0, 2, 0, 1, bg_hex="E2E8F0", bold=True, h_align="CENTER", v_align="MIDDLE", wrap="WRAP"),
    ]

    for idx, span in enumerate(layout.big_q_spans):
        top_hex, sub_hex = BIG_Q_HEX[idx % len(BIG_Q_HEX)]
        reqs.append(
            _repeat_cell(
                sheet_id,
                0,
                1,
                span.start_col - 1,
                span.end_col,
                bg_hex=top_hex,
                bold=True,
                h_align="LEFT",
                v_align="MIDDLE",
                wrap="WRAP",
            )
        )
        reqs.append(
            _repeat_cell(
                sheet_id,
                1,
                2,
                span.start_col - 1,
                span.end_col,
                bg_hex=sub_hex,
                bold=True,
                h_align="CENTER",
                v_align="MIDDLE",
                wrap="WRAP",
            )
        )

    # FINAL header
    reqs.append(
        _repeat_cell(
            sheet_id,
            0,
            2,
            layout.final_col - 1,
            layout.final_col,
            bg_hex="FEF3C7",
            bold=True,
            h_align="CENTER",
            v_align="MIDDLE",
            wrap="WRAP",
        )
    )

    if total_cols > layout.final_col:
        # Grade + Class Index headers
        reqs.append(
            _repeat_cell(
                sheet_id,
                1,
                2,
                layout.grade_col - 1,
                layout.class_idx_col,
                bg_hex="E2E8F0",
                bold=True,
                h_align="CENTER",
                v_align="MIDDLE",
                wrap="WRAP",
            )
        )
        # Scale & Distribution headers
        reqs.append(
            _repeat_cell(
                sheet_id,
                1,
                2,
                layout.scale_col - 1,
                layout.dist_level_col,
                bg_hex="E2E8F0",
                bold=True,
                h_align="CENTER",
                v_align="MIDDLE",
                wrap="WRAP",
            )
        )

    return reqs


def _gradebook_format_requests(sheet_id: int, layout: SheetLayout, num_rows: int) -> list[dict[str, Any]]:
    reqs = _header_format_requests(sheet_id, layout, layout.gradebook_cols)
    cand_end = layout.last_candidate_row

    # Candidate table body styling
    reqs.append(
        _repeat_cell(sheet_id, 2, cand_end, 0, 1, bg_hex="F1F5F9", bold=True, h_align="CENTER", v_align="MIDDLE")
    )
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            cand_end,
            layout.sub_q_start_col - 1,
            layout.sub_q_end_col,
            bold=False,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            cand_end,
            layout.final_col - 1,
            layout.final_col,
            bg_hex="FEF3C7",
            bold=True,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            cand_end,
            layout.grade_col - 1,
            layout.class_idx_col,
            bold=True,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )
    reqs.append(_borders_req(sheet_id, 0, cand_end, 0, layout.class_idx_col))

    # Grade Scale & Distribution block
    scale_end = layout.grade_scale_end_row
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            scale_end,
            layout.scale_col - 1,
            layout.dist_level_col,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )
    reqs.append(_borders_req(sheet_id, 1, scale_end, layout.scale_col - 1, layout.dist_level_col))

    # Column widths
    reqs.append(_col_width_req(sheet_id, 0, 1, 130))
    reqs.append(_col_width_req(sheet_id, layout.sub_q_start_col - 1, layout.sub_q_end_col, 105))
    reqs.append(_col_width_req(sheet_id, layout.final_col - 1, layout.final_col, 105))
    reqs.append(_col_width_req(sheet_id, layout.grade_col - 1, layout.class_idx_col, 85))
    reqs.append(_col_width_req(sheet_id, layout.spacer_col - 1, layout.spacer_col, 32))
    reqs.append(_col_width_req(sheet_id, layout.scale_col - 1, layout.dist_level_col, 105))

    # Grade Distribution Bar Chart
    reqs.append(
        {
            "addChart": {
                "chart": {
                    "spec": {
                        "title": "Mark Distribution vs. Grade Level",
                        "basicChart": {
                            "chartType": "COLUMN",
                            "legendPosition": "NO_LEGEND",
                            "axis": [
                                {"position": "BOTTOM_AXIS", "title": "Grade Level"},
                                {"position": "LEFT_AXIS", "title": "Mark Distribution"},
                            ],
                            "domains": [
                                {
                                    "domain": {
                                        "sourceRange": {
                                            "sources": [
                                                _grid_range(
                                                    sheet_id,
                                                    layout.grade_scale_start_row - 1,
                                                    layout.grade_scale_end_row,
                                                    layout.dist_level_col - 1,
                                                    layout.dist_level_col,
                                                )
                                            ]
                                        }
                                    }
                                }
                            ],
                            "series": [
                                {
                                    "series": {
                                        "sourceRange": {
                                            "sources": [
                                                _grid_range(
                                                    sheet_id,
                                                    layout.grade_scale_start_row - 1,
                                                    layout.grade_scale_end_row,
                                                    layout.dist_col - 1,
                                                    layout.dist_col,
                                                )
                                            ]
                                        }
                                    },
                                    "targetAxis": "LEFT_AXIS",
                                }
                            ],
                        },
                    },
                    "position": {
                        "overlayPosition": {
                            "anchorCell": {
                                "sheetId": sheet_id,
                                "rowIndex": layout.grade_scale_end_row + 1,
                                "columnIndex": layout.scale_col - 1,
                            },
                            "widthPixels": 520,
                            "heightPixels": 320,
                        }
                    },
                }
            }
        }
    )

    return reqs


def _candidate_format_requests(sheet_id: int, layout: SheetLayout, num_rows: int) -> list[dict[str, Any]]:
    reqs = _header_format_requests(sheet_id, layout, layout.candidate_tab_cols)

    # Row 3: Final / Aggregated row
    reqs.append(_row_height_req(sheet_id, 2, 3, 30))
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            3,
            0,
            layout.final_col - 1,
            bg_hex="DBEAFE",
            bold=True,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )
    reqs.append(
        _repeat_cell(sheet_id, 2, 3, 0, 1, bg_hex="DBEAFE", bold=True, h_align="LEFT", v_align="MIDDLE")
    )
    reqs.append(
        _repeat_cell(
            sheet_id,
            2,
            3,
            layout.final_col - 1,
            layout.final_col,
            bg_hex="FEF3C7",
            bold=True,
            h_align="CENTER",
            v_align="MIDDLE",
        )
    )

    # Grader rows
    for r_score in layout.grader_score_rows:
        r0 = r_score - 1
        reqs.append(_row_height_req(sheet_id, r0, r0 + 1, 28))
        reqs.append(_repeat_cell(sheet_id, r0, r0 + 1, 0, 1, bg_hex="F1F5F9", bold=True, h_align="LEFT", v_align="MIDDLE"))
        reqs.append(
            _repeat_cell(
                sheet_id,
                r0,
                r0 + 1,
                layout.sub_q_start_col - 1,
                layout.sub_q_end_col,
                bold=False,
                h_align="CENTER",
                v_align="MIDDLE",
            )
        )
        reqs.append(
            _repeat_cell(
                sheet_id,
                r0,
                r0 + 1,
                layout.final_col - 1,
                layout.final_col,
                bg_hex="FEF3C7",
                bold=True,
                h_align="CENTER",
                v_align="MIDDLE",
            )
        )

    for r_desc in layout.grader_desc_rows:
        r0 = r_desc - 1
        reqs.append(_row_height_req(sheet_id, r0, r0 + 1, 80))
        reqs.append(
            _repeat_cell(
                sheet_id,
                r0,
                r0 + 1,
                0,
                layout.candidate_tab_cols,
                bg_hex="F8FAFC",
                bold=False,
                h_align="LEFT",
                v_align="TOP",
                wrap="WRAP",
            )
        )
        reqs.append(
            _repeat_cell(sheet_id, r0, r0 + 1, 0, 1, bg_hex="F8FAFC", bold=True, h_align="LEFT", v_align="TOP", wrap="WRAP")
        )

    reqs.append(_borders_req(sheet_id, 0, num_rows, 0, layout.candidate_tab_cols))

    # Column widths
    reqs.append(_col_width_req(sheet_id, 0, 1, 180))
    reqs.append(_col_width_req(sheet_id, layout.sub_q_start_col - 1, layout.sub_q_end_col, 140))
    reqs.append(_col_width_req(sheet_id, layout.final_col - 1, layout.final_col, 105))

    return reqs


def test_google_connection(credentials_path: str | Path, spreadsheet_url: str | None = None) -> dict[str, Any]:
    """Verify service account credentials and optionally test opening a spreadsheet."""
    cred_path = Path(credentials_path)
    if not cred_path.exists():
        raise FileNotFoundError(f"Credentials file not found: {cred_path}")

    email = get_service_account_email(cred_path)
    creds = Credentials.from_service_account_file(str(cred_path), scopes=SCOPES)
    gc = gspread.authorize(creds)

    result: dict[str, Any] = {"service_account_email": email, "authenticated": True}
    if spreadsheet_url and spreadsheet_url.strip():
        try:
            ss = _open_spreadsheet(gc, spreadsheet_url)
            result["spreadsheet_title"] = ss.title
            result["existing_tabs"] = [ws.title for ws in ss.worksheets()]
        except gspread.exceptions.APIError as exc:
            if "403" in str(exc):
                raise PermissionError(
                    f"Service account does not have access to this spreadsheet. "
                    f"Please share the spreadsheet (Editor access) with: {email}"
                ) from exc
            raise
    return result


def sync_to_google_sheet(
    config: GradingConfig,
    spreadsheet_url: str,
    credentials_path: str | Path,
    overwrite_existing: bool = True,
) -> dict[str, Any]:
    """Create or update GradeBook and per-candidate tabs in a target Google Spreadsheet."""
    layout = compute_layout(config)
    cred_path = Path(credentials_path)
    if not cred_path.exists():
        raise FileNotFoundError(f"Credentials file not found at {cred_path}")

    service_email = get_service_account_email(cred_path)
    creds = Credentials.from_service_account_file(str(cred_path), scopes=SCOPES)
    gc = gspread.authorize(creds)

    try:
        spreadsheet = _open_spreadsheet(gc, spreadsheet_url)
    except gspread.exceptions.APIError as exc:
        if "403" in str(exc):
            raise PermissionError(
                f"Permission denied (403). Share the Google Sheet with Editor access to: {service_email}"
            ) from exc
        raise

    summary_title = sanitize_sheet_title(config.summary_sheet_name)
    candidate_titles = [sanitize_sheet_title(c) for c in config.candidates]

    meta = spreadsheet.fetch_sheet_metadata(params={"fields": "sheets(properties,charts.chartId)"})
    existing_by_title: dict[str, dict[str, Any]] = {}
    for sh in meta.get("sheets", []):
        props = sh["properties"]
        existing_by_title[props["title"]] = sh

    gradebook_rows = build_gradebook_rows(config, layout)
    gb_rows_needed = max(len(gradebook_rows) + 15, 30)
    gb_cols_needed = max(layout.gradebook_cols + 2, 12)

    cand_rows_count = 3 + 2 * len(config.graders)
    cand_rows_needed = max(cand_rows_count + 5, 15)
    cand_cols_needed = max(layout.candidate_tab_cols + 2, 8)

    # Step 1: Ensure summary sheet & candidate sheets exist (batched)
    structural_reqs: list[dict[str, Any]] = []
    sheets_to_write: list[str] = [summary_title]
    skipped_sheets: list[str] = []

    if summary_title not in existing_by_title:
        # If this is a brand-new blank sheet with only "Sheet1", rename it to summary_title
        if len(existing_by_title) == 1 and "Sheet1" in existing_by_title:
            s1_id = existing_by_title["Sheet1"]["properties"]["sheetId"]
            structural_reqs.append(
                {
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": s1_id,
                            "title": summary_title,
                            "index": 0,
                            "gridProperties": {"rowCount": gb_rows_needed, "columnCount": gb_cols_needed},
                        },
                        "fields": "title,index,gridProperties.rowCount,gridProperties.columnCount",
                    }
                }
            )
        else:
            structural_reqs.append(
                {
                    "addSheet": {
                        "properties": {
                            "title": summary_title,
                            "index": 0,
                            "gridProperties": {"rowCount": gb_rows_needed, "columnCount": gb_cols_needed},
                        }
                    }
                }
            )
    else:
        gb_meta = existing_by_title[summary_title]
        gb_id = gb_meta["properties"]["sheetId"]
        structural_reqs.append(
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": gb_id,
                        "index": 0,
                        "gridProperties": {"rowCount": gb_rows_needed, "columnCount": gb_cols_needed},
                    },
                    "fields": "index,gridProperties.rowCount,gridProperties.columnCount",
                }
            }
        )
        # Clear existing values & remove old charts on GradeBook before re-creating
        structural_reqs.append({"updateCells": {"range": {"sheetId": gb_id}, "fields": "userEnteredValue,userEnteredFormat"}})
        for chart in gb_meta.get("charts", []):
            structural_reqs.append({"deleteEmbeddedObject": {"objectId": chart["chartId"]}})

    for idx, cand_title in enumerate(candidate_titles, start=1):
        if cand_title in existing_by_title:
            if not overwrite_existing:
                skipped_sheets.append(cand_title)
                continue
            cid = existing_by_title[cand_title]["properties"]["sheetId"]
            structural_reqs.append(
                {
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": cid,
                            "index": idx,
                            "gridProperties": {"rowCount": cand_rows_needed, "columnCount": cand_cols_needed},
                        },
                        "fields": "index,gridProperties.rowCount,gridProperties.columnCount",
                    }
                }
            )
            structural_reqs.append({"updateCells": {"range": {"sheetId": cid}, "fields": "userEnteredValue,userEnteredFormat"}})
            sheets_to_write.append(cand_title)
        else:
            structural_reqs.append(
                {
                    "addSheet": {
                        "properties": {
                            "title": cand_title,
                            "index": idx,
                            "gridProperties": {"rowCount": cand_rows_needed, "columnCount": cand_cols_needed},
                        }
                    }
                }
            )
            sheets_to_write.append(cand_title)

    if structural_reqs:
        spreadsheet.batch_update({"requests": structural_reqs})

    # Re-fetch updated sheet IDs
    updated_meta = spreadsheet.fetch_sheet_metadata(params={"fields": "sheets.properties"})
    sheet_id_map = {sh["properties"]["title"]: sh["properties"]["sheetId"] for sh in updated_meta.get("sheets", [])}

    # Step 2: Write all values & canonical formulas in one batched updateCells call (locale-safe)
    cell_reqs: list[dict[str, Any]] = [
        _update_cells_req(sheet_id_map[summary_title], gradebook_rows)
    ]
    for cand_title in candidate_titles:
        if cand_title in skipped_sheets:
            continue
        c_rows = build_candidate_sheet_rows(config, cand_title, layout)
        cell_reqs.append(_update_cells_req(sheet_id_map[cand_title], c_rows))

    if cell_reqs:
        spreadsheet.batch_update({"requests": cell_reqs})

    # Step 3: Apply styling, column widths, row heights, freeze panes, and GradeBook chart in one batch
    format_reqs: list[dict[str, Any]] = []
    format_reqs.extend(_gradebook_format_requests(sheet_id_map[summary_title], layout, len(gradebook_rows)))
    for cand_title in candidate_titles:
        if cand_title in skipped_sheets:
            continue
        format_reqs.extend(_candidate_format_requests(sheet_id_map[cand_title], layout, cand_rows_count))

    if format_reqs:
        spreadsheet.batch_update({"requests": format_reqs})

    return {
        "spreadsheet_title": spreadsheet.title,
        "spreadsheet_url": spreadsheet.url,
        "sheets_written": sheets_to_write,
        "skipped_sheets": skipped_sheets,
        "total_candidates": len(candidate_titles),
    }
