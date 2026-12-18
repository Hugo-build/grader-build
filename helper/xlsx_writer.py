"""Export a GradingConfig to a formatted local Excel (.xlsx) workbook with formulas and chart."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from grading_model import (
    GradingConfig,
    SheetLayout,
    build_candidate_sheet_rows,
    build_gradebook_rows,
    col_letter,
    compute_layout,
    sanitize_sheet_title,
)


BIG_Q_PALETTE = [
    ("DCE6F1", "EDF2F8"),  # soft blue
    ("E2EFDA", "F1F7ED"),  # soft green
    ("FFF2CC", "FFF9E6"),  # soft amber
    ("FCE4D6", "FDF1EA"),  # soft peach
    ("E4DFEC", "F2EFF6"),  # soft lavender
    ("D9E1F2", "ECF0F9"),  # soft periwinkle
]

THIN_GRAY = Side(border_style="thin", color="CBD5E1")
MED_HEADER = Side(border_style="medium", color="64748B")

CELL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
HEADER_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=MED_HEADER)

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="0F172A")
FONT_SUBHEADER = Font(name="Calibri", size=10, bold=True, color="1E293B")
FONT_REGULAR = Font(name="Calibri", size=10, bold=False, color="0F172A")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
FONT_DESC = Font(name="Calibri", size=10, italic=False, color="334155")

FILL_FINAL = PatternFill("solid", fgColor="FEF3C7")
FILL_FINAL_ROW = PatternFill("solid", fgColor="DBEAFE")
FILL_SCALE_HDR = PatternFill("solid", fgColor="E2E8F0")
FILL_DESC = PatternFill("solid", fgColor="F8FAFC")
FILL_CAND_COL = PatternFill("solid", fgColor="F1F5F9")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_DESC = Alignment(horizontal="left", vertical="top", wrap_text=True)


def _style_header_rows(ws, layout: SheetLayout, last_col: int) -> None:
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 30

    # Style Col A headers
    for r in (1, 2):
        c = ws.cell(row=r, column=1)
        c.fill = FILL_SCALE_HDR
        c.font = FONT_HEADER if r == 1 else FONT_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = HEADER_BORDER if r == 2 else CELL_BORDER

    # Style Big Question spans with rotating pastel tints
    for idx, span in enumerate(layout.big_q_spans):
        top_hex, sub_hex = BIG_Q_PALETTE[idx % len(BIG_Q_PALETTE)]
        top_fill = PatternFill("solid", fgColor=top_hex)
        sub_fill = PatternFill("solid", fgColor=sub_hex)
        for col in range(span.start_col, span.end_col + 1):
            c1 = ws.cell(row=1, column=col)
            c1.fill = top_fill
            c1.font = FONT_HEADER
            c1.alignment = ALIGN_LEFT if col == span.start_col else ALIGN_CENTER
            c1.border = CELL_BORDER

            c2 = ws.cell(row=2, column=col)
            c2.fill = sub_fill
            c2.font = FONT_SUBHEADER
            c2.alignment = ALIGN_CENTER
            c2.border = HEADER_BORDER

    # Style FINAL header
    for r in (1, 2):
        c = ws.cell(row=r, column=layout.final_col)
        c.fill = FILL_FINAL
        c.font = FONT_HEADER
        c.alignment = ALIGN_CENTER
        c.border = HEADER_BORDER if r == 2 else CELL_BORDER

    # Style extra GradeBook columns (Grade, Class Index, Scale table)
    for col in range(layout.final_col + 1, last_col + 1):
        if col == layout.spacer_col:
            continue
        c1 = ws.cell(row=1, column=col)
        c1.border = CELL_BORDER
        c2 = ws.cell(row=2, column=col)
        c2.fill = FILL_SCALE_HDR
        c2.font = FONT_SUBHEADER
        c2.alignment = ALIGN_CENTER
        c2.border = HEADER_BORDER


def _populate_gradebook_sheet(ws, config: GradingConfig, layout: SheetLayout) -> None:
    rows = build_gradebook_rows(config, layout)
    for r_idx, row_vals in enumerate(rows, start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            if val != "":
                ws.cell(row=r_idx, column=c_idx, value=val)

    _style_header_rows(ws, layout, layout.gradebook_cols)

    # Style candidate rows
    for r in range(layout.first_candidate_row, layout.last_candidate_row + 1):
        ws.row_dimensions[r].height = 20
        for col in range(1, layout.class_idx_col + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = CELL_BORDER
            if col == 1:
                cell.fill = FILL_CAND_COL
                cell.font = FONT_BOLD
                cell.alignment = ALIGN_CENTER
            elif col == layout.final_col:
                cell.fill = FILL_FINAL
                cell.font = FONT_BOLD
                cell.alignment = ALIGN_CENTER
            elif col in (layout.grade_col, layout.class_idx_col):
                cell.font = FONT_BOLD
                cell.alignment = ALIGN_CENTER
            else:
                cell.font = FONT_REGULAR
                cell.alignment = ALIGN_CENTER

    # Style Grade Scale & Distribution block
    for r in range(layout.grade_scale_start_row, layout.grade_scale_end_row + 1):
        for col in range(layout.scale_col, layout.dist_level_col + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = CELL_BORDER
            cell.font = FONT_BOLD if col in (layout.level_col, layout.dist_level_col) else FONT_REGULAR
            cell.alignment = ALIGN_CENTER

    # Column widths
    ws.column_dimensions["A"].width = 18
    for col in range(layout.sub_q_start_col, layout.sub_q_end_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.column_dimensions[get_column_letter(layout.final_col)].width = 14
    ws.column_dimensions[get_column_letter(layout.grade_col)].width = 10
    ws.column_dimensions[get_column_letter(layout.class_idx_col)].width = 11
    ws.column_dimensions[get_column_letter(layout.spacer_col)].width = 4
    for col in range(layout.scale_col, layout.dist_level_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 14

    ws.freeze_panes = "B3"

    # Grade Distribution Bar Chart
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Mark Distribution vs. Grade Level"
    chart.y_axis.title = "Mark Distribution"
    chart.x_axis.title = "Grade Level"
    chart.legend = None

    data_ref = Reference(
        ws,
        min_col=layout.dist_col,
        min_row=layout.grade_scale_start_row,
        max_row=layout.grade_scale_end_row,
    )
    cats_ref = Reference(
        ws,
        min_col=layout.dist_level_col,
        min_row=layout.grade_scale_start_row,
        max_row=layout.grade_scale_end_row,
    )
    chart.add_data(data_ref, titles_from_data=False)
    chart.set_categories(cats_ref)
    chart.width = 15
    chart.height = 9
    anchor = f"{col_letter(layout.scale_col)}{layout.grade_scale_end_row + 2}"
    ws.add_chart(chart, anchor)


def _populate_candidate_sheet(ws, config: GradingConfig, candidate_id: str, layout: SheetLayout) -> None:
    rows = build_candidate_sheet_rows(config, candidate_id, layout)
    for r_idx, row_vals in enumerate(rows, start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            if val != "":
                ws.cell(row=r_idx, column=c_idx, value=val)

    _style_header_rows(ws, layout, layout.candidate_tab_cols)

    # Row 3: Final / Aggregated score row
    ws.row_dimensions[3].height = 24
    for col in range(1, layout.candidate_tab_cols + 1):
        cell = ws.cell(row=3, column=col)
        cell.fill = FILL_FINAL if col == layout.final_col else FILL_FINAL_ROW
        cell.font = FONT_BOLD
        cell.alignment = ALIGN_LEFT if col == 1 else ALIGN_CENTER
        cell.border = HEADER_BORDER

    # Grader rows (Score + Description pairs)
    score_row_set = set(layout.grader_score_rows)
    desc_row_set = set(layout.grader_desc_rows)
    for r in range(4, len(rows) + 1):
        is_score = r in score_row_set
        is_desc = r in desc_row_set
        ws.row_dimensions[r].height = 22 if is_score else 60
        for col in range(1, layout.candidate_tab_cols + 1):
            cell = ws.cell(row=r, column=col)
            cell.border = CELL_BORDER
            if is_score:
                if col == 1:
                    cell.fill = FILL_CAND_COL
                    cell.font = FONT_BOLD
                    cell.alignment = ALIGN_LEFT
                elif col == layout.final_col:
                    cell.fill = FILL_FINAL
                    cell.font = FONT_BOLD
                    cell.alignment = ALIGN_CENTER
                else:
                    cell.font = FONT_REGULAR
                    cell.alignment = ALIGN_CENTER
            elif is_desc:
                cell.fill = FILL_DESC
                cell.font = FONT_BOLD if col == 1 else FONT_DESC
                cell.alignment = ALIGN_DESC

    ws.column_dimensions["A"].width = 24
    for col in range(layout.sub_q_start_col, layout.sub_q_end_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 18
    ws.column_dimensions[get_column_letter(layout.final_col)].width = 14
    ws.freeze_panes = "B3"


def export_xlsx(config: GradingConfig, output_path: str | Path) -> Path:
    """Generate and save a formatted .xlsx grading workbook."""
    layout = compute_layout(config)
    wb = Workbook()

    summary_ws = wb.active
    summary_ws.title = sanitize_sheet_title(config.summary_sheet_name)
    _populate_gradebook_sheet(summary_ws, config, layout)

    for cand in config.candidates:
        tab_title = sanitize_sheet_title(cand)
        ws = wb.create_sheet(title=tab_title)
        _populate_candidate_sheet(ws, config, tab_title, layout)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
