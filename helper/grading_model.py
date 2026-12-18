"""Core data model, candidate discovery, and formula/grid builders for grading sheets."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
import json
from pathlib import Path
import re
import secrets
import string
from typing import Any


INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")


def col_letter(col_idx: int) -> str:
    """Convert a 1-based column index to an Excel/Sheets column letter (1 -> A)."""
    if col_idx < 1:
        raise ValueError(f"Column index must be >= 1, got {col_idx}")
    letters: list[str] = []
    n = col_idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(ord("A") + rem))
    return "".join(reversed(letters))


def format_marks(value: float) -> str:
    """Format mark numbers cleanly (10.0 -> '10', 2.5 -> '2.5')."""
    if float(value).is_integer():
        return str(int(round(value)))
    return f"{float(value):.4f}".rstrip("0").rstrip(".")


def sanitize_sheet_title(title: str, max_len: int = 31) -> str:
    """Sanitize a worksheet title for compatibility with both Excel and Google Sheets."""
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", str(title).strip())
    cleaned = cleaned.strip("'")
    if not cleaned:
        cleaned = "Sheet"
    return cleaned[:max_len]


def _natural_sort_key(text: str) -> list[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def discover_candidates(papers_dir: str | Path) -> list[str]:
    """Discover candidate numbers from PDF filenames in papers_dir."""
    path = Path(papers_dir)
    if not path.exists() or not path.is_dir():
        return []
    candidates = [p.stem.strip() for p in path.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"]
    unique = list(dict.fromkeys(c for c in candidates if c))
    unique.sort(key=_natural_sort_key)
    return unique


@dataclass
class SubQuestion:
    label: str
    marks: float

    def to_dict(self) -> dict[str, Any]:
        return {"label": self.label, "marks": float(self.marks)}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> SubQuestion:
        return cls(label=str(data.get("label", "")).strip(), marks=float(data.get("marks", 0)))


@dataclass
class BigQuestion:
    name: str
    sub_questions: list[SubQuestion] = field(default_factory=list)

    @property
    def total_marks(self) -> float:
        return sum(float(sq.marks) for sq in self.sub_questions)

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "sub_questions": [sq.to_dict() for sq in self.sub_questions],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> BigQuestion:
        return cls(
            name=str(data.get("name", "")).strip(),
            sub_questions=[SubQuestion.from_dict(sq) for sq in data.get("sub_questions", [])],
        )


@dataclass
class GradeThreshold:
    level: str
    min_exclusive: float | None
    class_index: int

    def to_dict(self) -> dict[str, Any]:
        return {
            "level": self.level,
            "min_exclusive": None if self.min_exclusive is None else float(self.min_exclusive),
            "class_index": int(self.class_index),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> GradeThreshold:
        raw_min = data.get("min_exclusive")
        min_val = None if raw_min in (None, "") else float(raw_min)
        return cls(
            level=str(data.get("level", "")).strip(),
            min_exclusive=min_val,
            class_index=int(data.get("class_index", 1)),
        )


def default_grade_scale() -> list[GradeThreshold]:
    """Default A-F scale matching OFF585_GradingSheet_2025FALL.xlsx."""
    return [
        GradeThreshold("A", 89.0, 1),
        GradeThreshold("B", 79.0, 2),
        GradeThreshold("C", 59.0, 3),
        GradeThreshold("D", 49.0, 4),
        GradeThreshold("E", 39.0, 5),
        GradeThreshold("F", None, 6),
    ]


def default_workbook_title() -> str:
    suffix = secrets.choice(string.ascii_letters + string.digits)
    return f"GradingSheet_{datetime.now():%Y%m%d_%H%M%S}_{suffix}"


@dataclass
class GradingConfig:
    title: str = field(default_factory=default_workbook_title)
    summary_sheet_name: str = "GradeBook"
    big_questions: list[BigQuestion] = field(default_factory=list)
    graders: list[str] = field(default_factory=lambda: ["Grader 1", "Grader 2"])
    aggregation_mode: str = "max"  # "max" | "average" | "manual"
    prefill_zeros: bool = True
    candidates: list[str] = field(default_factory=list)
    grade_scale: list[GradeThreshold] = field(default_factory=default_grade_scale)
    google_sheet_url: str = ""
    papers_dir: str = "../papers"

    @property
    def total_marks(self) -> float:
        return sum(bq.total_marks for bq in self.big_questions)

    @property
    def total_sub_questions(self) -> int:
        return sum(len(bq.sub_questions) for bq in self.big_questions)

    def validate(self) -> list[str]:
        errors: list[str] = []
        if not self.summary_sheet_name.strip():
            errors.append("Summary sheet name cannot be empty.")
        if not self.big_questions:
            errors.append("Add at least one big question.")
        for idx, bq in enumerate(self.big_questions, start=1):
            if not bq.name.strip():
                errors.append(f"Big question #{idx} needs a name.")
            if not bq.sub_questions:
                errors.append(f"Big question '{bq.name or idx}' must have at least one sub-question.")
            for s_idx, sq in enumerate(bq.sub_questions, start=1):
                if not sq.label.strip():
                    errors.append(f"Sub-question #{s_idx} in '{bq.name}' needs a label.")
                if sq.marks < 0:
                    errors.append(f"Marks for '{bq.name} {sq.label}' cannot be negative.")
        if not self.graders:
            errors.append("Add at least one grader.")
        if any(not str(g).strip() for g in self.graders):
            errors.append("Grader names cannot be empty.")
        if self.aggregation_mode not in ("max", "average", "manual"):
            errors.append(f"Unsupported aggregation_mode: {self.aggregation_mode}")
        if not self.candidates:
            errors.append("Add at least one candidate.")
        sanitized_summary = sanitize_sheet_title(self.summary_sheet_name)
        seen: set[str] = {sanitized_summary.lower()}
        for cand in self.candidates:
            s = sanitize_sheet_title(cand)
            if not str(cand).strip():
                errors.append("Candidate numbers cannot be empty.")
                continue
            if s.lower() in seen:
                errors.append(f"Duplicate or conflicting sheet name for candidate '{cand}'.")
            seen.add(s.lower())
        if len(self.grade_scale) < 2:
            errors.append("Grade scale must define at least 2 grade levels.")
        return errors

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "summary_sheet_name": self.summary_sheet_name,
            "big_questions": [bq.to_dict() for bq in self.big_questions],
            "graders": [str(g).strip() for g in self.graders],
            "aggregation_mode": self.aggregation_mode,
            "prefill_zeros": bool(self.prefill_zeros),
            "candidates": [str(c).strip() for c in self.candidates],
            "grade_scale": [gt.to_dict() for gt in self.grade_scale],
            "google_sheet_url": self.google_sheet_url,
            "papers_dir": self.papers_dir,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> GradingConfig:
        raw_scale = data.get("grade_scale")
        scale = [GradeThreshold.from_dict(g) for g in raw_scale] if raw_scale else default_grade_scale()
        return cls(
            title=str(data.get("title") or "").strip() or default_workbook_title(),
            summary_sheet_name=str(data.get("summary_sheet_name", "GradeBook")).strip() or "GradeBook",
            big_questions=[BigQuestion.from_dict(bq) for bq in data.get("big_questions", [])],
            graders=[str(g).strip() for g in data.get("graders", ["Grader 1", "Grader 2"]) if str(g).strip()],
            aggregation_mode=str(data.get("aggregation_mode", "max")).strip().lower(),
            prefill_zeros=bool(data.get("prefill_zeros", True)),
            candidates=[str(c).strip() for c in data.get("candidates", []) if str(c).strip()],
            grade_scale=scale,
            google_sheet_url=str(data.get("google_sheet_url", "")).strip(),
            papers_dir=str(data.get("papers_dir", "../papers")).strip() or "../papers",
        )


def default_config(papers_dir: str | Path | None = None) -> GradingConfig:
    """Create a starter config modeled after OFF585_GradingSheet_2025FALL.xlsx."""
    resolved_papers = Path(papers_dir) if papers_dir is not None else Path(__file__).resolve().parent.parent / "papers"
    candidates = discover_candidates(resolved_papers)
    return GradingConfig(
        summary_sheet_name="GradeBook",
        big_questions=[
            BigQuestion(
                "P1",
                [
                    SubQuestion("a)", 2.5),
                    SubQuestion("b)", 2.5),
                    SubQuestion("c)", 2.5),
                    SubQuestion("d)", 2.5),
                ],
            ),
            BigQuestion("P2", [SubQuestion("a)", 20.0)]),
            BigQuestion(
                "P3",
                [
                    SubQuestion("a)", 3.0),
                    SubQuestion("b)", 8.0),
                    SubQuestion("c)", 5.0),
                    SubQuestion("d)", 4.0),
                ],
            ),
            BigQuestion(
                "P4",
                [
                    SubQuestion("a)", 6.0),
                    SubQuestion("b)", 6.0),
                    SubQuestion("c)", 6.0),
                    SubQuestion("d)", 6.0),
                    SubQuestion("e)", 6.0),
                ],
            ),
            BigQuestion(
                "P5",
                [
                    SubQuestion("a)", 5.0),
                    SubQuestion("b)", 5.0),
                    SubQuestion("c)", 5.0),
                    SubQuestion("d)", 5.0),
                ],
            ),
        ],
        graders=["Grader 1", "Grader 2"],
        aggregation_mode="max",
        prefill_zeros=True,
        candidates=candidates,
        grade_scale=default_grade_scale(),
        google_sheet_url="",
        papers_dir=str(resolved_papers),
    )


def save_config(config: GradingConfig, path: str | Path) -> Path:
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(config.to_dict(), indent=2, ensure_ascii=False), encoding="utf-8")
    return out


def load_config(path: str | Path) -> GradingConfig:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if data.get("title") == "OFF585_GradingSheet_2026":
        del data["title"]  # Migrate the original template default on load.
    return GradingConfig.from_dict(data)


@dataclass(frozen=True)
class BigQuestionSpan:
    big_question: BigQuestion
    start_col: int  # 1-based
    end_col: int    # 1-based inclusive


@dataclass(frozen=True)
class SheetLayout:
    """Computed 1-based column and row indices for GradeBook and candidate tabs."""

    big_q_spans: list[BigQuestionSpan]
    sub_questions: list[tuple[BigQuestion, SubQuestion, int]]  # (bq, sq, 1-based col)
    candidate_col: int
    sub_q_start_col: int
    sub_q_end_col: int
    final_col: int
    grade_col: int
    class_idx_col: int
    spacer_col: int
    scale_col: int
    level_col: int
    scale_idx_col: int
    dist_col: int
    dist_level_col: int
    candidate_tab_cols: int
    gradebook_cols: int
    first_candidate_row: int
    last_candidate_row: int
    grade_scale_start_row: int
    grade_scale_end_row: int
    grader_score_rows: list[int]
    grader_desc_rows: list[int]


def compute_layout(config: GradingConfig) -> SheetLayout:
    errors = config.validate()
    if errors:
        raise ValueError("Invalid grading configuration:\n- " + "\n- ".join(errors))

    spans: list[BigQuestionSpan] = []
    sub_qs: list[tuple[BigQuestion, SubQuestion, int]] = []
    cur_col = 2  # Col B
    for bq in config.big_questions:
        start = cur_col
        for sq in bq.sub_questions:
            sub_qs.append((bq, sq, cur_col))
            cur_col += 1
        spans.append(BigQuestionSpan(big_question=bq, start_col=start, end_col=cur_col - 1))

    sub_q_end = cur_col - 1
    final_col = sub_q_end + 1
    grade_col = final_col + 1
    class_idx_col = final_col + 2
    spacer_col = final_col + 3
    scale_col = final_col + 4
    level_col = final_col + 5
    scale_idx_col = final_col + 6
    dist_col = final_col + 7
    dist_level_col = final_col + 8

    first_cand_row = 3
    last_cand_row = first_cand_row + len(config.candidates) - 1
    scale_start_row = 3
    scale_end_row = scale_start_row + len(config.grade_scale) - 1

    # Row 3 is always Final/Aggregated; Graders occupy pairs of rows starting at Row 4
    score_rows = [4 + 2 * i for i in range(len(config.graders))]
    desc_rows = [5 + 2 * i for i in range(len(config.graders))]

    return SheetLayout(
        big_q_spans=spans,
        sub_questions=sub_qs,
        candidate_col=1,
        sub_q_start_col=2,
        sub_q_end_col=sub_q_end,
        final_col=final_col,
        grade_col=grade_col,
        class_idx_col=class_idx_col,
        spacer_col=spacer_col,
        scale_col=scale_col,
        level_col=level_col,
        scale_idx_col=scale_idx_col,
        dist_col=dist_col,
        dist_level_col=dist_level_col,
        candidate_tab_cols=final_col,
        gradebook_cols=dist_level_col,
        first_candidate_row=first_cand_row,
        last_candidate_row=last_cand_row,
        grade_scale_start_row=scale_start_row,
        grade_scale_end_row=scale_end_row,
        grader_score_rows=score_rows,
        grader_desc_rows=desc_rows,
    )


def _build_header_rows(config: GradingConfig, layout: SheetLayout, total_cols: int) -> tuple[list[Any], list[Any]]:
    row1: list[Any] = [""] * total_cols
    row2: list[Any] = [""] * total_cols

    for span in layout.big_q_spans:
        row1[span.start_col - 1] = f"{span.big_question.name} ({format_marks(span.big_question.total_marks)} mks)"

    row1[layout.final_col - 1] = f"Total ({format_marks(config.total_marks)} mks)"

    row2[0] = "Candidate NO"
    for _bq, sq, col in layout.sub_questions:
        row2[col - 1] = f"{sq.label} ({format_marks(sq.marks)} mks)"
    row2[layout.final_col - 1] = "FINAL"

    return row1, row2


def _build_nested_if_formula(
    final_cell: str,
    scale_col_ltr: str,
    target_col_ltr: str,
    scale_start_row: int,
    num_levels: int,
) -> str:
    """Build nested IF matching 2025FALL: IF(T3>$X$3,$Y$3,IF(T3>$X$4,$Y$4,...,$Y$8))."""
    fallback = f"${target_col_ltr}${scale_start_row + num_levels - 1}"
    expr = fallback
    for i in range(num_levels - 2, -1, -1):
        row = scale_start_row + i
        expr = f"IF({final_cell}>${scale_col_ltr}${row},${target_col_ltr}${row},{expr})"
    return f"={expr}"


def _sheet_cell_ref(sheet_title: str, cell_ref: str) -> str:
    """Build a direct cross-sheet cell reference compatible with Excel, Google Sheets, and Apple Numbers."""
    escaped = sheet_title.replace("'", "''")
    return f"'{escaped}'!{cell_ref}"


def build_candidate_sheet_rows(
    config: GradingConfig,
    candidate_id: str,
    layout: SheetLayout | None = None,
) -> list[list[Any]]:
    """Build all rows (values and formulas) for a single candidate's grading tab."""
    layout = layout or compute_layout(config)
    row1, row2 = _build_header_rows(config, layout, layout.candidate_tab_cols)

    first_sub_ltr = col_letter(layout.sub_q_start_col)
    last_sub_ltr = col_letter(layout.sub_q_end_col)

    # Row 3: Final / Aggregated score row (referenced directly by GradeBook)
    row3: list[Any] = [""] * layout.candidate_tab_cols
    row3[0] = f"{candidate_id} (Final)" if config.graders else str(candidate_id)

    for _bq, _sq, col in layout.sub_questions:
        c_ltr = col_letter(col)
        if config.aggregation_mode in ("max", "average"):
            fallback = "0" if config.prefill_zeros else '""'
            if len(layout.grader_score_rows) == 1:
                r = layout.grader_score_rows[0]
                row3[col - 1] = f'=IF({c_ltr}{r}="",{fallback},{c_ltr}{r})'
            elif len(layout.grader_score_rows) >= 2:
                refs = ",".join(f"{c_ltr}{r}" for r in layout.grader_score_rows)
                if config.aggregation_mode == "max":
                    if config.prefill_zeros:
                        row3[col - 1] = f"=MAX({refs})"
                    else:
                        row3[col - 1] = f'=IF(COUNT({refs})=0,"",MAX({refs}))'
                else:
                    row3[col - 1] = f"=IFERROR(AVERAGE({refs}),{fallback})"
        else:
            row3[col - 1] = 0 if config.prefill_zeros else ""

    row3[layout.final_col - 1] = f"=SUM({first_sub_ltr}3:{last_sub_ltr}3)"

    rows: list[list[Any]] = [row1, row2, row3]

    # Rows 4+: Each grader gets a Score row followed by a Description row
    for idx, grader in enumerate(config.graders):
        r_score = layout.grader_score_rows[idx]
        score_row: list[Any] = [""] * layout.candidate_tab_cols
        score_row[0] = grader
        if config.prefill_zeros:
            for _bq, _sq, col in layout.sub_questions:
                score_row[col - 1] = 0
        score_row[layout.final_col - 1] = f"=SUM({first_sub_ltr}{r_score}:{last_sub_ltr}{r_score})"
        rows.append(score_row)

        desc_row: list[Any] = [""] * layout.candidate_tab_cols
        desc_row[0] = f"{grader} - Description"
        rows.append(desc_row)

    return rows


def build_gradebook_rows(
    config: GradingConfig,
    layout: SheetLayout | None = None,
) -> list[list[Any]]:
    """Build all rows (values and formulas) for the summary GradeBook tab."""
    layout = layout or compute_layout(config)
    row1, row2 = _build_header_rows(config, layout, layout.gradebook_cols)

    row2[layout.grade_col - 1] = "Grade"
    row2[layout.class_idx_col - 1] = "Class\nIndex"
    row2[layout.scale_col - 1] = "Grade\nScale"
    row2[layout.level_col - 1] = "Grade\nLevel"
    row2[layout.scale_idx_col - 1] = "Grade Class\nIndex"
    row2[layout.dist_col - 1] = "Mark\nDistribution"
    row2[layout.dist_level_col - 1] = "Grade\nLevel"

    first_sub_ltr = col_letter(layout.sub_q_start_col)
    last_sub_ltr = col_letter(layout.sub_q_end_col)
    final_ltr = col_letter(layout.final_col)
    class_idx_ltr = col_letter(layout.class_idx_col)
    scale_ltr = col_letter(layout.scale_col)
    level_ltr = col_letter(layout.level_col)
    scale_idx_ltr = col_letter(layout.scale_idx_col)

    num_data_rows = max(len(config.candidates), len(config.grade_scale))
    rows: list[list[Any]] = [row1, row2]

    for i in range(num_data_rows):
        r = 3 + i
        row: list[Any] = [""] * layout.gradebook_cols

        if i < len(config.candidates):
            cand_title = sanitize_sheet_title(config.candidates[i])
            row[0] = cand_title
            for _bq, _sq, col in layout.sub_questions:
                c_ltr = col_letter(col)
                row[col - 1] = f"={_sheet_cell_ref(cand_title, f'{c_ltr}3')}"
            row[layout.final_col - 1] = f"=SUM({first_sub_ltr}{r}:{last_sub_ltr}{r})"
            row[layout.grade_col - 1] = _build_nested_if_formula(
                final_cell=f"{final_ltr}{r}",
                scale_col_ltr=scale_ltr,
                target_col_ltr=level_ltr,
                scale_start_row=layout.grade_scale_start_row,
                num_levels=len(config.grade_scale),
            )
            row[layout.class_idx_col - 1] = _build_nested_if_formula(
                final_cell=f"{final_ltr}{r}",
                scale_col_ltr=scale_ltr,
                target_col_ltr=scale_idx_ltr,
                scale_start_row=layout.grade_scale_start_row,
                num_levels=len(config.grade_scale),
            )

        if i < len(config.grade_scale):
            gt = config.grade_scale[i]
            row[layout.scale_col - 1] = "" if gt.min_exclusive is None else gt.min_exclusive
            row[layout.level_col - 1] = gt.level
            row[layout.scale_idx_col - 1] = gt.class_index
            row[layout.dist_col - 1] = (
                f"=COUNTIF(${class_idx_ltr}${layout.first_candidate_row}:"
                f"${class_idx_ltr}${layout.last_candidate_row},{scale_idx_ltr}{r})"
            )
            row[layout.dist_level_col - 1] = gt.level

        rows.append(row)

    return rows
