"""Generate starter SFIT Theory and Practical .xlsx templates in templates/."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TEMPLATES_DIR = PROJECT_ROOT / "templates"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TOTAL_FONT = Font(bold=True)

# 5 dummy SFIT students with full names (including parent/middle names) to test fuzzy matching
DUMMY_STUDENTS = [
    ("01", "221001", "Aarav Rajesh Kulkarni"),
    ("02", "221002", "Priya Suresh Nair"),
    ("03", "221003", "Rohan Mahesh Deshmukh"),
    ("04", "221004", "Sneha Vikram Joshi"),
    ("05", "221005", "Karan Anil Shetty"),
]


def _style_header_cell(cell) -> None:
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _apply_column_widths(ws, widths: list[int]) -> None:
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


def create_theory_template(output_path: Path) -> Path:
    """Create a Theory workbook template (ISE 40: CA 15 + Att 5 + MSE 20)."""
    wb = openpyxl.Workbook()

    # Tab 1: Raw_Marks
    raw_ws = wb.active
    raw_ws.title = "Raw_Marks"
    raw_headers = ["Roll No.", "PID No.", "Name", "Module 1"]
    for col, header in enumerate(raw_headers, start=1):
        _style_header_cell(raw_ws.cell(row=1, column=col, value=header))

    for row_idx, (roll_no, pid_no, name) in enumerate(DUMMY_STUDENTS, start=2):
        raw_ws.cell(row=row_idx, column=1, value=roll_no)
        raw_ws.cell(row=row_idx, column=2, value=pid_no)
        raw_ws.cell(row=row_idx, column=3, value=name)
        raw_ws.cell(row=row_idx, column=4, value="")  # Ready for Module 1 marks (out of 10)

    _apply_column_widths(raw_ws, [12, 14, 30, 14])
    raw_ws.freeze_panes = "D2"

    # Tab 2: Evaluation (ISE 40 formula structure)
    eval_ws = wb.create_sheet(title="Evaluation")
    eval_headers = [
        "Roll No.",
        "PID No.",
        "Name",
        "Scaled Assignments (15)",
        "Attendance (5)",
        "MSE (20)",
        "Total ISE (40)",
    ]
    for col, header in enumerate(eval_headers, start=1):
        _style_header_cell(eval_ws.cell(row=1, column=col, value=header))

    for r in range(2, len(DUMMY_STUDENTS) + 2):
        eval_ws.cell(row=r, column=1, value=f"=Raw_Marks!A{r}")
        eval_ws.cell(row=r, column=2, value=f"=Raw_Marks!B{r}")
        eval_ws.cell(row=r, column=3, value=f"=Raw_Marks!C{r}")
        eval_ws.cell(
            row=r,
            column=4,
            value=f"=IFERROR(ROUND((AVERAGE(Raw_Marks!D{r}:Z{r})/10)*15,2),0)",
        )
        eval_ws.cell(row=r, column=5, value="")
        eval_ws.cell(row=r, column=6, value="")
        total_cell = eval_ws.cell(row=r, column=7, value=f"=ROUND(SUM(D{r}:F{r}),2)")
        total_cell.font = TOTAL_FONT

    _apply_column_widths(eval_ws, [12, 14, 30, 24, 16, 14, 16])
    eval_ws.freeze_panes = "D2"

    wb.save(output_path)
    return output_path


def create_practical_template(output_path: Path) -> Path:
    """Create a Practical workbook template (25 Lab ISE: Exp Avg 15 + Att/Viva/MP 10)."""
    wb = openpyxl.Workbook()

    # Tab 1: Raw_Marks
    raw_ws = wb.active
    raw_ws.title = "Raw_Marks"
    raw_headers = ["Roll No.", "PID No.", "Name", "Exp 1"]
    for col, header in enumerate(raw_headers, start=1):
        _style_header_cell(raw_ws.cell(row=1, column=col, value=header))

    for row_idx, (roll_no, pid_no, name) in enumerate(DUMMY_STUDENTS, start=2):
        raw_ws.cell(row=row_idx, column=1, value=roll_no)
        raw_ws.cell(row=row_idx, column=2, value=pid_no)
        raw_ws.cell(row=row_idx, column=3, value=name)
        raw_ws.cell(row=row_idx, column=4, value="")  # Ready for Exp 1 marks (out of 15)

    _apply_column_widths(raw_ws, [12, 14, 30, 14])
    raw_ws.freeze_panes = "D2"

    # Tab 2: Evaluation (25-mark Lab ISE formula structure)
    eval_ws = wb.create_sheet(title="Evaluation")
    eval_headers = [
        "Roll No.",
        "PID No.",
        "Name",
        "Avg Exp (15)",
        "Att / Viva / MP (10)",
        "Total Lab ISE (25)",
    ]
    for col, header in enumerate(eval_headers, start=1):
        _style_header_cell(eval_ws.cell(row=1, column=col, value=header))

    for r in range(2, len(DUMMY_STUDENTS) + 2):
        eval_ws.cell(row=r, column=1, value=f"=Raw_Marks!A{r}")
        eval_ws.cell(row=r, column=2, value=f"=Raw_Marks!B{r}")
        eval_ws.cell(row=r, column=3, value=f"=Raw_Marks!C{r}")
        eval_ws.cell(
            row=r,
            column=4,
            value=f"=IFERROR(ROUND(AVERAGE(Raw_Marks!D{r}:Z{r}),2),0)",
        )
        eval_ws.cell(row=r, column=5, value="")
        total_cell = eval_ws.cell(
            row=r,
            column=6,
            value=f"=ROUND(D{r}+IF(ISNUMBER(E{r}),E{r},0),2)",
        )
        total_cell.font = TOTAL_FONT

    _apply_column_widths(eval_ws, [12, 14, 30, 15, 20, 18])
    eval_ws.freeze_panes = "D2"

    wb.save(output_path)
    return output_path


def main() -> None:
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    theory_path = create_theory_template(TEMPLATES_DIR / "TE_AIML_Sem5_DL_Theory.xlsx")
    lab_path = create_practical_template(TEMPLATES_DIR / "TE_AIML_Sem5_DL_Lab.xlsx")
    print(f"Created: {theory_path}")
    print(f"Created: {lab_path}")


if __name__ == "__main__":
    main()
