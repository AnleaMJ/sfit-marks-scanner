"""Unit tests for SFIT Raw_Marks matching, dynamic columns, and Evaluation tab handling."""

from __future__ import annotations

import io
import sys
from pathlib import Path

import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from drive_excel import DriveFile, match_drive_file, update_workbook_bytes  # noqa: E402
from extractor import CoverPageData, finalize_extracted_data  # noqa: E402


def _make_workbook_bytes(rows: list[list], headers: list[str] | None = None) -> bytes:
    """Create an in-memory .xlsx workbook with a Raw_Marks tab."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Raw_Marks"
    ws.append(headers or ["Roll No.", "PID No.", "Name", "Module 1"])
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_roll_no_zero_padded_matches_integer() -> None:
    """OCR roll '05' should match numeric roll 5 stored in Excel."""
    data = _make_workbook_bytes(
        [
            [1, "221001", "Aarav Rajesh Kulkarni", 8],
            [5, "221005", "Karan Anil Shetty", None],
        ]
    )

    result = update_workbook_bytes(
        data,
        record={
            "roll_no": "05",
            "name": "Wrong OCR Name",
            "subject_type": "Theory",
            "item_label": "Module 1",
            "marks": 9.5,
        },
        add_if_missing=False,
        theory_ise_total=30,
    )

    assert result.match_method == "roll_no"
    assert result.row_idx == 3
    assert result.matched_name == "Karan Anil Shetty"
    assert result.is_new_column is False

    wb = openpyxl.load_workbook(io.BytesIO(result.xlsx_bytes), data_only=False)
    assert wb["Raw_Marks"]["D3"].value == 9.5
    assert "Evaluation" in wb.sheetnames
    assert result.eval_sheet_created is True


def test_fuzzy_name_fallback_matches_full_parent_name() -> None:
    """When Roll No. misses, 'ANLEA MARIA JOSE' should fuzzy-match 'Anlea Maria Jose Siji Jose'."""
    data = _make_workbook_bytes(
        [
            ["01", "221001", "Anlea Maria Jose Siji Jose", 9],
            ["02", "221002", "Rohan Mahesh Deshmukh", 7],
        ]
    )

    result = update_workbook_bytes(
        data,
        record={
            "roll_no": "99",
            "name": "ANLEA MARIA JOSE",
            "subject_type": "Theory",
            "item_label": "Module 1",
            "marks": 10.0,
        },
        add_if_missing=False,
        theory_ise_total=40,
    )

    assert result.match_method == "fuzzy_name"
    assert result.match_score >= 70.0
    assert result.row_idx == 2
    assert result.matched_name == "Anlea Maria Jose Siji Jose"

    wb = openpyxl.load_workbook(io.BytesIO(result.xlsx_bytes), data_only=False)
    assert wb["Raw_Marks"]["D2"].value == 10.0


def test_create_new_module_column_then_update_existing() -> None:
    """Missing module column should be appended once, then updated in-place on subsequent scans."""
    data = _make_workbook_bytes(
        [
            ["05", "221005", "Anlea Maria Jose Siji Jose", 8],
        ]
    )

    # First upsert creates 'Module 5' in column E
    first = update_workbook_bytes(
        data,
        record={
            "roll_no": "05",
            "name": "Anlea Maria Jose",
            "subject_type": "Theory",
            "item_label": "Module 5",
            "marks": 8.5,
        },
        add_if_missing=False,
        theory_ise_total=30,
    )
    assert first.is_new_column is True
    assert first.column_letter == "E"
    assert first.eval_sheet_created is True

    # Second upsert updates 'Module 5' in-place and preserves the existing Evaluation tab
    second = update_workbook_bytes(
        first.xlsx_bytes,
        record={
            "roll_no": "5",
            "name": "Anlea Maria Jose",
            "subject_type": "Theory",
            "item_label": "module 5",
            "marks": 9.0,
        },
        add_if_missing=False,
        theory_ise_total=30,
    )
    assert second.is_new_column is False
    assert second.column_letter == "E"
    assert second.eval_sheet_created is False

    wb = openpyxl.load_workbook(io.BytesIO(second.xlsx_bytes), data_only=False)
    raw = wb["Raw_Marks"]
    assert [cell.value for cell in raw[1]] == ["Roll No.", "PID No.", "Name", "Module 1", "Module 5"]
    assert raw["E2"].value == 9.0


def test_subject_alias_matching() -> None:
    """Subject aliases should match abbreviations and full names bidirectionally."""
    files = [
        DriveFile(id="1", name="TE_AIML_Sem5_DL_Theory.xlsx"),
        DriveFile(id="2", name="TE_AIML_Sem5_DL_Lab.xlsx"),
        DriveFile(id="3", name="TE_AIML_Sem5_NLP_Lab.xlsx"),
        DriveFile(id="4", name="TE_AIML_Sem5_ML-Ops_Theory.xlsx"),
    ]

    nlp_ranked = match_drive_file(files, "TE", "AIML", "Natural Language Processing", "Practical")
    assert nlp_ranked[0][0].name == "TE_AIML_Sem5_NLP_Lab.xlsx"

    dl_ranked = match_drive_file(files, "TE", "AIML", "DL", "Theory")
    assert dl_ranked[0][0].name == "TE_AIML_Sem5_DL_Theory.xlsx"

    deep_learning_ranked = match_drive_file(files, "TE", "AIML", "Deep Learning", "Theory")
    assert deep_learning_ranked[0][0].name == "TE_AIML_Sem5_DL_Theory.xlsx"

    mlops_ranked = match_drive_file(files, "TE", "AIML", "MLOps", "Theory")
    assert mlops_ranked[0][0].name == "TE_AIML_Sem5_ML-Ops_Theory.xlsx"


def test_theory_title_and_practical_layout_postprocessing() -> None:
    """Verify Theory TITLE parsing, CLASS/BATCH split, Exp label, and direct TOTAL MARKS."""
    theory = finalize_extracted_data(
        CoverPageData(
            class_name="TE AIML",
            subject="DL",
            subject_type="Theory",
            item_label=None,
            title="ISE-2 CA ASSIGNMENT - MODULE 5",
            marks=8.0,
        )
    )
    assert theory.class_name == "TE"
    assert theory.dept == "AIML"
    assert theory.item_label == "Module 5"
    assert theory.marks == 8.0

    practical = finalize_extracted_data(
        CoverPageData(
            class_name="TE AIML / B1",
            subject="Natural Language Processing",
            subject_type="Practical",
            item_label="8",
            marks=13.5,
        )
    )
    assert practical.class_name == "TE"
    assert practical.dept == "AIML"
    assert practical.batch == "B1"
    assert practical.item_label == "Exp 8"
    assert practical.marks == 13.5
