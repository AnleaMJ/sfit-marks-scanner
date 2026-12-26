"""Google Drive integration and openpyxl workbook updater for SFIT marks."""

from __future__ import annotations

import io
import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from rapidfuzz import fuzz

DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

RAW_SHEET_NAME = "Raw_Marks"
EVAL_SHEET_NAME = "Evaluation"

# Lowercased, punctuation-stripped headers treated as student metadata (not mark columns)
METADATA_HEADERS = {
    "roll no",
    "rollno",
    "roll",
    "roll number",
    "sr no",
    "srno",
    "s no",
    "serial no",
    "pid",
    "pid no",
    "pidno",
    "pid number",
    "uid",
    "name",
    "student name",
    "full name",
    "batch",
    "dept",
    "department",
    "class",
    "class name",
    "sem",
    "semester",
    "div",
    "division",
    "email",
    "remarks",
}

ROLL_HEADER_CANDIDATES = {"roll no", "rollno", "roll", "roll number"}
PID_HEADER_CANDIDATES = {"pid no", "pidno", "pid", "uid"}
NAME_HEADER_CANDIDATES = {"name", "student name", "full name"}
BATCH_HEADER_CANDIDATES = {"batch"}

# SFIT Theory ISE splits:
# - ISE 30 (2-credit, e.g., NLP/SE/CC/ML-Ops): 5 modules * 2.5 = 12.5 CA + 2.5 Att + 15 MSE = 30
# - ISE 40 (3-4 credit, e.g., DL/GenAI/MDM/OEC): 15.0 CA + 5.0 Att + 20.0 MSE = 40 (adjustable)
THEORY_WEIGHTS: dict[int, dict[str, float]] = {
    30: {"ca": 12.5, "attendance": 2.5, "mse": 15.0, "total": 30.0},
    40: {"ca": 15.0, "attendance": 5.0, "mse": 20.0, "total": 40.0},
}

PRACTICAL_KEYWORDS = ("practical", "prac", "lab", "exp", "experiment")
THEORY_KEYWORDS = ("theory", "assign", "assignment", "tut", "tutorial", "module")

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TOTAL_FONT = Font(bold=True)


@dataclass
class DriveFile:
    """Metadata for an .xlsx file on Google Drive."""

    id: str
    name: str
    mime_type: str = XLSX_MIME
    modified_time: str | None = None
    parents: list[str] = field(default_factory=list)


@dataclass
class StudentMatch:
    """Result of matching a student row in Raw_Marks."""

    row_idx: int | None
    method: Literal["roll_no", "fuzzy_name", "not_found"]
    score: float
    matched_roll: str | None = None
    matched_name: str | None = None


@dataclass
class WorkbookPreview:
    """Dry-run summary shown to faculty before saving."""

    student_match: StudentMatch
    item_label: str
    is_new_column: bool
    existing_mark: float | str | None
    score_column_count: int


@dataclass
class UpdateResult:
    """Result returned after updating an .xlsx workbook."""

    xlsx_bytes: bytes
    row_idx: int
    match_method: Literal["roll_no", "fuzzy_name", "new_row"]
    match_score: float
    matched_name: str | None
    matched_roll: str | None
    item_label: str
    column_letter: str
    is_new_column: bool
    marks_written: float | None
    score_columns: list[str]
    eval_sheet_created: bool


def _clean_header_key(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    return " ".join(text.split())


def normalize_roll_no(value: Any) -> str:
    """Normalize Roll No. values across Excel numeric cells and OCR strings (e.g., '05' -> '5')."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]

    # Strip common "Roll" prefix and compare numeric rolls as canonical integers
    cleaned = re.sub(r"(?i)^roll\s*(?:no\.?|number|#)?\s*[-:]?\s*", "", text).strip()
    digits = re.sub(r"\D", "", cleaned)
    if digits and not re.search(r"[a-zA-Z]", cleaned):
        return str(int(digits))

    compact = re.sub(r"[\s\-\./_]+", "", cleaned)
    return compact.upper()


def _resolve_service_account_creds(
    service_account_json: str | None = None,
    service_account_path: str | Path = "service_account.json",
):
    """Load Google Service Account credentials from env var JSON or local file."""
    from google.oauth2 import service_account

    raw_env = service_account_json or os.getenv("GCP_SERVICE_ACCOUNT_JSON")
    if raw_env:
        stripped = raw_env.strip()
        if stripped.startswith("{"):
            info = json.loads(stripped)
            return service_account.Credentials.from_service_account_info(
                info, scopes=DRIVE_SCOPES
            )
        candidate = Path(stripped)
        if candidate.is_file():
            return service_account.Credentials.from_service_account_file(
                str(candidate), scopes=DRIVE_SCOPES
            )
        raise RuntimeError(
            "GCP_SERVICE_ACCOUNT_JSON must be a JSON string or a valid file path."
        )

    local_paths = [
        Path(service_account_path),
        Path(__file__).resolve().parent / service_account_path,
    ]
    for path in local_paths:
        if path.is_file():
            return service_account.Credentials.from_service_account_file(
                str(path), scopes=DRIVE_SCOPES
            )

    raise RuntimeError(
        "Google Drive credentials not found. Set GCP_SERVICE_ACCOUNT_JSON or place "
        "service_account.json in the project root."
    )


def get_drive_service(
    service_account_json: str | None = None,
    service_account_path: str | Path = "service_account.json",
):
    """Build an authenticated Google Drive API v3 service client."""
    from googleapiclient.discovery import build

    creds = _resolve_service_account_creds(service_account_json, service_account_path)
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def list_xlsx_files(service: Any, folder_id: str | None = None) -> list[DriveFile]:
    """List non-trashed .xlsx files accessible to the service account."""
    query_parts = [f"mimeType = '{XLSX_MIME}'", "trashed = false"]
    if folder_id and folder_id.strip():
        safe_id = folder_id.strip().replace("'", "\\'")
        query_parts.append(f"'{safe_id}' in parents")

    query = " and ".join(query_parts)
    files: list[DriveFile] = []
    page_token: str | None = None

    while True:
        response = (
            service.files()
            .list(
                q=query,
                spaces="drive",
                fields="nextPageToken, files(id, name, mimeType, modifiedTime, parents)",
                pageToken=page_token,
                pageSize=100,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        for item in response.get("files", []):
            files.append(
                DriveFile(
                    id=item["id"],
                    name=item["name"],
                    mime_type=item.get("mimeType", XLSX_MIME),
                    modified_time=item.get("modifiedTime"),
                    parents=item.get("parents", []),
                )
            )
        page_token = response.get("nextPageToken")
        if not page_token:
            break

    files.sort(key=lambda f: f.name.lower())
    return files


def _tokenize_name(name: str) -> str:
    stem = re.sub(r"\.xlsx$", "", name, flags=re.IGNORECASE)
    stem = re.sub(r"[_\-\.\(\)\[\]&]+", " ", stem)
    return " ".join(stem.lower().split())


SUBJECT_ALIASES: dict[str, str] = {
    "DL": "Deep Learning",
    "NLP": "Natural Language Processing",
    "SE": "Software Engineering",
    "CC": "Cloud Computing",
    "ML-Ops": "MLOps",
    "GenAI": "GenAI and LLM",
    "CV": "Computer Vision",
    "LMTA": "Language Modeling and Text Analytics",
    "DW": "Data Warehousing",
    "CNS": "Computer Networks and Security",
}


def _compact_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", text.lower())


def expand_subject_variants(subject: str | None) -> list[str]:
    """Expand an extracted subject into itself plus matching SFIT abbreviations/full names."""
    if not subject or not subject.strip():
        return []

    raw = " ".join(subject.strip().split())
    # Strip trailing type words like "Lab"/"Theory"/"Practical" when looking up aliases
    stripped = re.sub(r"(?i)\b(?:lab|practical|prac|theory)\b", "", raw).strip(" -_")
    candidates = [raw]
    if stripped and stripped.lower() != raw.lower():
        candidates.append(stripped)

    norm_set = {_tokenize_name(c) for c in candidates}
    compact_set = {_compact_key(c) for c in candidates}

    variants: list[str] = list(candidates)
    seen = {_tokenize_name(v) for v in variants}

    def _add(term: str) -> None:
        key = _tokenize_name(term)
        if key and key not in seen:
            variants.append(term)
            seen.add(key)

    for abbr, full_name in SUBJECT_ALIASES.items():
        abbr_norm = _tokenize_name(abbr)
        abbr_compact = _compact_key(abbr)
        full_norm = _tokenize_name(full_name)
        full_compact = _compact_key(full_name)

        matched = (
            abbr_compact in compact_set
            or full_compact in compact_set
            or abbr_norm in norm_set
            or full_norm in norm_set
            or any(
                fuzz.token_set_ratio(full_norm, c_norm) >= 90
                for c_norm in norm_set
                if len(c_norm.split()) >= 2
            )
            or any(
                abbr_norm in c_norm.split()
                for c_norm in norm_set
            )
        )
        if matched:
            _add(abbr)
            _add(full_name)

    return variants


def _subject_matches_filename(variant: str, norm_name: str, tokens: set[str], compact_name: str) -> bool:
    norm_variant = _tokenize_name(variant)
    if not norm_variant:
        return False

    compact_variant = _compact_key(variant)
    v_tokens = norm_variant.split()

    # Exact token / compact match prevents short codes like 'DL' matching unrelated substrings
    if len(v_tokens) == 1 and len(compact_variant) <= 4:
        return norm_variant in tokens or compact_variant in tokens

    if compact_variant and compact_variant in compact_name:
        return True
    return fuzz.partial_ratio(norm_variant, norm_name) >= 85


def match_drive_file(
    files: list[DriveFile],
    class_name: str | None = None,
    dept: str | None = None,
    subject: str | None = None,
    subject_type: str | None = None,
) -> list[tuple[DriveFile, float]]:
    """Rank Drive .xlsx files by fuzzy similarity to (class_name, dept, subject, subject_type)."""
    subject_variants = expand_subject_variants(subject) or ([subject.strip()] if subject and subject.strip() else [])
    base_parts = [p.strip() for p in (class_name, dept) if p and p.strip()]
    type_parts = [subject_type.strip()] if subject_type and subject_type.strip() else []

    target_type = (subject_type or "").strip().lower()
    scored: list[tuple[DriveFile, float]] = []

    for f in files:
        norm_name = _tokenize_name(f.name)
        tokens = set(norm_name.split())
        compact_name = _compact_key(norm_name)

        queries = [
            _tokenize_name(" ".join(base_parts + [sv] + type_parts))
            for sv in subject_variants
        ] or ([_tokenize_name(" ".join(base_parts + type_parts))] if (base_parts or type_parts) else [])

        if not queries or not any(queries):
            scored.append((f, 0.0))
            continue

        # Score against both the extracted subject and all alias/abbreviation variants
        base_score = max(
            0.65 * fuzz.token_set_ratio(q, norm_name) + 0.35 * fuzz.token_sort_ratio(q, norm_name)
            for q in queries
            if q
        )

        # Strongly separate Theory vs Practical workbooks when filename hints are present
        has_prac = any(kw in tokens for kw in PRACTICAL_KEYWORDS) or any(
            kw in norm_name for kw in ("practical", "lab")
        )
        has_theory = any(kw in tokens for kw in THEORY_KEYWORDS) or "theory" in norm_name

        bonus = 0.0
        if target_type == "practical":
            if has_prac:
                bonus += 15.0
            elif has_theory:
                bonus -= 20.0
        elif target_type == "theory":
            if has_theory:
                bonus += 15.0
            elif has_prac:
                bonus -= 20.0

        # Boost for matching dept / class_name / any subject alias variant,
        # and penalize subject mismatches so unrelated files don't tie at 100%.
        if class_name and class_name.strip().lower() in tokens:
            bonus += 5.0
        if dept and dept.strip().lower() in tokens:
            bonus += 5.0
        if subject_variants:
            if any(_subject_matches_filename(sv, norm_name, tokens, compact_name) for sv in subject_variants):
                bonus += 15.0
            else:
                bonus -= 25.0

        raw_score = base_score + bonus
        display_score = max(0.0, min(100.0, round(raw_score, 1)))
        scored.append((f, display_score, raw_score))

    scored.sort(key=lambda item: (item[2], item[1]), reverse=True)
    return [(f, display_score) for f, display_score, _ in scored]


def download_xlsx(service: Any, file_id: str) -> bytes:
    """Download an .xlsx file from Google Drive into bytes."""
    from googleapiclient.http import MediaIoBaseDownload

    request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buffer.getvalue()


def upload_xlsx_in_place(
    service: Any,
    file_id: str,
    xlsx_bytes: bytes,
    file_name: str | None = None,
) -> dict[str, Any]:
    """Overwrite an existing Google Drive .xlsx file in-place without changing its ID."""
    from googleapiclient.http import MediaIoBaseUpload

    media = MediaIoBaseUpload(
        io.BytesIO(xlsx_bytes),
        mimetype=XLSX_MIME,
        resumable=False,
    )
    body = {"name": file_name} if file_name else None
    return (
        service.files()
        .update(
            fileId=file_id,
            body=body,
            media_body=media,
            fields="id, name, modifiedTime",
            supportsAllDrives=True,
        )
        .execute()
    )


def list_local_xlsx_files(directory: str | Path = "templates") -> list[DriveFile]:
    """List local .xlsx files in the templates/ folder using the DriveFile interface."""
    folder = Path(directory)
    if not folder.is_dir():
        return []

    files = [
        DriveFile(
            id=str(path.resolve()),
            name=path.name,
            mime_type=XLSX_MIME,
        )
        for path in sorted(folder.glob("*.xlsx"), key=lambda p: p.name.lower())
        if not path.name.startswith("~$")
    ]
    return files


def read_local_xlsx(file_path: str | Path) -> bytes:
    """Read raw bytes from a local .xlsx file."""
    return Path(file_path).read_bytes()


def write_local_xlsx(file_path: str | Path, xlsx_bytes: bytes) -> None:
    """Overwrite a local .xlsx file in-place."""
    Path(file_path).write_bytes(xlsx_bytes)


def _find_sheet_ci(wb: openpyxl.Workbook, target_name: str) -> Worksheet | None:
    target = target_name.strip().lower()
    for sheet_name in wb.sheetnames:
        if sheet_name.strip().lower() == target:
            return wb[sheet_name]
    return None


def _style_header_cell(cell) -> None:
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def ensure_raw_marks_sheet(wb: openpyxl.Workbook) -> Worksheet:
    """Return the Raw_Marks worksheet, reusing a single default sheet or creating it if missing."""
    ws = _find_sheet_ci(wb, RAW_SHEET_NAME)
    if ws is not None:
        return ws

    # If the workbook only has a default blank/roster sheet (e.g. Sheet1), reuse it as Raw_Marks
    if len(wb.sheetnames) == 1:
        only_ws = wb.active
        if only_ws.title.strip().lower() in {"sheet", "sheet1"}:
            only_ws.title = RAW_SHEET_NAME
            if only_ws.max_row == 1 and only_ws.cell(row=1, column=1).value is None:
                default_headers = ["Roll No.", "PID No.", "Name"]
                for idx, header in enumerate(default_headers, start=1):
                    _style_header_cell(only_ws.cell(row=1, column=idx, value=header))
                only_ws.freeze_panes = "D2"
            return only_ws

    ws = wb.create_sheet(title=RAW_SHEET_NAME)
    default_headers = ["Roll No.", "PID No.", "Name"]
    for idx, header in enumerate(default_headers, start=1):
        _style_header_cell(ws.cell(row=1, column=idx, value=header))
    ws.freeze_panes = "D2"
    return ws


def find_header_row(ws: Worksheet, max_scan_rows: int = 10) -> tuple[int, dict[str, int | None]]:
    """Scan top rows to locate the header row containing Name (and Roll/PID/Batch)."""
    best_row = 1
    best_indices: dict[str, int | None] = {"roll": None, "pid": None, "name": None, "batch": None}

    limit = min(max_scan_rows, max(1, ws.max_row))
    for r in range(1, limit + 1):
        roll_col = pid_col = name_col = batch_col = None
        for col in range(1, ws.max_column + 1):
            key = _clean_header_key(ws.cell(row=r, column=col).value)
            if not key:
                continue
            if roll_col is None and (key in ROLL_HEADER_CANDIDATES or "roll" in key):
                roll_col = col
            elif pid_col is None and (key in PID_HEADER_CANDIDATES or "pid" in key):
                pid_col = col
            elif name_col is None and (key in NAME_HEADER_CANDIDATES or "name" in key):
                name_col = col
            elif batch_col is None and key in BATCH_HEADER_CANDIDATES:
                batch_col = col

        if name_col is not None and roll_col is not None:
            return r, {"roll": roll_col, "pid": pid_col, "name": name_col, "batch": batch_col}
        if name_col is not None and best_indices["name"] is None:
            best_row = r
            best_indices = {"roll": roll_col, "pid": pid_col, "name": name_col, "batch": batch_col}

    return best_row, best_indices


def get_score_column_indices(ws: Worksheet, header_row: int = 1) -> list[int]:
    """Return 1-based column indices of all assignment/experiment mark columns in Raw_Marks."""
    score_cols: list[int] = []
    for col in range(1, ws.max_column + 1):
        raw_header = ws.cell(row=header_row, column=col).value
        if raw_header is None or str(raw_header).strip() == "":
            continue
        key = _clean_header_key(raw_header)
        if key not in METADATA_HEADERS:
            score_cols.append(col)
    return score_cols


def _find_item_column(ws: Worksheet, item_label: str, header_row: int = 1) -> int | None:
    target = " ".join(item_label.strip().lower().split())
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=col).value
        if val is None:
            continue
        if " ".join(str(val).strip().lower().split()) == target:
            return col
    return None


def find_or_create_item_column(
    ws: Worksheet,
    item_label: str,
    header_row: int = 1,
) -> tuple[int, bool]:
    """Find an existing item_label column in the header row or append a new column at the end."""
    existing = _find_item_column(ws, item_label, header_row=header_row)
    if existing is not None:
        return existing, False

    last_non_empty = 0
    for col in range(1, ws.max_column + 1):
        if ws.cell(row=header_row, column=col).value is not None:
            last_non_empty = col

    new_col = last_non_empty + 1
    cell = ws.cell(row=header_row, column=new_col, value=item_label.strip())
    _style_header_cell(cell)
    ws.column_dimensions[get_column_letter(new_col)].width = max(12, len(item_label) + 4)
    return new_col, True


def find_student_row(
    ws: Worksheet,
    roll_no: str | None,
    name: str | None,
    header_row: int = 1,
    indices: dict[str, int | None] | None = None,
    name_threshold: float = 70.0,
) -> StudentMatch:
    """Match a student row by normalized Roll No. first, then fuzzy Name (>= 70)."""
    if indices is None:
        header_row, indices = find_header_row(ws)
    roll_col = indices["roll"]
    name_col = indices["name"]

    norm_target_roll = normalize_roll_no(roll_no)
    if roll_col is not None and norm_target_roll:
        for row in range(header_row + 1, ws.max_row + 1):
            cell_roll = ws.cell(row=row, column=roll_col).value
            if normalize_roll_no(cell_roll) == norm_target_roll:
                matched_name = (
                    ws.cell(row=row, column=name_col).value if name_col is not None else None
                )
                return StudentMatch(
                    row_idx=row,
                    method="roll_no",
                    score=100.0,
                    matched_roll=str(cell_roll) if cell_roll is not None else None,
                    matched_name=str(matched_name) if matched_name is not None else None,
                )

    clean_target_name = " ".join((name or "").strip().lower().split())
    if name_col is not None and clean_target_name:
        best_row: int | None = None
        best_score = 0.0
        best_name: str | None = None
        best_roll: str | None = None

        for row in range(header_row + 1, ws.max_row + 1):
            cell_name = ws.cell(row=row, column=name_col).value
            if cell_name is None or str(cell_name).strip() == "":
                continue
            candidate_name = " ".join(str(cell_name).strip().lower().split())
            score = float(fuzz.token_set_ratio(clean_target_name, candidate_name))
            if score > best_score:
                best_score = score
                best_row = row
                best_name = str(cell_name).strip()
                if roll_col is not None:
                    rval = ws.cell(row=row, column=roll_col).value
                    best_roll = str(rval).strip() if rval is not None else None

        if best_row is not None and best_score >= name_threshold:
            return StudentMatch(
                row_idx=best_row,
                method="fuzzy_name",
                score=round(best_score, 1),
                matched_roll=best_roll,
                matched_name=best_name,
            )

    return StudentMatch(row_idx=None, method="not_found", score=0.0)


def _get_dynamic_score_range(raw_ws: Worksheet, header_row: int, raw_row: int) -> str:
    """Return a Raw_Marks range covering all current and future dynamic mark columns (e.g., D2:Z2)."""
    score_cols = get_score_column_indices(raw_ws, header_row=header_row)
    if score_cols:
        start_col = min(score_cols)
        end_col = max(26, max(score_cols) + 5)
    else:
        # First column right after header metadata
        start_col = 4
        end_col = 26

    raw_title = raw_ws.title
    raw_ref = f"'{raw_title}'" if " " in raw_title else raw_title
    return f"{raw_ref}!{get_column_letter(start_col)}{raw_row}:{get_column_letter(end_col)}{raw_row}"


def ensure_evaluation_sheet(
    wb: openpyxl.Workbook,
    raw_ws: Worksheet,
    subject_type: str,
    theory_ise_total: int = 30,
    header_row: int = 1,
    indices: dict[str, int | None] | None = None,
) -> tuple[Worksheet, bool]:
    """Auto-create the Evaluation tab linked to Raw_Marks ONLY if missing.

    Existing Evaluation tabs are left untouched so custom faculty formulas
    (e.g., per-module 0.25 scaling) and formatting are always preserved.
    """
    existing_eval = _find_sheet_ci(wb, EVAL_SHEET_NAME)
    if existing_eval is not None:
        return existing_eval, False

    if indices is None:
        header_row, indices = find_header_row(raw_ws)

    eval_ws = wb.create_sheet(title=EVAL_SHEET_NAME)
    roll_col = indices["roll"] or 1
    pid_col = indices["pid"]
    name_col = indices["name"] or (3 if pid_col else 2)
    raw_title = raw_ws.title
    raw_ref = f"'{raw_title}'" if " " in raw_title else raw_title

    roll_ltr = get_column_letter(roll_col)
    pid_ltr = get_column_letter(pid_col) if pid_col is not None else None
    name_ltr = get_column_letter(name_col)

    is_practical = subject_type.strip().lower() == "practical"

    if is_practical:
        # Experiments out of 15 (averaged) + Attendance/Viva/Mini-Project (10) = 25 Lab ISE
        headers = [
            "Roll No.",
            "PID No.",
            "Name",
            "Avg Exp (15)",
            "Att / Viva / MP (10)",
            "Total Lab ISE (25)",
        ]
        for idx, h in enumerate(headers, start=1):
            _style_header_cell(eval_ws.cell(row=1, column=idx, value=h))

        out_row = 2
        for raw_row in range(header_row + 1, raw_ws.max_row + 1):
            raw_roll = raw_ws.cell(row=raw_row, column=roll_col).value
            raw_name = raw_ws.cell(row=raw_row, column=name_col).value
            if raw_roll is None and raw_name is None:
                continue

            avg_range = _get_dynamic_score_range(raw_ws, header_row, raw_row)
            eval_ws.cell(row=out_row, column=1, value=f"={raw_ref}!{roll_ltr}{raw_row}")
            eval_ws.cell(
                row=out_row,
                column=2,
                value=f"={raw_ref}!{pid_ltr}{raw_row}" if pid_ltr else "",
            )
            eval_ws.cell(row=out_row, column=3, value=f"={raw_ref}!{name_ltr}{raw_row}")
            eval_ws.cell(
                row=out_row,
                column=4,
                value=f"=IFERROR(ROUND(AVERAGE({avg_range}),2),0)",
            )
            eval_ws.cell(row=out_row, column=5, value="")
            total_cell = eval_ws.cell(
                row=out_row,
                column=6,
                value=f"=ROUND(D{out_row}+IF(ISNUMBER(E{out_row}),E{out_row},0),2)",
            )
            total_cell.font = TOTAL_FONT
            out_row += 1

        col_widths = [12, 14, 28, 15, 20, 18]
    else:
        weights = THEORY_WEIGHTS.get(theory_ise_total, THEORY_WEIGHTS[30])
        ca_max = weights["ca"]
        att_max = weights["attendance"]
        mse_max = weights["mse"]
        total_max = int(weights["total"])

        headers = [
            "Roll No.",
            "PID No.",
            "Name",
            f"Scaled Assignments ({ca_max:g})",
            f"Attendance ({att_max:g})",
            f"MSE ({mse_max:g})",
            f"Total ISE ({total_max})",
        ]
        for idx, h in enumerate(headers, start=1):
            _style_header_cell(eval_ws.cell(row=1, column=idx, value=h))

        out_row = 2
        for raw_row in range(header_row + 1, raw_ws.max_row + 1):
            raw_roll = raw_ws.cell(row=raw_row, column=roll_col).value
            raw_name = raw_ws.cell(row=raw_row, column=name_col).value
            if raw_roll is None and raw_name is None:
                continue

            avg_range = _get_dynamic_score_range(raw_ws, header_row, raw_row)
            eval_ws.cell(row=out_row, column=1, value=f"={raw_ref}!{roll_ltr}{raw_row}")
            eval_ws.cell(
                row=out_row,
                column=2,
                value=f"={raw_ref}!{pid_ltr}{raw_row}" if pid_ltr else "",
            )
            eval_ws.cell(row=out_row, column=3, value=f"={raw_ref}!{name_ltr}{raw_row}")
            eval_ws.cell(
                row=out_row,
                column=4,
                value=f"=IFERROR(ROUND((AVERAGE({avg_range})/10)*{ca_max},2),0)",
            )
            eval_ws.cell(row=out_row, column=5, value="")
            eval_ws.cell(row=out_row, column=6, value="")
            total_cell = eval_ws.cell(
                row=out_row,
                column=7,
                value=f"=ROUND(SUM(D{out_row}:F{out_row}),2)",
            )
            total_cell.font = TOTAL_FONT
            out_row += 1

        col_widths = [12, 14, 28, 24, 16, 14, 16]

    for idx, width in enumerate(col_widths, start=1):
        eval_ws.column_dimensions[get_column_letter(idx)].width = width
    eval_ws.freeze_panes = "D2"

    return eval_ws, True


def preview_workbook_update(
    xlsx_bytes: bytes,
    roll_no: str | None,
    name: str | None,
    item_label: str,
    name_threshold: float = 70.0,
) -> WorkbookPreview:
    """Inspect a workbook without modifying it to show match status before saving."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    raw_ws = _find_sheet_ci(wb, RAW_SHEET_NAME)
    if raw_ws is None:
        if len(wb.sheetnames) == 1:
            raw_ws = wb.active
        else:
            return WorkbookPreview(
                student_match=StudentMatch(row_idx=None, method="not_found", score=0.0),
                item_label=item_label.strip(),
                is_new_column=True,
                existing_mark=None,
                score_column_count=0,
            )

    header_row, indices = find_header_row(raw_ws)
    match = find_student_row(
        raw_ws, roll_no, name, header_row=header_row, indices=indices, name_threshold=name_threshold
    )
    item_col = _find_item_column(raw_ws, item_label, header_row=header_row)
    existing_mark = None
    if match.row_idx is not None and item_col is not None:
        existing_mark = raw_ws.cell(row=match.row_idx, column=item_col).value

    return WorkbookPreview(
        student_match=match,
        item_label=item_label.strip(),
        is_new_column=item_col is None,
        existing_mark=existing_mark,
        score_column_count=len(get_score_column_indices(raw_ws, header_row=header_row)),
    )


def update_workbook_bytes(
    xlsx_bytes: bytes,
    record: dict[str, Any],
    add_if_missing: bool = True,
    theory_ise_total: int = 30,
    name_threshold: float = 70.0,
) -> UpdateResult:
    """Update Raw_Marks and auto-create Evaluation (if missing) inside an .xlsx file in memory."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    raw_ws = ensure_raw_marks_sheet(wb)
    header_row, indices = find_header_row(raw_ws)

    roll_no = record.get("roll_no")
    name = record.get("name")
    batch = record.get("batch")
    dept = record.get("dept")
    class_name = record.get("class_name")
    sem = record.get("sem")
    subject_type = record.get("subject_type") or "Practical"
    item_label = (record.get("item_label") or "Item 1").strip()
    marks = record.get("marks")

    roll_col = indices["roll"] or 1
    name_col = indices["name"] or (3 if indices["pid"] else 2)

    match = find_student_row(
        raw_ws, roll_no, name, header_row=header_row, indices=indices, name_threshold=name_threshold
    )
    if match.row_idx is not None:
        target_row = match.row_idx
        match_method: Literal["roll_no", "fuzzy_name", "new_row"] = match.method
        match_score = match.score
        matched_roll = match.matched_roll
        matched_name = match.matched_name
    elif add_if_missing:
        target_row = max(raw_ws.max_row, header_row) + 1
        raw_ws.cell(row=target_row, column=roll_col, value=roll_no or "")
        raw_ws.cell(row=target_row, column=name_col, value=name or "")
        for col in range(1, raw_ws.max_column + 1):
            key = _clean_header_key(raw_ws.cell(row=header_row, column=col).value)
            if key in BATCH_HEADER_CANDIDATES and batch:
                raw_ws.cell(row=target_row, column=col, value=batch)
            elif key in {"dept", "department"} and dept:
                raw_ws.cell(row=target_row, column=col, value=dept)
            elif key in {"class", "class name"} and class_name:
                raw_ws.cell(row=target_row, column=col, value=class_name)
            elif key in {"sem", "semester"} and sem:
                raw_ws.cell(row=target_row, column=col, value=sem)

        match_method = "new_row"
        match_score = 0.0
        matched_roll = roll_no
        matched_name = name
    else:
        raise ValueError(
            f"Student not found for Roll No. '{roll_no}' / Name '{name}'."
        )

    item_col, is_new_col = find_or_create_item_column(raw_ws, item_label, header_row=header_row)
    if marks is not None:
        raw_ws.cell(row=target_row, column=item_col, value=float(marks))

    _, eval_created = ensure_evaluation_sheet(
        wb,
        raw_ws,
        subject_type=subject_type,
        theory_ise_total=theory_ise_total,
        header_row=header_row,
        indices=indices,
    )

    output = io.BytesIO()
    wb.save(output)
    score_cols = [get_column_letter(c) for c in get_score_column_indices(raw_ws, header_row=header_row)]

    return UpdateResult(
        xlsx_bytes=output.getvalue(),
        row_idx=target_row,
        match_method=match_method,
        match_score=match_score,
        matched_name=matched_name,
        matched_roll=matched_roll,
        item_label=item_label,
        column_letter=get_column_letter(item_col),
        is_new_column=is_new_col,
        marks_written=float(marks) if marks is not None else None,
        score_columns=score_cols,
        eval_sheet_created=eval_created,
    )
