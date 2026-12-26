"""Cover page OCR and structured data extraction using Gemini Vision."""

from __future__ import annotations

import os
import re
import time
from typing import Literal

from pydantic import BaseModel, Field, field_validator

DEFAULT_MODEL = "gemini-3.5-flash-lite"  # Swap to "gemini-3.8-flash" for very messy handwriting


class CoverPageData(BaseModel):
    """Structured fields extracted from an SFIT assignment/experiment cover page."""

    dept: str | None = Field(
        default=None,
        description="Department abbreviation, e.g. AIML, COMP, IT, EXTC, DS, ECS.",
    )
    class_name: str | None = Field(
        default=None,
        description="Academic year/class abbreviation, e.g. FE, SE, TE, BE.",
    )
    sem: str | None = Field(
        default=None,
        description="Semester numeral, e.g. I, II, III, IV, V, VI, VII, VIII.",
    )
    name: str | None = Field(
        default=None,
        description="Full student name as written on the cover page.",
    )
    roll_no: str | None = Field(
        default=None,
        description="Student roll number or PID, e.g. 221014, 15, A-23.",
    )
    batch: str | None = Field(
        default=None,
        description="Lab/practical batch if written, e.g. A, B, C, B1, B2.",
    )
    subject: str | None = Field(
        default=None,
        description="Subject name or standard abbreviation, e.g. DBMS, ML, OS, AI.",
    )
    subject_type: Literal["Theory", "Practical"] = Field(
        default="Practical",
        description=(
            "'Theory' for Assignments, Tutorials, or Module work (max 10 marks). "
            "'Practical' for Experiments, Labs, or Practical write-ups (max 15 marks)."
        ),
    )
    item_label: str | None = Field(
        default=None,
        description=(
            "Short, clean column header such as 'Exp 8', 'Module 5', 'Assign 2', or 'Tut 1'."
        ),
    )
    title: str | None = Field(
        default=None,
        description=(
            "Text written on the TITLE: line (used to infer module/assignment label if "
            "TUTORIAL / ASSIGNMENT NO.: is blank)."
        ),
    )
    marks: float | None = Field(
        default=None,
        description=(
            "Handwritten total marks from 'MARKS:' (Theory) or 'TOTAL MARKS:' (Practical). "
            "Return null if blank or illegible."
        ),
    )

    @field_validator("dept", "class_name", "sem", "batch", mode="before")
    @classmethod
    def _clean_short_code(cls, value: str | None) -> str | None:
        if value is None:
            return None
        cleaned = " ".join(str(value).strip().split())
        return cleaned.upper() if cleaned else None

    @field_validator("name", "roll_no", "subject", "item_label", "title", mode="before")
    @classmethod
    def _clean_text(cls, value: str | None) -> str | None:
        if value is None:
            return None
        cleaned = " ".join(str(value).strip().split())
        return cleaned if cleaned else None


EXTRACTION_PROMPT = """Extract handwritten fields from this St. Francis Institute of Technology (SFIT) cover page into JSON.

Recognize the exact SFIT layout first:

1. Theory / Assignment Cover Page
   - Printed labels: CLASS:, SEM:, NAME:, ROLL NO:, BATCH:, SUBJECT:, TUTORIAL / ASSIGNMENT NO.:, TITLE:, MARKS:.
   - Set subject_type = "Theory" (max 10 marks).
   - Split CLASS: (e.g., "TE AIML") into class_name ("TE") and dept ("AIML").
   - Set title to the text on the TITLE: line.
   - Set item_label from TUTORIAL / ASSIGNMENT NO.: if filled; otherwise extract the module/assignment identifier from TITLE: (e.g., "ISE-2 CA ASSIGNMENT - MODULE 5" -> "Module 5").
   - Extract marks directly from the MARKS: line (numeric numerator only, e.g., "8/10" -> 8). Leave null if blank.

2. Practical / Experiment Cover Page
   - Printed labels: CLASS / BATCH: (combined on one line, e.g., "TE AIML / B1"), SEM:, NAME:, ROLL NO:, SUBJECT:, EXPERIMENT NO.:, TITLE:, a "Correction Parameters" table, and TOTAL MARKS:.
   - Set subject_type = "Practical" (max 15 marks).
   - Split CLASS / BATCH: cleanly into class_name ("TE"), dept ("AIML"), and batch ("B1").
   - Set title to the text on the TITLE: line.
   - Set item_label to "Exp <number>" from EXPERIMENT NO.: (e.g., 8 -> "Exp 8").
   - Ignore the Correction Parameters table completely and extract marks directly from the TOTAL MARKS: line (numeric numerator only, e.g., "13.5/15" -> 13.5). Leave null if blank.

Common rules:
- sem: Semester in Roman numerals if possible (e.g., I, II, III, IV, V, VI, VII, VIII).
- name: Student's full name as written.
- roll_no: Student's roll number (exact digits/text written).
- subject: Subject name or abbreviation (e.g., DL, NLP, Deep Learning, Natural Language Processing, GenAI).
- If any field is missing or completely illegible, return null. Do not invent values.
"""


def get_max_marks(subject_type: str) -> float:
    """Return maximum allowed marks for the given subject type."""
    return 15.0 if subject_type == "Practical" else 10.0


def split_class_dept_batch(
    class_name: str | None,
    dept: str | None,
    batch: str | None,
) -> tuple[str | None, str | None, str | None]:
    """Deterministically split combined strings like 'TE AIML / B1' into class, dept, batch."""
    cls_val = (class_name or "").strip().upper() or None
    dept_val = (dept or "").strip().upper() or None
    batch_val = (batch or "").strip().upper() or None

    if cls_val and "/" in cls_val:
        left, right = [part.strip() for part in cls_val.split("/", 1)]
        cls_val = left or None
        if right and not batch_val:
            batch_val = right

    if cls_val:
        tokens = cls_val.split()
        if len(tokens) >= 2 and not dept_val:
            cls_val = tokens[0]
            dept_val = " ".join(tokens[1:])

    return cls_val, dept_val, batch_val


def parse_item_label_from_title(title: str | None) -> str | None:
    """Extract a clean module/assignment/tutorial/experiment label from a TITLE: string."""
    if not title:
        return None
    patterns = [
        (r"(?i)\b(?:module|mod\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(\d+[a-z]?)\b", r"Module \1"),
        (r"(?i)\b(?:experiment|expt\.?|exp\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(\d+[a-z]?)\b", r"Exp \1"),
        (r"(?i)\b(?:assignment|assign\.?|assg\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(\d+[a-z]?)\b", r"Assign \1"),
        (r"(?i)\b(?:tutorial|tut\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(\d+[a-z]?)\b", r"Tut \1"),
    ]
    for pattern, replacement in patterns:
        match = re.search(pattern, title)
        if match:
            return re.sub(pattern, replacement, match.group(0))
    return None


def normalize_item_label(
    label: str | None,
    subject_type: str = "Practical",
    title: str | None = None,
) -> str:
    """Normalize verbose cover-page item numbers/titles into short Excel column headers."""
    text = " ".join(label.strip().split()) if label and label.strip() else ""

    if not text:
        from_title = parse_item_label_from_title(title)
        if from_title:
            return from_title
        return "Exp 1" if subject_type == "Practical" else "Module 1"

    # Bare numeric label like "8" -> "Exp 8" (Practical) or "Module 8" (Theory)
    if re.fullmatch(r"\d+[a-zA-Z]?", text):
        prefix = "Exp" if subject_type == "Practical" else "Module"
        return f"{prefix} {text}"

    # Check if the model copied a long title (e.g., "ISE-2 CA ASSIGNMENT - MODULE 5")
    if len(text.split()) > 3:
        from_text = parse_item_label_from_title(text)
        if from_text:
            return from_text

    patterns = [
        (r"(?i)^(?:experiment|expt\.?|exp\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(.+)$", r"Exp \1"),
        (r"(?i)^(?:module|mod\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(.+)$", r"Module \1"),
        (r"(?i)^(?:assignment|assign\.?|assg\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(.+)$", r"Assign \1"),
        (r"(?i)^(?:tutorial|tut\.?)\s*(?:no\.?|number|#)?\s*[-:]?\s*(.+)$", r"Tut \1"),
    ]
    for pattern, replacement in patterns:
        if re.match(pattern, text):
            text = re.sub(pattern, replacement, text)
            break

    return text[:40].strip()


def finalize_extracted_data(data: CoverPageData) -> CoverPageData:
    """Apply deterministic SFIT post-processing (CLASS/BATCH split and item_label parsing)."""
    data.class_name, data.dept, data.batch = split_class_dept_batch(
        data.class_name, data.dept, data.batch
    )
    data.item_label = normalize_item_label(
        data.item_label,
        subject_type=data.subject_type,
        title=data.title,
    )
    return data


def _is_retryable_error(exc: Exception) -> bool:
    message = str(exc).lower()
    retry_tokens = ("503", "unavailable", "429", "rate limit", "deadline", "timeout", "overloaded")
    return any(token in message for token in retry_tokens)


def extract_cover_page(
    image_bytes: bytes,
    mime_type: str = "image/jpeg",
    api_key: str | None = None,
    model: str = DEFAULT_MODEL,
    max_retries: int = 3,
) -> CoverPageData:
    """Send a cover page image to Gemini Vision and return structured CoverPageData."""
    if not image_bytes:
        raise ValueError("No image bytes provided for extraction.")

    resolved_key = api_key or os.getenv("GEMINI_API_KEY")
    if not resolved_key:
        raise RuntimeError(
            "GEMINI_API_KEY is not set. Add it to your environment or .env file."
        )

    from google import genai
    from google.genai import types

    client = genai.Client(api_key=resolved_key)
    image_part = types.Part.from_bytes(data=image_bytes, mime_type=mime_type)
    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=CoverPageData,
        temperature=0.0,
    )

    last_error: Exception | None = None
    for attempt in range(1, max_retries + 1):
        try:
            response = client.models.generate_content(
                model=model,
                contents=[EXTRACTION_PROMPT, image_part],
                config=config,
            )
            if getattr(response, "text", None):
                data = CoverPageData.model_validate_json(response.text)
            elif getattr(response, "parsed", None) is not None:
                data = CoverPageData.model_validate(response.parsed)
            else:
                raise RuntimeError("Gemini returned an empty response.")

            return finalize_extracted_data(data)
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            if attempt < max_retries and _is_retryable_error(exc):
                time.sleep(1.5 * attempt)
                continue
            raise RuntimeError(f"Failed to extract cover page data: {exc}") from exc

    raise RuntimeError(f"Failed to extract cover page data: {last_error}")
