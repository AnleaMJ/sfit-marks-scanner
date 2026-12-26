"""Mobile-first Gradio 6 app for scanning SFIT header/cover pages and syncing marks to Excel."""

from __future__ import annotations

import mimetypes
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
import gradio as gr

from drive_excel import (
    DriveFile,
    download_xlsx,
    get_drive_service,
    list_local_xlsx_files,
    list_xlsx_files,
    match_drive_file,
    preview_workbook_update,
    read_local_xlsx,
    update_workbook_bytes,
    upload_xlsx_in_place,
    write_local_xlsx,
)
from extractor import CoverPageData, extract_cover_page, get_max_marks

load_dotenv()

TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"

CUSTOM_CSS = """
.gradio-container {
    max-width: 720px !important;
    margin: 0 auto !important;
    padding: 0.75rem !important;
}
.sfit-header {
    background: linear-gradient(135deg, #163a5f 0%, #245d8f 100%);
    color: #ffffff;
    padding: 1rem 1.2rem;
    border-radius: 0.85rem;
    margin-bottom: 0.5rem;
}
.sfit-header h1 {
    margin: 0 !important;
    font-size: 1.4rem !important;
    color: #ffffff !important;
}
.sfit-header p {
    margin: 0.25rem 0 0 0 !important;
    font-size: 0.9rem !important;
    opacity: 0.92;
}
.sfit-pill {
    display: inline-block;
    padding: 0.18rem 0.6rem;
    border-radius: 999px;
    font-size: 0.78rem;
    font-weight: 600;
    margin-right: 0.4rem;
    margin-top: 0.2rem;
}
.pill-ok { background: rgba(25, 135, 84, 0.18); color: #198754; }
.pill-warn { background: rgba(255, 193, 7, 0.24); color: #b58100; }
.pill-info { background: rgba(13, 110, 253, 0.16); color: #0d6efd; }
"""


def _default_local_mode() -> bool:
    if "--local" in sys.argv:
        return True
    return os.getenv("LOCAL_MODE", "").strip().lower() in {"1", "true", "yes", "on"}


def _status_html(local_mode: bool) -> str:
    has_gemini = bool(os.getenv("GEMINI_API_KEY"))
    has_drive = bool(
        os.getenv("GCP_SERVICE_ACCOUNT_JSON")
        or os.path.isfile("service_account.json")
        or (Path(__file__).resolve().parent / "service_account.json").is_file()
    )
    gemini_pill = (
        '<span class="sfit-pill pill-ok">Gemini Ready</span>'
        if has_gemini
        else '<span class="sfit-pill pill-warn">GEMINI_API_KEY Missing</span>'
    )
    if local_mode:
        storage_pill = '<span class="sfit-pill pill-info">Local Mode (templates/)</span>'
    elif has_drive:
        storage_pill = '<span class="sfit-pill pill-ok">Drive Credentials Ready</span>'
    else:
        storage_pill = '<span class="sfit-pill pill-warn">Drive Creds Missing</span>'

    subtitle = (
        "Scan handwritten header / cover pages → verify → save to local templates/"
        if local_mode
        else "Scan handwritten header / cover pages → verify → sync to Google Drive Excel"
    )
    return (
        f'<div class="sfit-header"><h1>SFIT Marks Scanner</h1><p>{subtitle}</p></div>'
        f"<div>{gemini_pill}{storage_pill}</div>"
    )


def _fetch_workbooks(local_mode: bool, folder_id: str) -> tuple[list[DriveFile], str | None]:
    try:
        if local_mode:
            return list_local_xlsx_files(TEMPLATES_DIR), None
        service = get_drive_service()
        return list_xlsx_files(service, folder_id=folder_id.strip() or None), None
    except Exception as exc:  # noqa: BLE001
        return [], str(exc)


def _format_choices(
    files: list[DriveFile],
    class_name: str,
    dept: str,
    subject: str,
    subject_type: str,
) -> tuple[list[tuple[str, str]], str | None, str]:
    if not files:
        return [], None, "No `.xlsx` files found."
    ranked = match_drive_file(
        files,
        class_name=class_name or None,
        dept=dept or None,
        subject=subject or None,
        subject_type=subject_type or None,
    )
    choices = [(f"{f.name} ({score:.0f}% match)", f.id) for f, score in ranked]
    best_file, best_score = ranked[0]
    hint = (
        f"**Auto-matched:** `{best_file.name}` ({best_score:.0f}%)"
        if best_score >= 65
        else f"**Low confidence match ({best_score:.0f}%):** please confirm the target workbook."
    )
    return choices, best_file.id, hint


def _read_workbook_bytes(local_mode: bool, file_id: str) -> bytes:
    if local_mode:
        return read_local_xlsx(file_id)
    service = get_drive_service()
    return download_xlsx(service, file_id)


def _refresh_workbooks_action(
    local_mode: bool,
    folder_id: str,
    class_name: str,
    dept: str,
    subject: str,
    subject_type: str,
):
    files, error = _fetch_workbooks(local_mode, folder_id)
    header = _status_html(local_mode)
    if error:
        return (
            header,
            files,
            gr.update(choices=[], value=None),
            f"⚠️ Storage error: {error}",
        )
    choices, selected, match_hint = _format_choices(files, class_name, dept, subject, subject_type)
    source_name = "templates/" if local_mode else "Google Drive"
    if not files:
        hint = (
            "Run `python scripts/generate_templates.py` to generate starter `.xlsx` files."
            if local_mode
            else "Share your Excel folder with the Service Account email (Editor access)."
        )
        return header, files, gr.update(choices=[], value=None), f"No `.xlsx` files found in {source_name}. {hint}"
    return (
        header,
        files,
        gr.update(choices=choices, value=selected),
        f"Loaded **{len(files)}** workbook(s) from {source_name}. {match_hint}",
    )


def _rematch_action(
    files: list[DriveFile],
    class_name: str,
    dept: str,
    subject: str,
    subject_type: str,
):
    choices, selected, match_hint = _format_choices(files, class_name, dept, subject, subject_type)
    return gr.update(choices=choices, value=selected), match_hint


def _toggle_type_ui(subject_type: str):
    max_marks = get_max_marks(subject_type)
    return (
        gr.update(label=f"Marks (out of {max_marks:g})", maximum=float(max_marks)),
        gr.update(visible=(subject_type == "Theory")),
    )


def _extract_action(
    image_path: str | None,
    model_name: str,
    local_mode: bool,
    folder_id: str,
    files: list[DriveFile],
    default_ise_label: str,
):
    if not image_path:
        return (
            "Please take a photo or upload a header/cover page image first.",
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            files,
            gr.update(),
            "",
        )

    mime_type = mimetypes.guess_type(image_path)[0] or "image/jpeg"
    image_bytes = Path(image_path).read_bytes()

    try:
        data: CoverPageData = extract_cover_page(
            image_bytes,
            mime_type=mime_type,
            model=model_name,
        )
    except Exception as exc:  # noqa: BLE001
        return (
            f"❌ Extraction failed: {exc}",
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            gr.update(),
            files,
            gr.update(),
            "",
        )

    # Auto-load workbooks if not loaded yet
    storage_note = ""
    if not files:
        loaded_files, err = _fetch_workbooks(local_mode, folder_id)
        if err:
            storage_note = f"⚠️ Storage error: {err}"
        else:
            files = loaded_files

    max_marks = get_max_marks(data.subject_type)
    marks_val = min(float(data.marks), float(max_marks)) if data.marks is not None else 0.0
    default_label = data.item_label or ("Exp 1" if data.subject_type == "Practical" else "Module 1")

    choices, selected, match_hint = _format_choices(
        files,
        data.class_name or "",
        data.dept or "",
        data.subject or "",
        data.subject_type,
    )
    if storage_note:
        match_hint = storage_note

    return (
        f"✅ Extracted **{data.subject_type}** header page — verify below and tap Save.",
        data.subject_type,
        data.roll_no or "",
        data.batch or "",
        data.name or "",
        data.dept or "",
        data.class_name or "",
        data.sem or "",
        data.subject or "",
        default_label,
        gr.update(
            value=marks_val,
            label=f"Marks (out of {max_marks:g})",
            maximum=float(max_marks),
        ),
        data.marks is None,
        gr.update(visible=(data.subject_type == "Theory"), value=default_ise_label),
        files,
        gr.update(choices=choices, value=selected),
        match_hint,
    )


def _preview_action(
    local_mode: bool,
    file_id: str | None,
    roll_no: str,
    name: str,
    item_label: str,
) -> str:
    if not file_id:
        return "⚠️ Select a target `.xlsx` workbook first."
    if not item_label.strip():
        return "⚠️ Enter a Column Header (`item_label`) first."
    try:
        raw_bytes = _read_workbook_bytes(local_mode, file_id)
        preview = preview_workbook_update(
            raw_bytes,
            roll_no=roll_no or None,
            name=name or None,
            item_label=item_label.strip(),
        )
        sm = preview.student_match
        if sm.method == "roll_no":
            row_msg = f"Matched **Row {sm.row_idx}** by Roll No. (`{sm.matched_roll}` — {sm.matched_name or 'No name'})."
        elif sm.method == "fuzzy_name":
            row_msg = f"Matched **Row {sm.row_idx}** by Fuzzy Name ({sm.score:.0f}%: `{sm.matched_name}`, Roll `{sm.matched_roll}`)."
        else:
            row_msg = "No matching student row found — will append a new row if enabled."

        if preview.is_new_column:
            col_msg = f"Column `{preview.item_label}` will be **created** at the end of `Raw_Marks`."
        else:
            col_msg = f"Column `{preview.item_label}` already exists (current value: `{preview.existing_mark}`)."
        return f"ℹ️ {row_msg} {col_msg}"
    except Exception as exc:  # noqa: BLE001
        return f"❌ Could not preview workbook: {exc}"


def _parse_ise_total(label: str) -> int:
    return 40 if "40" in (label or "") else 30


def _save_action(
    local_mode: bool,
    files: list[DriveFile],
    file_id: str | None,
    subject_type: str,
    roll_no: str,
    batch: str,
    name: str,
    dept: str,
    class_name: str,
    sem: str,
    subject: str,
    item_label: str,
    marks: float | None,
    leave_blank: bool,
    ise_label: str,
    add_if_missing: bool,
    history: list[list[Any]],
):
    if not file_id:
        return "⚠️ Please select a target `.xlsx` workbook first.", history, history
    if not item_label.strip():
        return "⚠️ Please enter a Column Header (`item_label`).", history, history

    file_name = next((f.name for f in files if f.id == file_id), Path(file_id).name)
    marks_to_save = None if leave_blank else float(marks or 0.0)
    theory_ise_total = _parse_ise_total(ise_label)

    record = {
        "dept": dept.strip() or None,
        "class_name": class_name.strip() or None,
        "sem": sem.strip() or None,
        "name": name.strip() or None,
        "roll_no": roll_no.strip() or None,
        "batch": batch.strip() or None,
        "subject": subject.strip() or None,
        "subject_type": subject_type,
        "item_label": item_label.strip(),
        "marks": marks_to_save,
    }

    try:
        if local_mode:
            current_bytes = read_local_xlsx(file_id)
            result = update_workbook_bytes(
                current_bytes,
                record=record,
                add_if_missing=add_if_missing,
                theory_ise_total=theory_ise_total,
            )
            write_local_xlsx(file_id, result.xlsx_bytes)
        else:
            service = get_drive_service()
            current_bytes = download_xlsx(service, file_id)
            result = update_workbook_bytes(
                current_bytes,
                record=record,
                add_if_missing=add_if_missing,
                theory_ise_total=theory_ise_total,
            )
            upload_xlsx_in_place(service, file_id, result.xlsx_bytes)

        col_note = "new column" if result.is_new_column else "existing column"
        eval_note = (
            " Evaluation tab auto-created."
            if result.eval_sheet_created
            else " Existing Evaluation tab preserved."
        )
        new_row = [
            datetime.now().strftime("%H:%M:%S"),
            file_name,
            result.matched_roll or roll_no,
            result.matched_name or name,
            result.item_label,
            "—" if result.marks_written is None else result.marks_written,
            result.match_method,
        ]
        updated_history = ([new_row] + list(history or []))[:25]
        msg = (
            f"✅ Saved `{result.marks_written}` to **{file_name}** "
            f"(Row {result.row_idx} via `{result.match_method}`, "
            f"Col {result.column_letter} `{result.item_label}` — {col_note}).{eval_note}"
        )
        return msg, updated_history, updated_history
    except Exception as exc:  # noqa: BLE001
        target = "local workbook" if local_mode else "Google Drive"
        return f"❌ Failed to save to {target}: {exc}", history, history


def build_demo() -> gr.Blocks:
    initial_local = _default_local_mode()

    with gr.Blocks(title="SFIT Marks Scanner") as demo:
        files_state = gr.State([])
        history_state = gr.State([])

        header_html = gr.HTML(_status_html(initial_local))

        with gr.Accordion("Settings & Storage", open=False):
            local_mode = gr.Checkbox(
                label="Local Mode (read/write templates/ folder instead of Google Drive)",
                value=initial_local,
            )
            folder_id = gr.Textbox(
                label="Google Drive Folder ID (optional)",
                value=os.getenv("GOOGLE_DRIVE_FOLDER_ID", ""),
                placeholder="Leave blank to list all shared .xlsx files",
            )
            with gr.Row():
                model_choice = gr.Dropdown(
                    label="Gemini Vision Model",
                    choices=["gemini-3.5-flash-lite", "gemini-3.8-flash"],
                    value="gemini-3.5-flash-lite",
                )
                default_ise = gr.Dropdown(
                    label="Default Theory ISE",
                    choices=["ISE 30 (CA 12.5 + Att 2.5 + MSE 15)", "ISE 40 (CA 15 + Att 5 + MSE 20)"],
                    value="ISE 30 (CA 12.5 + Att 2.5 + MSE 15)",
                )
            refresh_btn = gr.Button("Refresh Workbooks")
            gr.Markdown("*Existing `Evaluation` tabs and custom faculty formulas are always preserved.*")

        gr.Markdown("### 1. Capture Header / Cover Page")
        image_input = gr.Image(
            label="Take a photo or upload image",
            sources=["upload", "webcam"],
            type="filepath",
        )
        extract_btn = gr.Button("Scan Header Page with Gemini", variant="primary", size="lg")
        extract_status = gr.Markdown("")

        gr.Markdown("### 2. Verify & Save")
        with gr.Group():
            subject_type = gr.Radio(
                label="Subject Type",
                choices=["Practical", "Theory"],
                value="Practical",
            )
            with gr.Row():
                roll_no = gr.Textbox(label="Roll No.", placeholder="e.g., 05")
                batch = gr.Textbox(label="Batch", placeholder="e.g., B1")
            student_name = gr.Textbox(label="Student Name", placeholder="Full name")
            with gr.Row():
                dept = gr.Textbox(label="Dept", placeholder="e.g., AIML")
                class_name = gr.Textbox(label="Class", placeholder="e.g., TE")
                sem = gr.Textbox(label="Sem", placeholder="e.g., V")
            subject = gr.Textbox(label="Subject", placeholder="e.g., DL, NLP, Deep Learning")
            with gr.Row():
                item_label = gr.Textbox(
                    label="Column Header (item_label)",
                    placeholder="e.g., Exp 8 or Module 5",
                )
                marks = gr.Number(
                    label="Marks (out of 15)",
                    value=0.0,
                    minimum=0.0,
                    maximum=15.0,
                    step=0.5,
                )
            leave_blank = gr.Checkbox(label="Leave marks blank (null)", value=False)
            ise_scheme = gr.Radio(
                label="Theory Evaluation Weightage",
                choices=[
                    "ISE 30 (CA 12.5 + Att 2.5 + MSE 15)",
                    "ISE 40 (CA 15 + Att 5 + MSE 20)",
                ],
                value="ISE 30 (CA 12.5 + Att 2.5 + MSE 15)",
                visible=False,
            )

            target_file = gr.Dropdown(
                label="Target Excel Workbook (.xlsx)",
                choices=[],
                value=None,
                interactive=True,
            )
            match_status = gr.Markdown("")
            with gr.Row():
                rematch_btn = gr.Button("Re-match Workbook")
                preview_btn = gr.Button("Preview Match")
            preview_status = gr.Markdown("")
            add_if_missing = gr.Checkbox(
                label="Add new student row if not found in Raw_Marks",
                value=True,
            )
            save_btn = gr.Button("Confirm & Save Marks", variant="primary", size="lg")
            save_status = gr.Markdown("")

        with gr.Accordion("Recent Scans", open=False):
            history_table = gr.Dataframe(
                headers=["Time", "File", "Roll", "Name", "Item", "Marks", "Match"],
                datatype=["str", "str", "str", "str", "str", "str", "str"],
                interactive=False,
            )

        # Wire events
        local_mode.change(
            fn=_refresh_workbooks_action,
            inputs=[local_mode, folder_id, class_name, dept, subject, subject_type],
            outputs=[header_html, files_state, target_file, match_status],
        )
        refresh_btn.click(
            fn=_refresh_workbooks_action,
            inputs=[local_mode, folder_id, class_name, dept, subject, subject_type],
            outputs=[header_html, files_state, target_file, match_status],
        )
        subject_type.change(
            fn=_toggle_type_ui,
            inputs=[subject_type],
            outputs=[marks, ise_scheme],
        )
        extract_btn.click(
            fn=_extract_action,
            inputs=[image_input, model_choice, local_mode, folder_id, files_state, default_ise],
            outputs=[
                extract_status,
                subject_type,
                roll_no,
                batch,
                student_name,
                dept,
                class_name,
                sem,
                subject,
                item_label,
                marks,
                leave_blank,
                ise_scheme,
                files_state,
                target_file,
                match_status,
            ],
        )
        rematch_btn.click(
            fn=_rematch_action,
            inputs=[files_state, class_name, dept, subject, subject_type],
            outputs=[target_file, match_status],
        )
        preview_btn.click(
            fn=_preview_action,
            inputs=[local_mode, target_file, roll_no, student_name, item_label],
            outputs=[preview_status],
        )
        save_btn.click(
            fn=_save_action,
            inputs=[
                local_mode,
                files_state,
                target_file,
                subject_type,
                roll_no,
                batch,
                student_name,
                dept,
                class_name,
                sem,
                subject,
                item_label,
                marks,
                leave_blank,
                ise_scheme,
                add_if_missing,
                history_state,
            ],
            outputs=[save_status, history_state, history_table],
        )
        demo.load(
            fn=_refresh_workbooks_action,
            inputs=[local_mode, folder_id, class_name, dept, subject, subject_type],
            outputs=[header_html, files_state, target_file, match_status],
        )

    return demo


demo = build_demo()

if __name__ == "__main__":
    demo.launch(theme=gr.themes.Soft(), css=CUSTOM_CSS)
