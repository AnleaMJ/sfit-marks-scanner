"""Mobile-first Streamlit app for scanning SFIT cover pages and updating Drive Excel files."""

from __future__ import annotations

import hashlib
import json
import os
import sys
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
import streamlit as st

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


def _sync_streamlit_secrets_to_env() -> None:
    """Mirror Streamlit Community Cloud secrets into os.environ without overwriting existing env vars."""
    try:
        secrets = st.secrets
    except Exception:  # noqa: BLE001
        return

    for key in ("GEMINI_API_KEY", "GCP_SERVICE_ACCOUNT_JSON", "GOOGLE_DRIVE_FOLDER_ID", "LOCAL_MODE"):
        if os.getenv(key):
            continue
        try:
            if key in secrets:
                val = secrets[key]
                if isinstance(val, str):
                    os.environ[key] = val
                elif hasattr(val, "to_dict"):
                    os.environ[key] = json.dumps(val.to_dict())
                elif isinstance(val, dict):
                    os.environ[key] = json.dumps(val)
                else:
                    os.environ[key] = str(val)
        except Exception:  # noqa: BLE001
            continue


_sync_streamlit_secrets_to_env()

TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"


def _default_local_mode() -> bool:
    if "--local" in sys.argv:
        return True
    return os.getenv("LOCAL_MODE", "").strip().lower() in {"1", "true", "yes", "on"}

st.set_page_config(
    page_title="SFIT Marks Scanner",
    page_icon="📝",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# Mobile-first CSS: clean cards, generous tap targets, tight padding
st.markdown(
    """
    <style>
    .block-container {
        max-width: 680px;
        padding-top: 1.1rem;
        padding-bottom: 3rem;
        padding-left: 0.9rem;
        padding-right: 0.9rem;
    }
    .stButton > button, .stFormSubmitButton > button {
        width: 100%;
        min-height: 3rem;
        border-radius: 0.65rem;
        font-weight: 600;
        font-size: 1rem;
    }
    .app-header {
        background: linear-gradient(135deg, #163a5f 0%, #245d8f 100%);
        color: #ffffff;
        padding: 1rem 1.15rem;
        border-radius: 0.85rem;
        margin-bottom: 1rem;
    }
    .app-header h2 {
        margin: 0;
        font-size: 1.35rem;
        color: #ffffff;
    }
    .app-header p {
        margin: 0.25rem 0 0 0;
        font-size: 0.88rem;
        opacity: 0.92;
    }
    .status-pill {
        display: inline-block;
        padding: 0.2rem 0.55rem;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 600;
        margin-right: 0.35rem;
        margin-bottom: 0.25rem;
    }
    .pill-ok {
        background: rgba(25, 135, 84, 0.16);
        color: #198754;
    }
    .pill-warn {
        background: rgba(255, 193, 7, 0.22);
        color: #b58100;
    }
    .pill-info {
        background: rgba(13, 110, 253, 0.14);
        color: #0d6efd;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _init_state() -> None:
    defaults = {
        "drive_files": [],
        "drive_loaded": False,
        "drive_error": None,
        "folder_id": os.getenv("GOOGLE_DRIVE_FOLDER_ID", ""),
        "extracted": None,
        "last_image_hash": None,
        "file_bytes_cache": {},
        "scan_history": [],
        "theory_ise_total": 30,
        "gemini_model": "gemini-3.5-flash-lite",
        "local_mode": _default_local_mode(),
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def _credentials_status() -> tuple[bool, bool]:
    has_gemini = bool(os.getenv("GEMINI_API_KEY"))
    has_drive = bool(
        os.getenv("GCP_SERVICE_ACCOUNT_JSON")
        or os.path.isfile("service_account.json")
        or os.path.isfile(os.path.join(os.path.dirname(__file__), "service_account.json"))
    )
    return has_gemini, has_drive


def _refresh_drive_files(force: bool = False) -> None:
    if st.session_state.drive_loaded and not force:
        return
    try:
        if st.session_state.local_mode:
            files = list_local_xlsx_files(TEMPLATES_DIR)
        else:
            service = get_drive_service()
            files = list_xlsx_files(service, folder_id=st.session_state.folder_id or None)
        st.session_state.drive_files = files
        st.session_state.drive_loaded = True
        st.session_state.drive_error = None
        if force:
            st.session_state.file_bytes_cache = {}
    except Exception as exc:  # noqa: BLE001
        st.session_state.drive_error = str(exc)
        st.session_state.drive_loaded = False


def _get_cached_file_bytes(file_id: str) -> bytes:
    cache: dict[str, bytes] = st.session_state.file_bytes_cache
    if file_id not in cache:
        if st.session_state.local_mode:
            cache[file_id] = read_local_xlsx(file_id)
        else:
            service = get_drive_service()
            cache[file_id] = download_xlsx(service, file_id)
    return cache[file_id]


def _render_header() -> None:
    has_gemini, has_drive = _credentials_status()
    gemini_badge = (
        '<span class="status-pill pill-ok">Gemini Ready</span>'
        if has_gemini
        else '<span class="status-pill pill-warn">GEMINI_API_KEY Missing</span>'
    )
    if st.session_state.local_mode:
        storage_badge = '<span class="status-pill pill-info">Local Mode (templates/)</span>'
    elif has_drive:
        storage_badge = '<span class="status-pill pill-ok">Drive Credentials Ready</span>'
    else:
        storage_badge = '<span class="status-pill pill-warn">Drive Creds Missing</span>'

    subtitle = (
        "Scan handwritten header / cover pages &rarr; verify &rarr; save to local templates/"
        if st.session_state.local_mode
        else "Scan handwritten header / cover pages &rarr; verify &rarr; sync to Google Drive Excel"
    )
    st.markdown(
        f"""
        <div class="app-header">
            <h2>SFIT Marks Scanner</h2>
            <p>{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(f"{gemini_badge}{storage_badge}", unsafe_allow_html=True)


def _render_settings() -> None:
    with st.expander("Settings & Storage", expanded=False):
        local_toggle = st.toggle(
            "Local Mode (read/write templates/ folder instead of Google Drive)",
            value=st.session_state.local_mode,
            help="Or launch with `LOCAL_MODE=true` / `streamlit run app.py -- --local`.",
        )
        if local_toggle != st.session_state.local_mode:
            st.session_state.local_mode = local_toggle
            st.session_state.drive_loaded = False
            st.session_state.drive_error = None
            st.session_state.drive_files = []
            st.session_state.file_bytes_cache = {}
            st.session_state.pop("selected_drive_file", None)
            st.rerun()

        folder_input = st.text_input(
            "Google Drive Folder ID (optional)",
            value=st.session_state.folder_id,
            placeholder="Leave blank to list all shared .xlsx files",
            help="Restrict file matching to a specific Drive folder shared with your service account.",
            disabled=st.session_state.local_mode,
        )
        col1, col2 = st.columns(2)
        with col1:
            refresh_label = "Refresh Local Files" if st.session_state.local_mode else "Refresh Drive Files"
            if st.button(refresh_label, use_container_width=True):
                st.session_state.folder_id = folder_input.strip()
                _refresh_drive_files(force=True)
        with col2:
            scheme = st.selectbox(
                "Default Theory ISE",
                options=[30, 40],
                index=0 if st.session_state.theory_ise_total == 30 else 1,
                format_func=lambda v: f"ISE {v}",
            )
            st.session_state.theory_ise_total = scheme

        model_choice = st.selectbox(
            "Gemini Vision Model",
            options=["gemini-3.5-flash-lite", "gemini-3.8-flash"],
            index=0 if st.session_state.gemini_model == "gemini-3.5-flash-lite" else 1,
            help="Switch to gemini-3.8-flash for very messy handwriting.",
        )
        st.session_state.gemini_model = model_choice
        st.caption("Existing `Evaluation` tabs and custom formulas are always preserved.")

        if st.session_state.drive_error:
            st.error(st.session_state.drive_error)
        elif st.session_state.drive_loaded:
            source_label = "templates/" if st.session_state.local_mode else "Google Drive"
            st.caption(
                f"Connected ({source_label}): {len(st.session_state.drive_files)} .xlsx file(s) found."
            )


def _capture_image() -> tuple[bytes | None, str]:
    st.subheader("1. Capture Header / Cover Page")
    tab_cam, tab_upload = st.tabs(["Camera", "Upload Image"])

    image_bytes: bytes | None = None
    mime_type = "image/jpeg"

    with tab_cam:
        cam_file = st.camera_input(
            "Take a clear photo of the cover page",
            label_visibility="collapsed",
        )
        if cam_file is not None:
            image_bytes = cam_file.getvalue()
            mime_type = cam_file.type or "image/jpeg"

    with tab_upload:
        uploaded = st.file_uploader(
            "Upload cover page image",
            type=["jpg", "jpeg", "png", "webp"],
            label_visibility="collapsed",
        )
        if uploaded is not None:
            image_bytes = uploaded.getvalue()
            mime_type = uploaded.type or "image/jpeg"
            st.image(image_bytes, use_container_width=True)

    return image_bytes, mime_type


def _render_verification_card(data: CoverPageData) -> None:
    st.subheader("2. Verify & Save")

    # Auto-load workbooks once local mode is active or Drive credentials are present
    _, has_drive = _credentials_status()
    can_load = st.session_state.local_mode or has_drive
    if can_load and not st.session_state.drive_loaded and not st.session_state.drive_error:
        _refresh_drive_files(force=False)

    drive_files: list[DriveFile] = st.session_state.drive_files

    with st.container(border=True):
        c1, c2 = st.columns([2, 1])
        with c1:
            subject_type = st.radio(
                "Subject Type",
                options=["Practical", "Theory"],
                index=0 if data.subject_type == "Practical" else 1,
                horizontal=True,
                key="edit_subject_type",
            )
        with c2:
            max_marks = get_max_marks(subject_type)
            st.markdown(
                f"<div style='padding-top:1.7rem;font-size:0.9rem;color:#6c757d;'>"
                f"Max Marks: <strong>{max_marks:g}</strong></div>",
                unsafe_allow_html=True,
            )

        r1c1, r1c2 = st.columns([2, 1])
        with r1c1:
            roll_no = st.text_input("Roll No.", value=data.roll_no or "", key="edit_roll")
        with r1c2:
            batch = st.text_input("Batch", value=data.batch or "", key="edit_batch")

        name = st.text_input("Student Name", value=data.name or "", key="edit_name")

        r2c1, r2c2, r2c3 = st.columns(3)
        with r2c1:
            dept = st.text_input("Dept", value=data.dept or "", key="edit_dept")
        with r2c2:
            class_name = st.text_input("Class", value=data.class_name or "", key="edit_class")
        with r2c3:
            sem = st.text_input("Sem", value=data.sem or "", key="edit_sem")

        subject = st.text_input("Subject", value=data.subject or "", key="edit_subject")

        r3c1, r3c2 = st.columns([1.4, 1])
        with r3c1:
            default_label = data.item_label or ("Exp 1" if subject_type == "Practical" else "Module 1")
            item_label = st.text_input(
                "Column Header (item_label)",
                value=default_label,
                help="If this column doesn't exist in Raw_Marks, it will be created automatically.",
                key="edit_item_label",
            )
        with r3c2:
            marks_present = st.number_input(
                f"Marks (/{max_marks:g})",
                min_value=0.0,
                max_value=float(max_marks),
                value=min(float(data.marks), float(max_marks)) if data.marks is not None else 0.0,
                step=0.5,
                key="edit_marks",
            )
            leave_blank = st.checkbox(
                "Leave blank (null)",
                value=(data.marks is None),
                key="edit_marks_null",
            )

        theory_ise_total = st.session_state.theory_ise_total
        if subject_type == "Theory":
            theory_ise_total = st.radio(
                "Evaluation Weightage (Theory)",
                options=[30, 40],
                index=0 if st.session_state.theory_ise_total == 30 else 1,
                format_func=lambda v: (
                    "ISE 30 (CA 12.5 + Att 2.5 + MSE 15)"
                    if v == 30
                    else "ISE 40 (CA 15 + Att 5 + MSE 20)"
                ),
                horizontal=True,
                key="edit_ise_scheme",
            )
            st.session_state.theory_ise_total = theory_ise_total

        st.divider()

        # Fuzzy match target .xlsx workbook
        selected_file: DriveFile | None = None
        source_name = "local `templates/`" if st.session_state.local_mode else "Google Drive"
        if st.session_state.drive_error:
            st.error(f"Storage error: {st.session_state.drive_error}")
        elif not drive_files:
            hint = (
                "Run `python scripts/generate_templates.py` to generate starter `.xlsx` files."
                if st.session_state.local_mode
                else "Check your credentials or Folder ID in Settings."
            )
            st.warning(f"No `.xlsx` files found in {source_name}. {hint}")
        else:
            ranked = match_drive_file(
                drive_files,
                class_name=class_name,
                dept=dept,
                subject=subject,
                subject_type=subject_type,
            )
            options = [f for f, _ in ranked]
            score_map = {f.id: score for f, score in ranked}

            picker_label = (
                "Target Local Workbook (templates/*.xlsx)"
                if st.session_state.local_mode
                else "Target Google Drive Workbook (.xlsx)"
            )
            selected_file = st.selectbox(
                picker_label,
                options=options,
                index=0,
                format_func=lambda f: f"{f.name} ({score_map[f.id]:.0f}% match)",
                key="selected_drive_file",
            )

            best_score = score_map[selected_file.id]
            if best_score >= 65:
                st.markdown(
                    f'<span class="status-pill pill-ok">Auto-matched: {best_score:.0f}%</span>',
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    f'<span class="status-pill pill-info">Low confidence ({best_score:.0f}%) — please confirm file</span>',
                    unsafe_allow_html=True,
                )

            # Optional quick match preview
            if st.button("Preview Student & Column Match", use_container_width=True):
                with st.spinner("Checking workbook..."):
                    try:
                        raw_bytes = _get_cached_file_bytes(selected_file.id)
                        preview = preview_workbook_update(
                            raw_bytes,
                            roll_no=roll_no or None,
                            name=name or None,
                            item_label=item_label,
                        )
                        sm = preview.student_match
                        if sm.method == "roll_no":
                            st.info(
                                f"Matched Row {sm.row_idx} by Roll No. (`{sm.matched_roll}` — {sm.matched_name or 'No name'})."
                            )
                        elif sm.method == "fuzzy_name":
                            st.info(
                                f"Matched Row {sm.row_idx} by Fuzzy Name ({sm.score:.0f}%: `{sm.matched_name}`, Roll `{sm.matched_roll}`)."
                            )
                        else:
                            st.warning("No matching student row found — will append a new row if enabled.")

                        if preview.is_new_column:
                            st.caption(f"Column `{preview.item_label}` will be created at the end of `Raw_Marks`.")
                        else:
                            st.caption(
                                f"Column `{preview.item_label}` already exists (current value: `{preview.existing_mark}`)."
                            )
                    except Exception as exc:  # noqa: BLE001
                        st.error(f"Could not preview workbook: {exc}")

        add_if_missing = st.checkbox(
            "Add new student row if not found in Raw_Marks",
            value=True,
            key="edit_add_if_missing",
        )

        marks_to_save = None if leave_blank else float(marks_present)

        save_btn_label = (
            "Save to Local templates/" if st.session_state.local_mode else "Save to Google Drive"
        )
        save_disabled = selected_file is None or not item_label.strip()
        if st.button(
            save_btn_label,
            type="primary",
            disabled=save_disabled,
            use_container_width=True,
        ):
            if selected_file is None:
                st.error("Please select a target `.xlsx` workbook first.")
                return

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

            with st.spinner(f"Updating {selected_file.name}..."):
                try:
                    if st.session_state.local_mode:
                        current_bytes = read_local_xlsx(selected_file.id)
                        result = update_workbook_bytes(
                            current_bytes,
                            record=record,
                            add_if_missing=add_if_missing,
                            theory_ise_total=theory_ise_total,
                        )
                        write_local_xlsx(selected_file.id, result.xlsx_bytes)
                    else:
                        service = get_drive_service()
                        current_bytes = download_xlsx(service, selected_file.id)
                        result = update_workbook_bytes(
                            current_bytes,
                            record=record,
                            add_if_missing=add_if_missing,
                            theory_ise_total=theory_ise_total,
                        )
                        upload_xlsx_in_place(service, selected_file.id, result.xlsx_bytes)
                    # Update cache so subsequent previews stay fresh
                    st.session_state.file_bytes_cache[selected_file.id] = result.xlsx_bytes

                    col_note = "new column" if result.is_new_column else "existing column"
                    eval_note = (
                        " Evaluation tab created."
                        if result.eval_sheet_created
                        else " Existing Evaluation tab preserved."
                    )
                    st.success(
                        f"Saved `{result.marks_written}` to **{selected_file.name}** "
                        f"(Row {result.row_idx} via `{result.match_method}`, "
                        f"Col {result.column_letter} `{result.item_label}` — {col_note}).{eval_note}"
                    )
                    st.session_state.scan_history.insert(
                        0,
                        {
                            "Time": datetime.now().strftime("%H:%M:%S"),
                            "File": selected_file.name,
                            "Roll": result.matched_roll or roll_no,
                            "Name": result.matched_name or name,
                            "Item": result.item_label,
                            "Marks": "—" if result.marks_written is None else result.marks_written,
                            "Match": result.match_method,
                        },
                    )
                    st.session_state.scan_history = st.session_state.scan_history[:25]
                except Exception as exc:  # noqa: BLE001
                    target_label = "local workbook" if st.session_state.local_mode else "Google Drive"
                    st.error(f"Failed to save to {target_label}: {exc}")


def _render_history() -> None:
    if not st.session_state.scan_history:
        return
    with st.expander(f"Recent Scans ({len(st.session_state.scan_history)})", expanded=False):
        st.dataframe(st.session_state.scan_history, use_container_width=True, hide_index=True)


def main() -> None:
    _init_state()
    _render_header()
    _render_settings()

    image_bytes, mime_type = _capture_image()

    if image_bytes:
        img_hash = hashlib.md5(image_bytes).hexdigest()
        is_new_image = img_hash != st.session_state.last_image_hash
        extract_label = "Scan Cover Page with Gemini" if is_new_image else "Re-scan Cover Page"

        if st.button(extract_label, type="primary", use_container_width=True):
            with st.spinner("Extracting handwritten fields with Gemini Vision..."):
                try:
                    extracted = extract_cover_page(
                        image_bytes,
                        mime_type=mime_type,
                        model=st.session_state.gemini_model,
                    )
                    st.session_state.extracted = extracted
                    st.session_state.last_image_hash = img_hash
                    # Clear widget state keys so new OCR values populate immediately
                    for key in (
                        "edit_subject_type",
                        "edit_roll",
                        "edit_batch",
                        "edit_name",
                        "edit_dept",
                        "edit_class",
                        "edit_sem",
                        "edit_subject",
                        "edit_item_label",
                        "edit_marks",
                        "edit_marks_null",
                        "selected_drive_file",
                    ):
                        st.session_state.pop(key, None)
                    st.rerun()
                except Exception as exc:  # noqa: BLE001
                    st.error(str(exc))

    if st.session_state.extracted is not None:
        _render_verification_card(st.session_state.extracted)

    _render_history()


if __name__ == "__main__":
    main()
