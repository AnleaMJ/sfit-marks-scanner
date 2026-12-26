---
title: SFIT Marks Scanner
emoji: 📝
colorFrom: blue
colorTo: indigo
sdk: gradio
sdk_version: 6.34.0
python_version: "3.12"
app_file: app.py
pinned: false
---

# SFIT Marks Scanner

Mobile-friendly **Gradio** web app (with an optional local Streamlit UI in `streamlit_app.py`) for St. Francis Institute of Technology (SFIT) faculty to scan handwritten assignment/experiment header pages with **Gemini Vision (`gemini-3.5-flash-lite`)**, verify extracted details in one tap, and auto-populate subject-wise `.xlsx` workbooks on Google Drive (or locally in `templates/`).

## Features
- **Mobile-first capture:** Camera + photo upload with a 1-tap editable verification card.
- **Structured OCR:** `google-genai` SDK with Pydantic JSON schema (`dept`, `class_name`, `sem`, `name`, `roll_no`, `batch`, `subject`, `subject_type`, `item_label`, `title`, `marks`).
- **Smart workbook & student matching:** Fuzzy matches Drive `.xlsx` filenames using `(class_name, dept, subject, subject_type)` + bidirectional `SUBJECT_ALIASES`, and matches student rows by normalized `Roll No.` first, falling back to `rapidfuzz.fuzz.token_set_ratio` on `Name` (`>= 70`).
- **Dynamic columns & safe formulas:** Appends new module/experiment columns automatically in `Raw_Marks`, auto-creates an `Evaluation` tab if missing (`ISE 30` / `ISE 40` for Theory, `25 Lab ISE` for Practical), and preserves existing `Evaluation` tabs without overwriting custom faculty formulas.

## Google Cloud & Drive Setup
1. Open [Google Cloud Console](https://console.cloud.google.com/) and create (or select) a project.
2. Go to **APIs & Services → Library**, search for **Google Drive API**, and click **Enable**.
3. Go to **IAM & Admin → Service Accounts → Create Service Account**, give it a name (e.g., `sfit-marks-scanner`), and finish creation.
4. Open the created Service Account → **Keys → Add Key → Create new key → JSON** to download the credentials file.
5. Note the Service Account email (`...@...iam.gserviceaccount.com`).
6. In Google Drive, create or open your department's marks folder, click **Share**, add the Service Account email with **Editor** access, and uncheck notification if desired.

## Deploy on Hugging Face Spaces (Gradio / ZeroGPU Free)
1. Create a Space on [Hugging Face Spaces](https://huggingface.co/new-space) using **Gradio** (free tier).
2. Push this repository (never commit `.env` or `service_account.json` — both are excluded by `.gitignore`).
3. Go to **Settings → Variables and secrets → Secrets** and add:
   - `GEMINI_API_KEY`: Your Google Gemini API key.
   - `GCP_SERVICE_ACCOUNT_JSON`: The full contents of the downloaded Service Account JSON key file.
   - `GOOGLE_DRIVE_FOLDER_ID` *(optional)*: The Drive folder ID from the folder URL to limit file search to that folder.
4. Open the Space URL on your phone once it reaches **Running**.

## Recommended Excel File Naming Convention
Keep Theory and Practical workbooks as separate `.xlsx` files named:

```text
{Class}_{Dept}_Sem{N}_{Subject}_{Theory|Lab}.xlsx
```

Examples:
- `TE_AIML_Sem5_DL_Theory.xlsx`
- `TE_AIML_Sem5_DL_Lab.xlsx`
- `TE_AIML_Sem5_NLP_Theory.xlsx`
- `TE_AIML_Sem6_GenAI_Lab.xlsx`

### Workbook Tabs
- **`Raw_Marks`:** Roster columns (`Roll No.`, `PID No.`, `Name`) + dynamic score columns (`Module 1`, `Module 2`, … out of 10 for Theory; `Exp 1`, `Exp 2`, … out of 15 for Practical).
- **`Evaluation`:** Auto-created if missing; preserved untouched if already present.

## Local Testing (No Google Cloud Needed)
```bash
python -m venv .venv
# Windows PowerShell: .\.venv\Scripts\Activate.ps1
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt

# Generate starter Theory & Practical workbooks in templates/
python scripts/generate_templates.py

# Run with local templates/ folder instead of Google Drive
streamlit run app.py -- --local
# Or set LOCAL_MODE=true in .env
```

## Run Unit Tests
```bash
pytest
```
