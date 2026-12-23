
import io
import json
import os
from datetime import datetime

import pandas as pd
import streamlit as st
import fitz  # PyMuPDF

from google import genai
from google.genai import types

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# --------------------------------------------------
# PAGE CONFIGURATION
# --------------------------------------------------

st.set_page_config(
    page_title="AccountsAI",
    page_icon="🧾",
    layout="wide"
)

st.title("🧾 AccountsAI")
st.caption(
    "Convert handwritten accounts into an editable Excel workbook."
)


# --------------------------------------------------
# API CONFIGURATION
# --------------------------------------------------

def get_api_key():
    try:
        return st.secrets["GEMINI_API_KEY"]
    except Exception:
        return os.getenv("GEMINI_API_KEY", "")


api_key = get_api_key()
model = "gemini-2.5-flash"


# --------------------------------------------------
# SIDEBAR
# --------------------------------------------------

with st.sidebar:
    st.header("About")

    st.write(
        "Upload multiple notebook photographs or a multi-page PDF. "
        "Review extracted figures and export everything into Excel."
    )

    st.caption(
        "Working data is kept in the current Streamlit session. "
        "This prototype does not intentionally save uploaded images "
        "or extracted rows to a database."
    )

    st.divider()

    st.warning(
        "Do not upload confidential financial records using an "
        "unpaid Gemini API tier. Use anonymized test pages until "
        "the API project's data-protection terms are appropriate "
        "for your records."
    )


# --------------------------------------------------
# CHECK API KEY
# --------------------------------------------------

if not api_key:
    st.error(
        "Gemini API key is not configured."
    )
    st.info(
        'Add GEMINI_API_KEY = "your-key" in Streamlit Settings → Secrets.'
    )
    st.stop()


# --------------------------------------------------
# SESSION STATE
# --------------------------------------------------

if "rows" not in st.session_state:
    st.session_state.rows = None

if "totals" not in st.session_state:
    st.session_state.totals = None

if "notes" not in st.session_state:
    st.session_state.notes = []


# --------------------------------------------------
# GEMINI EXTRACTION
# --------------------------------------------------

def extract_page(image_bytes, mime_type):

    client = genai.Client(api_key=api_key)

    prompt = """
Transcribe this handwritten accounts/construction-cost notebook
page into JSON.

Return ONLY JSON with this exact shape:

{
 "rows": [
  {
   "section": "section number/title or blank",
   "description": "verbatim item description",
   "quantity": "verbatim quantity or blank",
   "unit": "verbatim unit or blank",
   "rate": "verbatim rate or blank",
   "main_amount": "darker/main amount, verbatim or blank",
   "right_side_amount": "lighter/right-side amount, verbatim or blank",
   "raw_line": "best-effort full line transcription",
   "uncertain_fields": ["field names that are unclear"]
  }
 ],
 "totals": [
  {
   "label": "verbatim total label",
   "amount": "verbatim amount",
   "uncertain": false
  }
 ],
 "page_notes": "brief notes about layout and ambiguity"
}

Rules:

- Do not guess unclear letters or digits.
- Use [?] where uncertain and list that field.
- Keep dark/main amounts and faint/right-side amounts
  in separate columns.
- Do not infer what the right-side column means.
- Preserve digit order, decimal points, signs, and comma
  grouping as written.
- Do not calculate, correct, or reconcile totals.
- Do not include faint bleed-through from the reverse page
  unless clearly part of this page.
- Put subtotal, overhead/profit, and final total lines
  in totals where possible.
"""

    image_part = types.Part.from_bytes(
        data=image_bytes,
        mime_type=mime_type
    )

    response = client.models.generate_content(
        model=model,
        contents=[prompt, image_part],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0
        )
    )

    return json.loads(response.text)


# --------------------------------------------------
# CONVERT PDF INTO PAGE IMAGES
# --------------------------------------------------

def pdf_to_images(pdf_bytes):

    document = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    pages = []

    for page_index, page in enumerate(document):

        # Render page at a readable resolution
        pix = page.get_pixmap(
            matrix=fitz.Matrix(2, 2),
            alpha=False
        )

        image_bytes = pix.tobytes("png")

        pages.append({
            "page_number": page_index + 1,
            "image_bytes": image_bytes,
            "mime_type": "image/png"
        })

    document.close()

    return pages


# --------------------------------------------------
# UPLOAD INTERFACE
# --------------------------------------------------

st.header("📷 Add your notebook pages")

st.write(
    "Upload 5–10 notebook photographs together, "
    "or upload one or more multi-page PDF files."
)

uploaded_files = st.file_uploader(
    "Drag and drop images or PDF files here",
    type=["png", "jpg", "jpeg", "webp", "pdf"],
    accept_multiple_files=True,
    key="batch_upload"
)

st.divider()

st.subheader("📸 Or take a photograph")

camera_photo = st.camera_input(
    "Capture an additional notebook page",
    key="camera_upload"
)


# --------------------------------------------------
# PREPARE ALL PAGES
# --------------------------------------------------

def prepare_pages(files, camera):

    pages = []

    for uploaded_file in files:

        file_bytes = uploaded_file.getvalue()
        file_name = uploaded_file.name

        if file_name.lower().endswith(".pdf"):

            pdf_pages = pdf_to_images(file_bytes)

            for pdf_page in pdf_pages:

                pages.append({
                    "source": file_name,
                    "page_number": pdf_page["page_number"],
                    "image_bytes": pdf_page["image_bytes"],
                    "mime_type": pdf_page["mime_type"]
                })

        else:

            pages.append({
                "source": file_name,
                "page_number": 1,
                "image_bytes": file_bytes,
                "mime_type": uploaded_file.type or "image/jpeg"
            })

    if camera is not None:

        pages.append({
            "source": "Camera photograph",
            "page_number": 1,
            "image_bytes": camera.getvalue(),
            "mime_type": camera.type or "image/jpeg"
        })

    return pages


# --------------------------------------------------
# BATCH PROCESSING
# --------------------------------------------------

if uploaded_files or camera_photo:

    try:

        pages = prepare_pages(
            uploaded_files,
            camera_photo
        )

        st.success(
            f"Ready to process {len(pages)} page(s)."
        )

        if len(pages) > 30:
            st.warning(
                "This prototype is intended for small batches. "
                "Please upload no more than 30 pages at a time."
            )

        if st.button(
            "✨ Process all pages",
            type="primary",
            use_container_width=True,
            disabled=len(pages) == 0 or len(pages) > 30
        ):

            all_rows = []
            all_totals = []
            all_notes = []

            progress = st.progress(0)

            status = st.empty()

            for index, page in enumerate(pages):

                status.write(
                    f"Reading page {index + 1} of {len(pages)}: "
                    f"{page['source']}"
                )

                try:

                    result = extract_page(
                        page["image_bytes"],
                        page["mime_type"]
                    )

                    for row in result.get("rows", []):

                        row["page_number"] = index + 1
                        row["source_file"] = page["source"]

                        all_rows.append(row)

                    for total in result.get("totals", []):

                        total["page_number"] = index + 1
                        total["source_file"] = page["source"]

                        all_totals.append(total)

                    all_notes.append({
                        "page_number": index + 1,
                        "source_file": page["source"],
                        "page_notes": result.get("page_notes", "")
                    })

                except Exception as exc:

                    st.error(
                        f"Could not process page {index + 1}: {exc}"
                    )

                    all_notes.append({
                        "page_number": index + 1,
                        "source_file": page["source"],
                        "page_notes": f"Processing failed: {exc}"
                    })

                progress.progress(
                    (index + 1) / len(pages)
                )

            st.session_state.rows = all_rows
            st.session_state.totals = all_totals
            st.session_state.notes = all_notes

            status.success(
                "Batch processing completed. Review every extracted value."
            )

            st.rerun()

    except Exception as exc:

        st.error(
            f"Could not prepare uploaded files: {exc}"
        )


# --------------------------------------------------
# REVIEW ENTRIES
# --------------------------------------------------

if st.session_state.rows is not None:

    st.divider()

    st.header("1. Review extracted entries")

    st.warning(
        "Verify every financial figure against the original pages. "
        "AI can misread handwriting. The main and right-side amounts "
        "are kept separate."
    )

    df = pd.DataFrame(
        st.session_state.rows
    )

    cols = [
        "page_number",
        "source_file",
        "section",
        "description",
        "quantity",
        "unit",
        "rate",
        "main_amount",
        "right_side_amount",
        "raw_line",
        "uncertain_fields"
    ]

    for col in cols:

        if col not in df.columns:
            df[col] = ""

    edited = st.data_editor(
        df[cols],
        num_rows="dynamic",
        use_container_width=True,
        key="entries_editor"
    )

    st.session_state.rows = edited.to_dict(
        orient="records"
    )


# --------------------------------------------------
# REVIEW TOTALS
# --------------------------------------------------

if st.session_state.rows is not None:

    st.divider()

    st.header("2. Review totals")

    tdf = pd.DataFrame(
        st.session_state.totals or []
    )

    total_cols = [
        "page_number",
        "source_file",
        "label",
        "amount",
        "uncertain"
    ]

    for col in total_cols:

        if col not in tdf.columns:
            tdf[col] = ""

    edited_totals = st.data_editor(
        tdf[total_cols],
        num_rows="dynamic",
        use_container_width=True,
        key="totals_editor"
    )

    st.session_state.totals = edited_totals.to_dict(
        orient="records"
    )


# --------------------------------------------------
# REVIEW NOTES
# --------------------------------------------------

if st.session_state.rows is not None:

    st.divider()

    st.header("3. Page notes")

    notes_df = pd.DataFrame(
        st.session_state.notes or []
    )

    st.dataframe(
        notes_df,
        use_container_width=True,
        hide_index=True
    )


# --------------------------------------------------
# EXCEL EXPORT
# --------------------------------------------------

if st.session_state.rows is not None:

    st.divider()

    st.header("4. Export combined Excel workbook")

    if st.button(
        "📊 Prepare Excel workbook",
        type="primary",
        use_container_width=True
    ):

        try:

            output = io.BytesIO()

            with pd.ExcelWriter(
                output,
                engine="openpyxl"
            ) as writer:

                pd.DataFrame(
                    st.session_state.rows
                ).to_excel(
                    writer,
                    index=False,
                    sheet_name="Entries"
                )

                pd.DataFrame(
                    st.session_state.totals
                ).to_excel(
                    writer,
                    index=False,
                    sheet_name="Totals"
                )

                pd.DataFrame(
                    st.session_state.notes
                ).to_excel(
                    writer,
                    index=False,
                    sheet_name="Page Notes"
                )

            output.seek(0)

            wb = load_workbook(output)

            for ws in wb.worksheets:

                ws.freeze_panes = "A2"
                ws.auto_filter.ref = ws.dimensions

                for cell in ws[1]:

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF"
                    )

                    cell.fill = PatternFill(
                        "solid",
                        fgColor="174A7E"
                    )

                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical="center"
                    )

                for cells in ws.columns:

                    width = max(
                        (
                            len(str(c.value or ""))
                            for c in cells
                        ),
                        default=10
                    )

                    ws.column_dimensions[
                        get_column_letter(cells[0].column)
                    ].width = min(
                        max(width + 2, 12),
                        42
                    )

                for row in ws.iter_rows(min_row=2):

                    for cell in row:

                        cell.alignment = Alignment(
                            vertical="top",
                            wrap_text=True
                        )

            final = io.BytesIO()

            wb.save(final)

            st.success(
                "Combined Excel workbook is ready!"
            )

            st.download_button(
                label="⬇️ Download Excel (.xlsx)",
                data=final.getvalue(),
                file_name=(
                    f"accounts_{datetime.now():%Y%m%d_%H%M}.xlsx"
                ),
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True
            )

        except Exception as exc:

            st.error(
                f"Could not create Excel workbook: {exc}"
            )


# --------------------------------------------------
# RESET
# --------------------------------------------------

if st.session_state.rows is not None:

    st.divider()

    if st.button(
        "🔄 Start a new batch",
        use_container_width=True
    ):

        st.session_state.rows = None
        st.session_state.totals = None
        st.session_state.notes = []

        st.rerun()


# --------------------------------------------------
# FOOTER
# --------------------------------------------------

st.divider()

st.caption(
    "AccountsAI | AI transcription can make mistakes. "
    "Verify all financial values before using or sharing "
    "the workbook."
)
