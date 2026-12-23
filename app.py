
import io
import base64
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


# --------------------------------------------------
# ACCOUNTSAI BRAND UI — LOGO-ALIGNED RESPONSIVE THEME
# --------------------------------------------------

APP_BG = "#050B18"
PANEL = "#0B1730"
PANEL_ALT = "#10213F"
NAVY = "#071B3B"
BLUE = "#0755C9"
CYAN = "#12DCE5"
TEXT = "#F4F8FF"
MUTED = "#9AAAC2"
BORDER = "rgba(105, 153, 210, 0.22)"

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&display=swap');

:root {{
    color-scheme: dark;
}}
html, body, [class*="css"] {{
    font-family: 'DM Sans', sans-serif;
}}
.stApp {{
    background:
      radial-gradient(ellipse at 8% 0%, rgba(7,85,201,.18), transparent 34%),
      radial-gradient(ellipse at 95% 12%, rgba(18,220,229,.10), transparent 30%),
      {APP_BG};
    color: {TEXT};
}}
.block-container {{
    max-width: 1440px;
    padding: 1.35rem clamp(.8rem, 3vw, 2.7rem) 3rem;
}}
header[data-testid="stHeader"] {{
    background: transparent;
}}
[data-testid="stToolbar"] {{
    right: 1rem;
}}
h1, h2, h3, h4, p, label, .stMarkdown {{
    color: {TEXT};
}}
h1 {{
    font-weight: 800 !important;
    letter-spacing: -1.4px;
}}
h2, h3 {{
    letter-spacing: -.45px;
}}
.topbar {{
    display:flex;
    align-items:center;
    justify-content:space-between;
    gap:18px;
    padding:12px 18px;
    margin: 0 0 28px;
    background:rgba(11,23,48,.88);
    border:1px solid {BORDER};
    border-radius:20px;
    box-shadow:0 12px 38px rgba(0,0,0,.20);
    backdrop-filter:blur(16px);
}}
.brand {{
    display:flex;
    align-items:center;
    gap:14px;
    min-width:0;
}}
.brand img {{
    width: clamp(150px, 23vw, 245px);
    max-height:78px;
    object-fit:contain;
    display:block;
}}
.brand-copy {{
    color:{MUTED};
    font-size:.78rem;
    line-height:1.5;
}}
.brand-tag {{
    border:1px solid rgba(18,220,229,.32);
    background:rgba(18,220,229,.08);
    color:{CYAN};
    padding:7px 12px;
    border-radius:999px;
    font-size:.72rem;
    font-weight:800;
    letter-spacing:1px;
    white-space:nowrap;
}}
.hero {{
    padding: 12px 2px 24px;
}}
.eyebrow {{
    color:{CYAN};
    font-size:.75rem;
    font-weight:800;
    letter-spacing:1.8px;
    text-transform:uppercase;
}}
.hero-title {{
    color:{TEXT};
    font-size:clamp(2rem, 4.6vw, 3.35rem);
    font-weight:800;
    line-height:1.08;
    letter-spacing:-1.8px;
    margin:.55rem 0 .7rem;
}}
.hero-title span {{
    background:linear-gradient(90deg, #1672E8, {CYAN});
    -webkit-background-clip:text;
    background-clip:text;
    color:transparent;
}}
.hero-desc {{
    color:{MUTED};
    max-width:760px;
    font-size:1rem;
    line-height:1.7;
}}
div[data-testid="stSidebar"] {{
    background:linear-gradient(180deg, #09172F, #061020);
    border-right:1px solid {BORDER};
}}
div[data-testid="stSidebar"] * {{
    color:{TEXT};
}}
div[data-testid="stFileUploader"] section {{
    background:{PANEL_ALT};
    border:1px dashed rgba(18,220,229,.55);
    border-radius:16px;
}}
div[data-testid="stCameraInput"] {{
    background:{PANEL};
    border:1px solid {BORDER};
    border-radius:16px;
    padding:12px;
}}
div.stButton > button, div.stDownloadButton > button {{
    min-height:46px;
    border-radius:12px;
    border:1px solid {BLUE};
    background:linear-gradient(100deg, {BLUE}, #087ECA);
    color:#FFFFFF;
    font-weight:750;
    transition:all .18s ease;
}}
div.stButton > button:hover, div.stDownloadButton > button:hover {{
    border-color:{CYAN};
    background:linear-gradient(100deg, #0648AD, #087ECA);
    color:#FFFFFF;
    box-shadow:0 0 0 3px rgba(18,220,229,.10);
}}
div.stButton > button:disabled {{
    background:#263750;
    border-color:#34445B;
    color:#9AAAC2;
}}
.stTextInput input, .stNumberInput input, .stSelectbox div[data-baseweb="select"] {{
    background:{PANEL_ALT};
    color:{TEXT};
    border-color:{BORDER};
    border-radius:10px;
}}
div[data-testid="stDataEditor"] {{
    border:1px solid {BORDER};
    border-radius:14px;
    overflow:hidden;
}}
div[data-testid="stAlert"] {{
    border-radius:12px;
}}
hr {{
    border-color:{BORDER};
}}
.section-note {{
    color:{MUTED};
    font-size:.86rem;
    line-height:1.6;
}}
.footer {{
    text-align:center;
    color:{MUTED};
    font-size:.78rem;
    padding:18px 0 4px;
}}
@media (max-width: 760px) {{
    .block-container {{
        padding: .75rem .75rem 2rem;
    }}
    .topbar {{
        align-items:flex-start;
        padding:10px 12px;
        margin-bottom:20px;
        border-radius:15px;
    }}
    .brand {{
        gap:8px;
    }}
    .brand img {{
        width: min(48vw, 185px);
        max-height:62px;
    }}
    .brand-tag {{
        display:none;
    }}
    .hero {{
        padding:5px 1px 18px;
    }}
    .hero-title {{
        font-size:2.15rem;
        letter-spacing:-1px;
    }}
    .hero-desc {{
        font-size:.9rem;
    }}
    h1 {{
        font-size:1.65rem !important;
    }}
    h2 {{
        font-size:1.3rem !important;
    }}
    div.stButton > button, div.stDownloadButton > button {{
        min-height:44px;
    }}
    [data-testid="stHorizontalBlock"] {{
        gap:.55rem;
    }}
}}
@media (max-width: 430px) {{
    .topbar {{
        padding:8px;
    }}
    .brand img {{
        width:58vw;
        max-height:54px;
    }}
    .hero-title {{
        font-size:1.85rem;
    }}
}}
</style>
""", unsafe_allow_html=True)

logo_path = os.path.join("assets", "accountsai-logo.webp")
if os.path.exists(logo_path):
    with open(logo_path, "rb") as logo_file:
        logo_b64 = base64.b64encode(logo_file.read()).decode("utf-8")
    logo_html = f'<img src="data:image/webp;base64,{logo_b64}" alt="AccountsAI logo">'
else:
    logo_html = '<div style="font-size:1.5rem;font-weight:800;color:#12DCE5">AccountsAI</div>'

st.markdown(f"""
<div class="topbar">
  <div class="brand">
    {logo_html}
    <div class="brand-copy">Smart handwritten accounts<br>to editable Excel</div>
  </div>
  <div class="brand-tag">AI-POWERED ACCOUNTS</div>
</div>
<div class="hero">
  <div class="eyebrow">Intelligent document processing</div>
  <div class="hero-title">Your accounts, <span>organized clearly.</span></div>
  <div class="hero-desc">
    Convert handwritten notebook pages into structured, editable account entries.
    Upload photographs or PDFs, review every extracted figure, and export one
    combined Excel workbook.
  </div>
</div>
""", unsafe_allow_html=True)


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
                        fgColor="0755C9"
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

st.markdown(
    '<div class="footer">AccountsAI · Smart accounts workspace · '
    'AI transcription can make mistakes. Verify all financial values '
    'before using or sharing the workbook.</div>',
    unsafe_allow_html=True
)