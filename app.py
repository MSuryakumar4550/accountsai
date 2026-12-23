import io
import json
import os
import base64
from datetime import datetime

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="AccountsAI", page_icon="🧾", layout="wide")

st.title("🧾 AccountsAI")
st.caption("Convert handwritten accounts into an editable Excel workbook.")

def get_api_key():
    try:
        return st.secrets["GEMINI_API_KEY"]
    except Exception:
        return os.getenv("GEMINI_API_KEY", "")

api_key = get_api_key()
model = "gemini-2.5-flash"

with st.sidebar:
    st.header("About")
    st.write("Upload a notebook photo, review the extracted figures, and export Excel.")
    st.caption("This prototype keeps working data in the current browser session and does not intentionally save uploaded images or extracted rows to a database.")
    st.divider()
    st.warning(
        "Do not upload confidential financial records using an unpaid Gemini API tier. "
        "Use anonymized test pages until the API project's data-protection terms are appropriate for your records."
    )

if not api_key:
    st.error("The application owner has not configured the Gemini API key in Streamlit Secrets yet.")
    st.info('The owner must add GEMINI_API_KEY = "your-key" in the app Settings → Secrets.')
    st.stop()

uploaded = st.file_uploader("Upload a notebook photo", type=["png", "jpg", "jpeg", "webp"])

if "rows" not in st.session_state:
    st.session_state.rows = None
if "totals" not in st.session_state:
    st.session_state.totals = None
if "notes" not in st.session_state:
    st.session_state.notes = ""

def extract_page(image_bytes, mime_type):
    client = genai.Client(api_key=api_key)
    prompt = """
Transcribe this handwritten accounts/construction-cost notebook page into JSON.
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
  {"label":"verbatim total label", "amount":"verbatim amount", "uncertain": false}
 ],
 "page_notes": "brief notes about layout and ambiguity"
}
Rules:
- Do not guess unclear letters or digits. Use [?] where uncertain and list that field.
- Keep dark/main amounts and faint/right-side amounts in separate columns. Do not infer what the right-side column means.
- Preserve digit order, decimal points, signs, and comma grouping as written.
- Do not calculate, correct, or reconcile totals.
- Do not include faint bleed-through from the reverse page unless clearly part of this page.
- Put subtotal, overhead/profit, and final total lines in totals where possible.
"""
    image_part = types.Part.from_bytes(data=image_bytes, mime_type=mime_type)
    response = client.models.generate_content(
        model=model,
        contents=[prompt, image_part],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0
        )
    )
    return json.loads(response.text)

if uploaded:
    st.image(uploaded, caption="Uploaded notebook page", use_container_width=True)
    if st.button("✨ Convert to Excel data", type="primary"):
        try:
            with st.spinner("Reading the handwriting…"):
                result = extract_page(uploaded.getvalue(), uploaded.type or "image/jpeg")
            st.session_state.rows = result.get("rows", [])
            st.session_state.totals = result.get("totals", [])
            st.session_state.notes = result.get("page_notes", "")
            st.success("Extraction finished. Verify every amount before downloading.")
        except Exception as exc:
            st.error(f"Could not extract this page: {exc}")

if st.session_state.rows is not None:
    st.subheader("1. Review entries")
    st.warning("Check every number against the photograph. Unclear values must be corrected manually. The lighter right-side figures remain separate because their meaning is unknown.")
    df = pd.DataFrame(st.session_state.rows)
    cols = ["section", "description", "quantity", "unit", "rate",
            "main_amount", "right_side_amount", "raw_line", "uncertain_fields"]
    for col in cols:
        if col not in df.columns:
            df[col] = ""
    edited = st.data_editor(df[cols], num_rows="dynamic", use_container_width=True, key="entries")
    st.session_state.rows = edited.to_dict(orient="records")

    st.subheader("2. Review totals")
    tdf = pd.DataFrame(st.session_state.totals or [])
    for col in ["label", "amount", "uncertain"]:
        if col not in tdf.columns:
            tdf[col] = ""
    edited_totals = st.data_editor(tdf[["label", "amount", "uncertain"]], num_rows="dynamic",
                                   use_container_width=True, key="totals")
    st.session_state.totals = edited_totals.to_dict(orient="records")

    st.subheader("3. Notes")
    st.session_state.notes = st.text_area("Unclear handwriting or other notes", value=st.session_state.notes)

    if st.button("Prepare Excel workbook", type="primary"):
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            pd.DataFrame(st.session_state.rows).to_excel(writer, index=False, sheet_name="Entries")
            pd.DataFrame(st.session_state.totals).to_excel(writer, index=False, sheet_name="Totals")
            pd.DataFrame([{"Page notes": st.session_state.notes}]).to_excel(writer, index=False, sheet_name="Notes")
        output.seek(0)
        wb = load_workbook(output)
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="174A7E")
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            for cells in ws.columns:
                width = max((len(str(c.value or "")) for c in cells), default=10)
                ws.column_dimensions[get_column_letter(cells[0].column)].width = min(max(width + 2, 12), 42)
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
        final = io.BytesIO()
        wb.save(final)
        st.download_button(
            "⬇️ Download Excel (.xlsx)",
            data=final.getvalue(),
            file_name=f"accounts_{datetime.now():%Y%m%d_%H%M}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

st.divider()
st.caption("Prototype only. AI transcription can make mistakes. Verify all financial values before using or sharing the workbook.")
