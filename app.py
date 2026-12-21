import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from io import BytesIO
import pdfplumber
import re
import tempfile
import os
from collections import defaultdict

# OCR
try:
    import pytesseract
    from pdf2image import convert_from_path
    OCR_AVAILABLE = True
except Exception:
    OCR_AVAILABLE = False

st.set_page_config(page_title="Hoosier Edison Line Co", page_icon="⚡", layout="wide")

st.markdown('<h1 style="color:#1e3a5f;">Hoosier Edison Line Co</h1>', unsafe_allow_html=True)
st.caption("Upload a work order • Review assembly units • Download Excel for invoicing")

def get_text_from_pdf(path):
    """Try normal text extraction first, then OCR if needed."""
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text += (page.extract_text() or "") + "\n"
    
    # If very little text was found and OCR is available, run OCR
    if len(text.strip()) < 300 and OCR_AVAILABLE:
        st.info("Scanned PDF detected — running OCR (this may take a moment)...")
        try:
            images = convert_from_path(path, dpi=200)
            ocr_text = ""
            for img in images:
                ocr_text += pytesseract.image_to_string(img) + "\n"
            if len(ocr_text.strip()) > len(text.strip()):
                text = ocr_text
        except Exception as e:
            st.warning("OCR failed. You may need to try a clearer PDF.")
    return text

def extract_rushshelby(text):
    new_units, retired_units = [], []
    current = None
    for line in text.splitlines():
        line = line.strip()
        if re.search(r"\bNew Units\b", line, re.I):
            current = "new"
            continue
        if re.search(r"\bRetired Units\b", line, re.I):
            current = "retired"
            continue
        m = re.match(r"^([A-Z0-9\.\-]+)\s+(\d+)\s+(.+)$", line)
        if m and current:
            entry = {"Unit": m.group(1), "Quantity": int(m.group(2)), "Description": m.group(3).strip()}
            (new_units if current == "new" else retired_units).append(entry)
    return new_units, retired_units

def extract_general(text):
    counts = defaultdict(int)
    patterns = [
        r"\b([A-Z]{1,4}[-.]?\d{1,4}[A-Z0-9\-]*)\b",
        r"\b(\d{2,3}\s*ACSR)\b",
        r"\b(C\d-\d)\b",
        r"\b(PL\d{2}-\d)\b",
        r"\b(HX-\d{3})\b",
        r"\b(AC-\d{3,4})\b",
        r"\b(E\d\.\d)\b",
        r"\b(F\d\.\d+)\b",
    ]
    for pattern in patterns:
        for match in re.findall(pattern, text, re.I):
            unit = re.sub(r"\s+", "", match.upper().strip())
            if 3 <= len(unit) <= 15:
                counts[unit] += 1
    units = [{"Unit": u, "Quantity": q, "Description": ""} for u, q in sorted(counts.items())]
    return units, []

def create_excel(new_df, retired_df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Assembly Units"
    ws["A1"] = "Hoosier Edison Line Co - Assembly Units"
    ws["A1"].font = Font(bold=True, size=14, color="1E3A5F")
    row = 3
    for title, df in [("NEW / INSTALL UNITS", new_df), ("RETIRED UNITS", retired_df)]:
        if df.empty:
            continue
        ws.cell(row, 1, title).font = Font(bold=True)
        row += 1
        for col, h in enumerate(["Unit", "Quantity", "Description"], 1):
            cell = ws.cell(row, col, h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1E4D7B")
        row += 1
        for _, r in df.iterrows():
            ws.cell(row, 1, r.get("Unit", ""))
            ws.cell(row, 2, int(r.get("Quantity", 0)))
            ws.cell(row, 3, r.get("Description", ""))
            row += 1
        row += 1
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 60
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# --- UI ---
utility = st.selectbox(
    "1. Select Utility",
    ["RushShelby", "NineStar", "Boone Power", "Tipmont", "Jasper County REMC", "JCREMC", "WVPA", "Other"]
)

uploaded = st.file_uploader("2. Upload Work Order PDF", type="pdf")

if uploaded:
    with st.spinner("Reading the work order..."):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(uploaded.getvalue())
            path = tmp.name
        text = get_text_from_pdf(path)
        os.unlink(path)

    if utility == "RushShelby":
        new_u, ret_u = extract_rushshelby(text)
    else:
        new_u, ret_u = extract_general(text)
        st.info("Using general detection for this utility. Please review the results.")

    if not new_u and not ret_u:
        st.warning("No assembly units were found.")
        with st.expander("Show raw text (for troubleshooting)"):
            st.text(text[:5000] if text.strip() else "No text extracted — OCR may have failed.")
    else:
        st.success(f"Found {len(new_u)} units")
        c1, c2 = st.columns(2)
        with c1:
            st.write("**New / Install Units**")
            df_new = st.data_editor(
                pd.DataFrame(new_u) if new_u else pd.DataFrame(columns=["Unit", "Quantity", "Description"]),
                num_rows="dynamic", use_container_width=True
            )
        with c2:
            st.write("**Retired Units**")
            df_ret = st.data_editor(
                pd.DataFrame(ret_u) if ret_u else pd.DataFrame(columns=["Unit", "Quantity", "Description"]),
                num_rows="dynamic", use_container_width=True
            )
        if st.button("Download Excel for Invoicing", type="primary"):
            st.download_button(
                "Click to Download Excel File",
                create_excel(df_new, df_ret),
                "Hoosier_Edison_Assembly_Units.xlsx"
            )
else:
    st.info("Select a utility and upload a work order PDF to get started.")

if not OCR_AVAILABLE:
    st.caption("Note: OCR libraries are not fully available in this environment.")
