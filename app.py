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

st.set_page_config(
    page_title="Hoosier Edison Line Co",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    .main-header { font-size: 2.4rem; font-weight: 600; color: #1e3a5f; margin-bottom: 0.2rem; }
    .sub-header { font-size: 1.1rem; color: #4a5568; margin-bottom: 1.5rem; }
    .how-to-box { background-color: #f8fafc; border-left: 4px solid #1e4d7b; padding: 1rem 1.25rem; border-radius: 6px; margin-bottom: 1.5rem; }
    .stButton>button { background-color: #1e4d7b; color: white; border-radius: 6px; padding: 0.5rem 1.5rem; font-weight: 500; }
    .stButton>button:hover { background-color: #163a5f; }
</style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-header">Hoosier Edison Line Co</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">Upload a work order • Review assembly units • Download Excel for invoicing</div>', unsafe_allow_html=True)

st.markdown("""
<div class="how-to-box">
<strong>How to Use</strong><br>
1. Choose the utility that matches your work order.<br>
2. Upload the PDF by dragging it onto the page or clicking to browse.<br>
3. Review the New Units and Retired Units tables. You can edit any numbers or descriptions if needed.<br>
4. Click <strong>Download Excel for Invoicing</strong> when everything looks correct.
</div>
""", unsafe_allow_html=True)

def extract_rushshelby(text):
    new_units = []
    retired_units = []
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    current_section = None
    for line in lines:
        if re.search(r"\bNew Units\b", line, re.I):
            current_section = "new"
            continue
        if re.search(r"\bRetired Units\b", line, re.I):
            current_section = "retired"
            continue
        match = re.match(r"^([A-Z0-9\.\-]+)\s+(\d+)\s+(.+)$", line)
        if match and current_section:
            unit, qty, desc = match.groups()
            entry = {"Unit": unit.strip(), "Quantity": int(qty), "Description": desc.strip()}
            if current_section == "new":
                new_units.append(entry)
            elif current_section == "retired":
                retired_units.append(entry)
    return new_units, retired_units

def extract_tabular_rollup(text):
    """Basic roll-up for tabular formats (NineStar, Boone Power, etc.)."""
    unit_counts = defaultdict(int)
    # Look for common unit-like patterns
    patterns = [
        r"\b([A-Z]{1,3}[\-\.]?\d{1,3}[A-Z]?)\b",  # e.g. C1-4, AC-1244, HX-052
        r"\b(\d{2,3}\s*ACSR)\b",
        r"\b(PL\d{2}-\d)\b",
    ]
    for pattern in patterns:
        matches = re.findall(pattern, text, re.I)
        for m in matches:
            unit = m.upper().strip()
            if len(unit) > 2:
                unit_counts[unit] += 1
    new_units = [{"Unit": u, "Quantity": q, "Description": ""} for u, q in sorted(unit_counts.items())]
    return new_units, []

def create_excel(new_df, retired_df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Assembly Units"
    ws["A1"] = "Hoosier Edison Line Co - Assembly Units"
    ws["A1"].font = Font(size=16, bold=True, color="1E3A5F")
    ws.merge_cells("A1:C1")
    start_row = 3
    ws.cell(start_row, 1, "NEW UNITS").font = Font(bold=True, size=12)
    headers = ["Unit", "Quantity", "Description"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(start_row + 1, col, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1E4D7B", end_color="1E4D7B", fill_type="solid")
    for i, row in new_df.iterrows():
        ws.cell(start_row + 2 + i, 1, row.get("Unit", ""))
        ws.cell(start_row + 2 + i, 2, row.get("Quantity", 0))
        ws.cell(start_row + 2 + i, 3, row.get("Description", ""))
    retired_start = start_row + 3 + len(new_df)
    ws.cell(retired_start, 1, "RETIRED UNITS").font = Font(bold=True, size=12)
    for col, header in enumerate(headers, 1):
        cell = ws.cell(retired_start + 1, col, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1E4D7B", end_color="1E4D7B", fill_type="solid")
    for i, row in retired_df.iterrows():
        ws.cell(retired_start + 2 + i, 1, row.get("Unit", ""))
        ws.cell(retired_start + 2 + i, 2, row.get("Quantity", 0))
        ws.cell(retired_start + 2 + i, 3, row.get("Description", ""))
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 65
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

st.markdown("### 1. Select Utility")
packet_type = st.selectbox(
    "Choose the utility that matches your work order",
    ["RushShelby", "Tipmont", "JCREMC", "WVPA", "Boone Power", "Jasper County REMC", "NineStar", "Other / Generic"],
    index=0,
    label_visibility="collapsed"
)

st.markdown("### 2. Upload Work Order")
uploaded_file = st.file_uploader("Drop your work order PDF here", type=["pdf"], label_visibility="collapsed")

if uploaded_file is not None:
    with st.spinner("Reading the work order..."):
        try:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                tmp.write(uploaded_file.getvalue())
                tmp_path = tmp.name
            text = ""
            with pdfplumber.open(tmp_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text() or ""
                    text += page_text + "\n"
            os.unlink(tmp_path)

            if packet_type == "RushShelby":
                new_units, retired_units = extract_rushshelby(text)
            else:
                st.info(f"Using general roll-up extraction for **{packet_type}**. Results may need review.")
                new_units, retired_units = extract_tabular_rollup(text)

            if not new_units and not retired_units:
                st.warning("No assembly units were found. The PDF may be image-based or use an unrecognized format.")
            else:
                st.success(f"Found {len(new_units)} units (rolled up).")
                st.markdown("### 3. Review Units")
                st.caption("Edit any values directly in the tables if something needs correcting.")
                col1, col2 = st.columns(2)
                with col1:
                    st.markdown("**New / Install Units**")
                    new_df = pd.DataFrame(new_units) if new_units else pd.DataFrame(columns=["Unit", "Quantity", "Description"])
                    edited_new = st.data_editor(new_df, num_rows="dynamic", use_container_width=True, hide_index=True)
                with col2:
                    st.markdown("**Retired Units**")
                    retired_df = pd.DataFrame(retired_units) if retired_units else pd.DataFrame(columns=["Unit", "Quantity", "Description"])
                    edited_retired = st.data_editor(retired_df, num_rows="dynamic", use_container_width=True, hide_index=True)
                st.markdown("### 4. Download Excel")
                if st.button("Download Excel for Invoicing", type="primary"):
                    excel_data = create_excel(edited_new, edited_retired)
                    st.download_button(
                        label="Click to Download Excel File",
                        data=excel_data,
                        file_name="Hoosier_Edison_Assembly_Units.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
        except Exception as e:
            st.error("Something went wrong while reading the file. Please try again.")
else:
    st.info("Select a utility above and upload a work order PDF to get started.")

st.markdown("---")
st.caption("Hoosier Edison Line Co")
