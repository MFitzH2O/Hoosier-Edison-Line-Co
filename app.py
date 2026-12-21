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

st.set_page_config(page_title="Hoosier Edison Line Co", page_icon="⚡", layout="wide")

st.markdown('<h1 style="color:#1e3a5f;">Hoosier Edison Line Co</h1>', unsafe_allow_html=True)
st.caption("Upload a work order • Review assembly units • Download Excel for invoicing")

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

def extract_boone_power(text):
    construct = defaultdict(int)
    retire = defaultdict(int)
    poles = defaultdict(int)
    wire = defaultdict(int)

    # Stronger patterns for full unit codes
    unit_pattern = re.compile(
        r"\b(\d{2,3}'?M-\d|[A-Z]{1,3}-\d{3,4}|[A-Z]\d\.\d+[A-Z]?|HX-\d{3}|F\d\.\d+|G\d\.\d+|H\d\.\d+|E\d\.\d+[A-Z]?)\b",
        re.I
    )

    lines = text.splitlines()
    for line in lines:
        line_upper = line.upper()

        # C / R / E action
        action = None
        if re.search(r"\bC\b", line):
            action = "C"
        elif re.search(r"\bR\b", line):
            action = "R"

        # Poles (height/class style and 60'M-1 style)
        for m in re.findall(r"\b(\d{2}'?M-\d|\d{2}/\d)\b", line_upper):
            poles[m] += 1

        # Wire footage (TOTAL WIRE)
        for footage, wtype in re.findall(r"(\d{2,5})\s*(HX-?\d{3})", line_upper):
            wire[wtype] += int(footage)

        # Assembly units
        for unit in unit_pattern.findall(line):
            unit = unit.upper().replace("'", "")
            target = construct if action != "R" else retire
            target[unit] += 1   # text extraction rarely gives clean qty pairing, so count occurrences

    # Build lists
    new_units = []
    for u, q in sorted(construct.items()):
        new_units.append({"Unit": u, "Quantity": q, "Description": ""})
    for p, q in sorted(poles.items()):
        new_units.append({"Unit": p, "Quantity": q, "Description": "Pole"})
    for w, ft in sorted(wire.items()):
        new_units.append({"Unit": w, "Quantity": ft, "Description": "Wire footage"})

    retired_units = [{"Unit": u, "Quantity": q, "Description": ""} for u, q in sorted(retire.items())]

    return new_units, retired_units

def create_excel(new_df, retired_df):
    wb = Workbook()
    ws = wb.active
    ws.title = "Assembly Units"
    ws["A1"] = "Hoosier Edison Line Co - Assembly Units"
    ws["A1"].font = Font(bold=True, size=14, color="1E3A5F")
    row = 3
    for title, df in [("NEW / INSTALL UNITS", new_df), ("RETIRED UNITS", retired_df)]:
        if df is None or len(df) == 0:
            continue
        ws.cell(row, 1, title).font = Font(bold=True)
        row += 1
        for col, h in enumerate(["Unit", "Quantity", "Description"], 1):
            cell = ws.cell(row, col, h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1E4D7B")
        row += 1
        for _, r in df.iterrows():
            ws.cell(row, 1, str(r.get("Unit", "")))
            try:
                ws.cell(row, 2, int(r.get("Quantity", 0)))
            except:
                ws.cell(row, 2, r.get("Quantity", 0))
            ws.cell(row, 3, str(r.get("Description", "")))
            row += 1
        row += 1
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 30
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# UI
utility = st.selectbox(
    "1. Select Utility",
    ["RushShelby", "Boone Power", "NineStar", "Tipmont", "Jasper County REMC", "JCREMC", "WVPA", "Other"]
)

uploaded = st.file_uploader("2. Upload Work Order PDF", type="pdf")

if uploaded:
    with st.spinner("Reading..."):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(uploaded.getvalue())
            path = tmp.name
        text = ""
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                text += (page.extract_text() or "") + "\n"
        os.unlink(path)

    if utility == "RushShelby":
        new_u, ret_u = extract_rushshelby(text)
    else:
        st.info("Using tabular extraction. Review and edit quantities as needed.")
        new_u, ret_u = extract_boone_power(text)

    if not new_u and not ret_u:
        st.warning("No units found.")
        with st.expander("Raw text"):
            st.text(text[:4000])
    else:
        st.success(f"Extracted {len(new_u)} items")
        c1, c2 = st.columns(2)
        with c1:
            st.write("**New / Install**")
            df_new = st.data_editor(pd.DataFrame(new_u), num_rows="dynamic", use_container_width=True)
        with c2:
            st.write("**Retired**")
            df_ret = st.data_editor(
                pd.DataFrame(ret_u) if ret_u else pd.DataFrame(columns=["Unit","Quantity","Description"]),
                num_rows="dynamic", use_container_width=True
            )
        if st.button("Download Excel", type="primary"):
            st.download_button("Download", create_excel(df_new, df_ret), "Assembly_Units.xlsx")
else:
    st.info("Select utility and upload PDF.")
