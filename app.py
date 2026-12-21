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

def extract_boone_from_tables(pdf_path):
    construct = defaultdict(int)
    retire = defaultdict(int)
    poles = defaultdict(int)
    wire = defaultdict(int)

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                if not table or len(table) < 2:
                    continue
                # Look for header row containing key columns
                header = [str(cell).upper() if cell else "" for cell in table[0]]
                if not any("HEIGHT" in h or "PRI OH" in h or "WIRE" in h for h in header):
                    continue

                for row in table[1:]:
                    row = [str(cell).strip() if cell else "" for cell in row]
                    if not any(row):
                        continue

                    # Find action (C/R/E) — usually early in the row
                    action = "C"
                    for cell in row[:5]:
                        if cell.upper() in ["C", "R", "E"]:
                            action = cell.upper()
                            break

                    # Height / Class / Pole (look for patterns like 60M-1 or 60/3)
                    for cell in row:
                        if re.search(r"\d{2}['M]?-\d|\d{2}/\d", cell.upper()):
                            poles[cell.upper().replace("'", "")] += 1

                    # Pair quantities with following unit cells (simple adjacent logic)
                    for i, cell in enumerate(row):
                        if cell.isdigit() and i + 1 < len(row):
                            qty = int(cell)
                            unit = row[i + 1].upper().strip()
                            if re.match(r"[A-Z0-9\-\.']{3,}", unit) and not unit.isdigit():
                                target = retire if action == "R" else construct
                                target[unit] += qty

                    # Wire totals (look for HX-xxx and nearby numbers)
                    for i, cell in enumerate(row):
                        if re.search(r"HX-?\d{3}", cell.upper()):
                            wtype = re.search(r"HX-?\d{3}", cell.upper()).group()
                            # Look for a number in nearby cells (prefer later columns for total)
                            for j in range(max(0, i-2), min(len(row), i+3)):
                                if row[j].isdigit() and int(row[j]) > 10:
                                    wire[wtype] += int(row[j])
                                    break

    new_units = [{"Unit": u, "Quantity": q, "Description": ""} for u, q in sorted(construct.items())]
    for p, q in sorted(poles.items()):
        new_units.append({"Unit": p, "Quantity": q, "Description": "Pole height/class"})
    for w, ft in sorted(wire.items()):
        new_units.append({"Unit": w, "Quantity": ft, "Description": "Total wire footage"})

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
            ws.cell(row, 2, int(r.get("Quantity", 0)) if str(r.get("Quantity", "")).isdigit() else r.get("Quantity", 0))
            ws.cell(row, 3, str(r.get("Description", "")))
            row += 1
        row += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 30
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# UI
utility = st.selectbox("1. Select Utility", ["RushShelby", "Boone Power", "NineStar", "Tipmont", "Jasper County REMC", "JCREMC", "WVPA", "Other"])
uploaded = st.file_uploader("2. Upload Work Order PDF", type="pdf")

if uploaded:
    with st.spinner("Processing..."):
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(uploaded.getvalue())
            path = tmp.name

        if utility == "RushShelby":
            text = ""
            with pdfplumber.open(path) as pdf:
                for page in pdf.pages:
                    text += (page.extract_text() or "") + "\n"
            new_u, ret_u = extract_rushshelby(text)
        else:
            st.info("Using table-based extraction for this utility.")
            new_u, ret_u = extract_boone_from_tables(path)

        os.unlink(path)

    if not new_u and not ret_u:
        st.warning("No units found. PDF may be image-only.")
    else:
        st.success(f"Extracted {len(new_u)} new items and {len(ret_u)} retired items.")
        c1, c2 = st.columns(2)
        with c1:
            st.write("**New / Install Units**")
            df_new = st.data_editor(pd.DataFrame(new_u), num_rows="dynamic", use_container_width=True)
        with c2:
            st.write("**Retired Units**")
            df_ret = st.data_editor(pd.DataFrame(ret_u) if ret_u else pd.DataFrame(columns=["Unit","Quantity","Description"]), num_rows="dynamic", use_container_width=True)
        if st.button("Download Excel", type="primary"):
            st.download_button("Download Excel File", create_excel(df_new, df_ret), "Hoosier_Edison_Units.xlsx")
else:
    st.info("Select a utility and upload a PDF.")
