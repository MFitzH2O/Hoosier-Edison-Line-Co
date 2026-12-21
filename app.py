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
    """Boone Power / tabular staking sheet logic."""
    construct = defaultdict(int)
    retire = defaultdict(int)
    poles = defaultdict(int)          # height/class
    wire_footage = defaultdict(int)   # by wire type

    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    for line in lines:
        # Look for C/R/E marker near the start of relevant rows
        action_match = re.search(r"\b([CRE])\b", line)
        action = action_match.group(1) if action_match else None

        # HEIGHT CLASS (example patterns: 60/3, 45/4, etc.)
        height_matches = re.findall(r"\b(\d{2}/\d)\b", line)
        for h in height_matches:
            poles[h] += 1

        # TOTAL WIRE style footage (numbers followed by wire type indicators)
        wire_matches = re.findall(r"(\d+)\s*(HX-?\d{3}|ACSR|\d{3}\s*ACSR)", line, re.I)
        for footage, wtype in wire_matches:
            wire_footage[wtype.upper()] += int(footage)

        # General unit + quantity pairs (very approximate for text extraction)
        unit_qty = re.findall(r"(\d+)\s+([A-Z]{1,4}[-.]?\d{1,4}[A-Z0-9\-]*)", line)
        for qty, unit in unit_qty:
            unit = unit.upper()
            if action == "C":
                construct[unit] += int(qty)
            elif action == "R":
                retire[unit] += int(qty)
            else:
                construct[unit] += int(qty)  # default to construct if unclear

    # Build result lists
    new_units = [{"Unit": u, "Quantity": q, "Description": ""} for u, q in sorted(construct.items())]
    # Add poles
    for h, q in sorted(poles.items()):
        new_units.append({"Unit": f"POLE {h}", "Quantity": q, "Description": "Pole by height/class"})
    # Add wire
    for w, ft in sorted(wire_footage.items()):
        new_units.append({"Unit": f"WIRE {w}", "Quantity": ft, "Description": "Total footage"})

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
        if df is None or df.empty:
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
            ws.cell(row, 2, int(r.get("Quantity", 0)) if pd.notna(r.get("Quantity")) else 0)
            ws.cell(row, 3, r.get("Description", ""))
            row += 1
        row += 1
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 40
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# --- UI ---
utility = st.selectbox(
    "1. Select Utility",
    ["RushShelby", "Boone Power", "NineStar", "Tipmont", "Jasper County REMC", "JCREMC", "WVPA", "Other"]
)

uploaded = st.file_uploader("2. Upload Work Order PDF", type="pdf")

if uploaded:
    with st.spinner("Reading the work order..."):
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
    elif utility in ["Boone Power", "NineStar", "JCREMC", "WVPA"]:
        st.info("Using Boone Power–style tabular extraction. Please review quantities.")
        new_u, ret_u = extract_boone_power(text)
    else:
        new_u, ret_u = extract_rushshelby(text)  # fallback

    if not new_u and not ret_u:
        st.warning("No units found. The PDF may be image-based.")
        with st.expander("Raw extracted text"):
            st.text(text[:3000] or "No text extracted.")
    else:
        st.success(f"Found {len(new_u)} new/install items and {len(ret_u)} retired items.")
        c1, c2 = st.columns(2)
        with c1:
            st.write("**New / Install Units**")
            df_new = st.data_editor(
                pd.DataFrame(new_u),
                num_rows="dynamic",
                use_container_width=True
            )
        with c2:
            st.write("**Retired Units**")
            df_ret = st.data_editor(
                pd.DataFrame(ret_u) if ret_u else pd.DataFrame(columns=["Unit", "Quantity", "Description"]),
                num_rows="dynamic",
                use_container_width=True
            )
        if st.button("Download Excel for Invoicing", type="primary"):
            st.download_button(
                "Click to Download Excel File",
                data=create_excel(df_new, df_ret),
                file_name="Hoosier_Edison_Assembly_Units.xlsx"
            )
else:
    st.info("Select a utility and upload a work order to begin.")

