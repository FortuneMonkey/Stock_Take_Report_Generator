"""Petty Cash — fills the Journal sheet from the 'Current claim' items on the Summary sheet."""
import io, re, zipfile
from datetime import date

import openpyxl
import pandas as pd
import streamlit as st

import ui.theme as ui

PC_MEASURE_UNITS = {
    "EA","CYL","BT","LGT","SET","L","CAN","ASY","ROL","KG","M3","BAG","BOX",
    "PAA","ML","UN","SHT","PAC","G","KIT","TUB","PL","PAD","OZ","PAIL","M",
    "DZ","IDR","Gram","METER","AU","RM","PC","GAL","TO","Pak","test","TON",
    "VL","LOT",
}

def pc_parse_qty_unit(description):
    matches = re.findall(r'\(([^)]+)\)', description)
    if not matches: return None, None
    last = matches[-1].strip()
    m = re.match(r'^([\d.,]+)\s*([A-Za-z]+)$', last)
    if not m: return None, None
    qty_str, unit = m.group(1), m.group(2)
    if unit not in PC_MEASURE_UNITS and unit.lower() not in {u.lower() for u in PC_MEASURE_UNITS}:
        return None, None
    try:
        qty = float(qty_str.replace(",", ""))
        qty = int(qty) if qty == int(qty) else qty
    except ValueError:
        return None, None
    return qty, unit

def pc_find_claim_start(ws_summary):
    # Use enumerate — avoids relying on cell.row which fails on EmptyCell in read_only mode
    for row_idx, row in enumerate(ws_summary.iter_rows(values_only=True), start=1):
        for val in row:
            if val and "Current claim" in str(val):
                return row_idx + 1
    raise ValueError("Could not find 'Current claim' row in Summary sheet.")

def pc_collect_items(ws_summary, start_row):
    items = []
    for row_idx, row in enumerate(ws_summary.iter_rows(values_only=True), start=1):
        if row_idx < start_row:
            continue
        # row is a tuple of values; col F=index5, col H=index7
        f_val = row[5] if len(row) > 5 else None
        h_val = row[7] if len(row) > 7 else None
        if f_val and "Total" in str(f_val):
            break
        if f_val and h_val:
            items.append((row_idx, str(f_val).strip(), h_val))
    return items

def pc_process_file(file_bytes: bytes, filename: str):
    """Process one petty cash Excel — fill the Journal sheet. Returns (updated bytes, item count)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    if "Summary" not in wb.sheetnames:
        raise ValueError(f"{filename}: Sheet 'Summary' not found.")
    if "Journal" not in wb.sheetnames:
        raise ValueError(f"{filename}: Sheet 'Journal' not found.")

    ws_s = wb["Summary"]
    ws_j = wb["Journal"]

    claim_start = pc_find_claim_start(ws_s)
    items = pc_collect_items(ws_s, claim_start)
    if not items:
        raise ValueError(f"{filename}: No claim items found.")

    JOURNAL_START = 4
    COL_REF, COL_CC, COL_DHT, COL_DOC, COL_POST, COL_CUR = 1, 2, 3, 4, 5, 6
    COL_AMT_DOC, COL_AMT_LOC, COL_QTY, COL_UNIT = 10, 11, 13, 14
    COL_ASSIGN, COL_TEXT = 15, 16

    # Header row
    ws_j.cell(JOURNAL_START, COL_REF).value   = "PC/R&D"
    ws_j.cell(JOURNAL_START, COL_CC).value    = 2007
    ws_j.cell(JOURNAL_START, COL_DHT).value   = "Reimbursement"
    ws_j.cell(JOURNAL_START, COL_CUR).value   = "IDR"

    src_fmt = ws_s["E4"].number_format
    date_fmt = src_fmt if src_fmt and src_fmt != "General" else "dd/mm/yyyy"
    for col in (COL_DOC, COL_POST):
        c = ws_j.cell(JOURNAL_START, col)
        c.value = "=Summary!E4"
        c.number_format = date_fmt

    # Per-item rows
    for idx, (sum_row, desc, _credit) in enumerate(items):
        j_row = JOURNAL_START + idx
        ws_j.cell(j_row, COL_TEXT).value     = f"=Summary!F{sum_row}"
        ws_j.cell(j_row, COL_AMT_DOC).value  = f"=Summary!H{sum_row}"
        ws_j.cell(j_row, COL_AMT_LOC).value  = "IDR"
        ws_j.cell(j_row, COL_ASSIGN).value   = "R&D"
        qty, unit = pc_parse_qty_unit(desc)
        ws_j.cell(j_row, COL_QTY).value  = qty
        ws_j.cell(j_row, COL_UNIT).value = unit

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), len(items)


# ══════════════════════════════════════════════════════════════════════════════
# PAGE
# ══════════════════════════════════════════════════════════════════════════════
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _preview_file(f):
    """Read-only preview of the claim items in one file."""
    with st.expander(f"📄 {f.name}", expanded=True):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(f.getvalue()), read_only=True, data_only=True)
            try:
                if "Summary" not in wb.sheetnames:
                    st.error("❌ No 'Summary' sheet found."); return
                if "Journal" not in wb.sheetnames:
                    st.warning("⚠️ No 'Journal' sheet found — this file will fail."); return
                items = pc_collect_items(wb["Summary"], pc_find_claim_start(wb["Summary"]))
            finally:
                wb.close()
        except ValueError as e:
            st.error(f"❌ {e}"); return
        except Exception as e:
            st.error(f"❌ Could not read file: {e}"); return
        if not items:
            st.warning("No claim items found in this file."); return
        st.success(f"✅ {len(items)} claim item(s) found")
        rows = []
        for _, desc, credit in items:
            qty, unit = pc_parse_qty_unit(desc)
            rows.append({"Description": desc, "Amount (IDR)": credit, "Qty": qty or "", "Unit": unit or ""})
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def render():
    ui.page_header("💰", "Petty Cash", "Fill the Journal sheet from the 'Current claim' items — one or many files")

    with ui.card("petty_cash-1"):
        ui.section("Upload files")
        files = st.file_uploader("Upload Petty Cash Excel file(s)", type=["xlsx"], accept_multiple_files=True,
                                 key="pc_upload", label_visibility="collapsed",
                                 help="Each file needs a **Summary** sheet (with a 'Current claim' section) and a **Journal** sheet.")
    if not files:
        st.info("Upload one or more Petty Cash Excel files to get started.")
        st.session_state.pop("pc_results", None)
        return

    with ui.card("petty_cash-2"):
        ui.section(f"Preview · {len(files)} file(s)")
        for f in files: _preview_file(f)

    with ui.card("petty_cash-3"):
        ui.section("Process")
        if st.button("⚙️ Process all files", type="primary", use_container_width=True):
            results, errors = [], []
            with st.spinner(f"Processing {len(files)} file(s)…"):
                for f in files:
                    try:
                        out_bytes, n_items = pc_process_file(f.getvalue(), f.name)
                        results.append((f.name, out_bytes, n_items))
                    except Exception as e:
                        errors.append((f.name, str(e)))
            st.session_state.pc_results = {"files": [f.name for f in files], "results": results, "errors": errors}

        res = st.session_state.get("pc_results")
        if not res or res["files"] != [f.name for f in files]:
            return                                  # nothing processed for the current upload yet
        for fname, err in res["errors"]:
            st.error(f"❌ {fname}: {err}")
        results = res["results"]
        if not results:
            return
        st.success(f"✅ {len(results)} file(s) processed.")
        if len(results) == 1:
            fname, out_bytes, n_items = results[0]
            st.download_button(f"⬇️ Download {fname}", data=out_bytes, file_name=fname, mime=XLSX_MIME,
                               use_container_width=True, type="primary")
            st.caption(f"{n_items} item(s) written to the Journal sheet.")
            return
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for fname, out_bytes, _ in results:
                zf.writestr(fname, out_bytes)
        zip_name = f"Petty_Cash_Processed_{date.today():%d-%b-%Y}.zip"
        st.download_button(f"⬇️ Download all {len(results)} files as ZIP", data=zip_buf.getvalue(),
                           file_name=zip_name, mime="application/zip", use_container_width=True, type="primary")
        with st.expander("Individual downloads"):
            for i, (fname, out_bytes, n_items) in enumerate(results):
                st.download_button(f"⬇️ {fname}  ({n_items} items)", data=out_bytes, file_name=fname,
                                   mime=XLSX_MIME, use_container_width=True, key=f"pc_dl_{i}")
