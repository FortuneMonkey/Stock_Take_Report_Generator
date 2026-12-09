"""Stock Report Updater — appends a new Balance / GR / GI / Balance period from an SAP transaction export."""
import io, re, copy
from collections import defaultdict
from datetime import date, datetime

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment as OxlAlignment
from openpyxl.utils import get_column_letter, column_index_from_string

from modules.common import safe_float
import ui.theme as ui

def _resolve_data_sheet_name(sheet_names, default=None):
    """Return the sheet name that matches 'data' case-insensitively, or `default`
    if no such sheet exists (so callers can fall back to the active/first sheet)."""
    for name in sheet_names:
        if str(name).strip().lower() == 'data':
            return name
    return default

def extract_section_from_ref(ref):
    if not ref or str(ref).strip() in ('', 'nan'): return ''
    ref = str(ref).strip()
    parts = re.split(r'[/\-]', ref, maxsplit=1)
    if len(parts) > 1:
        return parts[0].strip()
    return ' '.join(ref.split()[:3])

def prepare_transaction_df(uploaded_file):
    df = pd.read_excel(uploaded_file, sheet_name=0)
    if 'Section' not in df.columns:
        ref_col = next((c for c in df.columns if 'reference' in str(c).lower()), None)
        if ref_col: df['Section'] = df[ref_col].apply(extract_section_from_ref)
    if 'Code' not in df.columns:
        qty_col = next((c for c in df.columns if str(c).lower() == 'quantity'), None)
        if qty_col: df['Code'] = df[qty_col].apply(lambda x: 'GI' if safe_float(x) < 0 else 'GR')
    if 'Quantity(RemoveNegative)' not in df.columns:
        qty_col = next((c for c in df.columns if str(c).lower() == 'quantity'), None)
        if qty_col: df['Quantity(RemoveNegative)'] = df[qty_col].apply(lambda x: abs(safe_float(x)))
    return df

@st.cache_data(show_spinner=False)
def cached_load_stock_keys(stock_bytes: bytes) -> set:
    """Return set of (MC, Section) tuples. Uses pandas — fast, no openpyxl row iteration."""
    # Row 1 = date headers, row 2 = column names → header=1 (0-indexed)
    # Only read columns A (MC=0) and D (Section=3) — skip everything else
    xls = pd.ExcelFile(io.BytesIO(stock_bytes))
    data_sheet = _resolve_data_sheet_name(xls.sheet_names, default=0)
    df = pd.read_excel(
        xls,
        sheet_name=data_sheet,
        header=1,          # row 2 in Excel is the real header
        usecols=[0, 3],    # col A = MC, col D = Section
        dtype=str,
    )
    df.columns = ["MC", "Section"]
    df = df.dropna(subset=["MC"])
    return set(
        zip(df["MC"].str.strip(), df["Section"].fillna("").str.strip().str.upper())
    )

@st.cache_data(show_spinner=False)
def cached_load_transaction(trans_bytes: bytes) -> pd.DataFrame:
    """Read + enrich the transaction file once per file content (same rules as the report)."""
    return prepare_transaction_df(io.BytesIO(trans_bytes))

def generate_updated_stock_report(trans_df, stock_file):
    wb = openpyxl.load_workbook(stock_file)
    data_sheet = _resolve_data_sheet_name(wb.sheetnames)
    ws = wb[data_sheet] if data_sheet else wb.active

    today_dt = datetime.combine(date.today(), datetime.min.time())
    max_col = ws.max_column
    prev_bal_col = max_col          # last column = previous final balance (e.g. col 20 = T)
    prev_start_col = max_col - 3   # start of previous 4-col group (e.g. col 17 = Q)
    new_start = max_col + 1        # first column of new group (e.g. col 21 = U)

    # ── Row 1: date header — apply fill+style to ALL 4 new columns ─────────
    src_r1 = ws.cell(row=1, column=prev_start_col)
    date_cell = ws.cell(row=1, column=new_start)
    date_cell.value = today_dt
    for i in range(4):
        c = ws.cell(row=1, column=new_start + i)
        if src_r1.has_style:
            c.font          = copy.copy(src_r1.font)
            c.fill          = copy.copy(src_r1.fill)
            c.border        = copy.copy(src_r1.border)
            c.number_format = src_r1.number_format
        # Centre date across the merged span
        c.alignment = OxlAlignment(horizontal='center', vertical='center',
                                   wrap_text=src_r1.alignment.wrap_text if src_r1.has_style else False)
    # Merge the 4 date header cells so it spans like existing periods
    ws.merge_cells(start_row=1, start_column=new_start,
                   end_row=1,   end_column=new_start + 3)

    # ── Row 2: sub-headers Balance / GR / GI / Balance ─────────────────────
    for i, label in enumerate(['Balance', 'GR', 'GI', 'Balance']):
        cell = ws.cell(row=2, column=new_start + i)
        cell.value = label
        src2 = ws.cell(row=2, column=prev_start_col + i)
        if src2.has_style:
            cell.font      = copy.copy(src2.font)
            cell.fill      = copy.copy(src2.fill)
            cell.alignment = copy.copy(src2.alignment)
            cell.border    = copy.copy(src2.border)
            cell.number_format = src2.number_format

    # ── Column widths ────────────────────────────────────────────────────────
    for i in range(4):
        ws.column_dimensions[get_column_letter(new_start+i)].width = \
            ws.column_dimensions[get_column_letter(prev_start_col+i)].width

    # ── Build grouped lookup: (mat_str, sec_str, code) -> summed qty ─────────
    trans_df['_mat']  = trans_df['Material'].astype(str).str.strip()
    trans_df['_sec']  = trans_df['Section'].astype(str).str.strip().str.upper()
    trans_df['_code'] = trans_df['Code'].astype(str).str.strip()
    trans_df['_qty']  = trans_df['Quantity(RemoveNegative)'].fillna(0)
    grp = trans_df.groupby(['_mat','_sec','_code'])['_qty'].sum()

    # Column letters for formulas
    prev_bal_letter = get_column_letter(prev_bal_col)   # e.g. "T"
    new_bal_letter  = get_column_letter(new_start)      # e.g. "U"
    new_gr_letter   = get_column_letter(new_start+1)    # e.g. "V"
    new_gi_letter   = get_column_letter(new_start+2)    # e.g. "W"

    # ── Data rows (existing items) ────────────────────────────────────────────
    existing_keys = set()   # track (mc_str, sec_str) already in stock report
    last_data_row = 2       # track last row with data (for style reference)

    for row_idx in range(3, ws.max_row + 1):
        mc_val  = ws.cell(row=row_idx, column=1).value
        sec_val = ws.cell(row=row_idx, column=4).value
        if mc_val is None: continue

        mc_str  = str(mc_val).strip()
        sec_str = str(sec_val).strip() if sec_val is not None else ''
        sec_key = sec_str.upper()
        existing_keys.add((mc_str, sec_key))
        last_data_row = row_idx

        gr = safe_float(grp.get((mc_str, sec_key, 'GR'), 0))
        gi = safe_float(grp.get((mc_str, sec_key, 'GI'), 0))

        values_and_formulas = [
            f"={prev_bal_letter}{row_idx}",
            gr,
            gi,
            f"={new_bal_letter}{row_idx}+{new_gr_letter}{row_idx}-{new_gi_letter}{row_idx}",
        ]
        for i, val in enumerate(values_and_formulas):
            cell = ws.cell(row=row_idx, column=new_start+i)
            cell.value = val
            src3 = ws.cell(row=row_idx, column=prev_start_col+i)
            if src3.has_style:
                cell.font          = copy.copy(src3.font)
                cell.fill          = copy.copy(src3.fill)
                cell.alignment     = copy.copy(src3.alignment)
                cell.border        = copy.copy(src3.border)
                cell.number_format = src3.number_format

    # ── New items — materials in transaction not yet in stock report ──────────
    # Build lookup: (mc, sec) -> (desc, eun) from transaction
    desc_col = next((c for c in trans_df.columns if 'description' in str(c).lower()), None)
    eun_col  = next((c for c in trans_df.columns
                     if str(c).lower() in ('eun', 'uom', 'unit', 'base unit')), None)

    trans_meta = {}   # (mc, sec) -> (desc, eun)
    for _, row in trans_df[['_mat', '_sec']
                            + ([desc_col] if desc_col else [])
                            + ([eun_col]  if eun_col  else [])].drop_duplicates().iterrows():
        key = (str(row['_mat']).strip(), str(row['_sec']).strip())
        if key not in trans_meta:
            trans_meta[key] = (
                str(row[desc_col]).strip() if desc_col else '',
                str(row[eun_col]).strip()  if eun_col  else '',
            )

    new_items = [(k, v) for k, v in trans_meta.items() if k not in existing_keys]
    new_items.sort(key=lambda x: (x[0][1], x[0][0]))   # sort by Section then MC

    for (mc_str, sec_str), (desc, eun) in new_items:
        row_idx = ws.max_row + 1

        # Copy row style from last data row
        def _copy_cell(src_row, src_col, dst_row, dst_col, value):
            dst = ws.cell(row=dst_row, column=dst_col)
            dst.value = value
            src = ws.cell(row=src_row, column=src_col)
            if src.has_style:
                dst.font      = copy.copy(src.font)
                dst.fill      = copy.copy(src.fill)
                dst.alignment = copy.copy(src.alignment)
                dst.border    = copy.copy(src.border)
                dst.number_format = src.number_format

        # Fixed columns: MC, Description, EUn, Section
        _copy_cell(last_data_row, 1, row_idx, 1, mc_str)
        _copy_cell(last_data_row, 2, row_idx, 2, desc)
        _copy_cell(last_data_row, 3, row_idx, 3, eun)
        _copy_cell(last_data_row, 4, row_idx, 4, sec_str)

        # Previous period columns — fill with 0 so formulas resolve cleanly
        for col in range(5, new_start):
            _copy_cell(last_data_row, col, row_idx, col, 0)

        # New period: Balance=0 (no prior stock), GR, GI, final Balance
        gr = safe_float(grp.get((mc_str, sec_str, 'GR'), 0))
        gi = safe_float(grp.get((mc_str, sec_str, 'GI'), 0))
        new_period = [
            0,      # Balance (new item — no previous balance)
            gr,
            gi,
            f"={new_bal_letter}{row_idx}+{new_gr_letter}{row_idx}-{new_gi_letter}{row_idx}",
        ]
        for i, val in enumerate(new_period):
            _copy_cell(last_data_row, prev_start_col+i, row_idx, new_start+i, val)

    # ── Section tabs ─────────────────────────────────────────────────────────
    # Collect all rows (including new ones) into a dataframe for easy grouping
    final_max_row = ws.max_row
    final_max_col = ws.max_column

    # Read the full updated main sheet into memory (values only — fast)
    all_rows = []

    for r in range(3, final_max_row + 1):
        mc_v = ws.cell(r, 1).value
        if mc_v is None:
            continue
        row_data = []
        for c in range(1, final_max_col + 1):
            row_data.append(ws.cell(r, c).value)
        all_rows.append(row_data)

    # Group rows by Section (col 4, index 3)
    section_rows = defaultdict(list)
    for row_data in all_rows:
        sec = str(row_data[3]).strip() if row_data[3] is not None else "Unknown"
        section_rows[sec].append(row_data)

    def _num(v):
        # Preserve decimals (previous version used int(), which truncated
        # fractional balances to 0 and silently dropped anything < 1).
        return float(v) if isinstance(v, (int, float)) else 0.0

    _cell_ref_re = re.compile(r'([A-Z]+)(\d+)')

    def _resolve_row_formulas(row_data):
        """Resolve simple formula strings (e.g. '=U5' or '=U5+V5-W5') stored
        in the main sheet into actual numeric values, using values already
        resolved earlier in the same row. The formulas this app writes only
        ever reference earlier columns of the same row (previous period's
        Balance/Final Balance), so a single left-to-right pass is enough.
        Without this, re-updating an already-updated file wipes/zeroes every
        prior period's Balance columns because their cell values are stored
        as formula strings, not numbers."""
        resolved = {}
        for idx, raw in enumerate(row_data, start=1):
            if isinstance(raw, str) and raw.startswith('='):
                expr = raw[1:]
                def _repl(m):
                    col_idx = column_index_from_string(m.group(1))
                    return str(resolved.get(col_idx, 0))
                expr = _cell_ref_re.sub(_repl, expr)
                try:
                    resolved[idx] = eval(expr, {"__builtins__": {}})
                except Exception:
                    resolved[idx] = 0
            else:
                resolved[idx] = raw
        return resolved

    def _write_section_sheet(wb, sheet_name, rows):
        safe_name = sheet_name[:31]
        if safe_name in wb.sheetnames:
            del wb[safe_name]
        ws_sec = wb.create_sheet(title=safe_name)

        # ── Row 1: copy per-period date headers — fill ALL 4 cols per group + merge
        # Replicate every merge group from main sheet row 1 into section sheet
        main_merges_row1 = [
            m for m in ws.merged_cells.ranges if m.min_row == 1 and m.max_row == 1
        ]
        for m in main_merges_row1:
            # Apply fill/style to all cols in this merge group
            src_r1 = ws.cell(1, m.min_col)
            for c_idx in range(m.min_col, m.max_col + 1):
                c = ws_sec.cell(1, c_idx)
                if c_idx == m.min_col:
                    c.value = src_r1.value  # date value only on first cell
                if src_r1.has_style:
                    c.font          = copy.copy(src_r1.font)
                    c.fill          = copy.copy(src_r1.fill)
                    c.border        = copy.copy(src_r1.border)
                    c.number_format = src_r1.number_format
                    # Centre the date horizontally
                    c.alignment = OxlAlignment(horizontal='center', vertical='center',
                                               wrap_text=src_r1.alignment.wrap_text)
            ws_sec.merge_cells(start_row=1, start_column=m.min_col,
                               end_row=1,   end_column=m.max_col)

        # For any non-merged row-1 cols (static header cols), copy as-is
        merged_cols_r1 = {c for m in main_merges_row1 for c in range(m.min_col, m.max_col+1)}
        for c_idx in range(1, final_max_col + 4):
            if c_idx not in merged_cols_r1:
                c = ws_sec.cell(1, c_idx)
                src = ws.cell(1, c_idx)
                c.value = src.value
                if src.has_style:
                    c.font = copy.copy(src.font)
                    c.fill = copy.copy(src.fill)
                    c.alignment = copy.copy(src.alignment)
                    c.border = copy.copy(src.border)
                    c.number_format = src.number_format

        # ── Row 2: sub-headers — copy style + value from main sheet
        for c_idx in range(1, final_max_col + 4):
            c2 = ws_sec.cell(2, c_idx)
            src2 = ws.cell(2, c_idx)
            c2.value = src2.value
            if src2.has_style:
                c2.font      = copy.copy(src2.font)
                c2.fill      = copy.copy(src2.fill)
                c2.alignment = copy.copy(src2.alignment)
                c2.border    = copy.copy(src2.border)
                c2.number_format = src2.number_format

        # Data rows: row_data has cols 1..max_col (0-based index 0..max_col-1)
        # New period cols (new_start..new_start+3) must be computed here since
        # they don't exist in row_data (main sheet stores them as formulas)
        for r_idx, row_data in enumerate(rows, start=3):
            mc_str  = str(row_data[0]).strip()
            sec_str = str(row_data[3]).strip() if row_data[3] else ''
            resolved_row = _resolve_row_formulas(row_data)
            prev_bal = _num(resolved_row.get(prev_bal_col, 0))  # last col = prev balance
            gr = safe_float(grp.get((mc_str, sec_str.upper(), 'GR'), 0))
            gi = safe_float(grp.get((mc_str, sec_str.upper(), 'GI'), 0))
            new_bal = prev_bal + gr - gi

            for c_idx in range(1, final_max_col + 1):
                val = resolved_row.get(c_idx)
                cell = ws_sec.cell(r_idx, c_idx)
                cell.value = val
                src_c = ws.cell(3, c_idx)  # style ref from first data row of main
                if src_c.has_style:
                    cell.font = copy.copy(src_c.font)
                    cell.fill = copy.copy(src_c.fill)
                    cell.alignment = copy.copy(src_c.alignment)
                    cell.border = copy.copy(src_c.border)
                    cell.number_format = src_c.number_format

            # New period cols: Balance, GR, GI, New Balance
            for c_idx, val in enumerate([prev_bal, gr, gi, new_bal], start=new_start):
                cell = ws_sec.cell(r_idx, c_idx)
                cell.value = val
                src_c = ws.cell(3, c_idx)
                if src_c.has_style:
                    cell.font = copy.copy(src_c.font)
                    cell.fill = copy.copy(src_c.fill)
                    cell.alignment = copy.copy(src_c.alignment)
                    cell.border = copy.copy(src_c.border)
                    cell.number_format = src_c.number_format

        # Column widths
        for c_idx in range(1, final_max_col + 5):
            ws_sec.column_dimensions[get_column_letter(c_idx)].width =                 ws.column_dimensions[get_column_letter(c_idx)].width

        return ws_sec

    # Normalise section keys (e.g. "adM" -> "ADM") so they merge into one tab
    normalised = defaultdict(list)
    for sec_name, rows in section_rows.items():
        normalised[sec_name.strip().upper()].extend(rows)

    for sec_name in sorted(normalised.keys()):
        _write_section_sheet(wb, sec_name, normalised[sec_name])

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf


# ══════════════════════════════════════════════════════════════════════════════
# PAGE
# ══════════════════════════════════════════════════════════════════════════════
def _preview(trans_bytes, stock_bytes):
    """Show which transaction materials are new to the stock report."""
    df = cached_load_transaction(trans_bytes).copy()
    existing_keys = cached_load_stock_keys(stock_bytes)
    df["_mat"] = df["Material"].astype(str).str.strip()
    df["_sec"] = df["Section"].astype(str).str.strip().str.upper()
    idx = pd.MultiIndex.from_arrays([df["_mat"], df["_sec"]])
    df["is_new"] = ~idx.isin(pd.MultiIndex.from_tuples(existing_keys)) if existing_keys else True

    desc_col = next((c for c in df.columns if "description" in str(c).lower()), None)
    eun_col = next((c for c in df.columns if str(c).lower() in ("eun", "uom", "unit")), None)
    summary_cols = [c for c in ["Material", desc_col, "Section", eun_col] if c and c in df.columns]
    new_mc = (df[df["is_new"]][summary_cols].drop_duplicates()
              .sort_values(["Section", "Material"]).reset_index(drop=True))

    c1, c2, c3 = st.columns(3)
    c1.metric("Transactions", f"{len(df):,}")
    c2.metric("Materials", f"{df['_mat'].nunique():,}")
    c3.metric("New materials", f"{len(new_mc):,}")

    if len(new_mc):
        st.warning(f"**{len(new_mc)} new material(s)** are not in the stock report yet — they will be added as new rows.")
        with st.expander(f"📋 View {len(new_mc)} new material(s)", expanded=True):
            st.dataframe(new_mc, use_container_width=True, hide_index=True)
    else:
        st.success("✅ All transaction materials already exist in the stock report.")

    show_cols = [c for c in ["Material", "Material Description", "Section", "Code", "Quantity",
                             "Quantity(RemoveNegative)", "EUn"] if c in df.columns]
    with st.expander("👁️ Full transaction preview", expanded=False):
        new_rows = df[df["is_new"]][show_cols].drop_duplicates()
        old_rows = df[~df["is_new"]][show_cols].drop_duplicates()
        if not new_rows.empty:
            st.markdown(f"**🟡 New items ({len(new_rows)} rows)**")
            st.dataframe(new_rows.reset_index(drop=True), use_container_width=True, hide_index=True)
        if not old_rows.empty:
            st.markdown(f"**Existing items ({len(old_rows)} rows)**")
            st.dataframe(old_rows.reset_index(drop=True), use_container_width=True, hide_index=True)


def render():
    today_label = date.today().strftime("%d-%b-%Y")
    ui.page_header("📊", "Stock Report Updater",
                   f"Append today's period ({date.today():%d %b %Y}) from SAP GI/GR transaction data")

    with ui.card("stock_updater-1"):
        ui.section("Upload files")
        c1, c2 = st.columns(2)
        trans_file = c1.file_uploader("📋 Transaction file (.xlsx)", type=["xlsx"], key="trans_upload",
                                      help="SAP GI/GR export — needs Material, Reference, Quantity columns.")
        stock_file = c2.file_uploader("📦 Stock report (.xlsx)", type=["xlsx"], key="stock_upload",
                                      help="Current stock report with Balance / GR / GI / Balance column groups.")

    if not (trans_file and stock_file):
        st.info("Upload both files to continue.")
        return

    with ui.card("stock_updater-2"):
        ui.section("Preview")
        try:
            _preview(trans_file.getvalue(), stock_file.getvalue())
        except Exception as e:
            st.error(f"Could not process files: {e}")

    with ui.card("stock_updater-3"):
        ui.section("Generate")
        st.caption(f"A new column group **{today_label}** (Balance · GR · GI · New Balance) is appended, "
                   "and each section gets its own tab so every department can see its data without filtering.")
        if st.button("🔄 Generate Updated Stock Report", type="primary", use_container_width=True):
            with st.spinner("Processing…"):
                try:
                    trans_df = cached_load_transaction(trans_file.getvalue()).copy()
                    buf = generate_updated_stock_report(trans_df, io.BytesIO(stock_file.getvalue()))
                    out_name = f"Stock_Report_Updated_{today_label}.xlsx"
                    st.download_button(f"⬇️ Download {out_name}", buf, file_name=out_name,
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       use_container_width=True, type="primary")
                    st.success("✅ Done — new date column appended with formulas.")
                except Exception as e:
                    st.error(f"❌ {e}")
