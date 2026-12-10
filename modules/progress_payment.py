"""Progress Payment — builds MPP, Cover HK, Rekap Hasil Kerja and Rekap Banding (template layout)
from the upload / Section / Work Code sheets, and copies the source sheets into the report."""
import io, os, re, copy, json
from datetime import date, datetime

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl import Workbook as PPWorkbook
from openpyxl.styles import Alignment as PPAlignment, Border as PPBorder, Font as PPFont, Side as PPSide
from openpyxl.worksheet.pagebreak import Break as PPBreak
from openpyxl.utils import get_column_letter as pp_col

from modules.common import fmt_idr, data_path
import ui.theme as ui

_ID_MONTHS = ["Januari","Februari","Maret","April","Mei","Juni","Juli",
              "Agustus","September","Oktober","November","Desember"]

def pp_default_reporting_date(d=None):
    d = d or date.today()
    return f"{d:%A}, {_ID_MONTHS[d.month-1]} {d:%d}, {d.year}"

PP_DEFAULTS = {
    "contractor_mpp": "Koperasi Kuantan Madani",
    "contractor_rekap": "Koperasi Kuantan Madani, PT",
    "department": "APRIL Fiber Research and Development",
    "contract_number": "Approve RFC",
    "po_number": 9000883012,
    "reporting_date": None,       # None = today
    "period_text": None,          # None = auto from upload dates
    "pph_rate": 0.02,
    # Code values (matched ignoring case and spaces: "Over Time" = "Overtime")
    "manpower_code": "Manpower",
    "overtime_code": "Over Time",
    "ot_transport_code": "Over Time Transport",
    "transport_code": "Transport Deduction",
    "account_codes": {"Material": 4519900031, "Adjustment": 5040160000, "Penalty": 5040160000},
    # signatures
    "mpp_prepared": "Jessika Sembiring",
    "mpp_checked": "Susanna Chitraresmi",
    "mpp_approved": "Alvaro J. Duran S.",
    "rekap_prepared": "Jessika Sembiring",
    # per-section Acknowledged / Approved on Rekap Hasil Kerja (blank = not shown)
    "section_signers": {
        "Eucalyptus Silviculture":     {"acknowledged": "",                 "approved": "Iswandi"},
        "Eucalyptus Tree Improvement": {"acknowledged": "Hanar Prasetyo Aji", "approved": "M. Yuliarto"},
        "Soil Science":                {"acknowledged": "Marda Deta",       "approved": "Iswandi"},
    },
}
PP_OTHER_CODES = [("overtime_code", "Overtime Total"),
                  ("ot_transport_code", "Overtime Transport Total"),
                  ("transport_code", "Transport Deduction Total")]
PP_CONFIG_FILE = data_path("pp_config.json")


def pp_code_key(text):
    """'Over Time ' / 'overtime' / 'OVER-TIME' -> 'overtime' (how Code values are compared)."""
    return re.sub(r"[\s_\-]+", "", str(text).lower())
# source sheets copied into the report, in this order (matched ignoring case/spaces)
PP_SOURCE_SHEETS = ["upload", "Work Code", "Code", "Vendor", "Section"]

def pp_load_config():
    cfg = copy.deepcopy(PP_DEFAULTS)
    if os.path.exists(PP_CONFIG_FILE):
        try:
            with open(PP_CONFIG_FILE) as f: saved = json.load(f)
            signers = saved.pop("section_signers", {})
            cfg.update({k: v for k, v in saved.items() if k in cfg})
            cfg["section_signers"].update(signers)
        except Exception:
            pass
    return cfg

def pp_save_config(cfg):
    keep = ("contractor_mpp", "contractor_rekap", "department", "contract_number", "po_number", "pph_rate",
            "mpp_prepared", "mpp_checked", "mpp_approved", "rekap_prepared", "section_signers")
    with open(PP_CONFIG_FILE, "w") as f:
        json.dump({k: cfg[k] for k in keep}, f, indent=2)

# ── styles (same as the template) ─────────────────────────────────────────────
PP_FONT = "Calibri"
PP_BOLD = PPFont(name=PP_FONT, size=11, bold=True)
PP_NORMAL = PPFont(name=PP_FONT, size=11)
PP_TITLE = PPFont(name=PP_FONT, size=14, bold=True)
PP_ULINE = PPFont(name=PP_FONT, size=11, underline="single")
_T = PPSide(style="thin"); _H = PPSide(style="hair")
PP_NUM0 = '_-* #,##0_-;\\-* #,##0_-;_-* "-"??_-;_-@_-'
PP_NUM1 = '_-* #,##0.0_-;\\-* #,##0.0_-;_-* "-"??_-;_-@_-'
PP_NUM2 = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'
PP_NUM3 = '_-* #,##0.000_-;\\-* #,##0.000_-;_-* "-"??_-;_-@_-'
PP_INT = '#,##0_ ;\\-#,##0\\ '

def pp_put(ws, ref, value, bold=False, fmt=None, align=None, wrap=False, font=None):
    c = ws[ref]
    c.value = value
    c.font = font or (PP_BOLD if bold else PP_NORMAL)
    if fmt: c.number_format = fmt
    if align or wrap:
        c.alignment = PPAlignment(horizontal=align, vertical="center" if wrap else None, wrap_text=wrap or None)
    return c

def pp_line(ws, row, c1, c2, top=None, bottom=None):
    """Horizontal line(s) across columns c1..c2 of one row."""
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        b = cell.border
        cell.border = PPBorder(left=b.left, right=b.right, top=top or b.top, bottom=bottom or b.bottom)

def pp_row_lines(ws, first, last, c1, c2):
    """Template data-row style: thin line on top of the first row and under the last row,
    hairlines between rows."""
    for r in range(first, last + 1):
        pp_line(ws, r, c1, c2, top=_T if r == first else _H, bottom=_T if r == last else _H)

def pp_signature(ws, row, col, label, name, align=None):
    """Signature block like the template text boxes: label, 3 blank lines, underlined name."""
    if not (name or "").strip(): return
    pp_put(ws, f"{col}{row}", label, align=align)
    pp_put(ws, f"{col}{row+4}", name.strip(), font=PP_ULINE, align=align)

def pp_page(ws, landscape, centered, left, right, top=0.748, bottom=0.748, scale=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if scale: ws.page_setup.scale = scale
    ws.print_options.horizontalCentered = centered
    ws.page_margins.left, ws.page_margins.right = left, right
    ws.page_margins.top, ws.page_margins.bottom = top, bottom
    ws.page_margins.header = ws.page_margins.footer = 0.315

def pp_info_block(ws, cfg, period, contractor_key):
    for r, (k, v) in enumerate([("Work Period", period), ("Contractor Name", cfg[contractor_key]),
                                ("Department", cfg["department"]), ("Contract Number", cfg["contract_number"]),
                                ("PO Number", cfg["po_number"])], start=1):
        pp_put(ws, f"A{r}", k); pp_put(ws, f"B{r}", ":")
        pp_put(ws, f"C{r}", v, align="left" if r == 5 else None)

def pp_excel_sort_key(text):
    """Sort like Excel: hyphens/apostrophes ignored, symbols < digits < letters, case-insensitive."""
    out = []
    for ch in str(text).lower():
        if ch in "-'": continue
        out.append((2 if ch.isalpha() else 1 if ch.isdigit() else 0, ch))
    return out

# ── load ──────────────────────────────────────────────────────────────────────
def _pp_find_sheet(names, wanted):
    key = wanted.replace(" ", "").lower()
    return next((n for n in names if str(n).replace(" ", "").lower() == key), None)

def pp_load(file_bytes):
    """Return (upload dataframe, list of warnings)."""
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    names = {w: _pp_find_sheet(xls.sheet_names, w) for w in ("upload", "Section", "Work Code")}
    missing = [w for w, n in names.items() if n is None]
    if missing:
        raise ValueError(f"Sheet(s) not found: {', '.join(missing)}. Available: {', '.join(xls.sheet_names)}")
    up = pd.read_excel(xls, sheet_name=names["upload"])
    sec = pd.read_excel(xls, sheet_name=names["Section"])
    wc = pd.read_excel(xls, sheet_name=names["Work Code"])
    for df in (up, sec, wc):
        df.columns = [str(c).strip() for c in df.columns]

    need = ["Period", "Section Code", "Trial Code", "Work Code", "HK", "Hasil", "Code", "Rate", "Transport"]
    miss_cols = [c for c in need if c not in up.columns]
    if miss_cols:
        raise ValueError(f"Column(s) missing in 'upload' sheet: {', '.join(miss_cols)}")

    def _key(s): return s.astype(str).str.strip()
    up = up[up["Section Code"].notna() & (_key(up["Section Code"]) != "")].copy()
    sec_map = dict(zip(_key(sec["Section Code"]), sec["Section Name"]))
    wc = wc.assign(_k=_key(wc["Work Code"])).drop_duplicates("_k").set_index("_k")

    up["_raw_section"] = up["Section Name"] if "Section Name" in up.columns else None
    up["Section"] = _key(up["Section Code"]).map(sec_map)
    wk = _key(up["Work Code"])
    up["Work Name"] = wk.map(wc["Work Name"])
    up["UOM"] = wk.map(wc["UOM"]) if "UOM" in wc else ""
    up["Standard"] = wk.map(wc["Standard"]) if "Standard" in wc else None
    for col in ("HK", "Hasil", "Rate", "Transport"):
        up[col] = pd.to_numeric(up[col], errors="coerce").fillna(0)
    up["Trial Code"] = up["Trial Code"].fillna("").astype(str).str.strip()
    up["_code_raw"] = up["Code"].fillna("").astype(str)
    up["Code"] = up["_code_raw"].str.strip()
    up["_code"] = up["Code"].map(pp_code_key)      # ignore case and spaces
    up["Total"] = up["HK"] * (up["Rate"] + up["Transport"])

    warnings = []
    n_before = len(up)
    bad_sec = up.loc[up["Section"].isna(), "Section Code"]
    bad_wc = up.loc[up["Work Name"].isna(), "Work Code"]
    if len(bad_sec):
        warnings.append(f"{len(bad_sec)} row(s) skipped — Section Code not in 'Section' sheet: "
                        f"{', '.join(sorted(bad_sec.astype(str).unique()))}")
    if len(bad_wc):
        warnings.append(f"{len(bad_wc)} row(s) skipped — Work Code not in 'Work Code' sheet: "
                        f"{', '.join(sorted(bad_wc.astype(str).unique()))}")
    up = up.dropna(subset=["Section", "Work Name"]).reset_index(drop=True)
    up.attrs["dropped"] = n_before - len(up)
    known = {pp_code_key(PP_DEFAULTS[k]) for k in ("manpower_code", "overtime_code", "ot_transport_code", "transport_code")}
    odd = sorted(set(up.loc[~up["_code"].isin(known), "Code"]))
    if odd:
        warnings.append(f"Rows with an unrecognised Code are not in any report: {', '.join(odd) or '(blank)'}")
    return up, warnings

def pp_period_text(up, cfg):
    if cfg.get("period_text"): return cfg["period_text"]
    d = pd.to_datetime(up["Period"], errors="coerce").dropna()
    if d.empty: return ""
    start = d.min().replace(day=1)
    end = d.max() + pd.offsets.MonthEnd(0)
    return f"{start:%d-%b-%y} to {end:%d-%b-%y}"

def _pp_rows(up, cfg, key):
    return up[up["_code"] == pp_code_key(cfg[key])]

PP_BILLED_KEYS = ["manpower_code"] + [k for k, _ in PP_OTHER_CODES]

def _pp_billed(up, cfg):
    """Rows that are paid through the MPP: Manpower + every Cover HK code (= Cover HK Grand Total)."""
    return up[up["_code"].isin([pp_code_key(cfg[k]) for k in PP_BILLED_KEYS])]

def _pp_code_literal(up, cfg, key):
    """The exact Code text used in the upload sheet for this code (for SUMIFS), or None if it is
    written in more than one way (then a SUMIFS on one spelling would miss rows -> use values)."""
    raw = set(_pp_rows(up, cfg, key)["_code_raw"])
    if len(raw) > 1: return None
    return next(iter(raw)) if raw else cfg[key]

def _pp_upload_formula_cols(up, header):
    """If the copied upload sheet can drive live SUMIFS formulas (like the template's SUMIF),
    return its column letters; otherwise None and plain values are written."""
    if header is None: return None
    pos = {str(h).strip().lower(): i for i, h in enumerate(header, start=1) if h is not None}
    need = {"sec": "section name", "hk": "hk", "total": "total", "code": "code"}
    if not all(v in pos for v in need.values()): return None
    if up.attrs.get("dropped"): return None                            # SUMIFS would count skipped rows
    raw = up["_raw_section"]
    if raw.notna().any() and (raw.astype(str).str.strip() != up["Section"].astype(str)).any(): return None
    return {k: pp_col(pos[v]) for k, v in need.items()}

def _pp_sumifs(cols, sheet, what, crit_cell, code):
    s = f"'{sheet}'!" if not re.fullmatch(r"[A-Za-z_]\w*", sheet) else f"{sheet}!"
    return (f'=SUMIFS({s}${cols[what]}:${cols[what]},{s}${cols["sec"]}:${cols["sec"]},{crit_cell},'
            f'{s}${cols["code"]}:${cols["code"]},"{code}")')

# ── MPP ───────────────────────────────────────────────────────────────────────
def pp_build_mpp(wb, up, period, cfg, fcols, up_sheet):
    ws = wb.create_sheet("MPP")
    pp_info_block(ws, cfg, period, "contractor_mpp")
    ws.merge_cells("A7:L7"); pp_put(ws, "A7", "Monthly Progress Payment", font=PP_TITLE, align="center")
    pp_line(ws, 7, 1, 12, bottom=_T)
    ws.row_dimensions[7].height = 18.75

    for rng, t in [("A8:C9", "Activity"), ("D8:D9", "Quantity"), ("E8:E9", "Rate"),
                   ("F8:F9", "This Month Work Value"), ("G8:G9", "Adjustment"), ("H8:H9", "Material"),
                   ("I8:I9", "This Month Work Net Value"), ("L8:L9", "Payment to Contractor")]:
        ws.merge_cells(rng); pp_put(ws, rng[:2], t, True, align="center", wrap=True)
    ws.merge_cells("J8:K8"); pp_put(ws, "J8", "Deduction", True, align="center")
    pp_put(ws, "J9", f"PPh {cfg['pph_rate']*100:g}%", True, align="center", wrap=True)
    pp_put(ws, "K9", "Penalty", True, align="center", wrap=True)
    pp_line(ws, 8, 1, 12, top=_T); pp_line(ws, 9, 1, 12, bottom=_T); pp_line(ws, 8, 10, 11, bottom=_T)

    # MPP bills Manpower + Over Time + Over Time Transport (+ Transport Deduction) per section,
    # so its Total equals the Cover HK Grand Total.
    mp = _pp_rows(up, cfg, "manpower_code")
    sections = list(dict.fromkeys(mp["Section"]))              # manpower sections (used by the other sheets)
    billed = _pp_billed(up, cfg)
    mpp_sections = list(dict.fromkeys(sections + list(billed["Section"])))
    present = [k for k in PP_BILLED_KEYS if len(_pp_rows(up, cfg, k))]
    lits = [_pp_code_literal(up, cfg, k) for k in present]
    first = r = 10
    for s in mpp_sections:
        pp_put(ws, f"A{r}", s)
        pp_put(ws, f"D{r}", 1, fmt=PP_NUM0)
        if fcols and all(lits):              # live formula: one SUMIFS per code, like the template's SUMIF
            rate = "+".join(_pp_sumifs(fcols, up_sheet, "total", f"$A{r}", lit)[1:] for lit in lits)
            rate = "=" + rate
        else:
            rate = float(billed.loc[billed["Section"] == s, "Total"].sum())
        pp_put(ws, f"E{r}", rate, fmt=PP_NUM0)
        pp_put(ws, f"F{r}", f"=E{r}*D{r}", fmt=PP_NUM0)
        pp_put(ws, f"G{r}", 0, fmt=PP_NUM0); pp_put(ws, f"H{r}", 0, fmt=PP_NUM0)
        pp_put(ws, f"I{r}", f"=F{r}+G{r}+H{r}", fmt=PP_NUM0)
        pp_put(ws, f"J{r}", f"=I{r}*{cfg['pph_rate']*100:g}%", fmt=PP_NUM0)
        pp_put(ws, f"K{r}", 0, fmt=PP_NUM0)
        pp_put(ws, f"L{r}", f"=I{r}-J{r}", fmt=PP_NUM0)
        r += 1
    last = max(r - 1, first)
    pp_row_lines(ws, first, last, 1, 12)
    tot = last + 1
    ws.merge_cells(f"A{tot}:C{tot}"); pp_put(ws, f"A{tot}", "Total", True, align="center", wrap=True)
    for col in "FGHIJKL":
        pp_put(ws, f"{col}{tot}", f"=SUM({col}{first}:{col}{last})", True, PP_NUM0)

    # journal
    a = tot + 2
    pp_put(ws, f"A{a}", "Account Code", True, align="center")
    ws.merge_cells(f"B{a}:C{a}"); pp_put(ws, f"B{a}", "Description", True, align="center")
    pp_put(ws, f"D{a}", "Debit", True, align="center"); pp_put(ws, f"E{a}", "Credit", True, align="center")
    pp_line(ws, a, 1, 5, bottom=_T)
    ac = cfg["account_codes"]
    rows = [(None, "Work Value", f"=F{tot}", PP_NUM2, 0, PP_NUM2),
            (None, "Piutang Cost", 0, PP_NUM2, f"=L{tot}", PP_INT),
            (None, "Pph", 0, PP_NUM2, f"=J{tot}", PP_INT),
            (ac["Material"], "Material", 0, PP_NUM2, 0, PP_NUM2),
            (ac["Adjustment"], "Adjustment", f"=G{tot}", PP_NUM2, 0, PP_NUM2),
            (ac["Penalty"], "Penalty", 0, PP_NUM2, 0, PP_NUM2)]
    for i, (code, desc, d, dfmt, c, cfmt) in enumerate(rows, start=1):
        pp_put(ws, f"A{a+i}", code, align="center")
        ws.merge_cells(f"B{a+i}:C{a+i}"); pp_put(ws, f"B{a+i}", desc, align="left")
        pp_put(ws, f"D{a+i}", d, fmt=dfmt); pp_put(ws, f"E{a+i}", c, fmt=cfmt)
    pp_row_lines(ws, a + 1, a + len(rows), 1, 5)
    b = a + len(rows) + 1
    pp_put(ws, f"A{b}", "Balance", True, align="center")
    pp_put(ws, f"D{b}", f"=SUM(D{a+1}:D{b-1})", True, PP_INT)
    pp_put(ws, f"E{b}", f"=SUM(E{a+1}:E{b-1})", True, PP_INT)

    # signatures (template: same rows as the journal, columns G / I / K)
    pp_signature(ws, a, "G", "Prepared by,", cfg["mpp_prepared"])
    pp_signature(ws, a, "I", "Checked by,", cfg["mpp_checked"])
    pp_signature(ws, a, "K", "Approved by,", cfg["mpp_approved"])

    for col, w in {"A": 16.29, "B": 1.71, "C": 11.14, "D": 14.29, "E": 16.71, "F": 15.71, "G": 15.71,
                   "H": 15.71, "I": 15.71, "J": 11.0, "K": 11.0, "L": 15.71}.items():
        ws.column_dimensions[col].width = w
    pp_page(ws, landscape=True, centered=True, left=0.236, right=0.236, scale=85)
    return sections

# ── Cover HK ──────────────────────────────────────────────────────────────────
def pp_build_cover(wb, up, period, sections, cfg, fcols, up_sheet):
    ws = wb.create_sheet("Cover HK")
    pp_info_block(ws, cfg, period, "contractor_rekap")

    def header(row):
        ws.merge_cells(f"A{row}:B{row}")
        for col, t in zip("ACDEF", ("Section", "Total MD", "Rate", "Transport", "Total")):
            pp_put(ws, f"{col}{row}", t, True, align="center")
        pp_line(ws, row, 1, 6, bottom=_T)

    def block(head_row, min_rows, label_total, key, names, bold_total):
        """Header + one row per section + total row. Returns (total row, next free row)."""
        header(head_row)
        start = head_row + 1
        sub = _pp_rows(up, cfg, key)
        r = start
        for n in names:
            x = sub[sub["Section"] == n]
            md = float(x["HK"].sum())
            rate = float((x["HK"] * x["Rate"]).sum() / md) if md else 0        # HK-weighted average
            trans = float((x["HK"] * x["Transport"]).sum() / md) if md else 0
            pp_put(ws, f"A{r}", n)
            lit = _pp_code_literal(up, cfg, key)
            md_val = _pp_sumifs(fcols, up_sheet, "hk", f"$A{r}", lit) if fcols and lit else md
            pp_put(ws, f"C{r}", md_val, fmt=PP_NUM1)
            pp_put(ws, f"D{r}", round(rate, 2), fmt=PP_NUM0); pp_put(ws, f"E{r}", round(trans, 2), fmt=PP_NUM0)
            pp_put(ws, f"F{r}", f"=C{r}*(D{r}+E{r})", fmt=PP_NUM0)
            r += 1
        end = max(r - 1, start + min_rows - 1)          # keep the template's block height
        for rr in range(r, end + 1):
            for col, fmt in zip("CDEF", (PP_NUM1, PP_NUM0, PP_NUM0, PP_NUM0)):
                ws[f"{col}{rr}"].number_format = fmt
        pp_line(ws, end, 1, 6, bottom=_T)
        t = end + 1
        ws.merge_cells(f"A{t}:B{t}")
        pp_put(ws, f"A{t}", label_total, bold_total, align="right")
        pp_line(ws, t, 1, 2, top=_T)
        pp_put(ws, f"C{t}", f"=SUM(C{start}:C{end})", bold_total, PP_NUM1)
        pp_put(ws, f"F{t}", f"=SUM(F{start}:F{end})", bold_total, PP_NUM0)
        return t, t + 2

    totals = []
    t, nxt = block(7, 7, "Manpower Total", "manpower_code", sections, True)
    totals.append(t)
    for key, label in PP_OTHER_CODES:
        names = list(dict.fromkeys(_pp_rows(up, cfg, key)["Section"]))
        if key == "transport_code" and not names:
            continue                     # Transport Deduction table only when the upload has such rows
        t, nxt = block(nxt, 4, label, key, names, False)
        totals.append(t)

    # Grand Total = sum of every table's Total (IDR); boxed like Rekap Banding
    g = nxt
    ws.merge_cells(f"A{g}:B{g}")
    pp_put(ws, f"A{g}", "Grand Total", True, align="right")
    pp_put(ws, f"F{g}", "=" + "+".join(f"F{t}" for t in totals), True, PP_NUM0)
    for c in range(1, 7):
        ws.cell(g, c).font = PP_BOLD
        ws.cell(g, c).border = PPBorder(top=_T, bottom=_T, left=_T if c == 1 else None, right=_T if c == 6 else None)

    for col, w in zip("ABCDEF", (28.0, 1.6, 12.6, 13.0, 12.1, 16.7)):
        ws.column_dimensions[col].width = w
    pp_page(ws, landscape=True, centered=True, left=0.7, right=0.7, top=0.75, bottom=0.75)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1          # Cover HK prints on one page

# ── Rekap Hasil Kerja ─────────────────────────────────────────────────────────
def pp_header_lines(ws, r0, section, period, cfg, value_col):
    pp_put(ws, f"A{r0}", "REKAPITULASI HASIL KERJA KONTRAKTOR")
    pp_put(ws, f"A{r0+1}", "RESEARCH AND DEVELOPMENT DEPARTMENT")
    for i, (k, v) in enumerate([("Section", section), ("Contractor Name", cfg["contractor_rekap"]),
                                ("Reporting Date", cfg["reporting_date"]), ("Period", period)]):
        pp_put(ws, f"A{r0+3+i}", k); pp_put(ws, f"{value_col}{r0+3+i}", ": " + str(v))

def pp_build_rekap(wb, up, period, sections, cfg):
    ws = wb.create_sheet("Rekap Hasil Kerja")
    mp = _pp_rows(up, cfg, "manpower_code")
    r0 = 1
    for s in sections:
        pp_header_lines(ws, r0, s, period, cfg, "B")
        h = r0 + 8
        ws.merge_cells(f"A{h}:B{h}")
        for col, t in zip("ACDE", ("Work Name", "Unit", "Total Result", "Total (IDR)")):
            pp_put(ws, f"{col}{h}", t, True, align="center")
        pp_line(ws, h, 1, 5, bottom=_T)
        g = (mp[mp["Section"] == s].groupby("Work Name", sort=False)
             .agg(UOM=("UOM", "first"), Hasil=("Hasil", "sum"), Total=("Total", "sum")).reset_index())
        g = g.iloc[sorted(range(len(g)), key=lambda i: pp_excel_sort_key(g["Work Name"].iloc[i]))]
        r = h + 1
        for _, x in g.iterrows():
            pp_put(ws, f"A{r}", x["Work Name"])
            pp_put(ws, f"C{r}", x["UOM"] if pd.notna(x["UOM"]) else None, align="center")
            pp_put(ws, f"D{r}", round(float(x["Hasil"]), 4), fmt=PP_NUM2, align="center")
            pp_put(ws, f"E{r}", float(x["Total"]), fmt=PP_NUM0)
            r += 1
        pp_line(ws, r - 1, 1, 5, bottom=_T)
        pp_put(ws, f"A{r}", "Total:", True); pp_put(ws, f"E{r}", f"=SUM(E{h+1}:E{r-1})", True, PP_NUM0)

        sig = cfg["section_signers"].get(s, {})
        srow = r + 2
        pp_signature(ws, srow, "A", "Prepared by,", cfg["rekap_prepared"])
        pp_signature(ws, srow, "B", "Acknowledged by,", sig.get("acknowledged", ""), align="center")
        pp_signature(ws, srow, "D", "Approved by,", sig.get("approved", ""))

        r0 += max(33, srow + 6 - r0 + 2)       # template: a new section every 33 rows
        ws.row_breaks.append(PPBreak(id=r0 - 2))
    for col, w in {"A": 15.7, "B": 29.0, "C": 10.7, "D": 16.1, "E": 18.4}.items():
        ws.column_dimensions[col].width = w
    pp_page(ws, landscape=False, centered=False, left=0.709, right=0.709)
    ws.sheet_properties.pageSetUpPr.fitToPage = True              # never cut off the Total (IDR) column
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0

# ── Rekap Banding ─────────────────────────────────────────────────────────────
def _pp_banding_rows(ws, r, rows, manpower):
    """Write one row per upload line; returns the next free row."""
    for _, row in rows.iterrows():
        pp_put(ws, f"A{r}", row["Trial Code"] or None)
        pp_put(ws, f"E{r}", row["Work Name"])
        pp_put(ws, f"F{r}", row["UOM"] if pd.notna(row["UOM"]) else None, align="center")
        pp_put(ws, f"G{r}", float(row["HK"]), align="center")
        std = float(row["Standard"]) if pd.notna(row["Standard"]) else None
        if manpower:
            pp_put(ws, f"H{r}", float(row["Hasil"]), fmt=PP_NUM2, align="right")
            pp_put(ws, f"J{r}", std, fmt=PP_NUM3, align="right")
        else:                                           # overtime-type rows: plain numbers, like the template
            pp_put(ws, f"H{r}", float(row["Hasil"]), align="right")
            pp_put(ws, f"J{r}", std, align="right")
        pp_put(ws, f"I{r}", f"=IFERROR(H{r}/G{r},0)", fmt=PP_NUM3, align="right")
        pp_put(ws, f"K{r}", float(row["Rate"]), fmt=PP_NUM0)
        pp_put(ws, f"L{r}", f"=K{r}*G{r}", fmt=PP_NUM0)
        r += 1
    pp_line(ws, r - 1, 1, 12, bottom=_T)
    return r

def _pp_by_trial(df):
    return df.iloc[sorted(range(len(df)), key=lambda i: pp_excel_sort_key(df["Trial Code"].iloc[i]))]

def pp_build_banding(wb, up, period, sections, cfg):
    ws = wb.create_sheet("Rekap Banding")
    mp = _pp_rows(up, cfg, "manpower_code").reset_index(drop=True)
    other_keys = [pp_code_key(cfg[k]) for k, _ in PP_OTHER_CODES]
    other = up[up["_code"].isin(other_keys)].reset_index(drop=True)
    # sections with manpower first (MPP order), then sections that only have overtime-type rows
    all_sections = list(dict.fromkeys(list(sections) + list(other["Section"])))
    heads = [("A", "Trial Code", "left"), ("C", "Comp. No.", "center"), ("D", "Area (ha)", "center"),
             ("E", "Work Name", "left"), ("F", "Unit", "center"), ("G", "HK", "center"), ("H", "Hasil", "center"),
             ("I", "Productivity", "center"), ("J", "Standard", "center"),
             ("K", "Total Piece Rate (IDR)", "center"), ("L", "Total MD (IDR)", "center")]
    r0 = 1
    for s in all_sections:
        pp_header_lines(ws, r0, s, period, cfg, "C")
        h = r0 + 9
        ws.merge_cells(f"A{h}:B{h}")
        for col, t, al in heads:
            pp_put(ws, f"{col}{h}", t, True, align=al, wrap=True)
        ws[f"H{h}"].number_format = PP_NUM2
        pp_line(ws, h, 1, 12, bottom=_T)
        ws.row_dimensions[h].height = 30

        x = _pp_by_trial(mp[mp["Section"] == s])
        # overtime-type rows: in code order (Over Time, Over Time Transport, ...), then by trial code
        o = other[other["Section"] == s]
        o = pd.concat([_pp_by_trial(o[o["_code"] == k]) for k in other_keys]) if len(o) else o
        r = h + 1
        totals = []
        if len(x) or not len(o):
            r = _pp_banding_rows(ws, r, x, manpower=True)
            pp_put(ws, f"A{r}", "Total" if len(o) else "Grand Total", True)
            pp_put(ws, f"G{r}", f"=SUM(G{h+1}:G{r-1})", True, PP_NUM2)
            pp_put(ws, f"L{r}", f"=SUM(L{h+1}:L{r-1})", True, PP_NUM0)
            totals.append(f"L{r}")
            r += 2 if len(o) else 1
        if len(o):
            first = r
            r = _pp_banding_rows(ws, r, o, manpower=False)
            pp_put(ws, f"A{r}", "Total", True)
            pp_put(ws, f"L{r}", f"=SUM(L{first}:L{r-1})", True, PP_NUM0)
            totals.append(f"L{r}")
            r += 2
            # boxed Grand Total = manpower total + overtime-type total
            pp_put(ws, f"A{r}", "Grand Total", True)
            pp_put(ws, f"L{r}", "=" + "+".join(totals), True, PP_NUM0)
            for c in range(1, 13):
                ws.cell(r, c).font = PP_BOLD
                ws.cell(r, c).border = PPBorder(top=_T, bottom=_T, left=_T if c == 1 else None,
                                                right=_T if c == 12 else None)
            r += 1
        r0 += max(32, r - r0 + 2)               # template: a new section every 32 rows
        ws.row_breaks.append(PPBreak(id=r0 - 2))
    for col, w in {"A": 12.3, "C": 8.0, "D": 6.9, "E": 45.1, "H": 11.9, "I": 11.9, "J": 10.57, "K": 15.6, "L": 14.3}.items():
        ws.column_dimensions[col].width = w
    pp_page(ws, landscape=True, centered=True, left=0.709, right=0.709, scale=80)

# ── copy source sheets ────────────────────────────────────────────────────────
_PP_SHEET_REF = re.compile(r"'((?:[^']|'')+)'!|([A-Za-z_][\w\.]*)!")

def pp_copy_source_sheets(wb, src, src_vals):
    """Copy upload / Work Code / Code / Vendor / Section (values, formulas, styles, widths,
    merges) into wb. Formulas pointing at sheets that are not copied are replaced by their
    last calculated value so nothing shows #REF!. Returns (copied, missing)."""
    pairs = [(w, _pp_find_sheet(src.sheetnames, w)) for w in PP_SOURCE_SHEETS]
    copied = [w for w, n in pairs if n]
    missing = [w for w, n in pairs if not n]
    available = {n.lower() for _, n in pairs if n}

    def refs_ok(formula):
        for m in _PP_SHEET_REF.finditer(formula):
            name = (m.group(1) or m.group(2)).replace("''", "'")
            if "[" in name or name.lower() not in available:
                return False
        return True

    for wanted, name in pairs:
        if not name: continue
        s, sv = src[name], src_vals[name]
        t = wb.create_sheet(name[:31])
        for row in s.iter_rows():
            for c in row:
                if c.__class__.__name__ == "MergedCell": continue
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    if not refs_ok(v): v = sv[c.coordinate].value
                elif v is not None and not isinstance(v, (str, int, float, bool, datetime, date)):
                    v = sv[c.coordinate].value              # array/data-table formulas -> value
                nc = t.cell(c.row, c.column, v)
                if c.has_style:
                    nc.font = copy.copy(c.font); nc.fill = copy.copy(c.fill)
                    nc.border = copy.copy(c.border); nc.alignment = copy.copy(c.alignment)
                    nc.number_format = c.number_format; nc.protection = copy.copy(c.protection)
        for m in s.merged_cells.ranges:
            t.merge_cells(str(m))
        for k, d in s.column_dimensions.items():
            t.column_dimensions[k].width = d.width
            t.column_dimensions[k].hidden = d.hidden
        for k, d in s.row_dimensions.items():
            if d.height: t.row_dimensions[k].height = d.height
        _pp_copy_view(s, t)
        if s.auto_filter.ref: t.auto_filter.ref = s.auto_filter.ref
        if s.sheet_properties.tabColor is not None:
            t.sheet_properties.tabColor = copy.copy(s.sheet_properties.tabColor)
    return copied, missing

def _pp_copy_view(s, t):
    """Copy frozen rows/columns and zoom. openpyxl's `freeze_panes` returns the pane's scroll position
    (topLeftCell), which is wrong when the sheet was saved scrolled down — use xSplit/ySplit instead."""
    sv = s.sheet_view
    if sv.zoomScale: t.sheet_view.zoomScale = sv.zoomScale
    pane = sv.pane
    if pane is not None and pane.state in ("frozen", "frozenSplit"):
        cols, rows = int(pane.xSplit or 0), int(pane.ySplit or 0)
        if cols or rows:
            t.freeze_panes = f"{pp_col(cols + 1)}{rows + 1}"

# ── main entry ────────────────────────────────────────────────────────────────
def pp_generate(file_bytes, up, cfg):
    """Build the report workbook; returns (xlsx bytes, sections, period, copied, missing)."""
    cfg = {**PP_DEFAULTS, **cfg}
    if not cfg.get("reporting_date"): cfg["reporting_date"] = pp_default_reporting_date()
    period = pp_period_text(up, cfg)

    src = openpyxl.load_workbook(io.BytesIO(file_bytes))
    src_vals = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    up_sheet = _pp_find_sheet(src.sheetnames, "upload")
    header = [c.value for c in next(src[up_sheet].iter_rows(min_row=1, max_row=1))] if up_sheet else None
    fcols = _pp_upload_formula_cols(up, header)

    wb = PPWorkbook(); wb.remove(wb.active)
    sections = pp_build_mpp(wb, up, period, cfg, fcols, up_sheet)
    pp_build_cover(wb, up, period, sections, cfg, fcols, up_sheet)
    pp_build_rekap(wb, up, period, sections, cfg)
    pp_build_banding(wb, up, period, sections, cfg)
    copied, missing = pp_copy_source_sheets(wb, src, src_vals)
    src.close(); src_vals.close()
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue(), sections, period, copied, missing


# ══════════════════════════════════════════════════════════════════════════════
# PAGE
# ══════════════════════════════════════════════════════════════════════════════
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _settings(pp_cfg, up):
    """Header + signature settings. Returns (reporting_date, period_override)."""
    with st.expander("⚙️ Report header", expanded=False):
        c1, c2 = st.columns(2)
        pp_cfg["contractor_mpp"] = c1.text_input("Contractor name (MPP)", pp_cfg["contractor_mpp"])
        pp_cfg["contractor_rekap"] = c1.text_input("Contractor name (Cover / Rekap)", pp_cfg["contractor_rekap"])
        pp_cfg["department"] = c1.text_input("Department", pp_cfg["department"])
        pp_cfg["contract_number"] = c1.text_input("Contract Number", pp_cfg["contract_number"])
        po = c2.text_input("PO Number", str(pp_cfg["po_number"]))
        pp_cfg["po_number"] = int(po) if po.strip().isdigit() else po.strip()
        rep_date = c2.text_input("Reporting Date", pp_default_reporting_date())
        period_ov = c2.text_input("Work Period", "", placeholder="Leave blank = auto from upload dates")
        pp_cfg["pph_rate"] = c2.number_input("PPh rate (%)", value=float(pp_cfg["pph_rate"]) * 100,
                                             min_value=0.0, max_value=100.0, step=0.5) / 100

    with st.expander("✍️ Signatures", expanded=False):
        st.markdown("**MPP**")
        c1, c2, c3 = st.columns(3)
        pp_cfg["mpp_prepared"] = c1.text_input("Prepared by", pp_cfg["mpp_prepared"], key="pp_mpp_prep")
        pp_cfg["mpp_checked"] = c2.text_input("Checked by", pp_cfg["mpp_checked"], key="pp_mpp_chk")
        pp_cfg["mpp_approved"] = c3.text_input("Approved by", pp_cfg["mpp_approved"], key="pp_mpp_appr")
        st.markdown("**Rekap Hasil Kerja** — one signature block per section (leave a name blank to hide it)")
        pp_cfg["rekap_prepared"] = st.text_input("Prepared by (all sections)", pp_cfg["rekap_prepared"], key="pp_rk_prep")
        sec_names = list(pp_cfg["section_signers"].keys())
        mp_secs = []
        if up is not None:
            mp_secs = list(dict.fromkeys(up.loc[up["_code"] == pp_code_key(pp_cfg["manpower_code"]), "Section"]))
            sec_names = mp_secs + [s for s in sec_names if s not in mp_secs]
        sig_df = pd.DataFrame([{"Section": s,
                                "Acknowledged by": pp_cfg["section_signers"].get(s, {}).get("acknowledged", ""),
                                "Approved by": pp_cfg["section_signers"].get(s, {}).get("approved", "")}
                               for s in sec_names])
        sig_df = st.data_editor(sig_df, hide_index=True, use_container_width=True, num_rows="dynamic",
                                key="pp_sig_editor")
        pp_cfg["section_signers"] = {
            str(r["Section"]).strip(): {"acknowledged": str(r["Acknowledged by"] or "").strip(),
                                        "approved": str(r["Approved by"] or "").strip()}
            for _, r in sig_df.iterrows() if str(r["Section"] or "").strip() and str(r["Section"]) != "nan"}
        no_appr = [s for s in mp_secs if not pp_cfg["section_signers"].get(s, {}).get("approved")]
        if no_appr: st.warning(f"No approver set for: {', '.join(no_appr)}")

    if st.button("💾 Save header & signatures as default", key="pp_save_cfg"):
        pp_save_config(pp_cfg); st.success("✅ Saved — these will be used next time.")
    return rep_date, period_ov


def _summary(up, pp_cfg, sections, period):
    mp = _pp_billed(up, pp_cfg)          # same rows as the MPP total
    mp_total = float(mp["Total"].sum())
    pph = mp_total * pp_cfg["pph_rate"]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Upload rows", f"{len(up):,}")
    m2.metric("Sections", len(sections))
    m3.metric("Work value (IDR)", fmt_idr(round(mp_total)))
    m4.metric("Payment (IDR)", fmt_idr(round(mp_total - pph)))
    st.caption(f"Work period: **{period or '—'}**")

    pcol = f"PPh {pp_cfg['pph_rate']*100:g}%"
    prev = mp.groupby("Section", sort=False).agg(**{"Work Value (IDR)": ("Total", "sum")}).reset_index()
    man = up[up["_code"] == pp_code_key(pp_cfg["manpower_code"])]
    prev.insert(1, "Manpower MD", prev["Section"].map(man.groupby("Section")["HK"].sum()).fillna(0))
    prev[pcol] = prev["Work Value (IDR)"] * pp_cfg["pph_rate"]
    prev["Payment (IDR)"] = prev["Work Value (IDR)"] - prev[pcol]
    st.dataframe(prev.style.format({"Manpower MD": "{:,.2f}", "Work Value (IDR)": "{:,.0f}",
                                    pcol: "{:,.0f}", "Payment (IDR)": "{:,.0f}"}),
                 use_container_width=True, hide_index=True)
    other = up[up["_code"] != pp_code_key(pp_cfg["manpower_code"])]
    if not other.empty:
        with st.expander("Over Time / Over Time Transport / Transport Deduction rows", expanded=False):
            st.dataframe(other.groupby(["Code", "Section"], sort=False)
                              .agg(**{"Total MD": ("HK", "sum"), "Total (IDR)": ("Total", "sum")}).reset_index(),
                         use_container_width=True, hide_index=True)


def render():
    ui.page_header("💵", "Progress Payment",
                   "MPP · Cover HK · Rekap Hasil Kerja · Rekap Banding — in the standard template")

    with ui.card("progress_payment-1"):
        ui.section("Upload workbook")
        pp_file = st.file_uploader(
            "Upload Progress Payment workbook (.xlsx)", type=["xlsx"], key="pp_upload", label_visibility="collapsed",
            help="Needs sheets **upload**, **Section** and **Work Code** (Code and Vendor are copied too if present). "
                 "Values come from the raw `upload` columns: Period, Section Code, Trial Code, Work Code, "
                 "HK, Hasil, Code, Rate, Transport.")

    up = warns = None
    if pp_file:
        try:
            pp_bytes = pp_file.getvalue()
            up, warns = pp_load(pp_bytes)
        except Exception as e:
            st.error(f"❌ Could not read file: {e}")

    pp_cfg = pp_load_config()
    with ui.card("progress_payment-2"):
        ui.section("Settings")
        rep_date, period_ov = _settings(pp_cfg, up)

    if not pp_file:
        st.info("Upload the workbook to get started.")
        return
    if up is None:
        return

    with ui.card("progress_payment-3"):
        ui.section("Report")
        try:
            for w in warns: st.warning(f"⚠️ {w}")
            cfg_run = {**pp_cfg, "reporting_date": rep_date.strip() or None, "period_text": period_ov.strip() or None}
            out_bytes, sections, period, copied, missing = pp_generate(pp_bytes, up, cfg_run)
            _summary(up, pp_cfg, sections, period)
            st.success(f"✅ Report ready — MPP, Cover HK, Rekap Hasil Kerja, Rekap Banding + "
                       f"source sheets: {', '.join(copied)}")
            if missing:
                st.info(f"ℹ️ Not found in the uploaded file, so not copied: {', '.join(missing)}")
            out_name = f"{os.path.splitext(pp_file.name)[0]}_Report.xlsx"
            st.download_button(f"⬇️ Download {out_name}", data=out_bytes, file_name=out_name, mime=XLSX_MIME,
                               use_container_width=True, type="primary")
        except Exception as e:
            st.error(f"❌ Could not build the report: {e}")
