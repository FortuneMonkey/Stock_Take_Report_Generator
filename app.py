import streamlit as st
import openpyxl
import pandas as pd
import io, os, json, re, copy, zipfile, tempfile, shutil, gc
from datetime import datetime, date
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.enums import TA_RIGHT, TA_CENTER
from PIL import Image, ImageSequence

st.set_page_config(page_title="APRIL R&D Admin Automation", page_icon="📦", layout="wide")
st.markdown("""
<style>
/* ── Global ────────────────────────────────────────────── */
[data-testid="stAppViewContainer"]  { background: #f5f7fa; }
[data-testid="stMainBlockContainer"] { padding-top: 1.2rem; }

/* ── Sidebar ───────────────────────────────────────────── */
[data-testid="stSidebar"] {
    background: #ffffff;
    border-right: 1px solid #e8ecf0;
}
[data-testid="stSidebar"] > div:first-child { padding-bottom: 2rem; }

/* Nav buttons — make them look like menu items */
[data-testid="stSidebar"] .stButton > button {
    text-align: left !important;
    border-radius: 8px !important;
    border: none !important;
    font-size: .9rem !important;
    padding: .55rem .9rem !important;
    font-weight: 500 !important;
    transition: background .15s !important;
}
[data-testid="stSidebar"] .stButton > button[kind="secondary"] {
    background: transparent !important;
    color: #4a5568 !important;
}
[data-testid="stSidebar"] .stButton > button[kind="secondary"]:hover {
    background: #f0f5ff !important;
    color: #1F4E79 !important;
}
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: #e8f0fe !important;
    color: #1F4E79 !important;
    font-weight: 700 !important;
    border-left: 3px solid #2E75B6 !important;
    border-radius: 0 8px 8px 0 !important;
}

/* ── Tabs ──────────────────────────────────────────────── */
[data-testid="stTabs"] [role="tab"] { font-weight: 600; font-size: .88rem; }

/* ── Buttons ───────────────────────────────────────────── */
.stButton > button[kind="primary"] { border-radius: 8px; font-weight: 600; }
</style>
""", unsafe_allow_html=True)

STORE_DEFS = [
    {"key":"SOL",  "name":"Analytical Lab. Store",  "default_pic":"Nanda Aprilinati", "sloc":"4413","seed":False},
    {"key":"BIO",  "name":"Biomol Lab. Store",      "default_pic":"Jonawi Ng",         "sloc":"4413","seed":False},
    {"key":"SEED", "name":"GD Seed Store",          "default_pic":"Ela",               "sloc":"4413","seed":True},
    {"key":"TCL",  "name":"KTC Store",              "default_pic":"Anding Oktaviani",  "sloc":"4414","seed":False},
    {"key":"PHL",  "name":"Plant Health Lab. Store","default_pic":"Deviana Tan",      "sloc":"4413","seed":False},
    {"key":"RDS",  "name":"R&D Main Store",         "default_pic":"Deni Sried",        "sloc":"4413","seed":False},
    {"key":"KRN",  "name":"R&D Nursery Store",      "default_pic":"Pebriansyah Bakti", "sloc":"4413","seed":False},

]
NM_DEFS = [{"sloc":"4413","desc":"R&D Stores"},{"sloc":"4414","desc":"KTC Store"}]
CONFIG_FILE = "config.json"

def fmt_idr(val):
    try: v=int(val); return "-" if v==0 else f"{v:,}".replace(",",".")
    except: return "-"

def safe_int(v):
    if v is None: return 0
    if isinstance(v,(int,float)): return int(v)
    s=str(v).strip(); neg=s.startswith("-")
    s=s.lstrip("-").replace("Rp","").replace("rp","").replace(".","").replace(",","").strip()
    try: return -int(s) if neg else int(s)
    except: return 0

def safe_float(v):
    if v is None: return 0.0
    if isinstance(v,(int,float)): return float(v)
    s=str(v).strip(); neg=s.startswith("-")
    s=s.lstrip("-").replace("Rp","").replace(",","").strip()
    try: return -float(s) if neg else float(s)
    except: return 0.0

def safe_str(v): return str(v).strip() if v is not None else ""

def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE) as f: return json.load(f)
    return {"quarter":"Q3","year":"2025","start_date":"22-Sep-2025","end_date":"25-Sep-2025",
            "prepared_by":"Susanna Chitraresmi","acknowledged_by":"Sabar T. H. Siregar",
            "approved_by":"Alvaro J. Duran S.","approved_title":"APRIL Fiber R&D Head",
            "non_moving":[{"sloc":"4413","desc":"R&D Stores","count":72,"value":283043745},
                          {"sloc":"4414","desc":"KTC Store","count":92,"value":470126900}],
            "store_overrides":{}}

def save_config(cfg):
    with open(CONFIG_FILE,"w") as f: json.dump(cfg,f,indent=2)

def extract_quarter_from_filename(fn):
    m=re.search(r'Q(\d)',fn.upper()); return f"Q{m.group(1)}" if m else None

def extract_year_from_filename(fn):
    m=re.search(r'(20\d{2})',fn); return m.group(1) if m else None

def extract_date_from_filename(fn):
    """Extract stock take date e.g. 'STOCK TAKE BIO 22-Sep-2025 Q4.xlsx' -> '22-Sep-2025'"""
    m=re.search(r'(\d{1,2}-[A-Za-z]{3}-20\d{2})', fn)
    return m.group(1) if m else None

def detect_store(filename):
    fn=filename.upper()
    for sd in STORE_DEFS:
        if sd["key"] in fn: return sd
    return None

def detect_nm_file(filename):
    fn=filename.upper()
    if not any(k in fn for k in ["NON","MOVING","NMS"]): return None
    for nm in NM_DEFS:
        if nm["sloc"] in fn: return nm
    return None

def read_nm_auto(ws):
    header_found=False; rows=[]; total_mc=0; total_value=0.0; empty_streak=0
    for row in ws.iter_rows(min_row=1,max_row=20,values_only=True):
        if row is None or all(c is None for c in row):
            empty_streak+=1
            if empty_streak>3: break
            continue
        empty_streak=0
        row_strs=[str(c).strip().lower() if c is not None else "" for c in row]
        if any(h in row_strs for h in ["number of mc","need","criteria","no"]):
            header_found=True; continue
        if not header_found: continue
        criteria=str(row[1]).strip() if row[1] is not None else ""
        if not criteria: continue
        is_total=criteria.lower()=="total"
        mc_need=safe_int(row[2]) if len(row)>2 else 0
        mc_dont=safe_int(row[3]) if len(row)>3 else 0
        val_need=safe_float(row[4]) if len(row)>4 else 0.0
        val_dont=safe_float(row[5]) if len(row)>5 else 0.0
        if is_total:
            total_mc=mc_need+mc_dont; total_value=val_need+val_dont; break
        else:
            rows.append({"criteria":criteria,"mc_need":mc_need,"mc_dont":mc_dont,"mc_total":mc_need+mc_dont,
                         "val_need":val_need,"val_dont":val_dont,"val_total":val_need+val_dont})
    if total_mc==0 and rows:
        total_mc=sum(r["mc_total"] for r in rows); total_value=sum(r["val_total"] for r in rows)
    return {"count":total_mc,"value":int(total_value),"rows":rows}

def parse_nm_file(uploaded_file, nm_def):
    wb=openpyxl.load_workbook(uploaded_file,data_only=True,read_only=True)
    auto_ws=None
    for name in wb.sheetnames:
        if name.strip().lower()=="auto": auto_ws=wb[name]; break
    if auto_ws is None:
        wb.close(); return None,f"Sheet 'auto' not found. Available: {', '.join(wb.sheetnames)}"
    data=read_nm_auto(auto_ws); wb.close()
    data["sloc"]=nm_def["sloc"]; data["desc"]=nm_def["desc"]
    return data,None

def read_standard_auto(ws):
    result={}
    label_map={"balance":["balance","balance items"],"surplus":["surplus","surplus items"],
               "deficit":["deficit","deficit items"],"total":["total"]}
    for row in ws.iter_rows(min_row=1,values_only=True):
        if row is None: continue
        for col_idx,cell in enumerate(row):
            if cell is None: continue
            cell_str=str(cell).strip().lower()
            for key,patterns in label_map.items():
                if any(cell_str==p for p in patterns):
                    nums=[int(v) for v in row if isinstance(v,(int,float)) and v is not None]
                    if len(nums)>=3:
                        if nums[0] in [1,2,3] and key!="total": nums=nums[1:]
                        result[key]={"mc":nums[0] if len(nums)>0 else 0,"sap":nums[1] if len(nums)>1 else 0,
                                     "actual":nums[2] if len(nums)>2 else 0,"var":nums[3] if len(nums)>3 else 0}
                    break
    return result

def read_seed_auto(ws):
    header_row_idx=None; code_col=sap_val_col=actual_val_col=var_idr_col=None
    for r_idx,row in enumerate(ws.iter_rows(values_only=True),start=1):
        if row is None: continue
        rs=[str(c).strip().lower() if c is not None else "" for c in row]
        if "code" in rs and any("sap" in s for s in rs):
            header_row_idx=r_idx
            for i,h in enumerate(rs):
                if h=="code": code_col=i
                if ("sap value" in h or h=="sap value (idr)") and "actual" not in h: sap_val_col=i
                if "actual value" in h: actual_val_col=i
                if "var" in h and "idr" in h: var_idr_col=i
            break
    if header_row_idx is None: header_row_idx=1
    if code_col       is None: code_col=10
    if sap_val_col    is None: sap_val_col=7
    if actual_val_col is None: actual_val_col=8
    if var_idr_col    is None: var_idr_col=9
    groups={"balance":{"mc":0,"sap":0,"actual":0,"var":0},"surplus":{"mc":0,"sap":0,"actual":0,"var":0},
            "deficit":{"mc":0,"sap":0,"actual":0,"var":0}}
    species_rows=[]; total_from_sheet=None; row_num=0
    no_col=desc_col=unit_col=sap_qty_col=act_qty_col=var_qty_col=mc_col=None
    for r_idx,row in enumerate(ws.iter_rows(values_only=True),start=1):
        if r_idx==header_row_idx:
            rs=[str(c).strip().lower() if c is not None else "" for c in row]
            for i,h in enumerate(rs):
                if h in ("no","no.","#"): no_col=i
                if h=="mc": mc_col=i
                if "material description" in h or h=="description": desc_col=i
                if h=="unit": unit_col=i
                if "sap qty" in h and "value" not in h: sap_qty_col=i
                if ("actual qty" in h or "total actual qty" in h) and "value" not in h: act_qty_col=i
                if "var" in h and "idr" not in h and i<(sap_val_col or 99): var_qty_col=i
            break
    if sap_qty_col  is None: sap_qty_col=4
    if act_qty_col  is None: act_qty_col=5
    if var_qty_col  is None: var_qty_col=6
    if no_col       is None: no_col=0
    if mc_col       is None: mc_col=1
    if desc_col     is None: desc_col=2
    if unit_col     is None: unit_col=3
    for row in ws.iter_rows(min_row=header_row_idx+1,values_only=True):
        if row is None or all(c is None for c in row): continue
        first_text=next((str(c).strip().lower() for c in row if c is not None and
                         not str(c).strip().lstrip("-").replace("Rp","").replace(".","").replace(",","").isdigit()),"")
        if first_text=="total":
            total_from_sheet={"mc":0,
                "sap":safe_int(row[sap_val_col]) if sap_val_col is not None and len(row)>sap_val_col else 0,
                "actual":safe_int(row[actual_val_col]) if actual_val_col is not None and len(row)>actual_val_col else 0,
                "var":safe_int(row[var_idr_col]) if var_idr_col is not None and len(row)>var_idr_col else 0,
                "sap_qty":safe_int(row[sap_qty_col]) if sap_qty_col and len(row)>sap_qty_col else 0,
                "actual_qty":safe_int(row[act_qty_col]) if act_qty_col and len(row)>act_qty_col else 0,
                "var_qty":safe_int(row[var_qty_col]) if var_qty_col and len(row)>var_qty_col else 0}
            continue
        if code_col is None or len(row)<=code_col: continue
        code_raw=safe_str(row[code_col]).lower()
        if not code_raw: continue
        if   "balance" in code_raw: grp="balance"
        elif "surplus" in code_raw: grp="surplus"
        elif "deficit" in code_raw: grp="deficit"
        else: continue
        row_num+=1
        sap_v=safe_int(row[sap_val_col]) if sap_val_col is not None and len(row)>sap_val_col else 0
        actual_v=safe_int(row[actual_val_col]) if actual_val_col is not None and len(row)>actual_val_col else 0
        var_v=safe_int(row[var_idr_col]) if var_idr_col is not None and len(row)>var_idr_col else 0
        sap_qty_v=safe_int(row[sap_qty_col]) if sap_qty_col is not None and len(row)>sap_qty_col else 0
        actual_qty_v=safe_int(row[act_qty_col]) if act_qty_col is not None and len(row)>act_qty_col else 0
        var_qty_v=safe_int(row[var_qty_col]) if var_qty_col is not None and len(row)>var_qty_col else 0
        species_rows.append({"no":row_num,"mc":safe_str(row[mc_col]) if mc_col is not None and len(row)>mc_col else "",
                             "desc":safe_str(row[desc_col]) if desc_col is not None and len(row)>desc_col else "",
                             "unit":safe_str(row[unit_col]) if unit_col is not None and len(row)>unit_col else "",
                             "sap_qty":sap_qty_v,"actual_qty":actual_qty_v,"var_qty":var_qty_v,
                             "sap":sap_v,"actual":actual_v,"var":var_v,"code":grp})
        groups[grp]["mc"]+=1; groups[grp]["sap"]+=sap_v; groups[grp]["actual"]+=actual_v; groups[grp]["var"]+=var_v
    mc_total=sum(groups[k]["mc"] for k in groups)
    if total_from_sheet is not None:
        total_from_sheet["mc"]=mc_total; total=total_from_sheet
    else:
        total={"mc":mc_total,"sap":sum(groups[k]["sap"] for k in groups),
               "actual":sum(groups[k]["actual"] for k in groups),"var":sum(groups[k]["var"] for k in groups),
               "sap_qty":sum(r["sap_qty"] for r in species_rows),
               "actual_qty":sum(r["actual_qty"] for r in species_rows),
               "var_qty":sum(r["var_qty"] for r in species_rows)}
    return {**groups,"total":total,"species_rows":species_rows}

def parse_store_file(uploaded_file, store_def):
    wb=openpyxl.load_workbook(uploaded_file,data_only=True)
    auto_ws=None
    for name in wb.sheetnames:
        if name.strip().lower()=="auto": auto_ws=wb[name]; break
    if auto_ws is None:
        return None,f"Sheet 'auto' not found. Available: {', '.join(wb.sheetnames)}"
    if store_def["seed"]:
        data=read_seed_auto(auto_ws)
        seed_lots=0
        for name in wb.sheetnames:
            if "material master" in name.strip().lower():
                for row in wb[name].iter_rows(min_row=2,values_only=True):
                    if any(c is not None for c in row): seed_lots+=1
                break
        data["seed_lots_count"]=seed_lots
        data["species_count"]=len(data.get("species_rows",[]))
        total_g=sum(r["sap_qty"] for r in data.get("species_rows",[]))
        data["total_weight_tons"]=f"{total_g/1_000_000:.1f} tons"
        data["total_sap_qty_g"]=total_g
    else:
        data=read_standard_auto(auto_ws)
    if not data: return None,"Could not read data from 'auto' sheet"
    q=extract_quarter_from_filename(uploaded_file.name)
    if q: data["quarter_from_file"]=q
    y=extract_year_from_filename(uploaded_file.name)
    if y: data["year_from_file"]=y
    d=extract_date_from_filename(uploaded_file.name)
    if d: data["date_from_file"]=d
    return data,None

def auto_remarks(store_name, data, cfg):
    total=data.get("total",{}); total_var=total.get("var",0)
    quarter=cfg.get("quarter","Q3")
    overrides=cfg.get("store_overrides",{}).get(store_name,{})
    perf_ov=overrides.get("performance_note",None); act_ov=overrides.get("action_note",None)
    if total_var==0:
        perf=perf_ov if perf_ov is not None else f"{store_name} successfully managed to perform Zero Variance at {quarter} stock takes."
        action=act_ov if act_ov is not None else ""
    elif total_var>0:
        perf=perf_ov if perf_ov is not None else ""
        action=act_ov if act_ov is not None else "Must pay more attention on handling the issued material to requestor and make sure all material is handed over."
    else:
        perf=perf_ov if perf_ov is not None else ""
        action=act_ov if act_ov is not None else "Must to be strict on the administration of the material movement."
    return perf,action

def build_intro(store_name, data, store_def, cfg):
    total=data.get("total",{}); mc=total.get("mc",0); sap=total.get("sap",0)
    actual=total.get("actual",0); var=total.get("var",0)
    if store_def["seed"]:
        lots=str(data.get("seed_lots_count","")); species=str(data.get("species_count","")); weight=data.get("total_weight_tons","")
        if var==0:
            vl=(f"Total value of the seed stock on SAP worth IDR {fmt_idr(sap)},- where the actual value was IDR {fmt_idr(actual)},- and the quantity and value are matched.")
        elif var>0:
            vl=(f"Total value of the seed stock on SAP worth IDR {fmt_idr(sap)},- where the actual value was IDR {fmt_idr(actual)},- and surplus value was IDR {fmt_idr(abs(var))},-.")
        else:
            vl=(f"Total value of the seed stock on SAP worth IDR {fmt_idr(sap)},- where the actual value was IDR {fmt_idr(actual)},- and deficit value was IDR {fmt_idr(abs(var))},-.")
        return (f"Current number of Seed Lots maintained in {store_name} are {lots} seed lots from {species} Species with total weight \u00b1 {weight}. "
                f"These seed lots recorded on SAP by species based.\n\n{vl}")
    else:
        if var==0:   vt="where the actual quantity and value are matched."
        elif var>0:  vt=f"where the actual quantity was IDR {fmt_idr(actual)} and total surplus IDR {fmt_idr(var)}."
        else:        vt=f"where the actual quantity IDR {fmt_idr(actual)} and total deficit was IDR {fmt_idr(abs(var))},-"
        return f"Current number of materials kept in {store_name} are {mc} items with SAP total value worth IDR {fmt_idr(sap)},- {vt}"

def set_cell_bg(cell,hex_color):
    tc=cell._tc; tcPr=tc.get_or_add_tcPr(); shd=OxmlElement("w:shd")
    shd.set(qn("w:val"),"clear"); shd.set(qn("w:color"),"auto"); shd.set(qn("w:fill"),hex_color); tcPr.append(shd)

def set_cell_borders(cell,color="CCCCCC"):
    tc=cell._tc; tcPr=tc.get_or_add_tcPr(); tcBorders=OxmlElement("w:tcBorders")
    for side in ["top","left","bottom","right"]:
        b=OxmlElement(f"w:{side}"); b.set(qn("w:val"),"single"); b.set(qn("w:sz"),"4")
        b.set(qn("w:space"),"0"); b.set(qn("w:color"),color); tcBorders.append(b)
    tcPr.append(tcBorders)

def no_border(cell):
    tc=cell._tc; tcPr=tc.get_or_add_tcPr(); tcBorders=OxmlElement("w:tcBorders")
    for side in ["top","left","bottom","right"]:
        b=OxmlElement(f"w:{side}"); b.set(qn("w:val"),"none"); tcBorders.append(b)
    tcPr.append(tcBorders)

def add_run(para,text,bold=False,size=10,color=None):
    r=para.add_run(text); r.font.bold=bold; r.font.size=Pt(size)
    if color: r.font.color.rgb=RGBColor(*color)
    return r

def _add_header_footer(doc):
    for section in doc.sections:
        header=section.header; header.is_linked_to_previous=False
        hp=header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.clear(); hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT
        hr=hp.add_run("Internal"); hr.font.bold=True; hr.font.size=Pt(10); hr.font.name="Calibri"
        footer=section.footer; footer.is_linked_to_previous=False
        fp=footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.clear(); fp.alignment=WD_ALIGN_PARAGRAPH.CENTER
        run=fp.add_run(); run.font.size=Pt(9)
        fldChar1=OxmlElement("w:fldChar"); fldChar1.set(qn("w:fldCharType"),"begin")
        instrText=OxmlElement("w:instrText"); instrText.text="PAGE"; instrText.set(qn("xml:space"),"preserve")
        fldChar2=OxmlElement("w:fldChar"); fldChar2.set(qn("w:fldCharType"),"end")
        run._r.append(fldChar1); run._r.append(instrText); run._r.append(fldChar2)
        run2=fp.add_run(" of "); run2.font.size=Pt(9)
        run3=fp.add_run(); run3.font.size=Pt(9)
        fldChar3=OxmlElement("w:fldChar"); fldChar3.set(qn("w:fldCharType"),"begin")
        instrText2=OxmlElement("w:instrText"); instrText2.text="NUMPAGES"; instrText2.set(qn("xml:space"),"preserve")
        fldChar4=OxmlElement("w:fldChar"); fldChar4.set(qn("w:fldCharType"),"end")
        run3._r.append(fldChar3); run3._r.append(instrText2); run3._r.append(fldChar4)

def generate_docx(cfg, stores_results):
    doc=Document()
    for section in doc.sections:
        section.top_margin=Cm(3.0); section.bottom_margin=Cm(3.0)
        section.left_margin=Cm(3.0); section.right_margin=Cm(2.5)
    doc.styles["Normal"].font.name="Calibri"; doc.styles["Normal"].font.size=Pt(10)
    _add_header_footer(doc)
    quarter=cfg["quarter"]; year=cfg["year"]
    report_date=datetime.now().strftime("%d %B %Y").lstrip("0")
    start_date=cfg["start_date"]; end_date=cfg["end_date"]
    approved_by=cfg["approved_by"]; approved_ttl=cfg["approved_title"]
    prepared_by=cfg["prepared_by"]; acknowledged=cfg["acknowledged_by"]

    def para(text="",bold=False,size=10,align=WD_ALIGN_PARAGRAPH.LEFT,before=0,after=4):
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(before); p.paragraph_format.space_after=Pt(after)
        p.alignment=align
        if text: add_run(p,text,bold=bold,size=size)
        return p

    para(f"Pangkalan Kerinci, {report_date}",before=4)
    p=para(before=8,after=3); add_run(p,"Subject: ",bold=True); add_run(p,"Material Stock Take Report")
    p=para(before=3,after=3); add_run(p,"To: ",bold=True); add_run(p,f"Mr. {approved_by}")
    para(approved_ttl,before=0,after=10)
    para("Dear Sir,",before=4,after=6)
    para(f"Material Stock Take {quarter} at all R&D Stores had been done from {start_date} to {end_date}. "
         "The activity from Analytic Lab. Store, Biomolecular Lab., GD Seed Store, "
         "KTC Store., Plant Health Lab. Store, R&D Main Store, and R&D Nursery Store.",before=2,after=10)

    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(4)
    add_run(p,"A.\t",bold=True); add_run(p,"Code and Termination",bold=True)
    for level,runs in [
        (0,[("Store Location on SAP, R&D has two store locations:",False)]),
        (1,[("4413\t",False),("maintain all data from Genetic Deployment Seed Store, Analytic Lab. Store, Plant Health Lab. Store, Biomolecular Lab. R&D Main Store, and R&D Nursery Store.",False)]),
        (1,[("4414\t",False),("maintain data from RGE Tissue Culture Lab. and KTC Store.",False)]),
        (0,[("Balance",True),(" is where Actual Stock matched with SAP stock.",False)]),
        (0,[("Surplus",True),(" is where Actual Stock exceed from SAP stock.",False)]),
        (0,[("Deficit",True),(" is where Actual Stock less from SAP stock.",False)]),
        (0,[("Stock Take Procedure",False)]),
        (1,[("Basis data used is from SAP.",False)]),
        (1,[("Material that has been using before Stock Take with proven manual SR will be recorded SR process.",False)]),
        (1,[("Material which failed to be shown is recorded as none.",False)]),
    ]:
        p=doc.add_paragraph(style="List Bullet" if level==0 else "List Bullet 2")
        p.paragraph_format.space_before=Pt(1); p.paragraph_format.space_after=Pt(1)
        for text,bold in runs: add_run(p,text,bold=bold)

    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(4)
    add_run(p,"B.\t",bold=True); add_run(p,"Stock Take Summary",bold=True)
    col_widths=[Cm(1.0),Cm(4.5),Cm(2.5),Cm(3.5),Cm(3.5),Cm(3.0)]
    aligns=[WD_ALIGN_PARAGRAPH.CENTER,WD_ALIGN_PARAGRAPH.LEFT,WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,WD_ALIGN_PARAGRAPH.RIGHT,WD_ALIGN_PARAGRAPH.RIGHT]

    for idx,store_def in enumerate(STORE_DEFS,start=1):
        sname=store_def["name"]; result=stores_results.get(store_def["key"])
        if result is None: continue
        data=result["data"]; overrides=cfg.get("store_overrides",{}).get(sname,{})
        pic=overrides.get("pic",store_def["default_pic"])
        date=overrides.get("stock_take_date") or data.get("date_from_file") or cfg["start_date"]
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(12); p.paragraph_format.space_after=Pt(3)
        add_run(p,f"{idx}.\t{sname}, {date}, PIC {pic}.")
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(3); p.paragraph_format.space_after=Pt(6)
        add_run(p,build_intro(sname,data,store_def,cfg))
        total=data.get("total",{}); is_seed=store_def["seed"]
        if is_seed:
            sr=data.get("species_rows",[])
            sh=["No.","MC","Material Description","Unit","SAP Qty","Total Actual\nQty. (g)","Var.\n(g)","SAP Value\n(IDR)","Actual Value\n(IDR)","Var. (IDR)","Code"]
            sw=[Cm(0.7),Cm(1.4),Cm(3.8),Cm(1.0),Cm(1.8),Cm(1.8),Cm(1.3),Cm(2.6),Cm(2.6),Cm(1.8),Cm(1.5)]
            sa=[WD_ALIGN_PARAGRAPH.CENTER]*4+[WD_ALIGN_PARAGRAPH.RIGHT]*7
            tbl=doc.add_table(rows=1+len(sr)+1,cols=11); tbl.alignment=WD_TABLE_ALIGNMENT.CENTER; tbl.style="Table Grid"
            for i,(cell,text,w) in enumerate(zip(tbl.rows[0].cells,sh,sw)):
                cell.width=w; p2=cell.paragraphs[0]; p2.clear()
                r=p2.add_run(text); r.font.bold=True; r.font.size=Pt(7.5); r.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
                p2.alignment=WD_ALIGN_PARAGRAPH.CENTER; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"2E75B6"); set_cell_borders(cell,"FFFFFF")
            for r_i,s in enumerate(sr,start=1):
                vq=s["var_qty"]; vv=s["var"]
                vals=[str(s["no"]),str(s["mc"]),s["desc"],s["unit"],fmt_idr(s["sap_qty"]),fmt_idr(s["actual_qty"]),
                      "-" if vq==0 else fmt_idr(vq),fmt_idr(s["sap"]),fmt_idr(s["actual"]),"-" if vv==0 else fmt_idr(vv),s["code"].capitalize()]
                for i,(cell,val,align,w) in enumerate(zip(tbl.rows[r_i].cells,vals,sa,sw)):
                    cell.width=w; p2=cell.paragraphs[0]; p2.clear(); rn=p2.add_run(val); rn.font.size=Pt(7.5)
                    if i==9 and vv<0: rn.font.color.rgb=RGBColor(0xC0,0x00,0x00)
                    p2.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER; set_cell_borders(cell,"CCCCCC")
            tot=total; tvq=tot.get("var_qty",0); tv=tot.get("var",0)
            tv_vals=["","Total","","",fmt_idr(tot.get("sap_qty",0)),fmt_idr(tot.get("actual_qty",0)),
                     "-" if tvq==0 else fmt_idr(tvq),fmt_idr(tot.get("sap",0)),fmt_idr(tot.get("actual",0)),
                     "-" if tv==0 else fmt_idr(tv),""]
            for i,(cell,val,align,w) in enumerate(zip(tbl.rows[-1].cells,tv_vals,sa,sw)):
                cell.width=w; p2=cell.paragraphs[0]; p2.clear(); rn=p2.add_run(val); rn.font.bold=True; rn.font.size=Pt(7.5)
                if i==9 and tv<0: rn.font.color.rgb=RGBColor(0xC0,0x00,0x00)
                p2.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"D6E4F0"); set_cell_borders(cell,"AAAAAA")
        else:
            rs=[("Balance Items",data.get("balance",{})),("Surplus Items",data.get("surplus",{})),("Deficit Items",data.get("deficit",{}))]
            tbl=doc.add_table(rows=5,cols=6); tbl.alignment=WD_TABLE_ALIGNMENT.CENTER; tbl.style="Table Grid"
            hdr=["No.","Description","Number\nof MC","SAP Value\n(IDR)","Actual Value\n(IDR)","Var. (IDR)"]
            for i,(cell,text,w) in enumerate(zip(tbl.rows[0].cells,hdr,col_widths)):
                cell.width=w; p2=cell.paragraphs[0]; p2.clear()
                r=p2.add_run(text); r.font.bold=True; r.font.size=Pt(9); r.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
                p2.alignment=WD_ALIGN_PARAGRAPH.CENTER; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"2E75B6"); set_cell_borders(cell,"FFFFFF")
            for r_i,(desc,rd) in enumerate(rs,start=1):
                vv=rd.get("var",0); mc_d=fmt_idr(rd.get("mc",0)) if rd.get("mc",0)!=0 else "-"
                vals=[str(r_i),desc,mc_d,fmt_idr(rd.get("sap",0)),fmt_idr(rd.get("actual",0)),fmt_idr(vv)]
                for i,(cell,val,align,w) in enumerate(zip(tbl.rows[r_i].cells,vals,aligns,col_widths)):
                    cell.width=w; p2=cell.paragraphs[0]; p2.clear(); rn=p2.add_run(val); rn.font.size=Pt(9)
                    if i==5 and vv<0: rn.font.color.rgb=RGBColor(0xC0,0x00,0x00)
                    p2.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER; set_cell_borders(cell,"CCCCCC")
            tv=total.get("var",0)
            tv_vals=["","Total",fmt_idr(total.get("mc",0)),fmt_idr(total.get("sap",0)),fmt_idr(total.get("actual",0)),fmt_idr(tv)]
            for i,(cell,val,align,w) in enumerate(zip(tbl.rows[4].cells,tv_vals,aligns,col_widths)):
                cell.width=w; p2=cell.paragraphs[0]; p2.clear(); rn=p2.add_run(val); rn.font.bold=True; rn.font.size=Pt(9)
                if i==5 and tv<0: rn.font.color.rgb=RGBColor(0xC0,0x00,0x00)
                p2.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"D6E4F0"); set_cell_borders(cell,"AAAAAA")
        perf,action=auto_remarks(sname,data,cfg)
        if perf:
            p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(6); p.paragraph_format.space_after=Pt(3); add_run(p,perf)
        if action:
            p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(3); p.paragraph_format.space_after=Pt(10); add_run(p,action)
        if not perf and not action:
            doc.add_paragraph().paragraph_format.space_after=Pt(10)

    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(4)
    add_run(p,"C.\t",bold=True); add_run(p,"Non Moving Stock Report",bold=True)
    nm_list=[]
    if "nm_results" in st.session_state and st.session_state.nm_results:
        for nm_def in NM_DEFS:
            r=st.session_state.nm_results.get(nm_def["sloc"])
            if r: nm_list.append(r["data"])
    if not nm_list: nm_list=cfg.get("non_moving",[])
    for nm in nm_list:
        sloc_label="R&D Stores" if nm["sloc"]=="4413" else "KTC Store"
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(6); p.paragraph_format.space_after=Pt(2)
        add_run(p,f"{sloc_label} (S.Loc {nm['sloc']})",bold=True)
        p2=doc.add_paragraph(); p2.paragraph_format.space_before=Pt(2); p2.paragraph_format.space_after=Pt(4)
        add_run(p2,f"In {quarter} {year} was recorded in total {nm['count']} material codes which in not moving "
                   f"from around 1 year to 3 years (and more) with total value IDR {fmt_idr(nm['value'])}.")
        nm_rows=nm.get("rows",[])
        if nm_rows:
            nc=[Cm(1.0),Cm(3.0),Cm(2.2),Cm(2.2),Cm(4.0),Cm(4.0),Cm(2.0)]
            na=[WD_ALIGN_PARAGRAPH.CENTER,WD_ALIGN_PARAGRAPH.LEFT,WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER,WD_ALIGN_PARAGRAPH.RIGHT,WD_ALIGN_PARAGRAPH.RIGHT,WD_ALIGN_PARAGRAPH.RIGHT]
            tbl=doc.add_table(rows=1+len(nm_rows)+1,cols=7); tbl.alignment=WD_TABLE_ALIGNMENT.CENTER; tbl.style="Table Grid"
            nh=["No.","Criteria","MC\nNeed","MC\nDon't Need","Value Need\n(IDR)","Value Don't Need\n(IDR)","MC Total"]
            for i,(cell,text,w) in enumerate(zip(tbl.rows[0].cells,nh,nc)):
                cell.width=w; p3=cell.paragraphs[0]; p3.clear()
                r=p3.add_run(text); r.font.bold=True; r.font.size=Pt(8); r.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
                p3.alignment=WD_ALIGN_PARAGRAPH.CENTER; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"2E75B6"); set_cell_borders(cell,"FFFFFF")
            for r_i,nr in enumerate(nm_rows,start=1):
                vals=[str(r_i),nr["criteria"],str(nr["mc_need"]),str(nr["mc_dont"]),
                      fmt_idr(int(nr["val_need"])),fmt_idr(int(nr["val_dont"])),str(nr["mc_total"])]
                for i,(cell,val,align,w) in enumerate(zip(tbl.rows[r_i].cells,vals,na,nc)):
                    cell.width=w; p3=cell.paragraphs[0]; p3.clear(); rn=p3.add_run(val); rn.font.size=Pt(8)
                    p3.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER; set_cell_borders(cell,"CCCCCC")
            tv=[str(sum(r["mc_need"] for r in nm_rows)),str(sum(r["mc_dont"] for r in nm_rows)),
                fmt_idr(int(sum(r["val_need"] for r in nm_rows))),fmt_idr(int(sum(r["val_dont"] for r in nm_rows))),str(nm["count"])]
            tot_v=["","Total"]+tv
            for i,(cell,val,align,w) in enumerate(zip(tbl.rows[-1].cells,tot_v,na,nc)):
                cell.width=w; p3=cell.paragraphs[0]; p3.clear(); rn=p3.add_run(val); rn.font.bold=True; rn.font.size=Pt(8)
                p3.alignment=align; cell.vertical_alignment=WD_ALIGN_VERTICAL.CENTER
                set_cell_bg(cell,"D6E4F0"); set_cell_borders(cell,"AAAAAA")
            doc.add_paragraph().paragraph_format.space_after=Pt(6)

    para("Attached we also enclosed the Stock Take Details and Dead Stock Details, kindly review the report and approve.",before=10,after=4)
    para("Thank you.",before=2,after=16)
    sig_tbl=doc.add_table(rows=3,cols=3); sig_tbl.alignment=WD_TABLE_ALIGNMENT.CENTER
    for col_i,(label,name) in enumerate(zip(["Prepared by,","Acknowledged by,","Approved by,"],[prepared_by,acknowledged,approved_by])):
        c0=sig_tbl.cell(0,col_i); c0.paragraphs[0].clear(); add_run(c0.paragraphs[0],label); c0.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.CENTER
        sig_tbl.cell(1,col_i).paragraphs[0].add_run("\n\n\n")
        c2=sig_tbl.cell(2,col_i); c2.paragraphs[0].clear(); add_run(c2.paragraphs[0],name,bold=True); c2.paragraphs[0].alignment=WD_ALIGN_PARAGRAPH.CENTER
    for row in sig_tbl.rows:
        for cell in row.cells: no_border(cell)
    buf=io.BytesIO(); doc.save(buf); buf.seek(0); return buf

def generate_pdf(cfg, stores_results):
    buf=io.BytesIO()
    from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate
    def _on_page(canvas,doc):
        canvas.saveState(); W,H=A4
        canvas.setFont("Helvetica-Bold",10); canvas.drawRightString(W-2.5*cm,H-1.5*cm,"Internal")
        canvas.setFont("Helvetica",9); canvas.drawCentredString(W/2,1.2*cm,f"Page {doc.page}")
        canvas.restoreState()
    doc=BaseDocTemplate(buf,pagesize=A4,leftMargin=3*cm,rightMargin=2.5*cm,topMargin=3.2*cm,bottomMargin=3.0*cm)
    frame=Frame(doc.leftMargin,doc.bottomMargin,doc.width,doc.height,id="main")
    doc.addPageTemplates([PageTemplate(id="main",frames=[frame],onPage=_on_page)])
    BLUE_MID=colors.HexColor("#2E75B6"); BLUE_LIGHT=colors.HexColor("#D6E4F0"); GREY=colors.HexColor("#F2F2F2")
    def S(name,**kw): return ParagraphStyle(name,**kw)
    s_n=S("n",fontName="Helvetica",fontSize=10,leading=16,spaceAfter=4)
    s_b=S("b",fontName="Helvetica-Bold",fontSize=10,leading=16,spaceAfter=4)
    s_bp=S("bp",fontName="Helvetica",fontSize=10,leading=15,leftIndent=0.5*cm,spaceAfter=3)
    s_sb=S("sb",fontName="Helvetica",fontSize=10,leading=15,leftIndent=1.2*cm,spaceAfter=3)
    quarter=cfg["quarter"]; year=cfg["year"]
    report_date=datetime.now().strftime("%d %B %Y").lstrip("0")
    start_date=cfg["start_date"]; end_date=cfg["end_date"]
    approved_by=cfg["approved_by"]; approved_ttl=cfg["approved_title"]
    prepared_by=cfg["prepared_by"]; acknowledged=cfg["acknowledged_by"]
    story=[]; SP=lambda h: Spacer(1,h*cm)
    story.append(Paragraph(f"Pangkalan Kerinci, {report_date}",s_n)); story.append(SP(0.3))
    story.append(Paragraph(f"<b>Subject:</b> Material Stock Take Report",s_n))
    story.append(Paragraph(f"<b>To:</b> Mr. {approved_by}",s_n))
    story.append(Paragraph(approved_ttl,s_n)); story.append(SP(0.3))
    story.append(Paragraph("Dear Sir,",s_n)); story.append(SP(0.3))
    story.append(Paragraph(f"Material Stock Take {quarter} at all R&D Stores had been done from {start_date} to {end_date}. "
        "The activity started from Analytic Lab. Store, Biomolecular Lab., GD Seed Store, "
        "KTC Store., Plant Health Lab. Store, R&D Main Store, and R&D Nursery Store.",s_n)); story.append(SP(0.4))
    story.append(Paragraph("<b>A.&nbsp;&nbsp;&nbsp;Code and Termination</b>",s_b)); story.append(SP(0.35))
    story.append(Paragraph("•  Store Location on SAP, R&D has two store locations:",s_bp))
    story.append(Paragraph("–  4413&nbsp;&nbsp;maintain all data from Genetic Deployment Seed Store, Analytic Lab. Store, Plant Health Lab. Store, Biomolecular Lab. R&D Main Store, and R&D Nursery Store.",s_sb))
    story.append(Paragraph("–  4414&nbsp;&nbsp;maintain data from RGE Tissue Culture Lab. and KTC Store.",s_sb))
    story.append(SP(0.1))
    story.append(Paragraph("•  <b>Balance</b> is where Actual Stock <i>matched</i> with SAP stock.",s_bp))
    story.append(Paragraph("•  <b>Surplus</b> is where Actual Stock <i>exceed</i> from SAP stock.",s_bp))
    story.append(Paragraph("•  <b>Deficit</b> is where Actual Stock <i>less</i> from SAP stock.",s_bp))
    story.append(SP(0.1))
    story.append(Paragraph("•  Stock Take Procedure",s_bp))
    story.append(Paragraph("–  Basis data used is from SAP.",s_sb))
    story.append(Paragraph("–  Material that has been using before Stock Take with proven manual SR will be recorded SR process.",s_sb))
    story.append(Paragraph("–  Material which failed to be shown is recorded as none.",s_sb))
    story.append(SP(0.4))
    story.append(Paragraph("<b>B.&nbsp;&nbsp;&nbsp;Stock Take Summary</b>",s_b)); story.append(SP(0.35))
    col_widths=[1.2*cm,4.8*cm,2.4*cm,3.5*cm,3.5*cm,3.0*cm]
    base_style=[("BACKGROUND",(0,0),(-1,0),BLUE_MID),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),9),
                ("ALIGN",(0,0),(-1,0),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
                ("ROWBACKGROUNDS",(0,1),(-1,-2),[colors.white,GREY]),
                ("BACKGROUND",(0,-1),(-1,-1),BLUE_LIGHT),("FONTNAME",(0,-1),(-1,-1),"Helvetica-Bold"),
                ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#CCCCCC")),
                ("ALIGN",(2,1),(-1,-1),"RIGHT"),("ALIGN",(0,1),(0,-1),"CENTER"),
                ("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4),
                ("LEFTPADDING",(0,0),(-1,-1),5),("RIGHTPADDING",(0,0),(-1,-1),5)]
    for idx,store_def in enumerate(STORE_DEFS,start=1):
        sname=store_def["name"]; result=stores_results.get(store_def["key"])
        if result is None: continue
        data=result["data"]; overrides=cfg.get("store_overrides",{}).get(sname,{})
        pic=overrides.get("pic",store_def["default_pic"])
        date=overrides.get("stock_take_date") or data.get("date_from_file") or cfg["start_date"]
        story.append(SP(0.25))
        story.append(Paragraph(f"<b>{idx}.&nbsp;&nbsp;{sname}, {date}, PIC {pic}.</b>",s_n)); story.append(SP(0.2))
        story.append(Paragraph(build_intro(sname,data,store_def,cfg),s_n)); story.append(SP(0.25))
        total=data.get("total",{}); is_seed=store_def["seed"]
        if is_seed:
            sr=data.get("species_rows",[])
            sw=[0.55*cm,1.3*cm,3.6*cm,0.9*cm,1.7*cm,1.7*cm,1.2*cm,2.5*cm,2.5*cm,1.7*cm,1.3*cm]
            sh=["No.","MC","Material Description","Unit","SAP Qty","Total Actual\nQty. (g)","Var.\n(g)","SAP Value\n(IDR)","Actual Value\n(IDR)","Var. (IDR)","Code"]
            td=[sh]
            for s in sr:
                vq=s["var_qty"]; vv=s["var"]
                td.append([str(s["no"]),str(s["mc"]),s["desc"],s["unit"],fmt_idr(s["sap_qty"]),fmt_idr(s["actual_qty"]),
                           "-" if vq==0 else fmt_idr(vq),fmt_idr(s["sap"]),fmt_idr(s["actual"]),"-" if vv==0 else fmt_idr(vv),s["code"].capitalize()])
            tot=total; tvq=tot.get("var_qty",0); tv=tot.get("var",0)
            td.append(["","Total","","",fmt_idr(tot.get("sap_qty",0)),fmt_idr(tot.get("actual_qty",0)),
                       "-" if tvq==0 else fmt_idr(tvq),fmt_idr(tot.get("sap",0)),fmt_idr(tot.get("actual",0)),
                       "-" if tv==0 else fmt_idr(tv),""])
            ss=[("BACKGROUND",(0,0),(-1,0),BLUE_MID),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7),
                ("ALIGN",(0,0),(-1,0),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
                ("ROWBACKGROUNDS",(0,1),(-1,-2),[colors.white,GREY]),
                ("BACKGROUND",(0,-1),(-1,-1),BLUE_LIGHT),("FONTNAME",(0,-1),(-1,-1),"Helvetica-Bold"),
                ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#CCCCCC")),
                ("ALIGN",(4,1),(-1,-1),"RIGHT"),("ALIGN",(0,1),(3,-1),"CENTER"),
                ("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),3),
                ("LEFTPADDING",(0,0),(-1,-1),3),("RIGHTPADDING",(0,0),(-1,-1),3)]
            if tv<0: ss.append(("TEXTCOLOR",(9,-1),(9,-1),colors.red))
            for r_i,s in enumerate(sr,start=1):
                if s["var"]<0: ss.append(("TEXTCOLOR",(9,r_i),(9,r_i),colors.red))
            tbl=Table(td,colWidths=sw,repeatRows=1); tbl.setStyle(TableStyle(ss))
            story.append(tbl); story.append(SP(0.25))
        else:
            rs=[("Balance Items",data.get("balance",{})),("Surplus Items",data.get("surplus",{})),("Deficit Items",data.get("deficit",{}))]
            td=[["No.","Description","Number\nof MC","SAP Value\n(IDR)","Actual Value\n(IDR)","Var. (IDR)"]]
            for r_i,(desc,rd) in enumerate(rs,start=1):
                vv=rd.get("var",0); mc_d=fmt_idr(rd.get("mc",0)) if rd.get("mc",0)!=0 else "-"
                vd=f"({fmt_idr(abs(vv))})" if vv<0 else fmt_idr(vv)
                td.append([str(r_i),desc,mc_d,fmt_idr(rd.get("sap",0)),fmt_idr(rd.get("actual",0)),vd])
            tv=total.get("var",0); tvd=f"({fmt_idr(abs(tv))})" if tv<0 else fmt_idr(tv)
            td.append(["","Total",fmt_idr(total.get("mc",0)),fmt_idr(total.get("sap",0)),fmt_idr(total.get("actual",0)),tvd])
            sc=list(base_style)
            for r_i,(_,rd) in enumerate(rs,start=1):
                if rd.get("var",0)<0: sc.append(("TEXTCOLOR",(5,r_i),(5,r_i),colors.red))
            if tv<0: sc.append(("TEXTCOLOR",(5,-1),(5,-1),colors.red))
            tbl=Table(td,colWidths=col_widths,repeatRows=1); tbl.setStyle(TableStyle(sc))
            story.append(tbl); story.append(SP(0.35))
        perf,action=auto_remarks(sname,data,cfg)
        if perf:   story.append(Paragraph(perf,s_n)); story.append(SP(0.1))
        if action: story.append(Paragraph(action,s_n))
        story.append(SP(0.45))
    story.append(Paragraph("<b>C.&nbsp;&nbsp;&nbsp;Non Moving Stock Report</b>",s_b)); story.append(SP(0.35))
    nm_list_pdf=[]
    if "nm_results" in st.session_state and st.session_state.nm_results:
        for nm_def in NM_DEFS:
            r=st.session_state.nm_results.get(nm_def["sloc"])
            if r: nm_list_pdf.append(r["data"])
    if not nm_list_pdf: nm_list_pdf=cfg.get("non_moving",[])
    nm_col_w_pdf=[0.8*cm,2.5*cm,1.8*cm,1.8*cm,3.5*cm,3.5*cm,1.8*cm]
    nm_base_style=[("BACKGROUND",(0,0),(-1,0),BLUE_MID),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                   ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),8),
                   ("ALIGN",(0,0),(-1,0),"CENTER"),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
                   ("ROWBACKGROUNDS",(0,1),(-1,-2),[colors.white,colors.HexColor("#F2F2F2")]),
                   ("BACKGROUND",(0,-1),(-1,-1),BLUE_LIGHT),("FONTNAME",(0,-1),(-1,-1),"Helvetica-Bold"),
                   ("GRID",(0,0),(-1,-1),0.5,colors.HexColor("#CCCCCC")),
                   ("ALIGN",(2,1),(-1,-1),"RIGHT"),("ALIGN",(0,1),(1,-1),"CENTER"),
                   ("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),3),
                   ("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]
    for nm in nm_list_pdf:
        sloc_label="R&D Stores" if nm["sloc"]=="4413" else "KTC Store"
        story.append(Paragraph(f"<b>{sloc_label} (S.Loc {nm['sloc']})</b>",s_b)); story.append(SP(0.15))
        story.append(Paragraph(f"In {quarter} {year} was recorded in total {nm['count']} material codes which in not moving "
                               f"from around 1 year to 3 years (and more) with total value IDR {fmt_idr(nm['value'])}.",s_n))
        story.append(SP(0.2))
        nm_rows=nm.get("rows",[])
        if nm_rows:
            td=[["No.","Criteria","MC\nNeed","MC\nDon't Need","Value Need\n(IDR)","Value Don't Need\n(IDR)","MC Total"]]
            for r_i,nr in enumerate(nm_rows,start=1):
                td.append([str(r_i),nr["criteria"],str(nr["mc_need"]),str(nr["mc_dont"]),
                           fmt_idr(int(nr["val_need"])),fmt_idr(int(nr["val_dont"])),str(nr["mc_total"])])
            td.append(["","Total",str(sum(r["mc_need"] for r in nm_rows)),str(sum(r["mc_dont"] for r in nm_rows)),
                       fmt_idr(int(sum(r["val_need"] for r in nm_rows))),
                       fmt_idr(int(sum(r["val_dont"] for r in nm_rows))),str(nm["count"])])
            tbl=Table(td,colWidths=nm_col_w_pdf,repeatRows=1); tbl.setStyle(TableStyle(nm_base_style))
            story.append(tbl)
        story.append(SP(0.35))
    story.append(SP(0.4))
    story.append(Paragraph("Attached we also enclosed the Stock Take Details and Dead Stock Details, kindly review the report and approve.",s_n))
    story.append(SP(0.2)); story.append(Paragraph("Thank you.",s_n)); story.append(SP(0.8))
    sig_data=[["Prepared by,","Acknowledged by,","Approved by,"],["","",""],["","",""],["","",""],
              [prepared_by,acknowledged,approved_by]]
    sig_tbl=Table(sig_data,colWidths=[5.5*cm,5.5*cm,5.5*cm])
    sig_tbl.setStyle(TableStyle([("ALIGN",(0,0),(-1,-1),"CENTER"),("FONTNAME",(0,-1),(-1,-1),"Helvetica-Bold"),
                                  ("FONTSIZE",(0,0),(-1,-1),10),("VALIGN",(0,0),(-1,-1),"MIDDLE"),
                                  ("LINEABOVE",(0,-1),(-1,-1),0.5,colors.black)]))
    story.append(sig_tbl); doc.build(story); buf.seek(0); return buf

# ══════════════════════════════════════════════════════════════════════════════
# STOCK REPORT UPDATER
# ══════════════════════════════════════════════════════════════════════════════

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
    """Read and enrich transaction file. Cached by file content."""
    df = pd.read_excel(io.BytesIO(trans_bytes), sheet_name=0)
    # Derive Section — vectorised where possible
    if "Section" not in df.columns:
        ref_col = next((c for c in df.columns if "reference" in str(c).lower()), None)
        if ref_col:
            refs = df[ref_col].astype(str).str.strip()
            has_delim = refs.str.contains(r'[/\-]', regex=True)
            df["Section"] = refs.where(~has_delim, refs.str.split(r'[/\-]', n=1, regex=True).str[0].str.strip())
            df.loc[~has_delim, "Section"] = refs[~has_delim].str.split().str[:3].str.join(" ")
    # Derive Code and Qty — vectorised
    if "Code" not in df.columns:
        qty_col = next((c for c in df.columns if str(c).lower() == "quantity"), None)
        if qty_col:
            df["Code"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0)
            df["Code"] = df["Code"].apply(lambda x: "GI" if x < 0 else "GR")
    if "Quantity(RemoveNegative)" not in df.columns:
        qty_col = next((c for c in df.columns if str(c).lower() == "quantity"), None)
        if qty_col:
            df["Quantity(RemoveNegative)"] = pd.to_numeric(
                df[qty_col], errors="coerce"
            ).fillna(0).abs()
    return df

def generate_updated_stock_report(trans_df, stock_file):
    from openpyxl.utils import get_column_letter
    from datetime import datetime as dt
    wb = openpyxl.load_workbook(stock_file)
    data_sheet = _resolve_data_sheet_name(wb.sheetnames)
    ws = wb[data_sheet] if data_sheet else wb.active

    today_dt = dt.combine(date.today(), dt.min.time())
    max_col = ws.max_column
    prev_bal_col = max_col          # last column = previous final balance (e.g. col 20 = T)
    prev_start_col = max_col - 3   # start of previous 4-col group (e.g. col 17 = Q)
    new_start = max_col + 1        # first column of new group (e.g. col 21 = U)

    # ── Row 1: date header — apply fill+style to ALL 4 new columns ─────────
    from openpyxl.styles import Alignment as OxlAlignment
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
    new_final_letter= get_column_letter(new_start+3)    # e.g. "X"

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
    header_row1 = [ws.cell(1, c).value for c in range(1, final_max_col + 1)]
    header_row2 = [ws.cell(2, c).value for c in range(1, final_max_col + 1)]

    for r in range(3, final_max_row + 1):
        mc_v = ws.cell(r, 1).value
        if mc_v is None:
            continue
        row_data = []
        for c in range(1, final_max_col + 1):
            row_data.append(ws.cell(r, c).value)
        all_rows.append(row_data)

    # Group rows by Section (col 4, index 3)
    from collections import defaultdict
    section_rows = defaultdict(list)
    for row_data in all_rows:
        sec = str(row_data[3]).strip() if row_data[3] is not None else "Unknown"
        section_rows[sec].append(row_data)

    # Collect style templates from main sheet (row 2 headers + one data row)
    def _get_col_styles(ws_src, ref_data_row=3):
        """Return list of (font, fill, alignment, border, number_format) per column."""
        styles = []
        for c in range(1, final_max_col + 1):
            cell = ws_src.cell(ref_data_row, c)
            styles.append({
                'font':          copy.copy(cell.font)          if cell.has_style else None,
                'fill':          copy.copy(cell.fill)          if cell.has_style else None,
                'alignment':     copy.copy(cell.alignment)     if cell.has_style else None,
                'border':        copy.copy(cell.border)        if cell.has_style else None,
                'number_format': cell.number_format            if cell.has_style else 'General',
            })
        return styles

    data_styles  = _get_col_styles(ws, ref_data_row=3)
    hdr1_styles  = [{'font': copy.copy(ws.cell(1, c).font),
                     'fill': copy.copy(ws.cell(1, c).fill),
                     'alignment': copy.copy(ws.cell(1, c).alignment),
                     'border': copy.copy(ws.cell(1, c).border),
                     'number_format': ws.cell(1, c).number_format}
                    for c in range(1, final_max_col + 1)]
    hdr2_styles  = [{'font': copy.copy(ws.cell(2, c).font),
                     'fill': copy.copy(ws.cell(2, c).fill),
                     'alignment': copy.copy(ws.cell(2, c).alignment),
                     'border': copy.copy(ws.cell(2, c).border),
                     'number_format': ws.cell(2, c).number_format}
                    for c in range(1, final_max_col + 1)]

    col_widths = {c: ws.column_dimensions[get_column_letter(c)].width
                  for c in range(1, final_max_col + 1)}

    def _apply_style(cell, style_dict):
        if style_dict['font']:          cell.font          = copy.copy(style_dict['font'])
        if style_dict['fill']:          cell.fill          = copy.copy(style_dict['fill'])
        if style_dict['alignment']:     cell.alignment     = copy.copy(style_dict['alignment'])
        if style_dict['border']:        cell.border        = copy.copy(style_dict['border'])
        if style_dict['number_format']: cell.number_format = style_dict['number_format']

    def _num(v):
        # Preserve decimals (previous version used int(), which truncated
        # fractional balances to 0 and silently dropped anything < 1).
        return float(v) if isinstance(v, (int, float)) else 0.0

    from openpyxl.utils import column_index_from_string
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
        from openpyxl.styles import Alignment as OxlAlignment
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
# PETTY CASH AUTOMATION
# ══════════════════════════════════════════════════════════════════════════════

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

def pc_process_file(file_bytes: bytes, filename: str) -> bytes:
    """Process one petty cash Excel — fill Journal sheet, return updated bytes."""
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
# TIF → PDF CONVERTER
# ══════════════════════════════════════════════════════════════════════════════
Image.MAX_IMAGE_PIXELS = None   # scanned drawings can be very large
try:
    from pypdf import PdfWriter
    _HAS_PYPDF = True
except Exception:
    _HAS_PYPDF = False

TIF_ZIP_PART_LIMIT = 100 * 1024 * 1024   # keep each ZIP download under ~100 MB

def tif_prepare_frame(frame):
    """Return an RGB / L / 1-bit copy of a TIFF frame that PDF can embed."""
    if frame.mode in ("1", "L", "RGB"):
        return frame.copy()
    if frame.mode in ("RGBA", "LA", "PA"):
        rgba = frame.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    if frame.mode.startswith("I;16"):
        return frame.point(lambda x: x / 256).convert("L")
    if frame.mode in ("I", "F"):
        return frame.convert("L")
    return frame.convert("RGB")          # P, CMYK, YCbCr, etc.

def tif_save_pdf(pages, res=200.0, quality=85):
    """Write PIL pages to PDF bytes. Pure 1-bit scans keep lossless CCITT (no quality arg)."""
    buf = io.BytesIO()
    if all(p.mode == "1" for p in pages):
        pages[0].save(buf, format="PDF", save_all=True, append_images=pages[1:], resolution=res)
    else:
        pages = [p.convert("L") if p.mode == "1" else p for p in pages]
        pages[0].save(buf, format="PDF", save_all=True, append_images=pages[1:],
                      resolution=res, quality=quality)
    return buf.getvalue()

def tif_to_pdf_file(file_bytes: bytes, out_path: str, quality: int = 85, force_gray: bool = False) -> int:
    """Convert one TIFF to a PDF on disk, one page at a time so memory stays low.
    Returns the page count."""
    img = Image.open(io.BytesIO(file_bytes))
    dpi = img.info.get("dpi", (200, 200))
    try:    res = float(dpi[0])
    except Exception: res = 200.0
    if res < 50: res = 200.0

    n = 0
    if _HAS_PYPDF:
        writer = PdfWriter()
        for frame in ImageSequence.Iterator(img):
            pg = tif_prepare_frame(frame)
            if force_gray and pg.mode == "RGB": pg = pg.convert("L")
            writer.append(io.BytesIO(tif_save_pdf([pg], res, quality)))
            del pg; n += 1
        if n == 0: raise ValueError("No image data found in file.")
        with open(out_path, "wb") as fh: writer.write(fh)
        writer.close()
    else:   # fallback: needs all pages in memory
        pages = []
        for frame in ImageSequence.Iterator(img):
            pg = tif_prepare_frame(frame)
            if force_gray and pg.mode == "RGB": pg = pg.convert("L")
            pages.append(pg)
        if not pages: raise ValueError("No image data found in file.")
        n = len(pages)
        with open(out_path, "wb") as fh: fh.write(tif_save_pdf(pages, res, quality))
    img.close(); gc.collect()
    return n

def tif_merge_pdfs(paths, out_path):
    w = PdfWriter()
    for p in paths: w.append(p)
    with open(out_path, "wb") as fh: w.write(fh)
    w.close()

def tif_build_zip_parts(files, workdir, base_name):
    """files = [(name, path)]. Returns [(zip_name, zip_path)] each under TIF_ZIP_PART_LIMIT."""
    parts, cur, cur_size = [], [], 0
    for name, path in files:
        sz = os.path.getsize(path)
        if cur and cur_size + sz > TIF_ZIP_PART_LIMIT:
            parts.append(cur); cur, cur_size = [], 0
        cur.append((name, path)); cur_size += sz
    if cur: parts.append(cur)
    out = []
    for i, grp in enumerate(parts, 1):
        zname = f"{base_name}.zip" if len(parts) == 1 else f"{base_name}_part{i}of{len(parts)}.zip"
        zpath = os.path.join(workdir, zname)
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_STORED) as zf:   # PDFs are already compressed
            for name, path in grp: zf.write(path, arcname=name)
        out.append((zname, zpath))
    return out

def tif_cleanup():
    old = st.session_state.get("tif_out")
    if old and old.get("dir"): shutil.rmtree(old["dir"], ignore_errors=True)
    st.session_state.tif_out = None

# ══════════════════════════════════════════════════════════════════════════════
# PROGRESS PAYMENT
# ══════════════════════════════════════════════════════════════════════════════
# Reads sheets  upload / Section / Work Code  and builds a workbook laid out exactly
# like the admin's template:  MPP, Cover HK, Rekap Hasil Kerja, Rekap Banding,
# followed by copies of the source sheets (upload, Work Code, Code, Vendor, Section).
from openpyxl import Workbook as PPWorkbook
from openpyxl.styles import Alignment as PPAlignment, Border as PPBorder, Font as PPFont, Side as PPSide
from openpyxl.worksheet.pagebreak import Break as PPBreak
from openpyxl.utils import get_column_letter as pp_col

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
    "manpower_code": "Manpower",
    "overtime_code": "Overtime",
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
PP_CONFIG_FILE = "pp_config.json"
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
    up["_code"] = up["Code"].str.lower()          # case-insensitive matching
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
    known = {PP_DEFAULTS[k].lower() for k in ("manpower_code", "overtime_code", "transport_code")}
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
    return up[up["_code"] == cfg[key].lower()]

def _pp_upload_formula_cols(up, header):
    """If the copied upload sheet can drive live SUMIFS formulas (like the template's SUMIF),
    return its column letters; otherwise None and plain values are written."""
    if header is None: return None
    pos = {str(h).strip().lower(): i for i, h in enumerate(header, start=1) if h is not None}
    need = {"sec": "section name", "hk": "hk", "total": "total", "code": "code"}
    if not all(v in pos for v in need.values()): return None
    if up.attrs.get("dropped"): return None                            # SUMIFS would count skipped rows
    if (up["_code_raw"] != up["Code"]).any(): return None              # stray spaces break SUMIFS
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

    mp = _pp_rows(up, cfg, "manpower_code")
    sections = list(dict.fromkeys(mp["Section"]))
    first = r = 10
    for s in sections:
        pp_put(ws, f"A{r}", s)
        pp_put(ws, f"D{r}", 1, fmt=PP_NUM0)
        rate = (_pp_sumifs(fcols, up_sheet, "total", f"$A{r}", cfg["manpower_code"]) if fcols
                else float(mp.loc[mp["Section"] == s, "Total"].sum()))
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

    ws.merge_cells("A7:B7")
    for col, t in zip("ACDEF", ("Section", "Total MD", "Rate", "Transport", "Total")):
        pp_put(ws, f"{col}7", t, True, align="center")
    pp_line(ws, 7, 1, 6, bottom=_T)

    def block(start, min_rows, label_total, key, names, bold_total):
        sub = _pp_rows(up, cfg, key)
        r = start
        for n in names:
            x = sub[sub["Section"] == n]
            md = float(x["HK"].sum())
            rate = float((x["HK"] * x["Rate"]).sum() / md) if md else 0        # HK-weighted average
            trans = float((x["HK"] * x["Transport"]).sum() / md) if md else 0
            pp_put(ws, f"A{r}", n)
            md_val = _pp_sumifs(fcols, up_sheet, "hk", f"$A{r}", cfg[key]) if fcols else md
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
        return t + 2

    nxt = block(8, 7, "Manpower Total", "manpower_code", sections, True)
    ot = list(dict.fromkeys(_pp_rows(up, cfg, "overtime_code")["Section"]))
    nxt = block(nxt, 6, "Overtime Total", "overtime_code", ot, False)
    tr = list(dict.fromkeys(_pp_rows(up, cfg, "transport_code")["Section"]))
    block(nxt, 6, "Transport Deduction Total", "transport_code", tr, False)

    for col, w in zip("ABCDEF", (28.0, 1.6, 12.6, 13.0, 12.1, 16.7)):
        ws.column_dimensions[col].width = w
    pp_page(ws, landscape=True, centered=True, left=0.7, right=0.7, top=0.75, bottom=0.75)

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
def pp_build_banding(wb, up, period, sections, cfg):
    ws = wb.create_sheet("Rekap Banding")
    mp = _pp_rows(up, cfg, "manpower_code").reset_index(drop=True)
    heads = [("A", "Trial Code", "left"), ("C", "Comp. No.", "center"), ("D", "Area (ha)", "center"),
             ("E", "Work Name", "left"), ("F", "Unit", "center"), ("G", "HK", "center"), ("H", "Hasil", "center"),
             ("I", "Productivity", "center"), ("J", "Standard", "center"),
             ("K", "Total Piece Rate (IDR)", "center"), ("L", "Total MD (IDR)", "center")]
    r0 = 1
    for s in sections:
        pp_header_lines(ws, r0, s, period, cfg, "C")
        h = r0 + 9
        ws.merge_cells(f"A{h}:B{h}")
        for col, t, al in heads:
            pp_put(ws, f"{col}{h}", t, True, align=al, wrap=True)
        ws[f"H{h}"].number_format = PP_NUM2
        pp_line(ws, h, 1, 12, bottom=_T)
        ws.row_dimensions[h].height = 30
        x = mp[mp["Section"] == s]
        x = x.iloc[sorted(range(len(x)), key=lambda i: pp_excel_sort_key(x["Trial Code"].iloc[i]))]
        r = h + 1
        for _, row in x.iterrows():
            pp_put(ws, f"A{r}", row["Trial Code"] or None)
            pp_put(ws, f"E{r}", row["Work Name"])
            pp_put(ws, f"F{r}", row["UOM"] if pd.notna(row["UOM"]) else None, align="center")
            pp_put(ws, f"G{r}", float(row["HK"]), align="center")
            pp_put(ws, f"H{r}", float(row["Hasil"]), fmt=PP_NUM2, align="right")
            pp_put(ws, f"I{r}", f"=IFERROR(H{r}/G{r},0)", fmt=PP_NUM3, align="right")
            pp_put(ws, f"J{r}", float(row["Standard"]) if pd.notna(row["Standard"]) else None, fmt=PP_NUM3, align="right")
            pp_put(ws, f"K{r}", float(row["Rate"]), fmt=PP_NUM0)
            pp_put(ws, f"L{r}", f"=K{r}*G{r}", fmt=PP_NUM0)
            r += 1
        pp_line(ws, r - 1, 1, 12, bottom=_T)
        pp_put(ws, f"A{r}", "Grand Total", True)
        pp_put(ws, f"G{r}", f"=SUM(G{h+1}:G{r-1})", True, PP_NUM2)
        pp_put(ws, f"L{r}", f"=SUM(L{h+1}:L{r-1})", True, PP_NUM0)
        r0 += max(32, r - r0 + 3)               # template: a new section every 32 rows
        ws.row_breaks.append(PPBreak(id=r0 - 2))
    for col, w in {"A": 12.3, "C": 8.0, "D": 6.9, "E": 45.1, "H": 11.9, "I": 11.9, "K": 15.6, "L": 14.3}.items():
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
        t.freeze_panes = s.freeze_panes
        if s.auto_filter.ref: t.auto_filter.ref = s.auto_filter.ref
        if s.sheet_properties.tabColor is not None:
            t.sheet_properties.tabColor = copy.copy(s.sheet_properties.tabColor)
    return copied, missing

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
# UI
# ══════════════════════════════════════════════════════════════════════════════
if "stores_results" not in st.session_state: st.session_state.stores_results = {}
if "nm_results"     not in st.session_state: st.session_state.nm_results = {}
if "detected_q"     not in st.session_state: st.session_state.detected_q = None
if "detected_y"     not in st.session_state: st.session_state.detected_y = None
if "page"           not in st.session_state: st.session_state.page = "stock_take"

cfg = load_config()
if st.session_state.detected_q: cfg["quarter"] = st.session_state.detected_q
if st.session_state.detected_y: cfg["year"]    = st.session_state.detected_y

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(
        "<div style='text-align:center;padding:1.4rem 0 .6rem'>"
        "<span style='font-size:2.4rem'>📦</span><br>"
        "<span style='font-weight:800;color:#1F4E79;font-size:1rem'>APRIL Fiber R&D</span><br>"
        "<span style='font-size:.72rem;color:#888;letter-spacing:.06em;text-transform:uppercase'>"
        "Admin Automation Portal</span></div>",
        unsafe_allow_html=True,
    )
    st.divider()

    p = st.session_state.page
    if st.button("📋  Stock Take Report",   use_container_width=True,
                 type="primary" if p == "stock_take"    else "secondary", key="nav_st"):
        st.session_state.page = "stock_take";    st.rerun()
    if st.button("📊  Stock Report Updater", use_container_width=True,
                 type="primary" if p == "stock_updater" else "secondary", key="nav_su"):
        st.session_state.page = "stock_updater"; st.rerun()
    if st.button("💰  Petty Cash", use_container_width=True,
                 type="primary" if p == "petty_cash" else "secondary", key="nav_pc"):
        st.session_state.page = "petty_cash"; st.rerun()
    if st.button("🖼️  TIF Converter", use_container_width=True,
                 type="primary" if p == "tif_converter" else "secondary", key="nav_tif"):
        st.session_state.page = "tif_converter"; st.rerun()
    if st.button("💵  Progress Payment", use_container_width=True,
                 type="primary" if p == "progress_payment" else "secondary", key="nav_pp"):
        st.session_state.page = "progress_payment"; st.rerun()

    st.divider()

    total_loaded = len([s for s in STORE_DEFS if s["key"] in st.session_state.stores_results])
    total_nm     = len([n for n in NM_DEFS    if n["sloc"] in st.session_state.nm_results])
    ok_col, bad_col = "#198754", "#dc3545"

page = st.session_state.page

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 1 — STOCK TAKE REPORT GENERATOR
# ══════════════════════════════════════════════════════════════════════════════
if page == "stock_take":
    st.title("📋 Stock Take Report Generator")
    st.caption("APRIL Fiber R&D — Quarterly Stock Take Automation")
    st.divider()

    tab_upload, tab_config, tab_generate = st.tabs(
        ["📁 Upload Files", "⚙️ Configuration", "📄 Generate Report"]
    )

    # ── Tab 1: Upload ─────────────────────────────────────────────────────────
    with tab_upload:
        st.info(
            "Upload all 9 Excel files (7 store + 2 Non-Moving Stock). "
            "Each store file needs a sheet named **auto**.  \n"
            "Stores: `PHL` · `SOL` · `BIO` · `RDS` · `KRN` · `SEED` · `TCL`  \n"
            "Non-Moving: filename must contain `Non Moving` + `4413` or `4414`"
        )
        uploaded_files = st.file_uploader(
            "Upload Excel files", type=["xlsx", "xls"], accept_multiple_files=True
        )
        if uploaded_files:
            for f in uploaded_files:
                nm_def = detect_nm_file(f.name)
                if nm_def:
                    data, err = parse_nm_file(f, nm_def)
                    if err:
                        st.error(f"❌ **{f.name}** (NM {nm_def['sloc']}) — {err}")
                        st.session_state.nm_results.pop(nm_def["sloc"], None)
                    else:
                        st.session_state.nm_results[nm_def["sloc"]] = {"data": data, "filename": f.name}
                        q = extract_quarter_from_filename(f.name); y = extract_year_from_filename(f.name)
                        if q: st.session_state.detected_q = q; cfg["quarter"] = q
                        if y: st.session_state.detected_y = y; cfg["year"]    = y
                    continue
                store_def = detect_store(f.name)
                if store_def is None:
                    st.error(f"❌ **{f.name}** — unrecognised filename"); continue
                data, err = parse_store_file(f, store_def)
                if err:
                    st.error(f"❌ **{f.name}** ({store_def['name']}) — {err}")
                    st.session_state.stores_results.pop(store_def["key"], None)
                else:
                    st.session_state.stores_results[store_def["key"]] = {
                        "data": data, "filename": f.name, "store_def": store_def
                    }
                    q = extract_quarter_from_filename(f.name); y = extract_year_from_filename(f.name)
                    if q: st.session_state.detected_q = q; cfg["quarter"] = q
                    if y: st.session_state.detected_y = y; cfg["year"]    = y

        # Auto-detect date range
        all_dates = []
        for result in st.session_state.stores_results.values():
            d = result["data"].get("date_from_file")
            if d:
                try:
                    parsed = datetime.strptime(d, "%d-%b-%Y")
                    all_dates.append((parsed, d))
                except: pass
        if all_dates:
            all_dates.sort(key=lambda x: x[0])
            earliest, latest = all_dates[0][1], all_dates[-1][1]
            if cfg.get("start_date") != earliest or cfg.get("end_date") != latest:
                cfg["start_date"] = earliest; cfg["end_date"] = latest; save_config(cfg)
        if st.session_state.detected_q or st.session_state.detected_y:
            st.success(f"📅 Auto-detected — Quarter: **{cfg.get('quarter','?')}** | Year: **{cfg.get('year','?')}**")

        st.divider()
        store_ok = [s for s in STORE_DEFS if s["key"] in st.session_state.stores_results]
        nm_ok    = [n for n in NM_DEFS    if n["sloc"] in st.session_state.nm_results]
        total_ok = len(store_ok) + len(nm_ok)
        total_all = len(STORE_DEFS) + len(NM_DEFS)
        if total_ok == total_all:
            st.success(f"✅ All {total_all} files loaded and ready.")
        else:
            st.warning(f"📂 {total_ok}/{total_all} files loaded.")

        st.markdown("##### 🏪 Store Files")
        for sd in STORE_DEFS:
            result = st.session_state.stores_results.get(sd["key"])
            c1, c2, c3 = st.columns([2, 1, 5])
            c1.write(f"**{sd['name']}**")
            if result:
                dr = result["data"]; tot = dr.get("total", {}); var = tot.get("var", 0)
                c2.success("✅ OK")
                vt = ("Zero var" if var == 0
                      else f"▲ Surplus {fmt_idr(var)}" if var > 0
                      else f"▼ Deficit {fmt_idr(abs(var))}")
                dt_txt = f" · 📅 {dr.get('date_from_file','')}" if dr.get("date_from_file") else ""
                c3.caption(f"MC: **{tot.get('mc',0)}** · SAP: {fmt_idr(tot.get('sap',0))} · {vt}{dt_txt}")
            else:
                c2.error("⏳ Missing")
                c3.caption(f"Upload file with keyword `{sd['key']}`")

        st.markdown("##### 📦 Non-Moving Stock Files")
        for nm_def in NM_DEFS:
            result = st.session_state.nm_results.get(nm_def["sloc"])
            c1, c2, c3 = st.columns([2, 1, 5])
            c1.write(f"**SLoc {nm_def['sloc']}** — {nm_def['desc']}")
            if result:
                d = result["data"]
                c2.success("✅ OK")
                c3.caption(f"MC: **{d['count']}** · Value: IDR {fmt_idr(d['value'])}")
            else:
                c2.error("⏳ Missing")
                c3.caption(f"Upload `Non Moving Stock Report {nm_def['sloc']} - Q?.xlsx`")

    # ── Tab 2: Config ─────────────────────────────────────────────────────────
    with tab_config:
        st.subheader("Report Configuration")
        changed = False
        if st.session_state.detected_q or st.session_state.detected_y:
            st.info(f"📅 Auto-detected — Quarter: **{cfg.get('quarter','?')}** · Year: **{cfg.get('year','?')}**")

        st.markdown("**📅 Stock Take Period**")
        c1, c2 = st.columns(2)
        with c1:
            v = st.text_input("Start Date", cfg["start_date"], help="e.g. 22-Sep-2025")
            if v != cfg["start_date"]: cfg["start_date"] = v; changed = True
        with c2:
            v = st.text_input("End Date", cfg["end_date"])
            if v != cfg["end_date"]: cfg["end_date"] = v; changed = True

        st.markdown("**👤 Signatories**")
        c1, c2, c3 = st.columns(3)
        with c1:
            v = st.text_input("Prepared By", cfg["prepared_by"])
            if v != cfg["prepared_by"]: cfg["prepared_by"] = v; changed = True
        with c2:
            v = st.text_input("Acknowledged By", cfg["acknowledged_by"])
            if v != cfg["acknowledged_by"]: cfg["acknowledged_by"] = v; changed = True
        with c3:
            v = st.text_input("Approved By", cfg["approved_by"])
            if v != cfg["approved_by"]: cfg["approved_by"] = v; changed = True
            v = st.text_input("Approved By Title", cfg["approved_title"])
            if v != cfg["approved_title"]: cfg["approved_title"] = v; changed = True

        st.markdown("**🏪 Per-Store Overrides**")
        if "store_overrides" not in cfg: cfg["store_overrides"] = {}
        for sd in STORE_DEFS:
            sname = sd["name"]
            if sname not in cfg["store_overrides"]: cfg["store_overrides"][sname] = {}
            ov = cfg["store_overrides"][sname]
            with st.expander(f"{sname}", expanded=False):
                c1, c2 = st.columns(2)
                with c1:
                    v = st.text_input("PIC", ov.get("pic", sd["default_pic"]), key=f"pic_{sd['key']}")
                    if v != ov.get("pic", sd["default_pic"]): ov["pic"] = v; changed = True
                with c2:
                    v = st.text_input("Stock Take Date", ov.get("stock_take_date", cfg["start_date"]), key=f"date_{sd['key']}")
                    if v != ov.get("stock_take_date", cfg["start_date"]): ov["stock_take_date"] = v; changed = True
                st.caption("Leave blank to auto-generate remarks")
                v = st.text_area("Performance Note", ov.get("performance_note", ""), height=60, key=f"perf_{sd['key']}")
                if v != ov.get("performance_note", ""): ov["performance_note"] = v or None; changed = True
                v = st.text_area("Action Note", ov.get("action_note", ""), height=60, key=f"act_{sd['key']}")
                if v != ov.get("action_note", ""): ov["action_note"] = v or None; changed = True
                if sd["seed"]:
                    res = st.session_state.stores_results.get(sd["key"])
                    if res:
                        d = res["data"]
                        st.info(f"🌱 Lots: **{d.get('seed_lots_count','?')}** · Species: **{d.get('species_count','?')}** · Weight: **{d.get('total_weight_tons','?')}**")

        st.markdown("**📦 Non-Moving Stock (fallback)**")
        nm = cfg.get("non_moving", [
            {"sloc": "4413", "desc": "R&D Stores",  "count": 0, "value": 0},
            {"sloc": "4414", "desc": "KTC Store",   "count": 0, "value": 0},
        ])
        for i, entry in enumerate(nm):
            c1, c2, c3, c4 = st.columns([1, 2, 1, 2])
            with c1:
                v = st.text_input("SLoc", entry["sloc"], key=f"nm_sloc_{i}")
                if v != entry["sloc"]: nm[i]["sloc"] = v; changed = True
            with c2:
                v = st.text_input("Description", entry["desc"], key=f"nm_desc_{i}")
                if v != entry["desc"]: nm[i]["desc"] = v; changed = True
            with c3:
                v = st.number_input("MC Count", value=entry["count"], key=f"nm_cnt_{i}", min_value=0)
                if v != entry["count"]: nm[i]["count"] = v; changed = True
            with c4:
                v = st.number_input("Total Value (IDR)", value=entry["value"], key=f"nm_val_{i}", min_value=0, step=1_000_000)
                if v != entry["value"]: nm[i]["value"] = v; changed = True
        cfg["non_moving"] = nm
        if st.button("💾 Save Configuration", type="primary"):
            save_config(cfg); st.success("✅ Saved!")
        elif changed:
            save_config(cfg)

    # ── Tab 3: Generate ───────────────────────────────────────────────────────
    with tab_generate:
        st.subheader("Generate Report")
        loaded  = [s for s in STORE_DEFS if s["key"] in st.session_state.stores_results]
        missing = [s for s in STORE_DEFS if s["key"] not in st.session_state.stores_results]
        nm_miss = [n for n in NM_DEFS    if n["sloc"] not in st.session_state.nm_results]
        if missing: st.warning(f"Missing stores: {', '.join(s['name'] for s in missing)}")
        if nm_miss: st.info(f"NM files missing ({', '.join('SLoc '+n['sloc'] for n in nm_miss)}) — config fallback used.")
        if loaded:  st.success(f"✅ {len(loaded)}/7 stores loaded · Q{cfg.get('quarter','?')} {cfg.get('year','?')}")

        if st.session_state.stores_results:
            with st.expander("👁️ Preview auto-generated remarks"):
                for sd in STORE_DEFS:
                    r = st.session_state.stores_results.get(sd["key"])
                    if not r: continue
                    perf, action = auto_remarks(sd["name"], r["data"], cfg)
                    st.markdown(f"**{sd['name']}**")
                    if perf:   st.info(f"📝 {perf}")
                    if action: st.warning(f"⚠️ {action}")
                    if not perf and not action: st.caption("_(auto-fill after download)_")

        q = cfg.get("quarter", "Q?"); y = cfg.get("year", "????")
        fname = f"Stock_Take_Report_{q}_{y}"
        c1, c2 = st.columns(2)
        with c1:
            if st.button("📝 Generate Word (.docx)", use_container_width=True,
                         type="primary", disabled=not loaded):
                with st.spinner("Generating…"):
                    buf = generate_docx(cfg, st.session_state.stores_results)
                    st.download_button(
                        f"⬇️ Download {fname}.docx", buf,
                        file_name=f"{fname}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )
        with c2:
            if st.button("📄 Generate PDF", use_container_width=True,
                         type="primary", disabled=not loaded):
                with st.spinner("Generating…"):
                    buf = generate_pdf(cfg, st.session_state.stores_results)
                    st.download_button(
                        f"⬇️ Download {fname}.pdf", buf,
                        file_name=f"{fname}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                    )

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 2 — STOCK REPORT UPDATER
# ══════════════════════════════════════════════════════════════════════════════
elif page == "stock_updater":
    st.title("📊 Stock Report Updater")
    st.caption(f"Append today's period ({date.today().strftime('%d %b %Y')}) from SAP transaction data")
    st.divider()

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**📋 Transaction File**")
        trans_file = st.file_uploader(
            "Transaction (.xlsx)", type=["xlsx"], key="trans_upload",
            help="SAP GI/GR export — needs Material, Reference, Quantity columns.",
        )
    with c2:
        st.markdown("**📦 Stock Report File**")
        stock_file = st.file_uploader(
            "Stock Report (.xlsx)", type=["xlsx"], key="stock_upload",
            help="Current stock report with Balance / GR / GI / Balance column groups.",
        )

    if not (trans_file and stock_file):
        st.info("Upload both files above to continue.")
    else:
        try:
            # ── Load both files (cached by content — fast on re-render) ──
            trans_bytes = trans_file.read(); trans_file.seek(0)
            stock_bytes = stock_file.read(); stock_file.seek(0)

            df_prev       = cached_load_transaction(trans_bytes)
            existing_keys = cached_load_stock_keys(stock_bytes)

            # ── Vectorised new-item flag ──────────────────────────────────
            df_prev = df_prev.copy()
            df_prev["_mat"] = df_prev["Material"].astype(str).str.strip()
            df_prev["_sec"] = df_prev["Section"].astype(str).str.strip().str.upper()
            # pd.MultiIndex lookup — vectorised, no row-by-row apply
            idx = pd.MultiIndex.from_arrays([df_prev["_mat"], df_prev["_sec"]])
            df_prev["is_new"] = ~idx.isin(pd.MultiIndex.from_tuples(existing_keys))

            # ── New materials summary ─────────────────────────────────────
            desc_col = next((c for c in df_prev.columns if "description" in str(c).lower()), None)
            eun_col  = next((c for c in df_prev.columns if str(c).lower() in ("eun","uom","unit")), None)
            summary_cols = ["Material"] + ([desc_col] if desc_col else []) +                            ["Section"]  + ([eun_col]  if eun_col  else [])
            summary_cols = [c for c in summary_cols if c in df_prev.columns]

            new_mc_df = (
                df_prev[df_prev["is_new"]][summary_cols]
                .drop_duplicates()
                .sort_values(["Section", "Material"])
                .reset_index(drop=True)
            )
            n_new = len(new_mc_df)

            if n_new:
                st.warning(
                    f"**{n_new} new material(s)** found in the transaction that are not yet "
                    "in the stock report — they will be appended as new rows."
                )
                with st.expander(f"📋 View {n_new} new material(s)", expanded=True):
                    st.dataframe(new_mc_df, use_container_width=True, hide_index=True)
            else:
                st.success("✅ All transaction materials already exist in the stock report.")

            # ── Full transaction preview (two plain tables, no Styler) ────
            show_cols = [c for c in [
                "Material", "Material Description", "Section",
                "Code", "Quantity", "Quantity(RemoveNegative)", "EUn",
            ] if c in df_prev.columns]

            with st.expander("👁️ Full transaction preview", expanded=False):
                new_rows = df_prev[df_prev["is_new"]][show_cols].drop_duplicates()
                old_rows = df_prev[~df_prev["is_new"]][show_cols].drop_duplicates()
                if not new_rows.empty:
                    st.markdown(f"**🟡 New items ({len(new_rows)} rows)**")
                    st.dataframe(new_rows.reset_index(drop=True),
                                 use_container_width=True, hide_index=True)
                if not old_rows.empty:
                    st.markdown(f"**Existing items ({len(old_rows)} rows)**")
                    st.dataframe(old_rows.reset_index(drop=True),
                                 use_container_width=True, hide_index=True)

        except Exception as e:
            st.error(f"Could not process files: {e}")

        today_label = date.today().strftime("%d-%b-%Y")
        st.info(
            f"A new column group **{today_label}** (Balance · GR · GI · New Balance) "
            "will be appended to the stock report. "
            "📑 A separate tab will also be created for each section so every department "
            "can view their data directly without filtering."
        )
        if st.button("🔄 Generate Updated Stock Report", type="primary", use_container_width=True):
            with st.spinner("Processing…"):
                try:
                    trans_file.seek(0); stock_file.seek(0)
                    trans_df = prepare_transaction_df(trans_file)
                    stock_file.seek(0)
                    buf = generate_updated_stock_report(trans_df, stock_file)
                    out_name = f"Stock_Report_Updated_{today_label}.xlsx"
                    st.download_button(
                        f"⬇️ Download {out_name}", buf,
                        file_name=out_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True, type="primary",
                    )
                    st.success("✅ Done — new date column appended with formulas.")
                except Exception as e:
                    st.error(f"❌ {e}")

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 3 — PETTY CASH AUTOMATION
# ══════════════════════════════════════════════════════════════════════════════
elif page == "petty_cash":
    st.title("💰 Petty Cash Automation")
    st.caption("Upload one or more Petty Cash Excel files to run automation.")
    st.divider()

    pc_files = st.file_uploader(
        "Upload Petty Cash Excel file(s)",
        type=["xlsx"],
        accept_multiple_files=True,
        help="Each file must have a **Summary** sheet (with 'Current claim' section) and a **Journal** sheet.",
        key="pc_upload",
    )

    if not pc_files:
        st.info("Upload one or more Petty Cash Excel files to get started.")
    else:
        st.markdown(f"**{len(pc_files)} file(s) ready to process.**")

        # Preview each file
        for f in pc_files:
            with st.expander(f"📄 {f.name}", expanded=True):
                try:
                    f.seek(0)
                    file_bytes = f.read(); f.seek(0)
                    wb_prev = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)

                    if "Summary" not in wb_prev.sheetnames:
                        st.error("❌ No 'Summary' sheet found."); wb_prev.close(); continue
                    if "Journal" not in wb_prev.sheetnames:
                        st.warning("⚠️ No 'Journal' sheet found — it will be skipped."); wb_prev.close(); continue

                    ws_prev = wb_prev["Summary"]
                    try:
                        claim_start = pc_find_claim_start(ws_prev)
                        items_prev  = pc_collect_items(ws_prev, claim_start)
                    except ValueError as e:
                        st.error(f"❌ {e}"); wb_prev.close(); continue

                    wb_prev.close()

                    if not items_prev:
                        st.warning("No claim items found in this file.")
                        continue

                    st.success(f"✅ {len(items_prev)} claim item(s) found")

                    # Show items as a clean table
                    rows = []
                    for row_num, desc, credit in items_prev:
                        qty, unit = pc_parse_qty_unit(desc)
                        rows.append({
                            "Description": desc,
                            "Amount (IDR)": credit,
                            "Qty": qty if qty else "",
                            "Unit": unit if unit else "",
                        })
                    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

                except Exception as e:
                    st.error(f"❌ Could not read file: {e}")

        st.divider()

        if st.button("⚙️ Process & Download All Files", type="primary", use_container_width=True):
            results = []   # (filename, bytes) for successful files
            errors  = []

            with st.spinner(f"Processing {len(pc_files)} file(s)…"):
                for f in pc_files:
                    try:
                        f.seek(0)
                        out_bytes, n_items = pc_process_file(f.read(), f.name)
                        results.append((f.name, out_bytes, n_items))
                    except Exception as e:
                        errors.append((f.name, str(e)))

            if errors:
                for fname, err in errors:
                    st.error(f"❌ {fname}: {err}")

            if results:
                st.success(f"✅ {len(results)} file(s) processed successfully.")

                if len(results) == 1:
                    fname, out_bytes, n_items = results[0]
                    st.download_button(
                        f"⬇️ Download {fname}",
                        data=out_bytes,
                        file_name=fname,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True, type="primary",
                    )
                    st.caption(f"{n_items} item(s) written to Journal sheet.")
                else:
                    # Multiple files — zip them
                    import zipfile
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for fname, out_bytes, _ in results:
                            zf.writestr(fname, out_bytes)
                    zip_buf.seek(0)

                    today_label = date.today().strftime("%d-%b-%Y")
                    zip_name = f"Petty_Cash_Processed_{today_label}.zip"
                    st.download_button(
                        f"⬇️ Download all {len(results)} files as ZIP",
                        data=zip_buf.getvalue(),
                        file_name=zip_name,
                        mime="application/zip",
                        use_container_width=True, type="primary",
                    )
                    st.markdown("**Individual downloads:**")
                    for fname, out_bytes, n_items in results:
                        st.download_button(
                            f"⬇️ {fname}  ({n_items} items)",
                            data=out_bytes,
                            file_name=fname,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                        )


# ══════════════════════════════════════════════════════════════════════════════
# PAGE 4 — TIF CONVERTER
# ══════════════════════════════════════════════════════════════════════════════
elif page == "tif_converter":
    st.title("🖼️ TIF Converter")
    st.caption("Convert TIF / TIFF images (including multi-page scans) to PDF.")
    st.divider()

    if "tif_out" not in st.session_state: st.session_state.tif_out = None

    tif_files = st.file_uploader(
        "Upload TIF / TIFF file(s)",
        type=["tif", "tiff"],
        accept_multiple_files=True,
        help="Multi-page TIFFs become multi-page PDFs.",
        key="tif_upload",
    )

    with st.expander("⚙️ Options", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            tif_quality = st.slider("Image quality (colour / greyscale)", 30, 100, 85,
                                    help="Lower = smaller file. Black & white scans are unaffected.")
        with c2:
            tif_gray = st.checkbox("Convert colour pages to greyscale", value=False,
                                   help="Smaller PDF if the scan doesn't need colour.")
        tif_merge = st.checkbox("Merge all uploaded files into one PDF", value=False,
                                disabled=not _HAS_PYPDF,
                                help="Requires the pypdf package." if not _HAS_PYPDF else None)

    if not tif_files:
        st.info("Upload one or more TIF files to get started.")
    else:
        total_mb = sum(f.size for f in tif_files) / 1048576
        st.markdown(f"**{len(tif_files)} file(s) ready · {total_mb:,.1f} MB total.**")
        # lightweight list only — no image decoding on every rerun
        st.dataframe(
            pd.DataFrame({"File": [f.name for f in tif_files],
                          "Size (MB)": [round(f.size / 1048576, 2) for f in tif_files]}),
            use_container_width=True, hide_index=True, height=min(35 * len(tif_files) + 38, 300),
        )

        st.divider()
        if st.button("🔄 Convert to PDF", type="primary", use_container_width=True, key="tif_convert_btn"):
            tif_cleanup()
            workdir = tempfile.mkdtemp(prefix="tif2pdf_")
            done, errors = [], []          # done = (pdf_name, path, pages)
            used_names = set()
            bar = st.progress(0.0, text="Starting…")
            total = len(tif_files)

            for i, f in enumerate(tif_files, 1):
                bar.progress((i - 1) / total, text=f"Converting {i}/{total}: {f.name}")
                try:
                    base = os.path.splitext(f.name)[0]
                    name, k = base + ".pdf", 2
                    while name.lower() in used_names:            # avoid duplicate names overwriting
                        name = f"{base}_{k}.pdf"; k += 1
                    used_names.add(name.lower())
                    path = os.path.join(workdir, name)
                    n = tif_to_pdf_file(f.getvalue(), path, tif_quality, tif_gray)
                    done.append((name, path, n))
                except Exception as e:
                    errors.append((f.name, f"{type(e).__name__}: {e}"))
                gc.collect()

            if done and tif_merge and _HAS_PYPDF:
                bar.progress(1.0, text="Merging…")
                try:
                    mname = f"Merged_{date.today().strftime('%d-%b-%Y')}.pdf"
                    mpath = os.path.join(workdir, mname)
                    tif_merge_pdfs([p for _, p, _ in done], mpath)
                    mpages = sum(n for _, _, n in done)
                    for _, p, _ in done: os.remove(p)
                    done = [(mname, mpath, mpages)]
                except Exception as e:
                    errors.append(("Merge", f"{type(e).__name__}: {e}"))

            zips = []
            if len(done) > 1:
                bar.progress(1.0, text="Creating ZIP…")
                zips = tif_build_zip_parts([(n, p) for n, p, _ in done], workdir,
                                           f"TIF_to_PDF_{date.today().strftime('%d-%b-%Y')}")
            bar.empty()
            st.session_state.tif_out = {"dir": workdir, "files": done, "zips": zips, "errors": errors}

        # ── results (kept in session state, so downloading doesn't wipe them) ──
        out = st.session_state.tif_out
        if out:
            for fname, err in out["errors"]:
                st.error(f"❌ {fname}: {err}")
            files = [x for x in out["files"] if os.path.exists(x[1])]
            if files:
                st.success(f"✅ {len(files)} PDF(s) created.")
                if len(files) == 1:
                    fname, path, n = files[0]
                    with open(path, "rb") as fh: data = fh.read()
                    st.download_button(f"⬇️ Download {fname}", data=data, file_name=fname,
                                       mime="application/pdf", use_container_width=True, type="primary")
                    st.caption(f"{n} page(s) · {len(data)/1024:,.0f} KB")
                else:
                    for zname, zpath in out["zips"]:
                        with open(zpath, "rb") as fh: zdata = fh.read()
                        label = f"⬇️ Download {zname}  ({len(zdata)/1048576:,.1f} MB)"
                        st.download_button(label, data=zdata, file_name=zname, mime="application/zip",
                                           use_container_width=True, type="primary", key=f"tif_zip_{zname}")
                    if len(out["zips"]) > 1:
                        st.caption("Large batch — split into several ZIPs to stay within the download size limit.")
                    with st.expander(f"📄 Converted files ({len(files)})"):
                        st.dataframe(pd.DataFrame({"PDF": [x[0] for x in files],
                                                   "Pages": [x[2] for x in files],
                                                   "Size (KB)": [round(os.path.getsize(x[1]) / 1024) for x in files]}),
                                     use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════════
# PAGE 5 — PROGRESS PAYMENT
# ══════════════════════════════════════════════════════════════════════════════
elif page == "progress_payment":
    st.title("💵 Progress Payment")
    st.caption("Upload the Progress Payment workbook → get MPP, Cover HK, Rekap Hasil Kerja and Rekap Banding "
               "in the standard template, plus the source sheets.")
    st.divider()

    pp_file = st.file_uploader(
        "Upload Progress Payment workbook (.xlsx)", type=["xlsx"], key="pp_upload",
        help="Needs sheets **upload**, **Section** and **Work Code** (Code and Vendor are copied too if present). "
             "Report values come from the raw `upload` columns: Period, Section Code, Trial Code, Work Code, "
             "HK, Hasil, Code, Rate, Transport.",
    )
    pp_cfg = pp_load_config()

    with st.expander("⚙️ Report header settings", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            pp_cfg["contractor_mpp"]   = st.text_input("Contractor name (MPP)", pp_cfg["contractor_mpp"])
            pp_cfg["contractor_rekap"] = st.text_input("Contractor name (Cover / Rekap)", pp_cfg["contractor_rekap"])
            pp_cfg["department"]       = st.text_input("Department", pp_cfg["department"])
            pp_cfg["contract_number"]  = st.text_input("Contract Number", pp_cfg["contract_number"])
        with c2:
            po = st.text_input("PO Number", str(pp_cfg["po_number"]))
            pp_cfg["po_number"] = int(po) if po.strip().isdigit() else po.strip()
            pp_rep_date  = st.text_input("Reporting Date", pp_default_reporting_date())
            pp_period_ov = st.text_input("Work Period", "", placeholder="Leave blank = auto from upload dates")
            pp_cfg["pph_rate"] = st.number_input("PPh rate (%)", value=float(pp_cfg["pph_rate"]) * 100,
                                                 min_value=0.0, max_value=100.0, step=0.5) / 100

    # sections in the current upload (for the signature table)
    up = pp_warn = None
    if pp_file:
        try:
            pp_bytes = pp_file.getvalue()
            up, pp_warn = pp_load(pp_bytes)
        except Exception as e:
            st.error(f"❌ Could not read file: {e}")

    with st.expander("✍️ Signatures", expanded=False):
        st.markdown("**MPP**")
        c1, c2, c3 = st.columns(3)
        pp_cfg["mpp_prepared"] = c1.text_input("Prepared by", pp_cfg["mpp_prepared"], key="pp_mpp_prep")
        pp_cfg["mpp_checked"]  = c2.text_input("Checked by",  pp_cfg["mpp_checked"],  key="pp_mpp_chk")
        pp_cfg["mpp_approved"] = c3.text_input("Approved by", pp_cfg["mpp_approved"], key="pp_mpp_appr")
        st.markdown("**Rekap Hasil Kerja** — one signature block per section (leave a name blank to hide it)")
        pp_cfg["rekap_prepared"] = st.text_input("Prepared by (all sections)", pp_cfg["rekap_prepared"], key="pp_rk_prep")
        sec_names = list(pp_cfg["section_signers"].keys())
        if up is not None:
            mp_secs = list(dict.fromkeys(up.loc[up["_code"] == pp_cfg["manpower_code"].lower(), "Section"]))
            sec_names = mp_secs + [s for s in sec_names if s not in mp_secs]
        sig_df = pd.DataFrame([{"Section": s,
                                "Acknowledged by": pp_cfg["section_signers"].get(s, {}).get("acknowledged", ""),
                                "Approved by": pp_cfg["section_signers"].get(s, {}).get("approved", "")}
                               for s in sec_names])
        sig_df = st.data_editor(sig_df, hide_index=True, use_container_width=True, num_rows="dynamic",
                                key="pp_sig_editor", disabled=False)
        pp_cfg["section_signers"] = {
            str(r["Section"]).strip(): {"acknowledged": str(r["Acknowledged by"] or "").strip(),
                                        "approved": str(r["Approved by"] or "").strip()}
            for _, r in sig_df.iterrows() if str(r["Section"] or "").strip() and str(r["Section"]) != "nan"}
        if up is not None:
            no_appr = [s for s in mp_secs if not pp_cfg["section_signers"].get(s, {}).get("approved")]
            if no_appr: st.warning(f"No approver set for: {', '.join(no_appr)}")

    if st.button("💾 Save header & signatures as default", key="pp_save_cfg"):
        pp_save_config(pp_cfg); st.success("✅ Saved — these will be used next time.")

    if not pp_file:
        st.info("Upload the workbook to get started.")
    elif up is not None:
        try:
            for w in pp_warn: st.warning(f"⚠️ {w}")
            cfg_run = {**pp_cfg, "reporting_date": pp_rep_date.strip() or None,
                       "period_text": pp_period_ov.strip() or None}
            out_bytes, sections, period, pp_copied, pp_missing = pp_generate(pp_bytes, up, cfg_run)
            st.success(f"✅ Report ready — MPP, Cover HK, Rekap Hasil Kerja, Rekap Banding + "
                       f"source sheets: {', '.join(pp_copied)}")
            if pp_missing:
                st.info(f"ℹ️ Not found in the uploaded file, so not copied: {', '.join(pp_missing)}")

            # ── Summary ────────────────────────────────────────────────────
            mp = up[up["_code"] == pp_cfg["manpower_code"].lower()]
            mp_total = float(mp["Total"].sum())
            pph = mp_total * pp_cfg["pph_rate"]
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Upload rows", f"{len(up):,}")
            m2.metric("Sections", len(sections))
            m3.metric("Work Value (IDR)", fmt_idr(round(mp_total)))
            m4.metric("Payment to Contractor", fmt_idr(round(mp_total - pph)))
            st.caption(f"Work period: **{period or '—'}**")

            with st.expander("👁️ Preview — Manpower by section", expanded=True):
                pcol = f"PPh {pp_cfg['pph_rate']*100:g}%"
                prev = (mp.groupby("Section", sort=False)
                          .agg(**{"Total MD": ("HK", "sum"), "Work Value (IDR)": ("Total", "sum")})
                          .reset_index())
                prev[pcol] = prev["Work Value (IDR)"] * pp_cfg["pph_rate"]
                prev["Payment (IDR)"] = prev["Work Value (IDR)"] - prev[pcol]
                st.dataframe(prev.style.format({"Total MD": "{:,.2f}", "Work Value (IDR)": "{:,.0f}",
                                                pcol: "{:,.0f}", "Payment (IDR)": "{:,.0f}"}),
                             use_container_width=True, hide_index=True)

            other = up[up["_code"] != pp_cfg["manpower_code"].lower()]
            if not other.empty:
                with st.expander("Overtime / Transport Deduction rows", expanded=False):
                    st.dataframe(other.groupby(["Code", "Section"], sort=False)
                                      .agg(**{"Total MD": ("HK", "sum"), "Total (IDR)": ("Total", "sum")})
                                      .reset_index(),
                                 use_container_width=True, hide_index=True)

            out_name = f"{os.path.splitext(pp_file.name)[0]}_Report.xlsx"
            st.download_button(
                f"⬇️ Download {out_name}", data=out_bytes, file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, type="primary",
            )
        except Exception as e:
            st.error(f"❌ Could not build the report: {e}")
