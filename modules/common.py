"""Small helpers shared by several modules."""
import os

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def data_path(name):
    """Settings files live next to app.py, whatever folder Streamlit is started from."""
    return os.path.join(APP_DIR, name)


def fmt_idr(val):
    """12345678 -> '12.345.678' (Indonesian thousands); 0/invalid -> '-'."""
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
