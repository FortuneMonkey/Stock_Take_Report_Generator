"""Liquid-glass theme and small layout helpers shared by every page."""
import html
import streamlit as st

ACCENT = "#2E6FD8"
ACCENT_DARK = "#1F4E79"

_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

:root{
  --glass-bg: rgba(255,255,255,.52);
  --glass-bg-strong: rgba(255,255,255,.70);
  --glass-border: rgba(255,255,255,.75);
  --glass-edge: rgba(31,78,121,.10);
  --glass-shadow: 0 10px 40px rgba(31,78,121,.10), 0 2px 8px rgba(31,78,121,.06);
  --glass-hi: inset 0 1px 0 rgba(255,255,255,.95), inset 0 -1px 0 rgba(255,255,255,.25);
  --blur: blur(22px) saturate(170%);
  --ink: #14243a; --ink-soft: #52627a;
  --accent: __ACCENT__; --accent-dark: __ACCENT_DARK__;
  --radius: 20px;
}

/* ── canvas: soft colour mesh behind the glass ─────────────────────── */
html, body, [data-testid="stApp"]{ font-family: 'Inter', system-ui, -apple-system, 'Segoe UI', sans-serif; color: var(--ink); }
[data-testid="stApp"]{
  background:
    radial-gradient(1100px 650px at 8% -5%,  rgba(120,170,255,.55), transparent 60%),
    radial-gradient(900px 600px at 105% 10%, rgba(150,225,215,.50), transparent 60%),
    radial-gradient(900px 700px at 60% 115%, rgba(196,170,255,.45), transparent 60%),
    linear-gradient(160deg, #eef3fb 0%, #f6f8fc 45%, #eef1f8 100%);
  background-attachment: fixed;
}
[data-testid="stHeader"]{ background: transparent; }
[data-testid="stDecoration"]{ display:none; }
[data-testid="stMainBlockContainer"]{ padding-top: 2.2rem; padding-bottom: 3rem; max-width: 1180px; }

/* ── glass surfaces ───────────────────────────────────────────────── */
[data-testid="stSidebar"] > div:first-child,
[class*="st-key-glass-card"],
[data-testid="stExpander"] details,
[data-testid="stMetric"],
.glass{
  background: var(--glass-bg) !important;
  backdrop-filter: var(--blur); -webkit-backdrop-filter: var(--blur);
  border: 1px solid var(--glass-border) !important;
  box-shadow: var(--glass-shadow), var(--glass-hi);
  border-radius: var(--radius) !important;
}
[data-testid="stSidebar"]{ background: transparent !important; border-right: none !important; }
[data-testid="stSidebar"] > div:first-child{
  margin: 12px; height: calc(100% - 24px); border-radius: 26px !important;
  background: rgba(255,255,255,.42) !important;
}
[class*="st-key-glass-card"]{ padding: 1.15rem 1.25rem 1.25rem !important; }
[data-testid="stExpander"] details{ overflow: hidden; }
[data-testid="stExpander"] summary{ font-weight: 600; color: var(--ink); }
[data-testid="stExpander"] summary:hover{ color: var(--accent); }
[data-testid="stMetric"]{ padding: 14px 18px; }
[data-testid="stMetricLabel"] p{ color: var(--ink-soft) !important; font-weight: 600; font-size: .78rem; letter-spacing:.04em; text-transform: uppercase; }
[data-testid="stMetricValue"]{ font-weight: 700; color: var(--ink); font-size: 1.55rem !important; }
[data-testid="stMetricValue"] > div{ overflow: visible !important; text-overflow: clip !important; }

/* ── typography ───────────────────────────────────────────────────── */
h1, h2, h3, h4, h5 { color: var(--ink); letter-spacing: -.01em; }
.stMarkdown p, .stCaption, label { color: var(--ink); }
[data-testid="stCaptionContainer"]{ color: var(--ink-soft); }
hr{ border-color: rgba(31,78,121,.10) !important; }

/* ── page hero ────────────────────────────────────────────────────── */
.hero{ display:flex; align-items:center; gap:18px; padding: 22px 26px; margin-bottom: 18px; }
.hero-icon{
  width:56px; height:56px; flex:0 0 56px; border-radius:18px; display:grid; place-items:center; font-size:28px;
  background: linear-gradient(145deg, rgba(255,255,255,.95), rgba(255,255,255,.45));
  border:1px solid rgba(255,255,255,.9); box-shadow: 0 6px 18px rgba(46,111,216,.18), inset 0 1px 0 #fff;
}
.hero h1{ font-size:1.65rem; font-weight:800; margin:0; padding:0; line-height:1.2; }
.hero p{ margin:.25rem 0 0; color: var(--ink-soft); font-size:.95rem; }
.section-title{ font-weight:700; font-size:.82rem; letter-spacing:.06em; text-transform:uppercase;
  color: var(--ink-soft); margin: .4rem 0 .6rem; }

/* ── sidebar brand + nav ──────────────────────────────────────────── */
.brand{ text-align:center; padding: 1.1rem 0 .4rem; }
.brand-mark{ width:58px; height:58px; margin:0 auto 10px; border-radius:20px; display:grid; place-items:center; font-size:30px;
  background: linear-gradient(145deg, rgba(255,255,255,.95), rgba(255,255,255,.4));
  border:1px solid rgba(255,255,255,.9); box-shadow: 0 8px 22px rgba(46,111,216,.20), inset 0 1px 0 #fff; }
.brand-name{ font-weight:800; color: var(--accent-dark); font-size:1rem; }
.brand-sub{ font-size:.68rem; color:#7a8699; letter-spacing:.12em; text-transform:uppercase; margin-top:2px; }
.nav-label{ font-size:.68rem; color:#8a95a8; letter-spacing:.12em; text-transform:uppercase; margin:.6rem .4rem .3rem; font-weight:700; }
[data-testid="stSidebar"] .stButton > button[kind]{
  justify-content:flex-start !important; text-align:left !important; width:100%;
  border-radius: 14px !important; border: 1px solid transparent !important;
  padding: .6rem .9rem !important; font-weight: 500 !important; font-size:.92rem !important;
  background: transparent !important; color: #3d4b60 !important; box-shadow:none !important;
  transition: background .2s, border-color .2s, transform .15s;
}
[data-testid="stSidebar"] .stButton > button[kind]:hover{ background: rgba(255,255,255,.55) !important; border-color: rgba(255,255,255,.8) !important; }
[data-testid="stSidebar"] .stButton > button[kind="primary"]{
  background: linear-gradient(145deg, rgba(255,255,255,.92), rgba(255,255,255,.62)) !important;
  border-color: rgba(255,255,255,.95) !important; color: var(--accent-dark) !important; font-weight: 700 !important;
  box-shadow: 0 6px 18px rgba(46,111,216,.16), inset 0 1px 0 #fff !important;
}
[data-testid="stSidebar"] .stButton > button > div{ justify-content:flex-start !important; width:100%; }
[data-testid="stSidebar"] .stButton > button[kind="secondary"]{ background: transparent !important; background-color: transparent !important; }
[data-testid="stSidebarResizeHandle"], [data-testid="stSidebarResizeHandle"] *{ background: transparent !important; border-color: transparent !important; }
.sidebar-foot{ font-size:.72rem; color:#8a95a8; text-align:center; margin-top:1.2rem; }

/* ── buttons ──────────────────────────────────────────────────────── */
.stButton > button, .stDownloadButton > button{
  border-radius: 14px !important; font-weight: 600 !important; padding: .55rem 1.1rem !important;
  transition: transform .15s, box-shadow .2s, background .2s !important;
}
.stButton > button[kind="secondary"], .stDownloadButton > button[kind="secondary"]{
  background: rgba(255,255,255,.6) !important; border: 1px solid rgba(255,255,255,.9) !important;
  backdrop-filter: blur(10px); color: var(--ink) !important; box-shadow: 0 2px 8px rgba(31,78,121,.08), inset 0 1px 0 #fff;
}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"]{
  background: linear-gradient(180deg, #4b8cf0 0%, var(--accent) 100%) !important;
  border: 1px solid rgba(255,255,255,.35) !important; color:#fff !important;
  box-shadow: 0 8px 22px rgba(46,111,216,.32), inset 0 1px 0 rgba(255,255,255,.45) !important;
}
.stButton > button:hover, .stDownloadButton > button:hover{ transform: translateY(-1px); }
.stButton > button:disabled{ opacity:.55; transform:none; }

/* ── inputs ───────────────────────────────────────────────────────── */
[data-baseweb="input"], [data-baseweb="textarea"], [data-baseweb="select"] > div, [data-testid="stNumberInputContainer"]{
  background: rgba(255,255,255,.62) !important; border-radius: 12px !important;
  border: 1px solid rgba(31,78,121,.12) !important;
}
[data-baseweb="input"] input, [data-baseweb="textarea"] textarea{ background: transparent !important; }
[data-baseweb="input"]:focus-within, [data-baseweb="textarea"]:focus-within{
  border-color: var(--accent) !important; box-shadow: 0 0 0 3px rgba(46,111,216,.15) !important; }

/* file uploader */
[data-testid="stFileUploaderDropzone"]{
  background: rgba(255,255,255,.45) !important; border: 1.5px dashed rgba(46,111,216,.35) !important;
  border-radius: 16px !important; transition: background .2s, border-color .2s;
}
[data-testid="stFileUploaderDropzone"]:hover{ background: rgba(255,255,255,.7) !important; border-color: var(--accent) !important; }

/* tabs → glass segmented control */
[data-testid="stTabs"] [role="tablist"]{
  gap: 4px; padding: 5px; border-radius: 16px; width: fit-content;
  background: rgba(255,255,255,.5); border:1px solid rgba(255,255,255,.85);
  box-shadow: inset 0 1px 0 #fff, 0 4px 14px rgba(31,78,121,.06); backdrop-filter: var(--blur);
}
[data-testid="stTabs"] [role="tab"]{ border-radius: 12px; padding: .45rem 1rem; font-weight: 600; font-size:.88rem; color: var(--ink-soft); }
[data-testid="stTabs"] [role="tab"][aria-selected="true"]{
  background: rgba(255,255,255,.95); color: var(--accent-dark);
  box-shadow: 0 3px 10px rgba(31,78,121,.12), inset 0 1px 0 #fff;
}
[data-testid="stTabs"] [data-baseweb="tab-highlight"], [data-testid="stTabs"] [data-baseweb="tab-border"]{ display:none; }

/* alerts, tables, progress */
[data-testid="stAlert"] > div, [data-testid="stAlertContainer"]{
  border-radius: 14px !important; backdrop-filter: blur(12px);
  border: 1px solid rgba(255,255,255,.7) !important; box-shadow: inset 0 1px 0 rgba(255,255,255,.7);
}
[data-testid="stDataFrame"], [data-testid="stDataEditor"]{
  border-radius: 14px; overflow: hidden; border: 1px solid rgba(255,255,255,.85);
  box-shadow: 0 4px 14px rgba(31,78,121,.06);
}
[data-testid="stProgress"] > div > div > div > div{ background: linear-gradient(90deg,#6aa6ff,var(--accent)) !important; }

/* status pills used in lists */
.pill{ display:inline-block; padding:2px 10px; border-radius:999px; font-size:.75rem; font-weight:700; }
.pill.ok{ background: rgba(25,135,84,.12); color:#157347; border:1px solid rgba(25,135,84,.25); }
.pill.miss{ background: rgba(220,53,69,.10); color:#b02a37; border:1px solid rgba(220,53,69,.22); }
.row-item{ display:flex; align-items:center; gap:12px; padding:10px 14px; border-radius:14px; margin-bottom:6px;
  background: rgba(255,255,255,.45); border:1px solid rgba(255,255,255,.8); }
.row-item .name{ font-weight:600; min-width: 220px; }
.row-item .meta{ color: var(--ink-soft); font-size:.86rem; }
</style>
""".replace("__ACCENT__", ACCENT).replace("__ACCENT_DARK__", ACCENT_DARK)


def apply_theme():
    st.markdown(_CSS, unsafe_allow_html=True)


def page_header(icon: str, title: str, subtitle: str = ""):
    """Glass hero at the top of each page."""
    sub = f"<p>{html.escape(subtitle)}</p>" if subtitle else ""
    st.markdown(
        f"<div class='glass hero'><div class='hero-icon'>{icon}</div>"
        f"<div><h1>{html.escape(title)}</h1>{sub}</div></div>",
        unsafe_allow_html=True,
    )


def section(title: str):
    """Small uppercase label above a group of controls."""
    st.markdown(f"<div class='section-title'>{html.escape(title)}</div>", unsafe_allow_html=True)


def status_row(name: str, ok: bool, meta: str):
    """One line of a 'file loaded?' checklist."""
    pill = "<span class='pill ok'>Loaded</span>" if ok else "<span class='pill miss'>Missing</span>"
    st.markdown(
        f"<div class='row-item'><span class='name'>{html.escape(name)}</span>{pill}"
        f"<span class='meta'>{meta}</span></div>",
        unsafe_allow_html=True,
    )


def card(name: str):
    """Glass card container. `name` must be unique on the page; the theme styles it via its key class."""
    return st.container(border=True, key=f"glass-card-{name}")
