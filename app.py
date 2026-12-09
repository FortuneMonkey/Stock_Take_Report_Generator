"""APRIL R&D Admin Automation — entry point.

Run:  streamlit run app.py

Layout
    app.py                      page config, theme, sidebar navigation, routing
    ui/theme.py                 liquid-glass styling + layout helpers
    modules/common.py           shared helpers (number formatting, settings paths)
    modules/stock_take.py       Stock Take Report
    modules/stock_updater.py    Stock Report Updater
    modules/petty_cash.py       Petty Cash
    modules/tif_converter.py    TIF Converter
    modules/progress_payment.py Progress Payment
"""
import os
import sys

import streamlit as st

# make `ui` and `modules` importable however Streamlit is launched
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

st.set_page_config(page_title="APRIL R&D Admin Automation", page_icon="📦", layout="wide")

from ui.theme import apply_theme                      # noqa: E402
from modules import (stock_take, stock_updater, petty_cash,   # noqa: E402
                     tif_converter, progress_payment)

# key → (icon, label, module)
PAGES = {
    "stock_take":       ("📋", "Stock Take Report",    stock_take),
    "stock_updater":    ("📊", "Stock Report Updater", stock_updater),
    "petty_cash":       ("💰", "Petty Cash",           petty_cash),
    "tif_converter":    ("🖼️", "TIF Converter",        tif_converter),
    "progress_payment": ("💵", "Progress Payment",     progress_payment),
}


def sidebar():
    if st.session_state.get("page") not in PAGES:
        st.session_state.page = "stock_take"
    with st.sidebar:
        st.markdown(
            "<div class='brand'><div class='brand-mark'>📦</div>"
            "<div class='brand-name'>APRIL Fiber R&amp;D</div>"
            "<div class='brand-sub'>Admin Automation</div></div>"
            "<div class='nav-label'>Tools</div>",
            unsafe_allow_html=True,
        )
        for key, (icon, label, _) in PAGES.items():
            active = st.session_state.page == key
            if st.button(f"{icon}  {label}", key=f"nav_{key}", use_container_width=True,
                         type="primary" if active else "secondary"):
                if not active:
                    st.session_state.page = key
                    st.rerun()
        st.markdown("<div class='sidebar-foot'>Files are processed in memory and not stored.</div>",
                    unsafe_allow_html=True)


apply_theme()
sidebar()
PAGES[st.session_state.page][2].render()
