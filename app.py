"""
================================================================================
TRACKON COMMAND CENTER — ARCHITECTURE & DECISION-FIRST DIRECTIVE
================================================================================
Mandatory rules for every AI assistant and developer maintaining this codebase:

1. DECISION-FIRST, ZERO-CONFUSION DESIGN:
   - Every module, table, and Excel export must drive immediate operational
     decisions and escalations (worst-first sorting, clear Red/Amber/Green
     status, and plain-English written escalation remarks).
   - Never dump raw unprioritized tables when a crisp Branch / RO / Zone /
     Vendor action statement answers the question in 2 seconds.

2. LEAN, DYNAMIC & ZERO CODE BLOAT:
   - Do NOT duplicate helper functions, filter bars, or legacy views.
   - Delete dead/superseded functions whenever replacing a feature so file
     size stays lean and maintainable.
   - All filters, call lookups, summaries, and raw inspectors must cascade
     dynamically from the active dataset.

3. SUB-SECOND SPEED & ON-DEMAND EXPORTS:
   - Never generate Excel workbooks during normal page reruns; always build
     Excel bytes on-demand behind an explicit "Prepare" button.
   - Cache workbook sheets (disk pickle + session RAM) and JSON configs
     (mtime memory cache) so module switching stays instant (<0.3s).

4. STRICT DATA SEPARATION & FREE-FOREVER STACK:
   - Keep `All Trips & Additional/Manual Audit` strictly separate from
     Operations SLA, Vendor Performance SLA, Overall Issues, and Communication Hub.
   - Exclude NON SCHEDULED (Manual) trips from Operations & Vendor SLA.
   - 100% free-forever stack: Streamlit Community Cloud + GitHub Releases
     7-day cloud persistence + local .zip backup + open-source Python only.
================================================================================
"""
import streamlit as st
from duckdb_engine import save_sheets_to_parquet, load_sheets_from_parquet
import pandas as pd
import numpy as np
import datetime
import urllib.parse
import os
import warnings
import json
import gc
import hashlib
import hmac
import base64
import tempfile
import logging
import io
import re
import html as html_module
import textwrap
import inspect
import zipfile
import pickle
import threading
import time
import ssl
import smtplib
import imaplib
from email.message import EmailMessage
import xml.etree.ElementTree as ET

# Disable SettingWithCopyWarning for Pandas
warnings.filterwarnings('ignore')
pd.options.mode.chained_assignment = None

# ==========================================
# 1. PAGE SETUP (Trackon Executive Dashboard)
# ==========================================
st.set_page_config(
    page_title="Trackon Command Center",
    page_icon="🚀",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Global Center + Middle Alignment for all Streamlit DataFrames & Data Editors
_COL_CFG_HAS_ALIGNMENT = False
try:
    _COL_CFG_HAS_ALIGNMENT = "alignment" in inspect.signature(st.column_config.Column).parameters
except Exception:
    _COL_CFG_HAS_ALIGNMENT = False

def _apply_center_col_config(data_obj, existing_cfg=None):
    if not _COL_CFG_HAS_ALIGNMENT:
        return existing_cfg
    cols = []
    try:
        if hasattr(data_obj, "data") and hasattr(data_obj.data, "columns"):
            cols = list(data_obj.data.columns)
        elif hasattr(data_obj, "columns"):
            cols = list(data_obj.columns)
    except Exception:
        return existing_cfg
    cfg = dict(existing_cfg) if isinstance(existing_cfg, dict) else {}
    for c in cols:
        c_str = str(c)
        if c_str == "Select 👁️":
            continue
        if c in cfg and isinstance(cfg[c], dict):
            item = dict(cfg[c])
            item.setdefault("alignment", "center")
            cfg[c] = item
        elif c not in cfg:
            cfg[c] = st.column_config.Column(alignment="center")
    return cfg

def _extract_raw_df_from_obj(data_obj):
    try:
        if isinstance(data_obj, pd.DataFrame):
            return data_obj
        if hasattr(data_obj, "data") and isinstance(data_obj.data, pd.DataFrame):
            return data_obj.data
    except Exception:
        pass
    return None

def _build_quick_styled_xlsx_bytes(df_in, sheet_name="Data"):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        if "write_styled_sheet_to_excel" in globals():
            write_styled_sheet_to_excel(writer, df_in, sheet_name[:31], sheet_type="generic", preserve_order=True)
        else:
            df_in.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return buf.getvalue()

st.session_state["_tbl_bar_seq"] = 0

if not getattr(st, "_trackon_center_wrapped", False):
    _orig_st_dataframe = st.dataframe
    _orig_st_data_editor = st.data_editor

    def _centered_st_dataframe(data=None, *args, **kwargs):
        raw_df = _extract_raw_df_from_obj(data)
        seq = int(st.session_state.get("_tbl_bar_seq", 0)) + 1
        st.session_state["_tbl_bar_seq"] = seq
        t_key = str(kwargs.get("key") or f"tbl_{seq}")

        # Apply any saved user edits (bulk or single-cell) to this table
        edits_store = st.session_state.setdefault("_trackon_table_edits", {})
        active_df = edits_store.get(t_key, raw_df)
        is_edited = t_key in edits_store and isinstance(active_df, pd.DataFrame)

        # Render compact top action bar (Formatted XLSX Export + Bulk/Single-Cell Correction)
        if isinstance(active_df, pd.DataFrame) and len(active_df) > 0 and len(active_df.columns) >= 2:
            bar_c1, bar_c2, bar_c3 = st.columns([5.5, 1.4, 1.5])
            with bar_c1:
                if is_edited:
                    st.caption(f"✏️ **Edited View Active** ({len(active_df):,} rows) · Click *Edit / Bulk* to reset or download.")
            with bar_c2:
                if hasattr(st, "popover"):
                    with st.popover("📥 Excel (.xlsx)", use_container_width=True):
                        if st.button("⚡ Generate Formatted .xlsx", key=f"_gen_xl_{t_key}_{seq}", use_container_width=True):
                            st.session_state[f"_xl_bytes_{t_key}"] = _build_quick_styled_xlsx_bytes(active_df, "Trackon_Table")
                        if st.session_state.get(f"_xl_bytes_{t_key}"):
                            st.download_button(
                                "⬇️ Download .xlsx",
                                data=st.session_state[f"_xl_bytes_{t_key}"],
                                file_name=f"Trackon_{re.sub(r'[^A-Za-z0-9_]+', '_', t_key)}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"_dl_xl_{t_key}_{seq}",
                                use_container_width=True,
                                type="primary"
                            )
            with bar_c3:
                if hasattr(st, "popover"):
                    with st.popover("✏️ Edit / Bulk", use_container_width=True):
                        st.markdown("**⚡ Bulk Correction**")
                        b_col = st.selectbox("Column", list(active_df.columns), key=f"_bc_{t_key}_{seq}")
                        b_find = st.text_input("Find Value (blank = ALL rows)", key=f"_bf_{t_key}_{seq}")
                        b_repl = st.text_input("New Value", key=f"_br_{t_key}_{seq}")
                        bc1, bc2 = st.columns(2)
                        if bc1.button("✅ Apply Bulk", key=f"_ba_{t_key}_{seq}", type="primary", use_container_width=True):
                            df_mod = active_df.copy()
                            if b_find.strip() == "":
                                df_mod[b_col] = b_repl
                            else:
                                mask = df_mod[b_col].astype(str).str.strip().str.casefold() == b_find.strip().casefold()
                                df_mod.loc[mask, b_col] = b_repl
                            edits_store[t_key] = df_mod
                            st.session_state.pop(f"_xl_bytes_{t_key}", None)
                            st.rerun()
                        if bc2.button("↺ Reset", key=f"_brst_{t_key}_{seq}", use_container_width=True):
                            edits_store.pop(t_key, None)
                            st.session_state.pop(f"_xl_bytes_{t_key}", None)
                            st.rerun()
                        st.markdown("---")
                        st.markdown("**📝 Single-Cell Live Editor**")
                        edited_live = _orig_st_data_editor(
                            active_df.head(300),
                            use_container_width=True,
                            height=300,
                            key=f"_ed_{t_key}_{seq}"
                        )
                        if st.button("💾 Save Cell Edits", key=f"_bsv_{t_key}_{seq}", use_container_width=True):
                            df_mod = active_df.copy()
                            df_mod.iloc[:len(edited_live)] = edited_live.values
                            edits_store[t_key] = df_mod
                            st.session_state.pop(f"_xl_bytes_{t_key}", None)
                            st.rerun()

        # Make tables big and spacious across the screen
        if isinstance(active_df, pd.DataFrame) and len(active_df) > 0:
            auto_h = min(680, max(260, (len(active_df) + 1) * 38 + 26))
            if "height" not in kwargs or (isinstance(kwargs.get("height"), int) and kwargs["height"] < 460):
                kwargs["height"] = max(auto_h, kwargs.get("height") or 0)

        render_obj = active_df if is_edited else data
        if _COL_CFG_HAS_ALIGNMENT and render_obj is not None:
            orig_cc = kwargs.get("column_config")
            try:
                kwargs["column_config"] = _apply_center_col_config(render_obj, orig_cc)
                return _orig_st_dataframe(render_obj, *args, **kwargs)
            except TypeError:
                if orig_cc is None:
                    kwargs.pop("column_config", None)
                else:
                    kwargs["column_config"] = orig_cc
        return _orig_st_dataframe(render_obj, *args, **kwargs)

    def _centered_st_data_editor(data, *args, **kwargs):
        if _COL_CFG_HAS_ALIGNMENT and data is not None:
            orig_cc = kwargs.get("column_config")
            try:
                kwargs["column_config"] = _apply_center_col_config(data, orig_cc)
                return _orig_st_data_editor(data, *args, **kwargs)
            except TypeError:
                if orig_cc is None:
                    kwargs.pop("column_config", None)
                else:
                    kwargs["column_config"] = orig_cc
        return _orig_st_data_editor(data, *args, **kwargs)

    st.dataframe = _centered_st_dataframe
    st.data_editor = _centered_st_data_editor
    st._trackon_center_wrapped = True


THEME_OPTIONS = {
    "🌌 Aurora Night": {
        "navy950": "#07111f", "navy900": "#0b1728", "navy800": "#10233a",
        "glow1": "rgba(37, 99, 235, .18)", "glow2": "rgba(20, 184, 166, .13)",
        "accent": "#55d6d2", "blue": "#60a5fa", "card1": "#182d46", "card2": "#0c1c2f",
        "sidebar1": "#0c1a2c", "sidebar2": "#081321", "line": "rgba(148, 163, 184, .20)",
        "text": "#e8f0fb", "muted": "#9fb1c8", "button1": "#1e4069", "button2": "#123348"
    },
    "🌊 Ocean Glass": {
        "navy950": "#061521", "navy900": "#082333", "navy800": "#0c3444",
        "glow1": "rgba(14, 165, 233, .20)", "glow2": "rgba(45, 212, 191, .14)",
        "accent": "#67e8f9", "blue": "#38bdf8", "card1": "#12384a", "card2": "#0b2536",
        "sidebar1": "#0a2635", "sidebar2": "#061923", "line": "rgba(103, 232, 249, .20)",
        "text": "#e8fbff", "muted": "#a4c9d5", "button1": "#155e75", "button2": "#164e63"
    },
    "🌿 Emerald Executive": {
        "navy950": "#081711", "navy900": "#0d2118", "navy800": "#143226",
        "glow1": "rgba(34, 197, 94, .16)", "glow2": "rgba(20, 184, 166, .12)",
        "accent": "#86efac", "blue": "#6ee7b7", "card1": "#1a3a2a", "card2": "#10271d",
        "sidebar1": "#10261a", "sidebar2": "#09170f", "line": "rgba(134, 239, 172, .19)",
        "text": "#effcf3", "muted": "#b1cdb9", "button1": "#166534", "button2": "#14532d"
    },
    "🤍 Bright Executive": {
        "navy950": "#f4f7fb", "navy900": "#ffffff", "navy800": "#eaf1f8",
        "glow1": "rgba(59, 130, 246, .10)", "glow2": "rgba(20, 184, 166, .08)",
        "accent": "#087e8b", "blue": "#2563eb", "card1": "#ffffff", "card2": "#f1f6fc",
        "sidebar1": "#edf4fb", "sidebar2": "#e5eef8", "line": "rgba(51, 65, 85, .18)",
        "text": "#172033", "muted": "#526176", "button1": "#dceafe", "button2": "#d8f3ee"
    },
    "📊 Power BI Pro": {
        "navy950": "#f3f6fb", "navy900": "#ffffff", "navy800": "#edf2f8",
        "glow1": "rgba(17, 141, 255, .11)", "glow2": "rgba(242, 200, 17, .12)",
        "accent": "#8a6d00", "blue": "#0f6cbd", "card1": "#ffffff", "card2": "#edf2f8",
        "sidebar1": "#ffffff", "sidebar2": "#f6f8fc", "line": "rgba(23, 43, 77, .14)",
        "text": "#172b4d", "muted": "#5f6f86", "button1": "#e8f0fb", "button2": "#dce9f8"
    },
    "🧊 Arctic Blue": {
        "navy950": "#eef6fb", "navy900": "#ffffff", "navy800": "#e4f0f7",
        "glow1": "rgba(14, 165, 233, .12)", "glow2": "rgba(6, 182, 212, .08)",
        "accent": "#0e7490", "blue": "#0369a1", "card1": "#ffffff", "card2": "#e4f0f7",
        "sidebar1": "#f9fcff", "sidebar2": "#edf5fa", "line": "rgba(18, 48, 71, .15)",
        "text": "#123047", "muted": "#536d80", "button1": "#dceef8", "button2": "#d8eafa"
    },
    "🌅 Sandstone Luxe": {
        "navy950": "#f7f3ed", "navy900": "#fffdf9", "navy800": "#f1e9dd",
        "glow1": "rgba(217, 119, 6, .10)", "glow2": "rgba(180, 83, 9, .07)",
        "accent": "#9a5b13", "blue": "#8b4513", "card1": "#fffdf9", "card2": "#f1e9dd",
        "sidebar1": "#fffdf9", "sidebar2": "#f7f1e8", "line": "rgba(48, 40, 31, .15)",
        "text": "#30281f", "muted": "#6e6255", "button1": "#f3e7d5", "button2": "#eee0cb"
    },
    "🌑 Midnight Graphite": {
        "navy950": "#101319", "navy900": "#191e27", "navy800": "#222a35",
        "glow1": "rgba(59, 130, 246, .14)", "glow2": "rgba(251, 191, 36, .09)",
        "accent": "#fbbf24", "blue": "#60a5fa", "card1": "#191e27", "card2": "#222a35",
        "sidebar1": "#171b22", "sidebar2": "#101319", "line": "rgba(203, 213, 225, .17)",
        "text": "#f4f6fa", "muted": "#a7b0bf", "button1": "#303a49", "button2": "#263342"
    },
    "🟣 Amethyst Studio": {
        "navy950": "#120f1d", "navy900": "#1b1730", "navy800": "#28213e",
        "glow1": "rgba(139, 92, 246, .18)", "glow2": "rgba(217, 70, 239, .10)",
        "accent": "#c4b5fd", "blue": "#a78bfa", "card1": "#1b1730", "card2": "#28213e",
        "sidebar1": "#191429", "sidebar2": "#100d19", "line": "rgba(196, 181, 253, .19)",
        "text": "#f5f1ff", "muted": "#b8aecf", "button1": "#47336f", "button2": "#342650"
    },
    "🍷 Burgundy Executive": {
        "navy950": "#1a0f16", "navy900": "#26151f", "navy800": "#36202d",
        "glow1": "rgba(244, 63, 94, .15)", "glow2": "rgba(192, 38, 101, .10)",
        "accent": "#fda4af", "blue": "#fb7185", "card1": "#26151f", "card2": "#36202d",
        "sidebar1": "#21111b", "sidebar2": "#160b12", "line": "rgba(253, 164, 175, .19)",
        "text": "#fff1f3", "muted": "#d3adb8", "button1": "#623143", "button2": "#472332"
    }
}
_theme_names = list(THEME_OPTIONS)
_default_theme = _theme_names.index("📊 Power BI Pro")
selected_theme_name = st.sidebar.selectbox(
    "🎨 Dashboard theme", _theme_names, index=_default_theme, key="app_visual_theme"
)
selected_theme = THEME_OPTIONS[selected_theme_name]
THEME_LIGHT_NAMES = {"🤍 Bright Executive", "📊 Power BI Pro", "🧊 Arctic Blue", "🌅 Sandstone Luxe"}
THEME_IS_LIGHT = selected_theme_name in THEME_LIGHT_NAMES
theme_primary_text = "#ffffff" if THEME_IS_LIGHT else selected_theme["navy950"]
if THEME_IS_LIGHT:
    THEME_STATUS_PALETTE = {
        'green': ('#dcfce7', '#166534'), 'red': ('#fee2e2', '#991b1b'),
        'soft_red': ('#fff1f2', '#9f1239'), 'yellow': ('#fef3c7', '#92400e'),
        'purple': ('#f3e8ff', '#6b21a8'), 'muted': ('#f1f5f9', selected_theme['muted'])
    }
else:
    THEME_STATUS_PALETTE = {
        'green': ('rgba(34,197,94,.16)', '#86efac'), 'red': ('rgba(248,113,113,.20)', '#fecaca'),
        'soft_red': ('rgba(244,63,94,.16)', '#fda4af'), 'yellow': ('rgba(234,179,8,.17)', '#fde68a'),
        'purple': ('rgba(168,85,247,.18)', '#e9d5ff'), 'muted': ('rgba(148,163,184,.10)', selected_theme['muted'])
    }

# Custom CSS adapts to the selected theme.
theme_css = """
    <style>
    :root {
        --navy-950: __NAVY950__;
        --navy-900: __NAVY900__;
        --navy-800: __NAVY800__;
        --line: __LINE__;
        --cyan: __ACCENT__;
        --blue: __BLUE__;
        --text: __TEXT__;
        --muted: __MUTED__;
        --card-1: __CARD1__;
        --card-2: __CARD2__;
        --sidebar-1: __SIDEBAR1__;
        --sidebar-2: __SIDEBAR2__;
        --button-1: __BUTTON1__;
        --button-2: __BUTTON2__;
    }
    .stApp {
        background:
            radial-gradient(ellipse at 8% 0%, __GLOW1__, transparent 34%),
            radial-gradient(ellipse at 92% 8%, __GLOW2__, transparent 30%),
            linear-gradient(145deg, var(--navy-950) 0%, var(--navy-900) 52%, var(--navy-800) 100%);
        color: var(--text);
    }
    [data-testid="stHeader"] { background: rgba(7, 17, 31, .78); }
    [data-testid="stAppViewContainer"] { background: transparent; }
    [data-testid="stMainBlockContainer"], .block-container {
        padding-top: 2.1rem;
        padding-bottom: 3rem;
        max-width: 100% !important; padding-left: 1rem !important; padding-right: 1rem !important;
    }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, var(--sidebar-1) 0%, var(--sidebar-2) 100%);
        border-right: 1px solid var(--line);
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color: #c1d0e2; }
    h1, h2, h3, h4 {
        color: #f5f9ff !important;
        letter-spacing: -.025em;
        font-weight: 740 !important;
    }
    h1 { font-size: clamp(2rem, 3vw, 2.8rem) !important; }
    h2 { margin-top: .4rem !important; }
    p, label, [data-testid="stCaptionContainer"] { color: #c2d1e3; }
    [data-testid="metric-container"] {
        background: linear-gradient(145deg, color-mix(in srgb, var(--card-1) 92%, transparent), color-mix(in srgb, var(--card-2) 94%, transparent));
        border: 1px solid color-mix(in srgb, var(--blue) 28%, transparent);
        border-radius: 16px;
        padding: 1.1rem 1.2rem;
        box-shadow: 0 14px 36px rgba(0, 0, 0, .20);
        transition: transform .18s ease, border-color .18s ease;
    }
    [data-testid="metric-container"]:hover {
        transform: translateY(-2px);
        border-color: color-mix(in srgb, var(--cyan) 56%, transparent);
    }
    [data-testid="stMetricLabel"] { color: #aabbd0 !important; }
    [data-testid="stMetricValue"] { color: #f4f8ff !important; }
    [data-testid="stDataFrame"], [data-testid="stDataEditor"] {
        border: 1px solid var(--line);
        border-radius: 14px;
        overflow: hidden;
        background: rgba(12, 26, 43, .72);
    }
    th { background-color: #153657 !important; color: #f7fbff !important; font-weight: 650 !important; }
    .stButton > button, .stDownloadButton > button {
        border: 1px solid color-mix(in srgb, var(--blue) 44%, transparent);
        border-radius: 10px;
        font-weight: 650;
        color: #edf6ff;
        background: linear-gradient(120deg, var(--button-1), var(--button-2));
        transition: transform .16s ease, box-shadow .16s ease, border-color .16s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        transform: translateY(-1px);
        border-color: color-mix(in srgb, var(--cyan) 78%, transparent);
        box-shadow: 0 8px 22px rgba(0, 0, 0, .22);
        color: white;
    }
    [data-baseweb="tab"] { color: #aebfd2; }
    [aria-selected="true"][data-baseweb="tab"] { color: #78e0da !important; }
    [data-testid="stAlert"] { border-radius: 12px; }
    [data-baseweb="select"] > div, [data-baseweb="input"] > div, [data-baseweb="textarea"] > div {
        background: color-mix(in srgb, var(--navy-800) 84%, transparent);
        border-color: var(--line);
        border-radius: 10px;
    }
    [data-testid="stRadio"] label, [data-testid="stSegmentedControl"] button { border-radius: 9px; }
    [data-testid="stRadio"] label:hover, [data-testid="stSegmentedControl"] button:hover { color: var(--cyan); }
    [data-testid="stSidebar"] [data-testid="stSelectbox"] label { color: var(--cyan) !important; font-weight: 700; }
    hr { border-color: rgba(148, 163, 184, .16); }
    .app-topline {
        display: flex; justify-content: space-between; align-items: center; gap: 1rem;
        margin: .25rem 0 1.2rem; padding: .95rem 1.15rem;
        border: 1px solid var(--line); border-radius: 16px;
        background: linear-gradient(110deg, var(--card-1), var(--card-2));
        box-shadow: 0 8px 24px rgba(15, 23, 42, .045);
    }
    .app-eyebrow, .section-kicker { color: var(--cyan); font-size: .72rem; font-weight: 800; letter-spacing: .12em; text-transform: uppercase; }
    .app-brandline { color: var(--text); font-size: 1.05rem; font-weight: 750; margin-top: .12rem; }
    .app-subline { color: var(--muted); font-size: .82rem; font-weight: 500; margin-left: .45rem; }
    .app-chip { border: 1px solid var(--line); border-radius: 999px; padding: .42rem .72rem; color: var(--muted); font-size: .76rem; font-weight: 650; white-space: nowrap; }
    .ops-overview-line { display:flex; justify-content:space-between; align-items:end; gap:1rem; margin:.15rem 0 .7rem; }
    .ops-overview-line h3 { margin:.2rem 0 0 !important; }
    .ops-data-chip { border:1px solid var(--line); border-radius:999px; padding:.45rem .8rem; color:var(--muted); font-size:.82rem; font-weight:650; white-space:nowrap; }
    .gauge-grid { display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:12px; margin:.6rem 0 1.1rem; }
    .gauge-card { min-width:0; text-align:center; background:linear-gradient(145deg,var(--card-1),var(--card-2)); border:1px solid var(--line); border-radius:15px; padding:1rem .55rem .8rem; box-shadow:0 8px 22px rgba(15,23,42,.05); }
    .gauge-label { min-height:2.35rem; color:var(--text); font-size:.82rem; font-weight:700; display:flex; justify-content:center; align-items:center; }
    .gauge-card svg { display:block; width:min(100%,170px); height:auto; margin:.2rem auto -.15rem; overflow:visible; }
    .gauge-caption { color:var(--muted); font-size:.72rem; font-weight:550; }
    .outcome-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(185px,1fr)); gap:10px; margin:.5rem 0 1rem; }
    .outcome-card { border:1px solid #e2e8f0; border-radius:13px; padding:.72rem .85rem; background:#fff; box-shadow:0 5px 16px rgba(15,23,42,.045); }
    .outcome-label { font-size:.76rem; font-weight:700; line-height:1.25; min-height:2.1em; }
    .outcome-value { font-size:1.25rem; font-weight:800; margin:.25rem 0 .1rem; }
    .outcome-share { font-size:.72rem; opacity:.82; }
    .outcome-green { background:#f0fdf4; border-color:#bbf7d0; color:#166534; }
    .outcome-soft-red { background:#fff1f2; border-color:#fecdd3; color:#9f1239; }
    .outcome-red { background:#fef2f2; border-color:#fecaca; color:#991b1b; }
    .outcome-yellow { background:#fffbeb; border-color:#fde68a; color:#92400e; }
    .outcome-purple { background:#faf5ff; border-color:#e9d5ff; color:#6b21a8; }
    .outcome-muted { background:#f8fafc; border-color:#e2e8f0; color:#475569; }
    [data-testid="stDataEditor"], [data-testid="stDataFrame"] {
        --gdg-bg-cell: #ffffff;
        --gdg-bg-cell-medium: #f8fafc;
        --gdg-bg-cell-medium-hover: #f1f5f9;
        --gdg-bg-cell-light: #ffffff;
        --gdg-bg-header: #eef3f9;
        --gdg-bg-header-hovered: #e4edf8;
        --gdg-bg-header-has-focus: #dbeafe;
        --gdg-bg-header-has-focus-hovered: #dbeafe;
        --gdg-text-dark: #1e293b;
        --gdg-text-medium: #334155;
        --gdg-text-light: #64748b;
        --gdg-text-header: #172033;
        --gdg-text-group-header: #334155;
        --gdg-border-color: #e2e8f0;
        --gdg-horizontal-border-color: #e2e8f0;
        --gdg-accent-color: #2563eb;
        --gdg-link-color: #0f766e;
        --gdg-font-family: Inter, ui-sans-serif, system-ui, sans-serif;
    }
    @media (max-width: 1100px) { .gauge-grid { grid-template-columns:repeat(3,minmax(0,1fr)); } }
    @media (max-width: 700px) {
        .gauge-grid { grid-template-columns:repeat(2,minmax(0,1fr)); }
        .app-topline, .ops-overview-line { align-items:flex-start; flex-direction:column; }
    }
    @media (max-width: 420px) { .gauge-grid { grid-template-columns:1fr; } }
    </style>
"""
for theme_key, theme_value in selected_theme.items():
    theme_css = theme_css.replace(f"__{theme_key.upper()}__", theme_value)
st.markdown(theme_css, unsafe_allow_html=True)
if selected_theme_name == "🤍 Bright Executive":
    st.markdown("""
    <style>
    html, body, [class*="css"] { font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; }
    :root { color-scheme:light; --primary-color:#2563eb !important; --background-color:#f4f7fb !important; --secondary-background-color:#ffffff !important; --text-color:#172033 !important; }
    .stApp {
        background:
          radial-gradient(ellipse at 7% 0%, rgba(59,130,246,.08), transparent 34%),
          radial-gradient(ellipse at 94% 8%, rgba(20,184,166,.06), transparent 31%),
          linear-gradient(145deg, #f4f7fb 0%, #ffffff 56%, #edf3f9 100%);
        color: #172033;
    }
    [data-testid="stHeader"] { background: transparent !important; }
    [data-testid="stMainBlockContainer"], .block-container { max-width:100% !important; padding-left:1rem !important; padding-right:1rem !important; padding-top:1.15rem; padding-bottom:3rem; }
    [data-testid="stSidebar"] { background:linear-gradient(180deg,#fff 0%,#f5f8fc 100%); border-right:1px solid rgba(51,65,85,.14); }
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3, [data-testid="stSidebar"] h4 { font-size:1rem !important; letter-spacing:-.01em; }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"], [data-testid="stSidebar"] p, [data-testid="stSidebar"] label,
    p, label, [data-testid="stCaptionContainer"], [data-testid="stMarkdownContainer"] { color:#334155; }
    [data-testid="stCaptionContainer"] { color:#64748b !important; }
    h1, h2, h3, h4 { color:#172033 !important; letter-spacing:-.03em; font-weight:720 !important; }
    h1 { font-size:clamp(2rem,3vw,2.65rem) !important; }
    h2 { font-size:clamp(1.4rem,2vw,1.85rem) !important; }
    [data-testid="metric-container"] {
        background:linear-gradient(145deg,#fff,#f7faff); border:1px solid rgba(51,65,85,.13);
        border-radius:16px; padding:1rem 1.15rem; box-shadow:0 8px 24px rgba(15,23,42,.055);
        transition:transform .18s ease, box-shadow .18s ease, border-color .18s ease;
    }
    [data-testid="metric-container"]:hover { transform:translateY(-2px); border-color:rgba(37,99,235,.35); box-shadow:0 12px 28px rgba(15,23,42,.09); }
    [data-testid="stMetricLabel"] { color:#64748b !important; font-weight:600; }
    [data-testid="stMetricValue"] { color:#172033 !important; font-weight:750; }
    [data-testid="stDataFrame"], [data-testid="stDataEditor"], [data-testid="stTable"] {
        background:#fff !important; border:1px solid rgba(51,65,85,.14); border-radius:14px; overflow:hidden;
    }
    th { background-color:#edf3f9 !important; color:#172033 !important; font-weight:650 !important; }
    .stButton > button, .stDownloadButton > button {
        border:1px solid rgba(37,99,235,.22); border-radius:10px; min-height:2.55rem; font-weight:650;
        color:#17314f !important; background:linear-gradient(120deg,#e3edfb,#e0f3f0);
        transition:transform .16s ease, box-shadow .16s ease, border-color .16s ease;
    }
    .stApp button[data-testid="stBaseButton-secondary"], .stApp button[data-testid="stBaseButton-secondary"]:hover {
        background:linear-gradient(120deg,#e8f0fd,#e5f5f1) !important; color:#17314f !important;
        border:1px solid rgba(37,99,235,.22) !important; box-shadow:none;
    }
    .stApp button[data-testid="stBaseButton-secondary"]:disabled {
        background:#f1f5f9 !important; color:#64748b !important; border:1px solid #dce4ed !important; opacity:1 !important;
    }
    .stButton > button:hover, .stDownloadButton > button:hover { transform:translateY(-1px); border-color:#087e8b; box-shadow:0 8px 20px rgba(15,23,42,.1); color:#0f253e !important; }
    button[data-testid="stBaseButton-primary"] { color:#fff !important; background:linear-gradient(120deg,#2563eb,#087e8b) !important; border:0 !important; }
    [role="tablist"] { gap:.35rem; border-bottom:1px solid rgba(51,65,85,.14); }
    [data-baseweb="tab"] { color:#64748b; font-weight:600; }
    [aria-selected="true"][data-baseweb="tab"] { color:#2563eb !important; }
    [data-testid="stAlert"] { border-radius:12px; }
    [data-baseweb="select"] > div, [data-baseweb="input"] > div, [data-baseweb="textarea"] > div {
        background:#fff !important; color:#172033 !important; border-color:rgba(51,65,85,.18); border-radius:10px;
    }
    [data-baseweb="select"] > div > div, [data-baseweb="select"] [role="combobox"],
    [data-baseweb="input"] input, [data-baseweb="textarea"] textarea,
    input, textarea { background:#fff !important; color:#172033 !important; }
    [data-testid="stDateInput"] [data-baseweb="input"],
    [data-testid="stDateInput"] [data-baseweb="input"] *,
    [data-testid="stDateInput"] input, [data-testid="stDateInput"] button,
    [data-testid="stDateInput"] [role="button"] {
        background-color:#fff !important; color:#172033 !important; border-color:#cbd5e1 !important;
    }
    [data-testid="stDateInput"] svg { fill:#64748b !important; color:#64748b !important; }
    [data-baseweb="select"] svg { fill:#64748b !important; }
    .stApp [data-baseweb="select"] > div, .stApp [data-baseweb="select"] > div > div,
    .stApp [data-baseweb="select"] [role="combobox"] { background-color:#fff !important; color:#172033 !important; }
    .stApp [data-baseweb="select"], .stApp [data-baseweb="select"] * { background-color:#fff !important; color:#172033 !important; }
    .stApp [data-baseweb="select"] [data-testid="stMarkdownContainer"], .stApp [data-baseweb="select"] span { color:#172033 !important; }
    .stApp [data-testid*="DateInput"] [data-baseweb="input"],
    .stApp [data-testid*="DateInput"] [data-baseweb="input"] *,
    .stApp [data-testid*="DateInput"] input, .stApp [data-testid*="DateInput"] button {
        background:#fff !important; color:#172033 !important; border-color:#cbd5e1 !important;
    }
    .stApp [data-testid^="stBaseButton-"] { font-weight:650 !important; border-radius:10px !important; }
    .stApp button[data-testid="stBaseButton-secondary"] { background:#e8f0fd !important; color:#17314f !important; border:1px solid #cbdcf2 !important; }
    .stApp button[data-testid="stBaseButton-secondary"]:disabled { background:#f1f5f9 !important; color:#64748b !important; }
    [data-baseweb="popover"] [role="listbox"] { background:#fff; color:#172033; }
    [data-testid="stRadio"] label, [data-testid="stSegmentedControl"] button { border-radius:9px; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label { padding:.48rem .6rem; margin:.08rem 0; font-size:.88rem; border-radius:9px; }
    [data-testid="stSidebar"] [data-testid="stRadio"] [data-baseweb="radio"] { display:none !important; }
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked),
    [data-testid="stSidebar"] [data-testid="stRadio"] label:has([aria-checked="true"]) { background:#eaf2ff; color:#1d4ed8 !important; font-weight:700; }
    [data-testid="stSidebar"] [data-testid="stSelectbox"] label { color:#087e8b !important; font-weight:700; }
    hr { border-color:rgba(51,65,85,.14); }
    .app-topline {
        display:flex; justify-content:space-between; align-items:center; gap:1rem; margin:.25rem 0 1.2rem;
        padding:.95rem 1.15rem; border:1px solid rgba(51,65,85,.13); border-radius:16px;
        background:linear-gradient(110deg,#fff,#f5f8fc); box-shadow:0 8px 24px rgba(15,23,42,.045);
    }
    .app-eyebrow { color:#087e8b; font-size:.68rem; font-weight:800; letter-spacing:.13em; text-transform:uppercase; }
    .app-brandline { color:#172033; font-size:1.05rem; font-weight:750; letter-spacing:-.02em; margin-top:.12rem; }
    .app-subline { color:#64748b; font-size:.82rem; font-weight:500; margin-left:.45rem; }
    .app-chip { border:1px solid rgba(51,65,85,.14); border-radius:999px; padding:.42rem .72rem; color:#526176; font-size:.76rem; font-weight:650; white-space:nowrap; }
    .section-kicker { color:#087e8b; font-size:.72rem; font-weight:800; letter-spacing:.11em; text-transform:uppercase; margin:.2rem 0 -.35rem; }
    .gauge-card { background:linear-gradient(145deg,#fff,#f7faff); border-color:rgba(51,65,85,.13); box-shadow:0 8px 24px rgba(15,23,42,.055); }
    .gauge-label { color:#172033; }
    .gauge-caption, .ops-data-chip { color:#64748b; }
    @media (max-width:700px) { .block-container { padding:.75rem .8rem 2rem; } .app-topline { align-items:flex-start; flex-direction:column; } }
    </style>
    """, unsafe_allow_html=True)


theme_mode = "light" if THEME_IS_LIGHT else "dark"
theme_control_bg = "#ffffff" if THEME_IS_LIGHT else selected_theme["navy900"]
theme_nav_active_text = selected_theme["blue"] if THEME_IS_LIGHT else selected_theme["accent"]
theme_override_css = f"""
<style>
:root {{
    color-scheme:{theme_mode};
    --theme-bg:{selected_theme['navy950']}; --theme-surface:{selected_theme['navy900']};
    --theme-surface-alt:{selected_theme['navy800']}; --theme-text:{selected_theme['text']};
    --theme-muted:{selected_theme['muted']}; --theme-accent:{selected_theme['accent']};
    --theme-blue:{selected_theme['blue']}; --theme-line:{selected_theme['line']};
    --theme-sidebar:{selected_theme['sidebar1']}; --theme-sidebar-alt:{selected_theme['sidebar2']};
    --theme-control-bg:{theme_control_bg}; --theme-control-text:{selected_theme['text']};
    --theme-nav-active-text:{theme_nav_active_text};
    --gdg-bg-cell:{selected_theme['card1']}; --gdg-bg-cell-medium:{selected_theme['card2']};
    --gdg-bg-cell-medium-hover:{selected_theme['card2']}; --gdg-bg-cell-light:{selected_theme['card1']};
    --gdg-bg-header:{selected_theme['card2']}; --gdg-bg-header-hovered:{selected_theme['card2']};
    --gdg-bg-header-has-focus:{selected_theme['card2']}; --gdg-bg-header-has-focus-hovered:{selected_theme['card2']};
    --gdg-text-dark:{selected_theme['text']}; --gdg-text-medium:{selected_theme['text']};
    --gdg-text-light:{selected_theme['muted']}; --gdg-text-header:{selected_theme['text']};
    --gdg-text-group-header:{selected_theme['text']}; --gdg-border-color:{selected_theme['line']};
    --gdg-horizontal-border-color:{selected_theme['line']}; --gdg-accent-color:{selected_theme['blue']};
    --gdg-link-color:{selected_theme['accent']};
}}
.stApp {{ color:var(--theme-text) !important; background:linear-gradient(145deg,var(--theme-bg),var(--theme-surface),var(--theme-surface-alt)) !important; }}
[data-testid="stHeader"] {{ background:transparent !important; }}
.stApp h1,.stApp h2,.stApp h3,.stApp h4 {{ color:var(--theme-text) !important; }}
.stApp p,.stApp label,.stApp [data-testid="stCaptionContainer"],.stApp [data-testid="stMarkdownContainer"] {{ color:var(--theme-text) !important; }}
.stApp [data-testid="stCaptionContainer"] {{ color:var(--theme-muted) !important; }}
[data-testid="stSidebar"] {{ background:linear-gradient(180deg,var(--theme-sidebar),var(--theme-sidebar-alt)) !important; }}
[data-testid="stSidebar"] p,[data-testid="stSidebar"] label,[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] {{ color:var(--theme-text) !important; }}
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] {{ color:var(--theme-muted) !important; }}
[data-testid="stMetricLabel"] {{ color:var(--theme-muted) !important; }}
[data-testid="stMetricValue"] {{ color:var(--theme-text) !important; }}
[data-testid="stTable"] {{ background:{selected_theme['card1']} !important; color:{selected_theme['text']} !important; }}
[data-testid="stTable"] th {{ background:{selected_theme['card2']} !important; color:{selected_theme['text']} !important; border-color:var(--theme-line) !important; text-align:center !important; vertical-align:middle !important; }}
[data-testid="stTable"] td {{ background:{selected_theme['card1']} !important; color:{selected_theme['text']} !important; border-color:var(--theme-line) !important; text-align:center !important; vertical-align:middle !important; }}
[data-testid="stDataFrame"],[data-testid="stDataEditor"] {{
    --gdg-bg-cell:{selected_theme['card1']} !important; --gdg-bg-cell-medium:{selected_theme['card2']} !important;
    --gdg-bg-cell-medium-hover:{selected_theme['card2']} !important; --gdg-bg-cell-light:{selected_theme['card1']} !important;
    --gdg-bg-header:{selected_theme['card2']} !important; --gdg-bg-header-hovered:{selected_theme['card2']} !important;
    --gdg-bg-header-has-focus:{selected_theme['card2']} !important; --gdg-bg-header-has-focus-hovered:{selected_theme['card2']} !important;
    --gdg-text-dark:{selected_theme['text']} !important; --gdg-text-medium:{selected_theme['text']} !important;
    --gdg-text-light:{selected_theme['muted']} !important; --gdg-text-header:{selected_theme['text']} !important;
    --gdg-text-group-header:{selected_theme['text']} !important; --gdg-border-color:{selected_theme['line']} !important;
    --gdg-horizontal-border-color:{selected_theme['line']} !important; --gdg-accent-color:{selected_theme['blue']} !important;
}}
[data-baseweb="select"] > div,[data-baseweb="input"] > div,[data-baseweb="textarea"] > div,
[data-testid="stDateInput"] input,[data-testid="stDateInput"] button {{
    background:var(--theme-control-bg) !important; color:var(--theme-control-text) !important; border-color:var(--theme-line) !important;
}}
.stApp [data-baseweb="select"] *,[data-baseweb="popover"],[data-baseweb="popover"] [role="listbox"],
[data-baseweb="popover"] [role="option"] {{ background-color:var(--theme-control-bg) !important; color:var(--theme-control-text) !important; }}
.stApp input,.stApp textarea {{ background:var(--theme-control-bg) !important; color:var(--theme-control-text) !important; }}
[data-testid="stSidebar"] [data-testid="stRadio"] label {{ color:var(--theme-text) !important; }}
[data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked),
[data-testid="stSidebar"] [data-testid="stRadio"] label:has([aria-checked="true"]) {{
    background:color-mix(in srgb,var(--theme-accent) 16%,var(--theme-sidebar)) !important;
    color:var(--theme-nav-active-text) !important; border:1px solid var(--theme-line); font-weight:750;
}}
[data-testid="stSidebar"] [data-testid="stSelectbox"] label {{ color:var(--theme-accent) !important; }}
.stApp button[data-testid="stBaseButton-secondary"],.stApp button[data-testid="stBaseButton-secondary"]:hover {{
    background:linear-gradient(120deg,{selected_theme['button1']},{selected_theme['button2']}) !important;
    color:var(--theme-text) !important; border-color:var(--theme-line) !important;
}}
.stApp button[data-testid="stBaseButton-primary"] {{ background:var(--theme-blue) !important; color:{theme_primary_text} !important; border-color:var(--theme-blue) !important; }}
[data-baseweb="tab"] {{ color:var(--theme-muted) !important; }}
[data-baseweb="tab"][aria-selected="true"] {{ color:var(--theme-blue) !important; }}
hr {{ border-color:var(--theme-line) !important; }}
.app-topline {{ background:linear-gradient(110deg,{selected_theme['card1']},{selected_theme['card2']}) !important; border-color:var(--theme-line) !important; }}
.app-brandline,.app-chip {{ color:var(--theme-text) !important; }}
.app-subline,.gauge-caption,.ops-data-chip {{ color:var(--theme-muted) !important; }}
.app-eyebrow,.section-kicker {{ color:var(--theme-accent) !important; }}
.theme-preview {{ display:flex; align-items:center; gap:.38rem; margin:-.15rem 0 .7rem; color:var(--theme-muted); font-size:.73rem; font-weight:650; }}
.theme-swatch {{ width:.68rem; height:.68rem; border-radius:50%; border:1px solid var(--theme-line); }}
/* Power BI Sticky Unified Filter Strip & Active Filter Chips */
[data-testid="stVerticalBlock"]:has(> .element-container .pbi-sticky-anchor) {{
    position: sticky;
    top: 3.2rem;
    z-index: 95;
    background: color-mix(in srgb, var(--theme-surface) 94%, transparent);
    backdrop-filter: blur(10px);
    -webkit-backdrop-filter: blur(10px);
    border: 1px solid var(--theme-line);
    border-radius: 14px;
    padding: .75rem .9rem .55rem;
    margin: 0 0 1rem;
    box-shadow: 0 10px 26px rgba(15, 23, 42, .12);
}}
.pbi-chip-bar {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: .4rem;
    margin: .35rem 0 .15rem;
}}
.pbi-chip-title {{
    color: var(--theme-muted);
    font-size: .72rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: .06em;
    margin-right: .2rem;
}}
.pbi-chip {{
    display: inline-flex;
    align-items: center;
    gap: .3rem;
    padding: .22rem .62rem;
    border-radius: 999px;
    font-size: .74rem;
    font-weight: 650;
    border: 1px solid color-mix(in srgb, var(--theme-blue) 40%, var(--theme-line));
    background: color-mix(in srgb, var(--theme-blue) 14%, var(--theme-surface));
    color: var(--theme-text);
}}
.pbi-chip-muted {{
    opacity: .8;
    border-color: var(--theme-line);
    background: var(--theme-surface-alt);
    color: var(--theme-muted);
}}
@media (max-width: 768px) {{
    [data-testid="stVerticalBlock"]:has(> .element-container .pbi-sticky-anchor) {{
        position: static !important;
        top: auto !important;
        box-shadow: none !important;
        padding: .5rem .55rem !important;
    }}
}}
</style>
"""
st.markdown(theme_override_css, unsafe_allow_html=True)
st.sidebar.markdown(
    f"<div class='theme-preview'><span class='theme-swatch' style='background:{selected_theme['navy950']}'></span>"
    f"<span class='theme-swatch' style='background:{selected_theme['card1']}'></span>"
    f"<span class='theme-swatch' style='background:{selected_theme['blue']}'></span>"
    f"<span class='theme-swatch' style='background:{selected_theme['accent']}'></span>"
    f"<span>{html_module.escape(selected_theme_name)}</span></div>",
    unsafe_allow_html=True
)

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uploaded_raw_data")
if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

FILE_MAP = {
    "PAYMENT": os.path.join(DATA_DIR, "payment_data.xlsx"),
    "LEGWISE": os.path.join(DATA_DIR, "legwise_data.xlsx"),
    "ROUTE_MASTER": os.path.join(DATA_DIR, "route_master.xlsx"),
    "ROUTE_MASTER_RF": os.path.join(DATA_DIR, "route_master_rf.xlsx"),
    "BRANCH_MASTER": os.path.join(DATA_DIR, "branch_master.xlsx"),
    "MCD_VENDOR": os.path.join(DATA_DIR, "mcd_vendor.xlsx"),
    "CPK_UTIL": os.path.join(DATA_DIR, "cpk_util.xlsx"),
    "ROUTE_LOOKUP": os.path.join(DATA_DIR, "route_lookup.xlsx"),
    "VEHICLE_MASTER_NZ": os.path.join(DATA_DIR, "vehicle_master_nz.xlsx"),
    "VEHICLE_MASTER_RF": os.path.join(DATA_DIR, "vehicle_master_rf.xlsx"),
    "FINAL_OUTPUT": os.path.join(DATA_DIR, "Auto_Generated_Monitoring_Data.xlsx"),
    "EXECUTIVE_REPORT": os.path.join(DATA_DIR, "Trackon_VIP_Executive_Report.xlsx"),
    "RATE_CORRECTIONS": os.path.join(DATA_DIR, "rate_corrections.json"),
    "VENDOR_MASTER": os.path.join(DATA_DIR, "vendor_master.json"),
    "ACTION_PLANS": os.path.join(DATA_DIR, "action_plans.json"),
    "USERS_DB": os.path.join(DATA_DIR, "users_master.json"),
    "VENDOR_CATEGORY_MAP": os.path.join(DATA_DIR, "vendor_category_mapping.json"),
    "USER_VENDOR_CATEGORY_MAP": os.path.join(DATA_DIR, "user_vendor_category_mappings.json"),
    "USER_TRACKED_VENDORS": os.path.join(DATA_DIR, "user_tracked_vendors.json"),
    "DATA_META": os.path.join(DATA_DIR, "data_meta.json"),
    "CUSTOM_BRANCH_RO_MAP": os.path.join(DATA_DIR, "custom_branch_ro_map.json"),
    "ACTIVITY_LOG": os.path.join(DATA_DIR, "activity_log.json"),
    "ADMIN_TASKS": os.path.join(DATA_DIR, "admin_tasks.json"),
    "LD_PROGRESS": os.path.join(DATA_DIR, "ld_progress.json"),
    "CPK_OVERRIDES": os.path.join(DATA_DIR, "cpk_overrides.json")
}

DATA_RETENTION_DAYS = 7
DATA_RETENTION_TTL_SECS = DATA_RETENTION_DAYS * 86400

DEFAULT_VENDOR_CATEGORY_MAP = {
    "Vehicle Vendors bill": [
        "Contract - Feeder Connection vehicle charges",
        "Contract Network Vehicle Hired - Regional",
        "Contract Network Vehicle Hired - Zonal",
        "Contract Network Vehicle Hired - National"
    ]
}

_JSON_MEM_CACHE = {}
_CLOUD_SYNC_LOCK = threading.Lock()
_CLOUD_PUSH_TIMER = None
_CLOUD_RESTORE_IN_PROGRESS = False
_LAST_LIVE_SYNC_STATUS = {"ok": None, "at": "", "msg": ""}

LIVE_STATE_JSON_FILES = [
    "admin_tasks.json",
    "ld_progress.json",
    "users_master.json",
    "custom_branch_ro_map.json",
    "action_plans.json",
    "vendor_category_mapping.json",
    "user_vendor_category_mappings.json",
    "user_tracked_vendors.json",
    "rate_corrections.json",
    "vendor_master.json",
    "cpk_overrides.json",
    "activity_log.json",
    "data_meta.json",
]

DEFAULT_BACKUP_EMAIL_TO = "lh.fleetops@trackon.in"

def _get_github_sync_config():
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
        repo = st.secrets.get("GITHUB_DATA_REPO", "ar7630481/trackon-dashboard")
        if token and repo:
            return str(token).strip(), str(repo).strip()
    except Exception:
        pass
    return "", ""

def _get_backup_email_config():
    """Read SMTP/IMAP settings from Streamlit Secrets (zero hardcoding, defaults to lh.fleetops@trackon.in)."""
    cfg = {
        "to_email": DEFAULT_BACKUP_EMAIL_TO,
        "smtp_user": DEFAULT_BACKUP_EMAIL_TO,
        "smtp_pass": "",
        "smtp_host": "smtp.gmail.com",
        "smtp_port": 465,
        "imap_host": "imap.gmail.com",
        "imap_port": 993,
        "daily_mode": "send",  # "send" (direct mail) or "draft" (Gmail Drafts)
    }
    try:
        cfg["to_email"] = str(st.secrets.get("BACKUP_EMAIL_TO", cfg["to_email"]) or cfg["to_email"]).strip()
        cfg["smtp_user"] = str(st.secrets.get("SMTP_USER", cfg["to_email"]) or cfg["to_email"]).strip()
        cfg["smtp_pass"] = str(st.secrets.get("SMTP_APP_PASSWORD", "") or "").strip()
        cfg["smtp_host"] = str(st.secrets.get("SMTP_HOST", "smtp.gmail.com") or "smtp.gmail.com").strip()
        cfg["smtp_port"] = int(st.secrets.get("SMTP_PORT", 465) or 465)
        cfg["imap_host"] = str(st.secrets.get("IMAP_HOST", "imap.gmail.com") or "imap.gmail.com").strip()
        cfg["imap_port"] = int(st.secrets.get("IMAP_PORT", 993) or 993)
        mode_s = str(st.secrets.get("DAILY_BACKUP_MODE", "send") or "send").strip().lower()
        cfg["daily_mode"] = "draft" if mode_s == "draft" else "send"
    except Exception:
        pass
    return cfg

def _gh_get_or_create_release(token, repo, tag="dashboard-7day-snapshot"):
    import requests
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }
    r = requests.get(f"https://api.github.com/repos/{repo}/releases/tags/{tag}", headers=headers, timeout=20)
    if r.status_code == 404:
        r = requests.post(
            f"https://api.github.com/repos/{repo}/releases",
            headers=headers,
            json={"tag_name": tag, "name": "Trackon Permanent Cloud Backup", "prerelease": True},
            timeout=20
        )
    if r.status_code not in (200, 201):
        return None, headers, f"GitHub API {r.status_code}"
    return r.json(), headers, ""

def push_live_state_to_github_now(token_override="", repo_override=""):
    """Upload lightweight JSON bundle (tasks, L&D, users, mappings, shifts) to GitHub Release (<50KB, <1s)."""
    token = token_override
    repo = repo_override
    if not token or not repo:
        token, repo = _get_github_sync_config()
    if not token or not repo:
        return False, "GITHUB_TOKEN not set"
    with _CLOUD_SYNC_LOCK:
        try:
            import requests
            bundle = {
                "saved_at_utc": datetime.datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S"),
                "files": {}
            }
            for fn in LIVE_STATE_JSON_FILES:
                fp = os.path.join(DATA_DIR, fn)
                if os.path.exists(fp):
                    try:
                        with open(fp, 'r', encoding='utf-8') as f:
                            bundle["files"][fn] = json.load(f)
                    except Exception:
                        pass
            if not bundle["files"]:
                return False, "No JSON state files yet"
            payload_bytes = json.dumps(bundle, ensure_ascii=False).encode("utf-8")
            rel_data, headers, err = _gh_get_or_create_release(token, repo)
            if err or not rel_data:
                return False, err or "Release error"
            asset_name = "trackon_live_state.json"
            for asset in rel_data.get("assets", []):
                if asset.get("name") == asset_name:
                    requests.delete(asset["url"], headers=headers, timeout=20)
            upload_url = rel_data["upload_url"].split("{")[0] + f"?name={asset_name}"
            up_headers = dict(headers)
            up_headers["Content-Type"] = "application/json"
            ur = requests.post(upload_url, headers=up_headers, data=payload_bytes, timeout=30)
            now_s = (datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)).strftime("%I:%M:%S %p IST")
            if ur.status_code in (200, 201):
                _LAST_LIVE_SYNC_STATUS.update({"ok": True, "at": now_s, "msg": f"Synced {len(bundle['files'])} files ({len(payload_bytes)/1024:.1f} KB)"})
                return True, _LAST_LIVE_SYNC_STATUS["msg"]
            _LAST_LIVE_SYNC_STATUS.update({"ok": False, "at": now_s, "msg": f"HTTP {ur.status_code}"})
            return False, f"Upload HTTP {ur.status_code}"
        except Exception as exc:
            _LAST_LIVE_SYNC_STATUS.update({"ok": False, "at": "", "msg": str(exc)[:120]})
            return False, str(exc)

def _schedule_live_state_cloud_push():
    """Debounced 1.5s background upload so clicking tasks has 0ms UI lag yet saves permanently to cloud."""
    global _CLOUD_PUSH_TIMER
    if _CLOUD_RESTORE_IN_PROGRESS:
        return
    token, repo = _get_github_sync_config()
    if not token or not repo:
        return
    try:
        if _CLOUD_PUSH_TIMER is not None:
            _CLOUD_PUSH_TIMER.cancel()
        t = threading.Timer(1.5, push_live_state_to_github_now, kwargs={"token_override": token, "repo_override": repo})
        t.daemon = True
        t.start()
        _CLOUD_PUSH_TIMER = t
    except Exception:
        pass

def _read_json_fast(path, default_val):
    if not path or not os.path.exists(path):
        return default_val() if callable(default_val) else default_val
    try:
        sig = os.stat(path).st_mtime_ns
        cached = _JSON_MEM_CACHE.get(path)
        if cached and cached[0] == sig:
            return cached[1]
        with open(path, 'r', encoding='utf-8') as f:
            val = json.load(f)
        _JSON_MEM_CACHE[path] = (sig, val)
        return val
    except Exception:
        return default_val() if callable(default_val) else default_val

def _write_json_fast(path, payload, sync_cloud=True):
    """Atomic JSON write + automatic background cloud sync for permanent zero-loss storage."""
    tmp_p = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', dir=os.path.dirname(path) or DATA_DIR, suffix='.json.tmp', delete=False, encoding='utf-8') as tf:
            tmp_p = tf.name
            json.dump(payload, tf, indent=4, ensure_ascii=False)
        os.replace(tmp_p, path)
    finally:
        if tmp_p and os.path.exists(tmp_p):
            try:
                os.remove(tmp_p)
            except Exception:
                pass
    try:
        _JSON_MEM_CACHE[path] = (os.stat(path).st_mtime_ns, payload)
    except Exception:
        _JSON_MEM_CACHE.pop(path, None)
    if sync_cloud and os.path.basename(path) in LIVE_STATE_JSON_FILES:
        _schedule_live_state_cloud_push()

def restore_live_state_from_github_now():
    """Download latest `trackon_live_state.json` from GitHub Cloud and restore all JSON state files."""
    global _CLOUD_RESTORE_IN_PROGRESS
    token, repo = _get_github_sync_config()
    if not token or not repo:
        return 0, "GITHUB_TOKEN not configured"
    try:
        import requests
        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28"
        }
        r = requests.get(f"https://api.github.com/repos/{repo}/releases/tags/dashboard-7day-snapshot", headers=headers, timeout=20)
        if r.status_code != 200:
            return 0, f"No cloud release ({r.status_code})"
        rel_data = r.json()
        asset = next((a for a in rel_data.get("assets", []) if a.get("name") == "trackon_live_state.json"), None)
        if not asset:
            return 0, "No live state asset yet"
        dl_headers = dict(headers)
        dl_headers["Accept"] = "application/octet-stream"
        dr = requests.get(asset["url"], headers=dl_headers, timeout=30)
        if dr.status_code != 200 or not dr.content:
            return 0, f"Download HTTP {dr.status_code}"
        bundle = json.loads(dr.content.decode("utf-8"))
        files_map = bundle.get("files") if isinstance(bundle, dict) else None
        if not isinstance(files_map, dict):
            return 0, "Invalid state bundle"
        _CLOUD_RESTORE_IN_PROGRESS = True
        restored = 0
        try:
            for fn, content in files_map.items():
                if fn not in LIVE_STATE_JSON_FILES:
                    continue
                target = os.path.join(DATA_DIR, fn)
                _write_json_fast(target, content, sync_cloud=False)
                if fn in ("admin_tasks.json", "ld_progress.json"):
                    _write_json_fast(target + ".bak", content, sync_cloud=False)
                restored += 1
        finally:
            _CLOUD_RESTORE_IN_PROGRESS = False
        _JSON_MEM_CACHE.clear()
        return restored, f"Restored {restored} live state files from Cloud"
    except Exception as exc:
        _CLOUD_RESTORE_IN_PROGRESS = False
        return 0, str(exc)

@st.cache_resource(show_spinner=False)
def _cold_boot_permanent_cloud_restore():
    """
    Runs ONCE per server container boot BEFORE USERS_DB or any module loads.
    1) Restores full Excel + fast-cache snapshot if local disk was wiped by Streamlit sleep/reboot.
    2) Always overlays latest `trackon_live_state.json` so tasks, shifts, L&D & mappings NEVER disappear!
    """
    global _CLOUD_RESTORE_IN_PROGRESS
    token, repo = _get_github_sync_config()
    if not token or not repo:
        return {"ran": False, "zip_files": 0, "state_files": 0}
    zip_cnt = 0
    state_cnt = 0
    try:
        import requests
        headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/vnd.github+json",
            "X-GitHub-Api-Version": "2022-11-28"
        }
        r = requests.get(f"https://api.github.com/repos/{repo}/releases/tags/dashboard-7day-snapshot", headers=headers, timeout=20)
        if r.status_code == 200:
            rel_data = r.json()
            assets = rel_data.get("assets", [])
            # Step 1: Restore full ZIP if processed Excel is missing on disk
            if not os.path.exists(FILE_MAP["FINAL_OUTPUT"]):
                z_asset = next((a for a in assets if a.get("name") == "trackon_7day_snapshot.zip"), None)
                if z_asset:
                    dl_h = dict(headers)
                    dl_h["Accept"] = "application/octet-stream"
                    dr = requests.get(z_asset["url"], headers=dl_h, timeout=90)
                    if dr.status_code == 200 and dr.content:
                        _CLOUD_RESTORE_IN_PROGRESS = True
                        try:
                            with zipfile.ZipFile(io.BytesIO(dr.content), 'r') as zf:
                                for info in zf.infolist():
                                    base = os.path.basename(info.filename)
                                    if base and not info.is_dir():
                                        tgt = os.path.join(DATA_DIR, base)
                                        tmp_p = tgt + ".boot_tmp"
                                        with zf.open(info, 'r') as sf, open(tmp_p, 'wb') as df_out:
                                            df_out.write(sf.read())
                                        os.replace(tmp_p, tgt)
                                        zip_cnt += 1
                        finally:
                            _CLOUD_RESTORE_IN_PROGRESS = False
            # Step 2: Always overlay latest live JSON state (tasks, L&D, users, mappings)
            s_asset = next((a for a in assets if a.get("name") == "trackon_live_state.json"), None)
            if s_asset:
                dl_h = dict(headers)
                dl_h["Accept"] = "application/octet-stream"
                sr = requests.get(s_asset["url"], headers=dl_h, timeout=30)
                if sr.status_code == 200 and sr.content:
                    bundle = json.loads(sr.content.decode("utf-8"))
                    fmap = bundle.get("files") if isinstance(bundle, dict) else None
                    if isinstance(fmap, dict):
                        _CLOUD_RESTORE_IN_PROGRESS = True
                        try:
                            for fn, content in fmap.items():
                                if fn in LIVE_STATE_JSON_FILES:
                                    tgt = os.path.join(DATA_DIR, fn)
                                    _write_json_fast(tgt, content, sync_cloud=False)
                                    if fn in ("admin_tasks.json", "ld_progress.json"):
                                        _write_json_fast(tgt + ".bak", content, sync_cloud=False)
                                    state_cnt += 1
                        finally:
                            _CLOUD_RESTORE_IN_PROGRESS = False
            _JSON_MEM_CACHE.clear()
    except Exception as exc:
        _CLOUD_RESTORE_IN_PROGRESS = False
        logging.warning(f"Cold-boot cloud restore warning: {exc}")
    return {"ran": True, "zip_files": zip_cnt, "state_files": state_cnt}

_BOOT_RESTORE_RESULT = _cold_boot_permanent_cloud_restore()

def load_vendor_category_mapping():
    path = FILE_MAP["VENDOR_CATEGORY_MAP"]
    loaded = _read_json_fast(path, None)
    if isinstance(loaded, dict):
        return loaded
    save_vendor_category_mapping(DEFAULT_VENDOR_CATEGORY_MAP)
    return {k: list(v) for k, v in DEFAULT_VENDOR_CATEGORY_MAP.items()}

def save_vendor_category_mapping(mapping_dict):
    _write_json_fast(FILE_MAP["VENDOR_CATEGORY_MAP"], mapping_dict)

def load_all_user_vendor_category_mappings():
    data = _read_json_fast(FILE_MAP["USER_VENDOR_CATEGORY_MAP"], dict)
    return dict(data) if isinstance(data, dict) else {}

def load_user_vendor_category_mapping(username):
    if not username:
        return {}
    return dict(load_all_user_vendor_category_mappings().get(str(username), {}))

def save_user_vendor_category_mapping(username, mapping_dict):
    if not username:
        return
    all_maps = load_all_user_vendor_category_mappings()
    all_maps[str(username)] = mapping_dict
    _write_json_fast(FILE_MAP["USER_VENDOR_CATEGORY_MAP"], all_maps)

def load_all_user_tracked_vendors():
    data = _read_json_fast(FILE_MAP["USER_TRACKED_VENDORS"], dict)
    return dict(data) if isinstance(data, dict) else {}

def load_user_tracked_vendors(username):
    if not username:
        return {}
    return dict(load_all_user_tracked_vendors().get(str(username), {}))



def save_user_tracked_vendors(username, tracker_dict):
    if not username:
        return
    all_t = dict(load_all_user_tracked_vendors())
    all_t[str(username)] = tracker_dict
    _write_json_fast(FILE_MAP["USER_TRACKED_VENDORS"], all_t)

def load_custom_branch_ro_map():
    """Permanent user-defined Branch -> {ro, zone, name} overrides persisted across branch-master updates."""
    raw = _read_json_fast(FILE_MAP.get("CUSTOM_BRANCH_RO_MAP", ""), dict)
    if not isinstance(raw, dict):
        return {}
    clean = {}
    for brn, info in raw.items():
        b_key = str(brn).strip().upper()
        if not b_key:
            continue
        if isinstance(info, dict):
            ro_v = str(info.get("ro", "")).strip().upper()
            zn_v = str(info.get("zone", "")).strip().upper()
            nm_v = str(info.get("name", "")).strip()
        else:
            ro_v, zn_v, nm_v = str(info).strip().upper(), "", ""
        if ro_v:
            clean[b_key] = {"ro": ro_v, "zone": zn_v, "name": nm_v}
    return clean

def save_custom_branch_ro_map(mapping_dict):
    clean = {}
    for brn, info in (mapping_dict or {}).items():
        b_key = str(brn).strip().upper()
        if not b_key:
            continue
        if isinstance(info, dict):
            ro_v = str(info.get("ro", "")).strip().upper()
            zn_v = str(info.get("zone", "")).strip().upper()
            nm_v = str(info.get("name", "")).strip()
        else:
            ro_v, zn_v, nm_v = str(info).strip().upper(), "", ""
        if ro_v:
            clean[b_key] = {"ro": ro_v, "zone": zn_v, "name": nm_v}
    _write_json_fast(FILE_MAP["CUSTOM_BRANCH_RO_MAP"], clean)

def apply_custom_branch_ro_overrides_live(frame, branch_col='CD_FromBranch', ro_col='Origin RO', zone_col='Zone'):
    """Apply saved Custom Branch -> RO overrides instantaneously onto any loaded DataFrame."""
    if frame is None or frame.empty or branch_col not in frame.columns:
        return frame
    custom_map = load_custom_branch_ro_map()
    if not custom_map:
        return frame
    out = frame.copy()
    b_clean = out[branch_col].fillna('').astype(str).str.strip().str.upper()
    ro_override = b_clean.map({k: v['ro'] for k, v in custom_map.items() if v.get('ro')})
    if ro_col in out.columns and ro_override.notna().any():
        out.loc[ro_override.notna(), ro_col] = ro_override[ro_override.notna()]
    if zone_col and zone_col in out.columns:
        z_override = b_clean.map({k: v['zone'] for k, v in custom_map.items() if v.get('zone')})
        if z_override.notna().any():
            out.loc[z_override.notna(), zone_col] = z_override[z_override.notna()]
    return out


def get_sla_thresholds():
    """Return user-controlled dynamic SLA thresholds (zero hardcoding)."""
    return {
        "util_red_pct": float(st.session_state.get("cfg_util_red_pct", 60.0)),
        "chronic_days": int(st.session_state.get("cfg_chronic_days", 3)),
        "high_cpk": float(st.session_state.get("cfg_high_cpk", 5.0)),
        "late_dep_esc_pct": float(st.session_state.get("cfg_late_dep_esc_pct", 25.0)),
    }

def load_activity_log():
    path = FILE_MAP.get("ACTIVITY_LOG", "")
    data = _read_json_fast(path, list)
    return list(data) if isinstance(data, list) else []

def log_user_activity(username, action, details=""):
    """Append a lightweight audit event (keeps latest 300 entries)."""
    try:
        path = FILE_MAP.get("ACTIVITY_LOG", "")
        if not path:
            return
        events = load_activity_log()
        events.insert(0, {
            "Timestamp (IST)": get_ist_now().strftime("%d-%b-%Y %I:%M %p"),
            "User ID": str(username or "system"),
            "Action": str(action),
            "Details": str(details)[:220],
        })
        _write_json_fast(path, events[:300])
    except Exception:
        pass

DEFAULT_DIVISOR_30_VEHICLES = ["KL07CW8170", "KL63K6145"]

TRACKON_FLEET_LADDER = [
    (700, "Tata Ace / 7 ft (700 kg)"),
    (1200, "Bolero / 8 ft (1,200 kg)"),
    (1700, "10 ft / Dost (1,700 kg)"),
    (2500, "14 ft (2,500 kg)"),
    (3500, "17 ft (3,500 kg)"),
    (4500, "19 ft (4,500 kg)"),
    (6000, "20-22 ft (6,000 kg)"),
    (7000, "22 ft Heavy (7,000 kg)"),
    (9000, "24 ft / Taurus (9,000 kg)"),
    (13500, "32 ft MXL (13,500 kg)")
]

def _fleet_size_label(cap_kg):
    c = float(cap_kg or 0)
    if c <= 0:
        return "Unknown"
    best = min(TRACKON_FLEET_LADDER, key=lambda x: abs(x[0] - c))
    if abs(best[0] - c) <= max(250, c * 0.12):
        return best[1]
    return f"{int(round(c)):,} kg"



def load_vehicle_type_lookup_maps():
    """Load National/Zonal + Regional/Feeder Vehicle Onboarding Masters into fast lookup dicts (Active + Latest wins)."""
    sig = []
    for k in ("VEHICLE_MASTER_NZ", "VEHICLE_MASTER_RF"):
        p = FILE_MAP.get(k, "")
        if p and os.path.exists(p):
            st_i = os.stat(p)
            sig.append((k, st_i.st_mtime_ns, st_i.st_size))
    sig_t = tuple(sig)
    if not sig_t:
        return {}, {}, {}, {}, {}
    cache_hit = _JSON_MEM_CACHE.get("_veh_master_lookup_maps_v1")
    if cache_hit and cache_hit[0] == sig_t:
        return cache_hit[1]

    frames = []
    for k in ("VEHICLE_MASTER_NZ", "VEHICLE_MASTER_RF"):
        p = FILE_MAP.get(k, "")
        if not p or not os.path.exists(p):
            continue
        try:
            df_m = _read_excel_fast(p, sheet_name="VehicleReportModel")
        except Exception:
            try:
                df_m = _read_excel_fast(p, sheet_name=0)
            except Exception:
                continue
        if isinstance(df_m, pd.DataFrame) and not df_m.empty:
            df_m.columns = df_m.columns.astype(str).str.strip()
            frames.append(df_m)
    if not frames:
        return {}, {}, {}, {}, {}

    vm_all = pd.concat(frames, ignore_index=True)
    c_vno = get_col(vm_all, ['Vehicle Number', 'VehicleNo', 'Vehicle No'])
    c_rt = get_col(vm_all, ['Route Path', 'RoutePath', 'Route'])
    c_cap = get_col(vm_all, ['Vehicle Capacity', 'Capacity', 'VehCap'])
    c_vt = get_col(vm_all, ['Vehicle Type', 'VehicleType'])
    c_st = get_col(vm_all, ['Status'])
    c_upd = get_col(vm_all, ['Updated On', 'Created On'])

    if not c_vt:
        return {}, {}, {}, {}, {}

    vm_all['_vno'] = vm_all[c_vno].fillna('').astype(str).str.strip().str.upper() if c_vno else ''
    vm_all['_rt'] = vm_all[c_rt].fillna('').astype(str).str.strip().str.upper() if c_rt else ''
    vm_all['_cap'] = pd.to_numeric(vm_all[c_cap], errors='coerce').fillna(0).round(0).astype(int) if c_cap else 0
    vm_all['_vtype'] = vm_all[c_vt].fillna('').astype(str).str.strip().str.upper()
    vm_all['_act'] = vm_all[c_st].fillna('').astype(str).str.strip().str.upper().eq('ACTIVE').astype(int) if c_st else 1
    vm_all['_upd'] = pd.to_datetime(vm_all[c_upd], errors='coerce') if c_upd else pd.NaT

    vm_sorted = vm_all[vm_all['_vtype'].ne('') & ~vm_all['_vtype'].isin(['NAN', 'NONE'])].sort_values(
        by=['_act', '_upd'], ascending=[False, False], na_position='last'
    )

    def _p_key(r_txt):
        pts = [x.strip() for x in str(r_txt).upper().replace(' TO ', '-').split('-') if x.strip()]
        return f"{min(pts[0], pts[-1])}-{max(pts[0], pts[-1])}" if len(pts) >= 2 else str(r_txt).upper()

    rt_cap_df = vm_sorted[vm_sorted['_rt'].ne('') & (vm_sorted['_cap'] > 0)].copy()
    rt_cap_df['_pair'] = rt_cap_df['_rt'].map(_p_key)

    rt_cap_map = rt_cap_df.drop_duplicates(subset=['_rt', '_cap']).set_index(['_rt', '_cap'])['_vtype'].to_dict()
    pair_cap_map = rt_cap_df.drop_duplicates(subset=['_pair', '_cap']).set_index(['_pair', '_cap'])['_vtype'].to_dict()
    vno_cap_map = vm_sorted[vm_sorted['_vno'].ne('') & (vm_sorted['_cap'] > 0)].drop_duplicates(subset=['_vno', '_cap']).set_index(['_vno', '_cap'])['_vtype'].to_dict()
    vno_map = vm_sorted[vm_sorted['_vno'].ne('')].drop_duplicates(subset=['_vno']).set_index('_vno')['_vtype'].to_dict()
    cap_mode_map = vm_sorted[vm_sorted['_cap'] > 0].groupby('_cap')['_vtype'].agg(
        lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0]
    ).to_dict()

    res_maps = (rt_cap_map, pair_cap_map, vno_cap_map, vno_map, cap_mode_map)
    _JSON_MEM_CACHE["_veh_master_lookup_maps_v1"] = (sig_t, res_maps)
    return res_maps

def enrich_vehicle_type_column(df, route_col='Final_Route', pair_col='Route_Pair', vno_col='Vehicle No', cap_col='Cap', type_col='Final_Type'):
    """Attach accurate `VehType` column using Onboarding Masters (National/Zonal: Route+Cap first; Regional/Feeder: VehNo+Cap first)."""
    if df is None or df.empty:
        return df
    rt_cap_map, pair_cap_map, vno_cap_map, vno_map, cap_mode_map = load_vehicle_type_lookup_maps()
    out = df.copy()
    if not (rt_cap_map or vno_cap_map or vno_map or cap_mode_map):
        if 'VehType' not in out.columns:
            out['VehType'] = out.get(cap_col, pd.Series(0, index=out.index)).apply(
                lambda c: _fleet_size_label(c).split(' (')[0] if float(pd.to_numeric(c, errors='coerce') or 0) > 0 else '-'
            )
        return out

    rt_s = out[route_col].fillna('').astype(str).str.strip().str.upper() if route_col in out.columns else pd.Series('', index=out.index)
    pr_s = out[pair_col].fillna('').astype(str).str.strip().str.upper() if pair_col in out.columns else rt_s
    vn_s = out[vno_col].fillna('').astype(str).str.strip().str.upper() if vno_col in out.columns else pd.Series('', index=out.index)
    cp_s = pd.to_numeric(out[cap_col], errors='coerce').fillna(0).round(0).astype(int) if cap_col in out.columns else pd.Series(0, index=out.index)

    m_rc = pd.Series(list(zip(rt_s, cp_s)), index=out.index).map(rt_cap_map)
    m_pc = pd.Series(list(zip(pr_s, cp_s)), index=out.index).map(pair_cap_map)
    m_vc = pd.Series(list(zip(vn_s, cp_s)), index=out.index).map(vno_cap_map)
    m_v = vn_s.map(vno_map)
    m_c = cp_s.map(cap_mode_map)

    if type_col in out.columns:
        is_nz = out[type_col].fillna('').astype(str).str.contains('National|Zonal', case=False, na=False)
    else:
        is_nz = pd.Series(False, index=out.index)

    vt_nz = m_rc.combine_first(m_pc).combine_first(m_vc).combine_first(m_v).combine_first(m_c)
    vt_rf = m_vc.combine_first(m_v).combine_first(m_rc).combine_first(m_c)
    resolved = pd.Series(np.where(is_nz, vt_nz.fillna(''), vt_rf.fillna('')), index=out.index)
    fallback_lbl = cp_s.apply(lambda c: _fleet_size_label(c).split(' (')[0] if c > 0 else '-')
    out['VehType'] = resolved.where(resolved.ne(''), fallback_lbl)
    return out

def load_cpk_overrides():
    path = FILE_MAP.get("CPK_OVERRIDES", "")
    raw = _read_json_fast(path, None)
    if isinstance(raw, dict):
        d30 = sorted({str(v).strip().upper() for v in raw.get("divisor_30_vehicles", DEFAULT_DIVISOR_30_VEHICLES) if str(v).strip()})
        corrs = raw.get("corrections", [])
        return {"divisor_30_vehicles": d30, "corrections": corrs if isinstance(corrs, list) else []}
    default_obj = {"divisor_30_vehicles": list(DEFAULT_DIVISOR_30_VEHICLES), "corrections": []}
    if path:
        try:
            _write_json_fast(path, default_obj)
        except Exception:
            pass
    return default_obj

def save_cpk_overrides(obj):
    path = FILE_MAP.get("CPK_OVERRIDES", "")
    if not path:
        return
    clean = {
        "divisor_30_vehicles": sorted({str(v).strip().upper() for v in obj.get("divisor_30_vehicles", []) if str(v).strip()}),
        "corrections": list(obj.get("corrections", []))
    }
    _write_json_fast(path, clean)

SCHEDULED_ROUTE_MASTER_TSV = r"""Route Path	Legwise	Legs	Scheduled Departure Time	Scheduled Arrival Time	Given Driving Hours	Scheduled Halting	Scheduled TAT Till Destination
BKLH-JPRBPH-DELAP	Leg1	BKLH to JPRBPH	01-09-2026 01:00	01-09-2026 16:00	15:00	Origin	23:01
BKLH-JPRBPH-DELAP	Leg2	JPRBPH to DELAP	01-09-2026 17:00	02-09-2026 00:01	7:01	1:00 at JPRBPH	23:01
BKLH-JPRH-DELAP	Leg1	BKLH to JPRH	12-09-2026 01:00	12-09-2026 16:00	15:00	Origin	23:01
BKLH-JPRH-DELAP	Leg2	JPRH to DELAP	12-09-2026 17:00	13-09-2026 00:01	7:01	1:00 at JPRH	23:01
DELAP-BKLH	Leg1	DELAP to BKLH	03-09-2026 15:00	04-09-2026 16:00	25:00	Origin	25:00
DELAP-JPRBPH-BKLH	Leg1	DELAP to JPRBPH	01-09-2026 15:00	01-09-2026 23:30	8:30	Origin	39:30
DELAP-JPRBPH-BKLH	Leg2	JPRBPH to BKLH	01-09-2026 01:30	02-09-2026 17:00	39:30	-22:00 at JPRBPH	39:30
DELAP-JPRH-BKLH	Leg1	DELAP to JPRH	10-09-2026 15:00	10-09-2026 23:30	8:30	Origin	39:30
DELAP-JPRH-BKLH	Leg2	JPRH to BKLH	10-09-2026 01:30	11-09-2026 17:00	39:30	-22:00 at JPRH	39:30
BLRSH-HYDH-NGPLAVA-DELAP	Leg1	BLRSH to HYDH	02-09-2026 08:00	02-09-2026 23:00	15:00	Origin	54:30
BLRSH-HYDH-NGPLAVA-DELAP	Leg2	HYDH to NGPLAVA	02-09-2026 23:59	03-09-2026 12:30	12:31	0:59 at HYDH	54:30
BLRSH-HYDH-NGPLAVA-DELAP	Leg3	NGPLAVA to DELAP	03-09-2026 13:30	04-09-2026 14:30	25:00	1:00 at NGPLAVA	54:30
DELAP-BLRSH	Leg1	DELAP to BLRSH	03-09-2026 05:00	05-09-2026 13:00	56:00	Origin	56:00
DELAP-NGPLAVA-HYDH-BLRSH	Leg1	DELAP to NGPLAVA	01-09-2026 05:00	02-09-2026 06:00	25:00	Origin	56:00
DELAP-NGPLAVA-HYDH-BLRSH	Leg2	NGPLAVA to HYDH	02-09-2026 07:30	02-09-2026 23:30	16:00	1:30 at NGPLAVA	56:00
DELAP-NGPLAVA-HYDH-BLRSH	Leg3	HYDH to BLRSH	02-09-2026 23:59	03-09-2026 13:00	13:01	0:29 at HYDH	56:00
BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH	Leg1	BWNDLH to PNQHWH	01-09-2026 08:00	01-09-2026 13:00	5:00	Origin	46:00
BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH	Leg2	PNQHWH to BLRSH	01-09-2026 14:30	02-09-2026 11:00	20:30	1:30 at PNQHWH	46:00
BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH	Leg3	BLRSH to HOSURH	02-09-2026 20:30	02-09-2026 22:00	1:30	9:30 at BLRSH	46:00
BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH	Leg4	HOSURH to CHIH	03-09-2026 22:30	04-09-2026 06:00	7:30	0:30 at HOSURH	46:00
CHIH-HOSURH-BLRSH-PNQHWH-BWNDLH	Leg1	CHIH to HOSURH	01-09-2026 04:30	01-09-2026 11:00	6:30	Origin	40:00
CHIH-HOSURH-BLRSH-PNQHWH-BWNDLH	Leg2	HOSURH to BLRSH	01-09-2026 11:30	01-09-2026 13:30	2:00	0:30 at HOSURH	40:00
CHIH-HOSURH-BLRSH-PNQHWH-BWNDLH	Leg3	BLRSH to PNQHWH	01-09-2026 15:30	02-09-2026 12:30	21:00	2:00 at BLRSH	40:00
CHIH-HOSURH-BLRSH-PNQHWH-BWNDLH	Leg4	PNQHWH to BWNDLH	12-09-2026 15:00	12-09-2026 20:30	5:30	2:30 at PNQHWH	40:00
BWNDLH-DELAP	Leg1	BWNDLH to DELAP	01-09-2026 10:30	03-09-2026 01:00	38:30	Origin	38:30
DELAP-BKLH-BWNDLH	Leg1	DELAP to BKLH	01-09-2026 05:00	02-09-2026 03:00	22:00	Origin	39:00
DELAP-BKLH-BWNDLH	Leg2	BKLH to BWNDLH	02-09-2026 05:00	02-09-2026 20:00	15:00	2:00 at BKLH	39:00
DELAP-BWNDLH	Leg1	DELAP to BWNDLH	02-09-2026 05:00	03-09-2026 20:00	39:00	Origin	39:00
BWNDLH-NGPLAVA-RAIH-HOWDG	Leg1	BWNDLH to NGPLAVA	01-09-2026 12:00	02-09-2026 04:00	16:00	Origin	50:00
BWNDLH-NGPLAVA-RAIH-HOWDG	Leg2	NGPLAVA to RAIH	02-09-2026 05:00	02-09-2026 17:00	12:00	1:00 at NGPLAVA	50:00
BWNDLH-NGPLAVA-RAIH-HOWDG	Leg3	RAIH to HOWDG	02-09-2026 18:00	03-09-2026 14:00	20:00	1:00 at RAIH	50:00
HOWDG-RAIH-NGPLAVA-BWNDLH	Leg1	HOWDG to RAIH	01-09-2026 13:00	02-09-2026 09:00	20:00	Origin	50:00
HOWDG-RAIH-NGPLAVA-BWNDLH	Leg2	RAIH to NGPLAVA	02-09-2026 10:00	02-09-2026 22:00	12:00	1:00 at RAIH	50:00
HOWDG-RAIH-NGPLAVA-BWNDLH	Leg3	NGPLAVA to BWNDLH	02-09-2026 23:00	03-09-2026 15:00	16:00	1:00 at NGPLAVA	50:00
BWNDLH-PNQHWH-HYDH	Leg1	BWNDLH to PNQHWH	01-09-2026 07:00	01-09-2026 13:00	6:00	Origin	19:00
BWNDLH-PNQHWH-HYDH	Leg2	PNQHWH to HYDH	01-09-2026 14:00	02-09-2026 02:00	12:00	1:00 at PNQHWH	19:00
HYDH-PNQHWH-BWNDLH	Leg1	HYDH to PNQHWH	01-09-2026 02:00	01-09-2026 15:00	13:00	Origin	25:00
HYDH-PNQHWH-BWNDLH	Leg2	PNQHWH to BWNDLH	01-09-2026 22:30	02-09-2026 03:00	4:30	7:30 at PNQHWH	25:00
CCUH-HOWDG-PATH-DELAP	Leg1	CCUH to HOWDG	01-09-2026 01:00	01-09-2026 02:00	1:00	Origin	46:30
CCUH-HOWDG-PATH-DELAP	Leg2	HOWDG to PATH	01-09-2026 03:00	01-09-2026 18:00	15:00	1:00 at HOWDG	46:30
CCUH-HOWDG-PATH-DELAP	Leg3	PATH to DELAP	02-09-2026 19:00	03-09-2026 23:30	28:30	1:00 at PATH	46:30
DELAP-PATH-CCUH	Leg1	DELAP to PATH	01-09-2026 03:00	02-09-2026 05:00	26:00	Origin	43:00
DELAP-PATH-CCUH	Leg2	PATH to CCUH	02-09-2026 06:00	02-09-2026 22:00	16:00	1:00 at PATH	43:00
DELAP-BHOH-INDH	Leg1	DELAP to BHOH	01-09-2026 04:30	02-09-2026 01:00	20:30	Origin	28:30
DELAP-BHOH-INDH	Leg2	BHOH to INDH	02-09-2026 04:00	02-09-2026 09:00	5:00	3:00 at BHOH	28:30
INDH-BHOH-GWLH-DELAP	Leg1	INDH to BHOH	01-09-2026 23:30	02-09-2026 04:30	5:00	Origin	27:30
INDH-BHOH-GWLH-DELAP	Leg2	BHOH to GWLH	02-09-2026 05:30	02-09-2026 16:30	11:00	1:00 at BHOH	27:30
INDH-BHOH-GWLH-DELAP	Leg3	GWLH to DELAP	02-09-2026 17:00	03-09-2026 03:00	10:00	0:30 at GWLH	27:30
PATH-VNS1	Leg1	PATH to VNS1	01-09-2026 23:30	02-09-2026 08:30	9:00	Origin	9:00
VNS1-PATH	Leg1	VNS1 to PATH	01-09-2026 23:30	02-09-2026 08:30	9:00	Origin	9:00
AGR1-MTHB-DELAP	Leg1	AGR1 to MTHB	01-09-2026 23:00	02-09-2026 01:00	2:00	Origin	6:00
AGR1-MTHB-DELAP	Leg2	MTHB to DELAP	02-09-2026 01:30	02-09-2026 05:00	3:30	0:30 at MTHB	6:00
DELAP-MTHB-AGR1	Leg1	DELAP to MTHB	01-09-2026 03:30	01-09-2026 07:00	3:30	Origin	9:00
DELAP-MTHB-AGR1	Leg2	MTHB to AGR1	01-09-2026 07:30	01-09-2026 09:00	1:30	0:30 at MTHB	9:00
ALGH-GZBH-DELAP	Leg1	ALGH to GZBH	01-09-2026 23:30	02-09-2026 02:00	2:30	Origin	4:30
ALGH-GZBH-DELAP	Leg2	GZBH to DELAP	02-09-2026 02:30	02-09-2026 04:00	1:30	0:30 at GZBH	4:30
DELAP-ALGH	Leg1	DELAP to ALGH	01-09-2026 04:30	01-09-2026 07:30	3:00	Origin	7:30
DELAP-GZBH-ALGH	Leg1	DELAP to GZBH	02-09-2026 05:00	02-09-2026 07:00	2:00	Origin	9:00
DELAP-GZBH-ALGH	Leg2	GZBH to ALGH	02-09-2026 07:30	02-09-2026 09:00	1:30	0:30 at GZBH	9:00
AMBH-DELAP	Leg1	AMBH to DELAP	01-09-2026 02:15	01-09-2026 06:45	4:30	Origin	6:45
DELAP-AMBH	Leg1	DELAP to AMBH	02-09-2026 00:00	02-09-2026 05:00	5:00	Origin	5:00
AMBH-PKLH-IXCH	Leg1	AMBH to PKLH	01-09-2026 07:30	01-09-2026 08:30	1:00	Origin	9:30
AMBH-PKLH-IXCH	Leg2	PKLH to IXCH	01-09-2026 09:00	01-09-2026 09:30	0:30	0:30 at PKLH	9:30
IXCH-AMBH	Leg1	IXCH to AMBH	01-09-2026 01:30	01-09-2026 02:30	1:00	Origin	2:30
AMBH-RJPH-LDHH-JLRH	Leg1	AMBH to RJPH	01-09-2026 06:30	01-09-2026 07:30	1:00	Origin	12:00
AMBH-RJPH-LDHH-JLRH	Leg2	RJPH to LDHH	01-09-2026 08:00	01-09-2026 10:00	2:00	0:30 at RJPH	12:00
AMBH-RJPH-LDHH-JLRH	Leg3	LDHH to JLRH	06-09-2026 10:30	06-09-2026 12:00	1:30	0:30 at LDHH	12:00
JLRH-LDHH-AMBH	Leg1	JLRH to LDHH	01-09-2026 22:30	02-09-2026 00:01	1:31	Origin	4:30
JLRH-LDHH-AMBH	Leg2	LDHH to AMBH	02-09-2026 01:00	02-09-2026 03:00	2:00	0:59 at LDHH	4:30
AMBH-KLKH	Leg1	AMBH to KLKH	01-09-2026 07:00	01-09-2026 08:30	1:30	Origin	8:30
KLKH-AMBH	Leg1	KLKH to AMBH	02-09-2026 01:00	02-09-2026 03:00	2:00	Origin	3:00
AMDH-AMDKKH-MUMH	Leg1	AMDH to AMDKKH	01-09-2026 22:00	01-09-2026 22:30	0:30	Origin	10:00
AMDH-AMDKKH-MUMH	Leg2	AMDKKH to MUMH	01-09-2026 23:00	02-09-2026 08:00	9:00	0:30 at AMDKKH	10:00
MUMH-VASAOH-AMDH	Leg1	MUMH to VASAOH	01-09-2026 23:00	02-09-2026 00:30	1:30	Origin	10:30
MUMH-VASAOH-AMDH	Leg2	VASAOH to AMDH	02-09-2026 00:40	02-09-2026 09:30	8:50	0:10 at VASAOH	10:30
ASRH-JLRH-DELAP	Leg1	ASRH to JLRH	01-09-2026 20:00	01-09-2026 22:00	2:00	Origin	11:00
ASRH-JLRH-DELAP	Leg2	JLRH to DELAP	01-09-2026 22:30	02-09-2026 07:00	8:30	0:30 at JLRH	11:00
DELAP-JLRH-ASRH	Leg1	DELAP to JLRH	02-09-2026 00:01	02-09-2026 08:30	8:29	Origin	11:00
DELAP-JLRH-ASRH	Leg2	JLRH to ASRH	02-09-2026 09:00	02-09-2026 11:00	2:00	0:30 at JLRH	11:00
BBSH-CTKH-JJPRH-BLSRB-HOWDG-CCUH	Leg1	BBSH to CTKH	01-09-2026 21:00	01-09-2026 22:30	1:30	Origin	16:00
BBSH-CTKH-JJPRH-BLSRB-HOWDG-CCUH	Leg2	CTKH to JJPRH	01-09-2026 23:00	02-09-2026 01:15	2:15	0:30 at CTKH	16:00
BBSH-CTKH-JJPRH-BLSRB-HOWDG-CCUH	Leg3	JJPRH to BLSRB	02-09-2026 01:45	02-09-2026 06:00	4:15	0:30 at JJPRH	16:00
BBSH-CTKH-JJPRH-BLSRB-HOWDG-CCUH	Leg4	BLSRB to HOWDG	02-09-2026 06:30	02-09-2026 11:30	5:00	0:30 at BLSRB	16:00
CCUH-HOWDG-BLSRB-JJPRH-CTKH-BBSH	Leg1	CCUH to HOWDG	01-09-2026 22:30	01-09-2026 23:30	1:00	Origin	14:00
CCUH-HOWDG-BLSRB-JJPRH-CTKH-BBSH	Leg2	HOWDG to BLSRB	01-09-2026 23:59	02-09-2026 05:30	5:31	0:29 at HOWDG	14:00
CCUH-HOWDG-BLSRB-JJPRH-CTKH-BBSH	Leg3	BLSRB to JJPRH	02-09-2026 06:00	02-09-2026 08:30	2:30	0:30 at BLSRB	14:00
CCUH-HOWDG-BLSRB-JJPRH-CTKH-BBSH	Leg4	JJPRH to CTKH	07-09-2026 09:00	07-09-2026 11:00	2:00	0:30 at JJPRH	14:00
CCUH-HOWDG-BLSRB-JJPRH-CTKH-BBSH	Leg5	CTKH to BBSH	15-09-2026 11:30	15-09-2026 12:30	1:00	0:30 at CTKH	14:00
BDQH-ANKH-SRTKDH-MUMH	Leg1	BDQH to ANKH	01-09-2026 22:00	01-09-2026 23:30	1:30	Origin	10:00
BDQH-ANKH-SRTKDH-MUMH	Leg2	ANKH to SRTKDH	01-09-2026 23:45	02-09-2026 02:00	2:15	0:15 at ANKH	10:00
BDQH-ANKH-SRTKDH-MUMH	Leg3	SRTKDH to MUMH	02-09-2026 02:30	02-09-2026 08:00	5:30	0:30 at SRTKDH	10:00
MUMH-VASAOH-SRTKDH-ANKH-BDQH	Leg1	MUMH to VASAOH	01-09-2026 23:30	02-09-2026 01:00	1:30	Origin	10:30
MUMH-VASAOH-SRTKDH-ANKH-BDQH	Leg2	VASAOH to SRTKDH	02-09-2026 01:10	02-09-2026 06:00	4:50	0:10 at VASAOH	10:30
BGHB-DELAP	Leg1	BGHB to DELAP	01-09-2026 23:00	02-09-2026 03:00	4:00	Origin	4:00
DELAP-BGHB	Leg1	DELAP to BGHB	01-09-2026 06:00	01-09-2026 07:30	1:30	Origin	7:30
BKLH-BDQH-ANKH-SRTKDH-MUMH	Leg1	BKLH to BDQH	01-09-2026 01:00	01-09-2026 03:00	2:00	Origin	14:00
BKLH-BDQH-ANKH-SRTKDH-MUMH	Leg2	BDQH to ANKH	01-09-2026 03:45	01-09-2026 05:30	1:45	0:45 at BDQH	14:00
BKLH-BDQH-ANKH-SRTKDH-MUMH	Leg3	ANKH to SRTKDH	01-09-2026 06:00	01-09-2026 08:30	2:30	0:30 at ANKH	14:00
BKLH-BDQH-ANKH-SRTKDH-MUMH	Leg4	SRTKDH to MUMH	15-09-2026 09:00	15-09-2026 14:00	5:00	0:30 at SRTKDH	14:00
MUMH-SRTKDH-BDQH-BKLH	Leg1	MUMH to SRTKDH	01-09-2026 04:00	01-09-2026 11:00	7:00	Origin	17:00
MUMH-SRTKDH-BDQH-BKLH	Leg2	SRTKDH to BDQH	01-09-2026 11:15	01-09-2026 14:15	3:00	0:15 at SRTKDH	17:00
BLRSH-HOSURH-SLMH-CJBH-COKAP	Leg1	BLRSH to HOSURH	01-09-2026 23:00	02-09-2026 00:30	1:30	Origin	14:00
BLRSH-HOSURH-SLMH-CJBH-COKAP	Leg2	HOSURH to SLMH	02-09-2026 01:00	02-09-2026 05:00	4:00	0:30 at HOSURH	14:00
BLRSH-HOSURH-SLMH-CJBH-COKAP	Leg3	SLMH to CJBH	02-09-2026 05:30	02-09-2026 09:00	3:30	0:30 at SLMH	14:00
BLRSH-HOSURH-SLMH-CJBH-COKAP	Leg4	CJBH to COKAP	16-09-2026 09:30	16-09-2026 13:00	3:30	0:30 at CJBH	14:00
COKAP-CJBH-SLMH-HOSURH-BLRSH	Leg1	COKAP to CJBH	01-09-2026 19:00	01-09-2026 23:00	4:00	Origin	15:30
COKAP-CJBH-SLMH-HOSURH-BLRSH	Leg2	CJBH to SLMH	01-09-2026 23:59	02-09-2026 03:30	3:31	0:59 at CJBH	15:30
COKAP-CJBH-SLMH-HOSURH-BLRSH	Leg3	SLMH to HOSURH	02-09-2026 04:00	02-09-2026 08:00	4:00	0:30 at SLMH	15:30
BLYH-DELAP	Leg1	BLYH to DELAP	09-09-2026 21:00	10-09-2026 06:30	9:30	Origin	9:30
BLYH-MBDH-DELAP	Leg1	BLYH to MBDH	01-09-2026 21:00	02-09-2026 00:30	3:30	Origin	9:30
BLYH-MBDH-DELAP	Leg2	MBDH to DELAP	02-09-2026 01:00	02-09-2026 06:30	5:30	0:30 at MBDH	9:30
DELAP-GZBH-MBDH-BLYH	Leg1	DELAP to GZBH	01-09-2026 02:00	01-09-2026 03:30	1:30	Origin	10:00
DELAP-GZBH-MBDH-BLYH	Leg2	GZBH to MBDH	01-09-2026 04:00	01-09-2026 07:00	3:00	0:30 at GZBH	10:00
DELAP-MBDH-BLYH	Leg1	DELAP to MBDH	03-09-2026 02:00	03-09-2026 08:00	6:00	Origin	11:45
DELAP-MBDH-BLYH	Leg2	MBDH to BLYH	03-09-2026 08:30	03-09-2026 11:45	3:15	0:30 at MBDH	11:45
BWNDH-BWNDLH-PNQHWH-PNQH	Leg1	BWNDH to BWNDLH	01-09-2026 22:30	01-09-2026 23:00	0:30	Origin	7:00
BWNDH-BWNDLH-PNQHWH-PNQH	Leg2	BWNDLH to PNQHWH	01-09-2026 23:15	02-09-2026 03:15	4:00	0:15 at BWNDLH	7:00
BWNDH-BWNDLH-PNQHWH-PNQH	Leg3	PNQHWH to PNQH	02-09-2026 04:15	02-09-2026 05:30	1:15	1:00 at PNQHWH	7:00
PNQH-PNQHWH-BWNDLH	Leg1	PNQH to PNQHWH	02-09-2026 00:01	02-09-2026 01:00	0:59	Origin	6:30
PNQH-PNQHWH-BWNDLH	Leg2	PNQHWH to BWNDLH	02-09-2026 03:30	02-09-2026 06:30	3:00	2:30 at PNQHWH	6:30
BWNDLH-PNQHWH	Leg1	BWNDLH to PNQHWH	15-09-2026 05:00	15-09-2026 10:00	5:00	Origin	10:00
CCUH-HOWDG-KGPRH-JSRH-RNC1	Leg1	CCUH to HOWDG	01-09-2026 23:00	02-09-2026 00:00	1:00	Origin	13:00
CCUH-HOWDG-KGPRH-JSRH-RNC1	Leg2	HOWDG to KGPRH	02-09-2026 00:30	02-09-2026 03:30	3:00	0:30 at HOWDG	13:00
CCUH-HOWDG-KGPRH-JSRH-RNC1	Leg3	KGPRH to JSRH	03-09-2026 04:00	03-09-2026 08:00	4:00	0:30 at KGPRH	13:00
CCUH-HOWDG-KGPRH-JSRH-RNC1	Leg4	JSRH to RNC1	05-09-2026 08:30	05-09-2026 12:00	3:30	0:30 at JSRH	13:00
RNC1-JSRH-KGPRH-HOWDG-CCUH	Leg1	RNC1 to JSRH	01-09-2026 22:00	02-09-2026 01:30	3:30	Origin	12:00
RNC1-JSRH-KGPRH-HOWDG-CCUH	Leg2	JSRH to KGPRH	02-09-2026 02:00	02-09-2026 05:30	3:30	0:30 at JSRH	12:00
RNC1-JSRH-KGPRH-HOWDG-CCUH	Leg3	KGPRH to HOWDG	02-09-2026 06:00	02-09-2026 08:00	2:00	0:30 at KGPRH	12:00
RNC1-JSRH-KGPRH-HOWDG-CCUH	Leg4	HOWDG to CCUH	05-09-2026 08:30	05-09-2026 10:00	1:30	0:30 at HOWDG	12:00
CHIH-SLMH-COKAP	Leg1	CHIH to SLMH	12-09-2026 23:30	13-09-2026 05:30	6:00	Origin	13:30
CHIH-SLMH-COKAP	Leg2	SLMH to COKAP	13-09-2026 06:30	13-09-2026 13:00	6:30	1:00 at SLMH	13:30
CHIH-VPMH-SLMH-PKDH-COKAP	Leg1	CHIH to VPMH	01-09-2026 23:30	02-09-2026 05:30	6:00	Origin	15:30
CHIH-VPMH-SLMH-PKDH-COKAP	Leg2	VPMH to SLMH	02-09-2026 06:30	02-09-2026 10:00	3:30	1:00 at VPMH	15:30
CHIH-VPMH-SLMH-PKDH-COKAP	Leg3	SLMH to PKDH	06-09-2026 10:30	06-09-2026 11:30	1:00	0:30 at SLMH	15:30
COKAP-SLMH-CHIH	Leg1	COKAP to SLMH	01-09-2026 19:00	02-09-2026 01:00	6:00	Origin	12:30
COKAP-SLMH-CHIH	Leg2	SLMH to CHIH	02-09-2026 01:30	02-09-2026 07:30	6:00	0:30 at SLMH	12:30
COKH-THRH-CJBH-TRPH1-ERDH	Leg1	COKH to THRH	01-09-2026 04:15	01-09-2026 05:15	1:00	Origin	11:00
COKH-THRH-CJBH-TRPH1-ERDH	Leg2	THRH to CJBH	01-09-2026 06:15	01-09-2026 08:45	2:30	1:00 at THRH	11:00
COKH-THRH-CJBH-TRPH1-ERDH	Leg3	CJBH to TRPH1	01-09-2026 09:00	01-09-2026 09:45	0:45	0:15 at CJBH	11:00
ERDH-TRPH1-CJBH-COKAP-COKH	Leg1	ERDH to TRPH1	01-09-2026 21:00	01-09-2026 22:00	1:00	Origin	6:45
ERDH-TRPH1-CJBH-COKAP-COKH	Leg2	TRPH1 to CJBH	01-09-2026 22:30	01-09-2026 23:15	0:45	0:30 at TRPH1	6:45
ERDH-TRPH1-CJBH-COKAP-COKH	Leg3	CJBH to COKAP	01-09-2026 23:45	02-09-2026 03:00	3:15	0:30 at CJBH	6:45
ERDH-TRPH1-CJBH-COKAP-COKH	Leg4	COKAP to COKH	02-09-2026 03:15	02-09-2026 03:45	0:30	0:15 at COKAP	6:45
DDNS-RRKH-GZBH-DELAP	Leg1	DDNS to RRKH	01-09-2026 23:00	02-09-2026 00:30	1:30	Origin	7:00
DDNS-RRKH-GZBH-DELAP	Leg2	RRKH to GZBH	02-09-2026 01:00	02-09-2026 04:00	3:00	0:30 at RRKH	7:00
DDNS-RRKH-GZBH-DELAP	Leg3	GZBH to DELAP	04-09-2026 04:15	04-09-2026 06:00	1:45	0:15 at GZBH	7:00
DELAP-GZBH-RRKH-DDNS	Leg1	DELAP to GZBH	01-09-2026 02:00	01-09-2026 03:30	1:30	Origin	10:00
DELAP-GZBH-RRKH-DDNS	Leg2	GZBH to RRKH	01-09-2026 04:00	01-09-2026 07:30	3:30	0:30 at GZBH	10:00
DELAP-GZBH-RRKH-DDNS	Leg3	RRKH to DDNS	01-09-2026 08:00	01-09-2026 10:00	2:00	0:30 at RRKH	10:00
DELAP-GZBH	Leg1	DELAP to GZBH	01-09-2026 05:00	01-09-2026 08:00	3:00	Origin	8:00
DELAP-SBDH-GZBH	Leg1	DELAP to SBDH	N/A	N/A		Origin	
DELAP-SBDH-GZBH	Leg2	SBDH to GZBH	N/A	N/A		0:00 at SBDH	
GZBH-DELAP	Leg1	GZBH to DELAP	01-09-2026 23:30	02-09-2026 01:00	1:30	Origin	1:30
GZBH-SBDH-DELAP	Leg1	GZBH to SBDH	01-09-2026 21:32	01-09-2026 22:15	0:43	Origin	23:45
GZBH-SBDH-DELAP	Leg2	SBDH to DELAP	01-09-2026 22:30	01-09-2026 23:45	1:15	0:15 at SBDH	23:45
DELAP-GZBH-MBDH-RUDH-HALDH	Leg1	DELAP to GZBH	01-09-2026 02:00	01-09-2026 03:30	1:30	Origin	11:00
DELAP-GZBH-MBDH-RUDH-HALDH	Leg2	GZBH to MBDH	01-09-2026 04:00	01-09-2026 07:00	3:00	0:30 at GZBH	11:00
DELAP-GZBH-MBDH-RUDH-HALDH	Leg3	MBDH to RUDH	16-09-2026 07:30	16-09-2026 09:30	2:00	0:30 at MBDH	11:00
DELAP-MBDH-RUDH-HALDH	Leg1	DELAP to MBDH	03-09-2026 01:30	03-09-2026 05:30	4:00	Origin	12:00
DELAP-MBDH-RUDH-HALDH	Leg2	MBDH to RUDH	03-09-2026 06:00	03-09-2026 08:30	2:30	0:30 at MBDH	12:00
DELAP-MBDH-RUDH-HALDH	Leg3	RUDH to HALDH	03-09-2026 09:00	03-09-2026 12:00	3:00	0:30 at RUDH	12:00
HALDH-RUDH-MBDH-GZBH-DELAP	Leg1	HALDH to RUDH	01-09-2026 20:30	01-09-2026 22:00	1:30	Origin	9:45
HALDH-RUDH-MBDH-GZBH-DELAP	Leg2	RUDH to MBDH	01-09-2026 23:00	02-09-2026 01:00	2:00	1:00 at RUDH	9:45
HALDH-RUDH-MBDH-GZBH-DELAP	Leg3	MBDH to GZBH	03-09-2026 01:30	03-09-2026 04:15	2:45	0:30 at MBDH	9:45
DELAP-RRKH-HRDH	Leg1	DELAP to RRKH	08-09-2026 02:00	08-09-2026 07:00	5:00	Origin	8:59
HRDH-RRKH-DELAP	Leg1	HRDH to RRKH	01-09-2026 23:00	02-09-2026 00:00	1:00	Origin	6:30
HRDH-RRKH-DELAP	Leg2	RRKH to DELAP	02-09-2026 00:30	02-09-2026 05:30	5:00	0:30 at RRKH	6:30
DELAP-RTQH-HSRH	Leg1	DELAP to RTQH	01-09-2026 04:30	01-09-2026 06:30	2:00	Origin	9:00
DELAP-RTQH-HSRH	Leg2	RTQH to HSRH	01-09-2026 07:00	01-09-2026 09:00	2:00	0:30 at RTQH	9:00
HSRH-RTQH-DELAP	Leg1	HSRH to RTQH	01-09-2026 21:00	02-09-2026 22:00	25:00	Origin	26:30
HSRH-RTQH-DELAP	Leg2	RTQH to DELAP	02-09-2026 22:30	02-09-2026 23:30	1:00	0:30 at RTQH	26:30
DELAP-AMBH-IXCH	Leg1	DELAP to AMBH	01-09-2026 03:30	01-09-2026 08:30	5:00	Origin	9:30
DELAP-AMBH-IXCH	Leg2	AMBH to IXCH	01-09-2026 09:00	01-09-2026 09:30	0:30	0:30 at AMBH	9:30
DELAP-IXCH	Leg1	DELAP to IXCH	01-09-2026 03:00	01-09-2026 08:30	5:30	Origin	8:30
IXCH-DELAP	Leg1	IXCH to DELAP	01-09-2026 00:30	01-09-2026 06:30	6:00	Origin	6:30
IXCH-PKLH-DELAP	Leg1	IXCH to PKLH	01-09-2026 20:30	01-09-2026 21:00	0:30	Origin	9:00
IXCH-PKLH-DELAP	Leg2	PKLH to DELAP	01-09-2026 23:30	02-09-2026 05:30	6:00	2:30 at PKLH	9:00
DELAP-LDHH-JLRH	Leg1	DELAP to LDHH	06-09-2026 00:30	06-09-2026 08:30	8:00	Origin	11:00
DELAP-LDHH-JLRH	Leg2	LDHH to JLRH	06-09-2026 09:30	06-09-2026 11:00	1:30	1:00 at LDHH	11:00
JPRBPH-JPRH-BEHH-DELAP	Leg1	JPRBPH to JPRH	03-09-2026 22:00	03-09-2026 22:30	0:30	Origin	7:30
JPRBPH-JPRH-BEHH-DELAP	Leg2	JPRH to BEHH	03-09-2026 23:00	04-09-2026 02:00	3:00	0:30 at JPRH	7:30
JPRBPH-JPRH-BEHH-DELAP	Leg3	BEHH to DELAP	04-09-2026 02:30	04-09-2026 05:30	3:00	0:30 at BEHH	7:30
DELAP-BEHH-JPRH	Leg1	DELAP to BEHH	01-09-2026 03:00	01-09-2026 06:30	3:30	Origin	9:00
DELAP-BEHH-JPRH	Leg2	BEHH to JPRH	01-09-2026 07:00	01-09-2026 09:00	2:00	0:30 at BEHH	9:00
DELAP-JPRH	Leg1	DELAP to JPRH	02-09-2026 00:00	02-09-2026 06:00	6:00	Origin	6:00
JPRH-BEHH-DELAP	Leg1	JPRH to BEHH	01-09-2026 22:00	02-09-2026 00:30	2:30	Origin	5:30
JPRH-BEHH-DELAP	Leg2	BEHH to DELAP	02-09-2026 00:45	02-09-2026 03:30	2:45	0:15 at BEHH	5:30
JPRH-DELAP	Leg1	JPRH to DELAP	01-09-2026 00:00	02-09-2026 06:00	30:00	Origin	30:00
JPRH-JPRBPH-DELAP	Leg1	JPRH to JPRBPH	04-09-2026 23:30	05-09-2026 00:01	0:31	Origin	7:00
JPRH-JPRBPH-DELAP	Leg2	JPRBPH to DELAP	05-09-2026 00:30	05-09-2026 06:30	6:00	0:29 at JPRBPH	7:00
DELAP-PKLH-KLKH	Leg1	DELAP to PKLH	01-09-2026 01:00	01-09-2026 07:00	6:00	Origin	9:30
DELAP-PKLH-KLKH	Leg2	PKLH to KLKH	01-09-2026 08:15	01-09-2026 09:30	1:15	1:15 at PKLH	9:30
KLKH-PKLH-DELAP	Leg1	KLKH to PKLH	01-09-2026 00:30	02-09-2026 01:30	25:00	Origin	30:00
KLKH-PKLH-DELAP	Leg2	PKLH to DELAP	04-09-2026 02:00	04-09-2026 06:30	4:30	0:30 at PKLH	30:00
DELAP-PNPH-KNLH	Leg1	DELAP to PNPH	01-09-2026 04:30	01-09-2026 07:00	2:30	Origin	9:00
DELAP-PNPH-KNLH	Leg2	PNPH to KNLH	01-09-2026 08:00	01-09-2026 09:00	1:00	1:00 at PNPH	9:00
KNLH-PNPH-DELAP	Leg1	KNLH to PNPH	01-09-2026 21:30	01-09-2026 23:30	2:00	Origin	5:30
KNLH-PNPH-DELAP	Leg2	PNPH to DELAP	01-09-2026 23:59	02-09-2026 03:00	3:01	0:29 at PNPH	5:30
DELAP-LDHH	Leg1	DELAP to LDHH	01-09-2026 00:30	01-09-2026 08:30	8:00	Origin	8:30
LDHH-DELAP	Leg1	LDHH to DELAP	01-09-2026 23:30	02-09-2026 07:00	7:30	Origin	7:30
DELAP-LKOH	Leg1	DELAP to LKOH	01-09-2026 23:59	02-09-2026 09:30	9:31	Origin	9:31
LKOH-DELAP	Leg1	LKOH to DELAP	01-09-2026 01:00	02-09-2026 12:00	35:00	Origin	35:00
DELAP-KNPKNB-LKOTP1	Leg1	DELAP to KNPKNB	01-09-2026 05:00	01-09-2026 16:00	11:00	Origin	19:00
DELAP-KNPKNB-LKOTP1	Leg2	KNPKNB to LKOTP1	01-09-2026 17:00	01-09-2026 19:00	2:00	1:00 at KNPKNB	19:00
DELAP-LKOTP1	Leg1	DELAP to LKOTP1	02-09-2026 03:00	03-09-2026 12:00	33:00	Origin	33:00
LKOTP1-DELAP	Leg1	LKOTP1 to DELAP	03-09-2026 16:00	04-09-2026 03:00	11:00	Origin	11:00
LKOTP1-KNPKNB-DELAP	Leg1	LKOTP1 to KNPKNB	01-09-2026 02:00	01-09-2026 04:30	2:30	Origin	16:00
LKOTP1-KNPKNB-DELAP	Leg2	KNPKNB to DELAP	01-09-2026 05:30	01-09-2026 16:00	10:30	1:00 at KNPKNB	16:00
DELAP-GZBH-MRTH	Leg1	DELAP to GZBH	01-09-2026 05:00	01-09-2026 06:30	1:30	Origin	8:30
DELAP-GZBH-MRTH	Leg2	GZBH to MRTH	01-09-2026 07:00	01-09-2026 08:30	1:30	0:30 at GZBH	8:30
MRTH-GZBH-DELAP	Leg1	MRTH to GZBH	01-09-2026 23:55	02-09-2026 01:00	1:05	Origin	3:35
MRTH-GZBH-DELAP	Leg2	GZBH to DELAP	02-09-2026 01:30	02-09-2026 03:30	2:00	0:30 at GZBH	3:35
DELAP-RRKH-HRDH-RKSH	Leg1	DELAP to RRKH	01-09-2026 03:00	02-09-2026 06:00	27:00	Origin	30:00
DELAP-RRKH-HRDH-RKSH	Leg2	RRKH to HRDH	06-09-2026 06:30	05-09-2026 08:30	-22:00	0:30 at RRKH	30:00
DELAP-SBDH	Leg1	DELAP to SBDH	N/A	N/A		Origin	
SBDH-DELAP	Leg1	SBDH to DELAP	N/A	N/A		Origin	
DELAP-SNP2-SNPH	Leg1	DELAP to SNP2	01-09-2026 05:00	01-09-2026 06:30	1:30	Origin	8:00
DELAP-SNP2-SNPH	Leg2	SNP2 to SNPH	01-09-2026 07:30	01-09-2026 08:00	0:30	1:00 at SNP2	8:00
SNPH-SNP2-DELAP	Leg1	SNPH to SNP2	01-09-2026 22:00	01-09-2026 23:00	1:00	Origin	3:30
SNPH-SNP2-DELAP	Leg2	SNP2 to DELAP	01-09-2026 23:30	02-09-2026 01:30	2:00	0:30 at SNP2	3:30
DELAP-MZNH-SREH	Leg1	DELAP to MZNH	01-09-2026 04:30	01-09-2026 08:30	4:00	Origin	10:00
DELAP-MZNH-SREH	Leg2	MZNH to SREH	01-09-2026 09:00	01-09-2026 10:00	1:00	0:30 at MZNH	10:00
SREH-MZNH-DELAP	Leg1	SREH to MZNH	01-09-2026 22:30	01-09-2026 23:55	1:25	Origin	27:20
SREH-MZNH-DELAP	Leg2	MZNH to DELAP	01-09-2026 00:10	02-09-2026 03:30	27:20	-23:45 at MZNH	27:20
DELAP-KNPKNB-IXD1-VNSTPT-VNS1	Leg1	DELAP to KNPKNB	04-09-2026 03:00	05-09-2026 14:00	35:00	Origin	45:20
DELAP-KNPKNB-IXD1-VNSTPT-VNS1	Leg2	KNPKNB to IXD1	05-09-2026 15:00	05-09-2026 20:00	5:00	1:00 at KNPKNB	45:20
DELAP-KNPKNB-IXD1-VNSTPT-VNS1	Leg3	IXD1 to VNSTPT	05-09-2026 21:00	06-09-2026 00:00	3:00	1:00 at IXD1	45:20
DELAP-KNPKNB-IXD1-VNSTPT-VNS1	Leg4	VNSTPT to VNS1	06-09-2026 00:15	06-09-2026 00:20	0:05	0:15 at VNSTPT	45:20
VNS1-VNSTPT-IXD1-KNPKNB-DELAP	Leg1	VNS1 to VNSTPT	01-09-2026 23:00	01-09-2026 23:30	0:30	Origin	47:59
VNS1-VNSTPT-IXD1-KNPKNB-DELAP	Leg2	VNSTPT to IXD1	01-09-2026 00:00	02-09-2026 02:30	26:30	-23:30 at VNSTPT	47:59
VNS1-VNSTPT-IXD1-KNPKNB-DELAP	Leg3	IXD1 to KNPKNB	04-09-2026 03:00	04-09-2026 07:00	4:00	0:30 at IXD1	47:59
DELAP-IXD1-VNSTPT	Leg1	DELAP to IXD1	04-09-2026 11:00	05-09-2026 23:00	36:00	Origin	36:00
DELAP-IXD1-VNSTPT	Leg2	IXD1 to VNSTPT	05-09-2026 01:00	05-09-2026 07:00	6:00	-22:00 at IXD1	36:00
DELAP-KNPKNB-IXD1-VNSTPT	Leg1	DELAP to KNPKNB	02-09-2026 11:00	03-09-2026 22:00	35:00	Origin	35:00
DELAP-KNPKNB-IXD1-VNSTPT	Leg2	KNPKNB to IXD1	03-09-2026 22:30	03-09-2026 03:00	-19:30	0:30 at KNPKNB	35:00
DELAP-KNPKNB-IXD1-VNSTPT	Leg3	IXD1 to VNSTPT	07-09-2026 03:30	07-09-2026 07:00	3:30	0:30 at IXD1	35:00
GZBH-MBDH-BLYH-LKOTP1	Leg1	GZBH to MBDH	02-09-2026 23:00	03-09-2026 02:30	3:30	Origin	13:30
GZBH-MBDH-BLYH-LKOTP1	Leg2	MBDH to BLYH	03-09-2026 03:00	03-09-2026 05:00	2:00	0:30 at MBDH	13:30
GZBH-MBDH-BLYH-LKOTP1	Leg3	BLYH to LKOTP1	03-09-2026 05:30	03-09-2026 12:30	7:00	0:30 at BLYH	13:30
LKOTP1-BLYH-MBDH-GZBH	Leg1	LKOTP1 to BLYH	01-09-2026 00:30	02-09-2026 06:30	30:00	Origin	37:30
LKOTP1-BLYH-MBDH-GZBH	Leg2	BLYH to MBDH	11-09-2026 07:00	11-09-2026 10:00	3:00	0:30 at BLYH	37:30
GZBH-NDAH-NDAPH2	Leg1	GZBH to NDAH	N/A	N/A		Origin	
GZBH-NDAH-NDAPH2	Leg2	NDAH to NDAPH2	N/A	N/A		0:00 at NDAH	
NDAPH2-NDAH-GZBH	Leg1	NDAPH2 to NDAH	N/A	N/A		Origin	
NDAPH2-NDAH-GZBH	Leg2	NDAH to GZBH	N/A	N/A		0:00 at NDAH	
MUMDAH-MUMTCS-MUMGTK-MUMSPD-PNQHWH	Leg1	MUMDAH to MUMTCS	01-09-2026 21:00	01-09-2026 22:15	1:15	Origin	6:30
MUMDAH-MUMTCS-MUMGTK-MUMSPD-PNQHWH	Leg2	MUMTCS to MUMGTK	01-09-2026 22:30	01-09-2026 23:00	0:30	0:15 at MUMTCS	6:30
MUMDAH-MUMTCS-MUMGTK-MUMSPD-PNQHWH	Leg3	MUMGTK to MUMSPD	01-09-2026 23:15	02-09-2026 00:01	0:46	0:15 at MUMGTK	6:30
MUMDAH-MUMTCS-MUMGTK-MUMSPD-PNQHWH	Leg4	MUMSPD to PNQHWH	02-09-2026 00:30	02-09-2026 03:30	3:00	0:29 at MUMSPD	6:30
MUMFORT -MUMLWP-MUMH-PNQHWH	Leg1	MUMFORT  to MUMLWP	01-09-2026 21:15	01-09-2026 21:50	0:35	Origin	5:15
MUMFORT -MUMLWP-MUMH-PNQHWH	Leg2	MUMLWP to MUMH	01-09-2026 22:00	01-09-2026 22:45	0:45	0:10 at MUMLWP	5:15
MUMFORT -MUMLWP-MUMH-PNQHWH	Leg3	MUMH to PNQHWH	02-09-2026 23:15	03-09-2026 02:30	3:15	0:30 at MUMH	5:15
MUMH-NSKH	Leg1	MUMH to NSKH	01-09-2026 05:00	01-09-2026 09:00	4:00	Origin	9:00
NSKH-MUMH	Leg1	NSKH to MUMH	01-09-2026 22:30	02-09-2026 03:00	4:30	Origin	4:30
MUMH-KHPH-PNQLH-PNQHWH-PNQH	Leg1	MUMH to KHPH	01-09-2026 02:30	01-09-2026 03:45	1:15	Origin	9:00
MUMH-KHPH-PNQLH-PNQHWH-PNQH	Leg2	KHPH to PNQLH	01-09-2026 04:00	01-09-2026 04:15	0:15	0:15 at KHPH	9:00
MUMH-KHPH-PNQLH-PNQHWH-PNQH	Leg3	PNQLH to PNQHWH	01-09-2026 04:45	01-09-2026 05:45	1:00	0:30 at PNQLH	9:00
PNQH-PNQBH-PNQPB-PNQLH-KHPH-MUMH	Leg1	PNQH to PNQBH	01-09-2026 22:30	01-09-2026 23:00	0:30	Origin	5:30
PNQH-PNQBH-PNQPB-PNQLH-KHPH-MUMH	Leg2	PNQBH to PNQPB	08-09-2026 23:10	08-09-2026 23:25	0:15	0:10 at PNQBH	5:30
PNQHWH-MUMH	Leg1	PNQHWH to MUMH	01-09-2026 03:00	01-09-2026 06:15	3:15	Origin	6:15
MUMH-VPIH	Leg1	MUMH to VPIH	01-09-2026 05:30	02-09-2026 09:00	27:30	Origin	27:30
VPIH-MUMH	Leg1	VPIH to MUMH	01-09-2026 23:00	02-09-2026 03:30	4:30	Origin	4:30
PNQHWH-MUMSPD	Leg1	PNQHWH to MUMSPD	01-09-2026 05:00	01-09-2026 09:00	4:00	Origin	9:00"""

ALL_PORTAL_MODULES = [
    "🏠 Executive Pulse",
    "📊 Operations Summary",
    "🚚 Vendor Performance",
    "💳 Payment Dashboard",
    "📱 Communication Hub",
    "💰 Network Utilization",
    "📝 Today's Call Action Plan",
    "🧭 Scheduled Route Master",
    "🗂️ All Trips & Additional/Manual Audit",
    "🎯 My Task & Focus Hub",
    "🤖 AI Analyst & Learning Hub",
    "🔐 User & Access Control",
    "🧩 Module Code Manager"
]

ADMIN_ONLY_MODULES = {"🎯 My Task & Focus Hub", "🤖 AI Analyst & Learning Hub", "🔐 User & Access Control", "🧩 Module Code Manager"}
STANDARD_MODULES = [m for m in ALL_PORTAL_MODULES if m not in ADMIN_ONLY_MODULES]

# Pre-defined National Route Pairs for Communication Hub
NATIONAL_ROUTE_PAIRS = {
    "HYDH-PNQHWH-BWNDLH": ["HYDH-PNQHWH-BWNDLH", "BWNDLH-PNQHWH-HYDH"],
    "PATH-VNS1": ["PATH-VNS1", "VNS1-PATH"],
    "BLRSH-HYDH-NGPLAVA-DELAP": ["BLRSH-HYDH-NGPLAVA-DELAP", "DELAP-NGPLAVA-HYDH-BLRSH"],
    "BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH": ["BWNDLH-PNQHWH-BLRSH-HOSURH-CHIH", "CHIH-HOSURH-BLRSH-PNQHWH-BWNDLH"],
    "BWNDLH-NGPLAVA-RAIH-HOWDG": ["BWNDLH-NGPLAVA-RAIH-HOWDG", "HOWDG-RAIH-NGPLAVA-BWNDLH"],
    "DELAP-PATH-CCUH": ["DELAP-PATH-CCUH", "CCUH-HOWDG-PATH-DELAP"],
    "DELAP-BKLH-BWNDLH": ["DELAP-BKLH-BWNDLH", "BWNDLH-DELAP", "BWNDLH-BKLH-DELAP"],
    "DELAP-JPRH-BKLH": ["DELAP-JPRH-BKLH", "BKLH-JPRH-DELAP"],
    "DELAP-BHOH-INDH": ["DELAP-BHOH-INDH", "INDH-BHOH-GWLH-DELAP"]
}

# Undesirable / Backend columns to strip from final downloaded Excel reports
JUNK_EXCEL_COLS = [
    'Zone', 'VehicleType', 'ReplaceVehicleNo', 'ContractTypeDesc', 'Loaded_wt',
    'MCD_StartYear', 'MCD_StartWeek', 'unloadwt', 'CD_FromBranch_Clean',
    'RPTBranchcode_Clean', 'Route Code_x', 'Route Branch Code_x', 'Dep_Route_Day',
    'Sch_Dep_Time_Raw', 'Route Code', 'Route Branch Code_y', 'Arr_Route_Day',
    'Sch_Arr_Time_Raw', 'Dep_Status', 'Arr_Status', 'Given_Secs', 'Actual_Secs',
    'Given Driving Hours_Raw', 'Actual Driving Hours_Raw', 'Delay Hours_Raw',
    'MCD_StartDate_DT', 'Date_DT', 'Leg_Num', 'E2E_Pair', 'OO_Cnt', 'LO_Cnt',
    'OL_Cnt', 'LL_Cnt', 'Ontime_Dep_IT_Cnt', 'Late_Dep_IT_Cnt', 'Ontime_Cnt',
    'Late_Cnt', 'Transit_Cnt', 'Sort_Pct', 'MergeKey', 'LKP_ROUTE', 'LKP_TYPE',
    'LKP_FROM', 'LKP_TO', 'Final_From', 'Final_To', 'Total_Cap_Raw',
    'Trip_Rate_Str', 'RO Name Clean', 'Late Dep', 'Late Arr', 'Missing',
    'Scheduled TAT Till Destination', 'Actual TAT Till Destination',
    'Overall Remark', 'MCD_EndDate', 'Origin', 'Destination', 'Region',
    'MCD_Created_By', 'RowKey', 'SortKey_Temp', 'Is_Single_Trip'
]

def get_ist_now():
    return datetime.datetime.utcnow() + datetime.timedelta(hours=5, minutes=30)

# ==========================================
# 2. DYNAMIC USER & ACCESS MANAGEMENT DB
# ==========================================
DEFAULT_USERS_SEED = {
    "admin": {
        "pass": "9211213",
        "role": "Admin",
        "label": "Master Admin",
        "active": True,
        "all_vendors": True,
        "vendors": [],
        "modules": ALL_PORTAL_MODULES
    },
    "admin2": {
        "pass": "1234",
        "role": "Admin",
        "label": "Operations Admin",
        "active": True,
        "all_vendors": True,
        "vendors": [],
        "modules": STANDARD_MODULES
    },
    "user": {
        "pass": "5272",
        "role": "User",
        "label": "Standard User",
        "active": True,
        "all_vendors": True,
        "vendors": [],
        "modules": STANDARD_MODULES
    },
    "EWL": {
        "pass": "1234",
        "role": "Vendor",
        "label": "E Wheels & Logistics",
        "active": True,
        "all_vendors": False,
        "vendors": ["E WHEELS AND LOGISTICS", "AAGFE8904K-E WHEELS AND LOGISTICS"],
        "modules": ["🚚 Vendor Performance"]
    },
    "MRT": {
        "pass": "1234",
        "role": "Vendor",
        "label": "Mehtaroad India Transport",
        "active": True,
        "all_vendors": False,
        "vendors": ["MEHTAROAD INDIA TRANSPORT PRIVATE LIMITED", "MEHTAROAD"],
        "modules": ["🚚 Vendor Performance"]
    },
    "vandna": {
        "pass": "1234",
        "role": "Vendor",
        "label": "Vandna Motors",
        "active": True,
        "all_vendors": False,
        "vendors": ["VANDNA MOTORS", "AAOFV8863G-VANDNA MOTORS"],
        "modules": ["🚚 Vendor Performance"]
    },
    "TEJAS": {
        "pass": "1234",
        "role": "Vendor",
        "label": "Tejas Cargo India Pvt Ltd",
        "active": True,
        "all_vendors": False,
        "vendors": ["TEJAS CARGO INDIA PVT LTD", "TEJAS"],
        "modules": ["🚚 Vendor Performance"]
    }
}

def load_users_db():
    path = FILE_MAP["USERS_DB"]
    db = {}
    loaded_u = _read_json_fast(path, dict)
    db = {k: dict(v) for k, v in loaded_u.items()} if isinstance(loaded_u, dict) else {}
    
    changed = False
    for u_k, u_v in DEFAULT_USERS_SEED.items():
        if u_k not in db:
            db[u_k] = u_v.copy()
            changed = True
        else:
            # Ensure all required keys exist
            for field_k, field_v in u_v.items():
                if field_k not in db[u_k]:
                    db[u_k][field_k] = field_v
                    changed = True

    # Give the seeded standard accounts access to the newly added default modules
    # when they still have the original standard-module set. Custom permissions stay intact.
    legacy_sets = [
        {
            "📊 Operations Summary", "🚚 Vendor Performance", "💳 Payment Dashboard",
            "📱 Communication Hub", "💰 Network Utilization", "📝 Today's Call Action Plan"
        },
        {
            "📊 Operations Summary", "🚚 Vendor Performance", "💳 Payment Dashboard",
            "📱 Communication Hub", "💰 Network Utilization", "📝 Today's Call Action Plan",
            "🧭 Scheduled Route Master"
        },
        {
            "📊 Operations Summary", "🚚 Vendor Performance", "💳 Payment Dashboard",
            "📱 Communication Hub", "💰 Network Utilization", "📝 Today's Call Action Plan",
            "🧭 Scheduled Route Master", "🗂️ All Trips & Additional/Manual Audit"
        }
    ]
    for seeded_id in ("admin2", "user"):
        if seeded_id in db and set(db[seeded_id].get("modules", [])) in legacy_sets:
            db[seeded_id]["modules"] = STANDARD_MODULES
            changed = True

    # Remove retired '⚠️ Overall Issues' from any existing user profiles cleanly
    for _uk, _uv in db.items():
        if isinstance(_uv, dict) and isinstance(_uv.get("modules"), list) and "⚠️ Overall Issues" in _uv["modules"]:
            _uv["modules"] = [m for m in _uv["modules"] if m != "⚠️ Overall Issues"]
            changed = True

    # Always guarantee master 'admin' has full access
    db["admin"]["role"] = "Admin"
    db["admin"]["active"] = True
    db["admin"]["all_vendors"] = True
    db["admin"]["modules"] = ALL_PORTAL_MODULES

    if changed or not os.path.exists(path):
        save_users_db(db)
    return db

def save_users_db(db_dict):
    _write_json_fast(FILE_MAP["USERS_DB"], db_dict)

USERS_DB = load_users_db()

ISSUE_LINK_KEY_PATH = os.path.join(DATA_DIR, ".overall_issues_link_key")

@st.cache_resource(show_spinner=False)
def _get_issue_link_key():
    """Return a private signing key used only for short-lived issue-detail links."""
    try:
        with open(ISSUE_LINK_KEY_PATH, 'rb') as key_file:
            key = key_file.read()
        if len(key) >= 32:
            return key
    except OSError:
        pass
    key = os.urandom(32)
    try:
        with open(ISSUE_LINK_KEY_PATH, 'xb') as key_file:
            key_file.write(key)
        return key
    except FileExistsError:
        with open(ISSUE_LINK_KEY_PATH, 'rb') as key_file:
            return key_file.read()

def create_ops_remark_access_token(username):
    """Create a 15-minute signed token scoped to Operations Summary Remark raw drill-down."""
    user = USERS_DB.get(username, {})
    if not user or not user.get('active', True):
        return ''
    if username != 'admin' and '📊 Operations Summary' not in user.get('modules', []):
        return ''
    now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
    cached = st.session_state.get('_ops_remark_link_token')
    if cached and cached[0] == username and cached[1] > now + 60:
        return cached[2]
    payload = json.dumps({
        'user': username,
        'scope': 'ops-remark-raw',
        'expires': now + 900
    }, separators=(',', ':')).encode('utf-8')
    encoded = base64.urlsafe_b64encode(payload).decode('ascii').rstrip('=')
    signature = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    token = f'{encoded}.{signature}'
    st.session_state['_ops_remark_link_token'] = (username, now + 900, token)
    return token

def verify_ops_remark_access_token(token):
    if not token or '.' not in token:
        return None
    encoded, supplied_signature = token.rsplit('.', 1)
    expected_signature = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(supplied_signature, expected_signature):
        return None
    try:
        padded = encoded + ('=' * (-len(encoded) % 4))
        payload = json.loads(base64.urlsafe_b64decode(padded.encode('ascii')).decode('utf-8'))
        username = str(payload.get('user', ''))
        user = USERS_DB.get(username, {})
        now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
        if payload.get('scope') != 'ops-remark-raw' or int(payload.get('expires', 0)) < now:
            return None
        if not user or not user.get('active', True):
            return None
        if username != 'admin' and '📊 Operations Summary' not in user.get('modules', []):
            return None
        return username
    except Exception:
        return None

def create_vendor_perf_access_token(username):
    """Create a 15-minute signed token scoped to Vendor Performance raw drill-down."""
    user = USERS_DB.get(username, {})
    if not user or not user.get('active', True):
        return ''
    if username != 'admin' and '🚚 Vendor Performance' not in user.get('modules', []):
        return ''
    now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
    cached = st.session_state.get('_ven_perf_link_token')
    if cached and cached[0] == username and cached[1] > now + 60:
        return cached[2]
    payload = json.dumps({
        'user': username,
        'scope': 'ven-perf-raw',
        'expires': now + 900
    }, separators=(',', ':')).encode('utf-8')
    encoded = base64.urlsafe_b64encode(payload).decode('ascii').rstrip('=')
    signature = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    token = f'{encoded}.{signature}'
    st.session_state['_ven_perf_link_token'] = (username, now + 900, token)
    return token

def verify_vendor_perf_access_token(token):
    if not token or '.' not in token:
        return None
    encoded, supplied_signature = token.rsplit('.', 1)
    expected_signature = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(supplied_signature, expected_signature):
        return None
    try:
        padded = encoded + ('=' * (-len(encoded) % 4))
        payload = json.loads(base64.urlsafe_b64decode(padded.encode('ascii')).decode('utf-8'))
        username = str(payload.get('user', ''))
        user = USERS_DB.get(username, {})
        now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
        if payload.get('scope') != 'ven-perf-raw' or int(payload.get('expires', 0)) < now:
            return None
        if not user or not user.get('active', True):
            return None
        if username != 'admin' and '🚚 Vendor Performance' not in user.get('modules', []):
            return None
        return username
    except Exception:
        return None

def _get_qp_str(key, default=""):
    """Clean query-param reader without deprecated st.experimental_* calls."""
    try:
        val = st.query_params.get(key, default)
        if isinstance(val, (list, tuple)):
            return str(val[0]) if val else str(default)
        return str(val) if val is not None else str(default)
    except Exception:
        return str(default)

def create_persistent_session_token(username):
    """Create a 12-hour HMAC-signed session token so F5 refresh does not log the user out."""
    user = USERS_DB.get(username, {})
    if not user or not user.get('active', True):
        return ''
    now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
    payload = json.dumps({
        'user': username,
        'scope': 'portal-session',
        'expires': now + 43200
    }, separators=(',', ':')).encode('utf-8')
    encoded = base64.urlsafe_b64encode(payload).decode('ascii').rstrip('=')
    signature = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    return f'{encoded}.{signature}'

def verify_persistent_session_token(token):
    if not token or '.' not in token:
        return None
    encoded, supplied_sig = token.rsplit('.', 1)
    expected_sig = hmac.new(_get_issue_link_key(), encoded.encode('ascii'), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(supplied_sig, expected_sig):
        return None
    try:
        padded = encoded + ('=' * (-len(encoded) % 4))
        payload = json.loads(base64.urlsafe_b64decode(padded.encode('ascii')).decode('utf-8'))
        username = str(payload.get('user', ''))
        user = USERS_DB.get(username, {})
        now = int(datetime.datetime.now(datetime.timezone.utc).timestamp())
        if payload.get('scope') != 'portal-session' or int(payload.get('expires', 0)) < now:
            return None
        if not user or not user.get('active', True):
            return None
        return username
    except Exception:
        return None

def rotate_overall_issue_link_key():
    """Revoke active session & drill-down links when the user logs out."""
    try:
        with open(ISSUE_LINK_KEY_PATH, 'wb') as key_file:
            key_file.write(os.urandom(32))
        _get_issue_link_key.clear()
        st.session_state.pop('_overall_issue_link_token', None)
        st.session_state.pop('_ops_remark_link_token', None)
        st.session_state.pop('_ven_perf_link_token', None)
        try:
            if 'sid' in st.query_params:
                del st.query_params['sid']
        except Exception:
            pass
    except OSError:
        logging.warning('Could not rotate Overall Issues link key during logout.')

if 'logged_in' not in st.session_state:
    st.session_state['logged_in'] = False
if 'role' not in st.session_state:
    st.session_state['role'] = None
if 'username' not in st.session_state:
    st.session_state['username'] = None
if 'allowed_vendors' not in st.session_state:
    st.session_state['allowed_vendors'] = []
if 'all_vendors' not in st.session_state:
    st.session_state['all_vendors'] = True
if 'allowed_modules' not in st.session_state:
    st.session_state['allowed_modules'] = []

# Signed, expiring links let a logged-in user open Ops/Vendor raw drill-downs
# or keep their session active across browser refreshes.
incoming_ops_raw_flag = _get_qp_str('ops_raw', '')
incoming_ops_token = _get_qp_str('ops_auth', '')
incoming_ven_raw_flag = _get_qp_str('ven_raw', '')
incoming_ven_token = _get_qp_str('ven_auth', '')
incoming_sid_token = _get_qp_str('sid', '')
if not st.session_state['logged_in']:
    token_user = None
    if incoming_ops_raw_flag == '1':
        token_user = verify_ops_remark_access_token(incoming_ops_token)
    elif incoming_ven_raw_flag == '1':
        token_user = verify_vendor_perf_access_token(incoming_ven_token)
    elif incoming_sid_token:
        token_user = verify_persistent_session_token(incoming_sid_token)
    if token_user:
        token_user_data = USERS_DB[token_user]
        st.session_state['logged_in'] = True
        st.session_state['username'] = token_user
        st.session_state['role'] = token_user_data.get('role', 'User')
        st.session_state['all_vendors'] = token_user_data.get('all_vendors', True)
        st.session_state['allowed_vendors'] = token_user_data.get('vendors', [])
        st.session_state['allowed_modules'] = token_user_data.get('modules', STANDARD_MODULES)
        st.session_state['user_label'] = token_user_data.get('label', token_user)

if not st.session_state['logged_in']:
    st.markdown("<br><br><br>", unsafe_allow_html=True)
    st.markdown("<h1 style='text-align: center; color: #60A5FA; font-size: 3rem;'>🚀 Trackon Command Center</h1>", unsafe_allow_html=True)
    st.markdown("<h3 style='text-align: center; color: #94A3B8; font-weight: 400;'>Enterprise Logistics & Fleet Operations Portal</h3>", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns([1, 1, 1])
    with col2:
        with st.form("login_form"):
            st.markdown("#### 🔒 Secure Access")
            username_in = st.text_input("Username").strip()
            password_in = st.text_input("Password", type="password").strip()
            submit = st.form_submit_button("Authenticate", width="stretch")
            
            if submit:
                USERS_DB = load_users_db()
                matched_user = None
                for u_key, u_info in USERS_DB.items():
                    if u_key.lower() == username_in.lower() and str(u_info.get("pass", "")) == password_in:
                        matched_user = (u_key, u_info)
                        break
                
                if matched_user:
                    u_id, u_data = matched_user
                    if not u_data.get("active", True):
                        st.error("🚫 Your account has been disabled by the Administrator.")
                    else:
                        st.session_state['logged_in'] = True
                        st.session_state['username'] = u_id
                        st.session_state['role'] = u_data.get('role', 'User')
                        st.session_state['all_vendors'] = u_data.get('all_vendors', True)
                        st.session_state['allowed_vendors'] = u_data.get('vendors', [])
                        st.session_state['allowed_modules'] = u_data.get('modules', STANDARD_MODULES)
                        st.session_state['user_label'] = u_data.get('label', u_id)
                        try:
                            st.query_params['sid'] = create_persistent_session_token(u_id)
                        except Exception:
                            pass
                        log_user_activity(u_id, "Login", f"Role: {u_data.get('role', 'User')}")
                        st.rerun()
                else:
                    st.error("❌ Invalid Credentials. Access Denied.")
    st.stop()

# Refresh live session permissions from DB on each run so Admin edits apply immediately
curr_u = st.session_state.get('username')
if curr_u and curr_u in USERS_DB:
    if not USERS_DB[curr_u].get('active', True) and curr_u != 'admin':
        st.session_state['logged_in'] = False
        st.rerun()
    st.session_state['role'] = USERS_DB[curr_u].get('role', 'User')
    st.session_state['all_vendors'] = USERS_DB[curr_u].get('all_vendors', True)
    st.session_state['allowed_vendors'] = USERS_DB[curr_u].get('vendors', [])
    st.session_state['allowed_modules'] = USERS_DB[curr_u].get('modules', STANDARD_MODULES)
    st.session_state['user_label'] = USERS_DB[curr_u].get('label', curr_u)

# ==========================================
# 3. HELPER FUNCTIONS & VENDOR NORMALIZATION
# ==========================================
def normalize_vendor_name(val):
    """
    Combines duplicate vendor names with PAN prefixes (like AAGFE8904K-E WHEELS AND LOGISTICS
    and E WHEELS AND LOGISTICS) into a single clean canonical vendor name.
    """
    if pd.isna(val):
        return ""
    s = str(val).strip().upper()
    if s in ["", "NAN", "NONE"]:
        return ""
    s = re.sub(r'^[A-Z]{5}[0-9]{4}[A-Z]\s*-\s*', '', s).strip()
    if "E WHEELS" in s:
        return "E WHEELS AND LOGISTICS"
    if "VANDNA MOTORS" in s:
        return "VANDNA MOTORS"
    if "MEHTAROAD" in s:
        return "MEHTAROAD INDIA TRANSPORT PRIVATE LIMITED"
    if "TEJAS CARGO" in s:
        return "TEJAS CARGO INDIA PVT LTD"
    return s

@st.cache_data(show_spinner=False, max_entries=8)
def normalize_vendor_column_cached(frame, column):
    """Normalize repeated vendor labels once per workbook version/frame."""
    result = frame.copy()
    if column in result.columns and not result.empty:
        source = result[column].fillna('').astype(str)
        mapping = {value: normalize_vendor_name(value) for value in source.unique()}
        result[column] = source.map(mapping)
    return result

def filter_df_by_user_vendors(df, vendor_col):
    """Filters any DataFrame by the logged-in user's allowed vendors if restricted."""
    if df is None or df.empty or vendor_col not in df.columns:
        return df
    if st.session_state.get('all_vendors', True):
        return df
    allowed_raw = st.session_state.get('allowed_vendors', [])
    if not allowed_raw:
        return df.iloc[0:0].copy()
    allowed_norm = [normalize_vendor_name(v) for v in allowed_raw if v]
    allowed_norm = list(dict.fromkeys([v for v in allowed_norm if v]))
    vendor_text = df[vendor_col].fillna('').astype(str)
    vendor_map = {value: normalize_vendor_name(value) for value in vendor_text.unique()}
    normalized_vendors = vendor_text.map(vendor_map)
    match_map = {
        vendor_name: any(allowed in vendor_name or vendor_name in allowed for allowed in allowed_norm if vendor_name)
        for vendor_name in normalized_vendors.unique()
    }
    mask = normalized_vendors.map(match_map)
    return df[mask].copy()

def save_file(uploaded_file, key):
    if uploaded_file is None:
        return False
    buffer = uploaded_file.getbuffer()
    digest = hashlib.sha256(buffer).hexdigest()
    state_key = f"saved_upload_{key}"
    path = FILE_MAP[key]
    if st.session_state.get(state_key) == digest and os.path.exists(path):
        return False
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(dir=DATA_DIR, suffix='.xlsx', delete=False) as f:
            temp_path = f.name
            f.write(buffer)
        os.replace(temp_path, path)
        st.session_state[state_key] = digest
        return True
    except Exception as exc:
        st.error(f"Could not save {key}: {exc}")
        return False
    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)

def get_file_time(key):
    path = FILE_MAP[key]
    if os.path.exists(path):
        ts = os.path.getmtime(path)
        return datetime.datetime.fromtimestamp(ts).strftime('%d %b %Y, %I:%M %p')
    return "Not Uploaded Yet ❌"

# ---------------------------------------------------------
# 3A. BULK FOLDER AUTO-DETECTOR & 7-DAY SNAPSHOT PERSISTENCE
# ---------------------------------------------------------
SLOT_LABELS = {
    "PAYMENT": "1. Payment Data",
    "LEGWISE": "2. Legwise Report",
    "ROUTE_MASTER": "3A. Scheduled Route Master (National & Zonal)",
    "ROUTE_MASTER_RF": "3B. Scheduled Route Master (Regional & Feeder)",
    "BRANCH_MASTER": "4. RO & Branch List",
    "MCD_VENDOR": "5. MCD Vendor Monitoring",
    "CPK_UTIL": "6. CPK & Util Raw File",
    "ROUTE_LOOKUP": "7. Route Lookup File",
    "VEHICLE_MASTER_NZ": "8A. Vehicle Onboarding Master (National & Zonal)",
    "VEHICLE_MASTER_RF": "8B. Vehicle Onboarding Master (Regional & Feeder)",
}

def _peek_xlsx_structure(file_bytes):
    """Fast header-only peek of an uploaded .xlsx file (zero full read, <30ms)."""
    sheet_names = []
    headers_lower = set()
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), 'r') as zf:
            names = set(zf.namelist())
            shared_strings = []
            if 'xl/sharedStrings.xml' in names:
                with zf.open('xl/sharedStrings.xml') as ss_f:
                    for _, elem in ET.iterparse(ss_f, events=('end',)):
                        if elem.tag.endswith('}si') or elem.tag == 'si':
                            shared_strings.append(''.join(t.text or '' for t in elem.iter() if t.tag.endswith('}t') or t.tag == 't'))
                            elem.clear()
                            if len(shared_strings) >= 400:
                                break
            wb_xml = ET.fromstring(zf.read('xl/workbook.xml'))
            rels_xml = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
            rel_map = {}
            for rel in rels_xml:
                rid = rel.attrib.get('Id')
                target = rel.attrib.get('Target', '')
                if rid and target:
                    rel_map[rid] = target.lstrip('/') if target.startswith('/') else ('xl/' + target if not target.startswith('xl/') else target)
            sheet_paths = []
            for sh in wb_xml.iter():
                if sh.tag.endswith('}sheet') or sh.tag == 'sheet':
                    s_name = sh.attrib.get('name', '')
                    sheet_names.append(s_name)
                    rid = next((v for k, v in sh.attrib.items() if k.endswith('}id') or k == 'r:id'), None)
                    if rid in rel_map:
                        sheet_paths.append(rel_map[rid])
            for sp in sheet_paths[:2]:
                if sp not in names:
                    continue
                with zf.open(sp) as sh_f:
                    for _, elem in ET.iterparse(sh_f, events=('end',)):
                        if elem.tag.endswith('}row') or elem.tag == 'row':
                            for c in elem:
                                t_attr = c.attrib.get('t', '')
                                val = None
                                if t_attr == 's':
                                    for ch in c:
                                        if (ch.tag.endswith('}v') or ch.tag == 'v') and ch.text is not None:
                                            si = int(ch.text)
                                            if 0 <= si < len(shared_strings):
                                                val = shared_strings[si]
                                            break
                                elif t_attr == 'inlineStr':
                                    val = ''.join(t.text or '' for t in c.iter() if t.tag.endswith('}t') or t.tag == 't')
                                else:
                                    for ch in c:
                                        if ch.tag.endswith('}v') or ch.tag == 'v':
                                            val = ch.text
                                            break
                                if val:
                                    headers_lower.add(str(val).strip().lower())
                            break
    except Exception:
        pass
    return sheet_names, headers_lower

def detect_raw_file_slot(uploaded_file):
    """Auto-detect which of the 7 Trackon raw slots an uploaded .xlsx file belongs to."""
    fname = str(getattr(uploaded_file, 'name', '') or '').lower()
    raw_bytes = bytes(uploaded_file.getbuffer())
    sheets, hdrs = _peek_xlsx_structure(raw_bytes)
    sheets_low = {s.strip().lower() for s in sheets}
    hdrs_norm = {re.sub(r'[\s_.-]+', '', h) for h in hdrs}

    # 1. Exact content-based detection (highest accuracy)
    if 'routepathreportmodel' in {re.sub(r'[^a-z0-9]+', '', s) for s in sheets_low} or (
        {'routecode', 'routebranchcode'}.issubset(hdrs_norm) and ('scheduledeparturetime' in hdrs_norm or 'scheduleddeparturetime' in hdrs_norm)
    ):
        if any(k in fname for k in ['regional', 'feeder', 'reg_feed', 'reg-feed', '_rf']):
            return "ROUTE_MASTER_RF"
        return "ROUTE_MASTER"
    if 'invoiceid' in hdrs_norm and ('roselection' in hdrs_norm or 'pendingwith' in hdrs_norm or 'baseamount' in hdrs_norm or 'report' in sheets_low):
        return "PAYMENT"
    if 'rptbranchcode' in hdrs_norm and 'rptro' in hdrs_norm:
        return "BRANCH_MASTER"
    if 'contractvehicle_detailreport' in sheets_low or 'vehicleusagetype' in hdrs_norm or (
        'refnumber' in hdrs_norm and ('totalcost' in hdrs_norm or 'contractcost' in hdrs_norm or 'vehiclecapacity' in hdrs_norm)
    ):
        return "CPK_UTIL"
    if 'mastercdno' in hdrs_norm and ('legwise' in hdrs_norm or 'mincdstartdatetime' in hdrs_norm):
        return "LEGWISE"
    if 'mastercdno' in hdrs_norm and ('mcdfrombranch' in hdrs_norm or 'lhtype' in hdrs_norm) and 'legwise' not in hdrs_norm:
        return "ROUTE_LOOKUP"
    if 'vehiclereportmodel' in {re.sub(r'[^a-z0-9]+', '', s) for s in sheets_low} or (
        {'vehiclenumber', 'vehicletype', 'vehiclecapacity'}.issubset(hdrs_norm)
    ):
        if any(k in fname for k in ['regional', 'feeder', 'reg_feed', 'reg-feed', '_rf']):
            return "VEHICLE_MASTER_RF"
        return "VEHICLE_MASTER_NZ"

    # 2. Filename fallback detection
    if any(k in fname for k in ['all_data', 'payment', 'invoice', 'bill']):
        return "PAYMENT"
    if any(k in fname for k in ['legwise', 'leg_wise', 'leg-wise']):
        return "LEGWISE"
    if any(k in fname for k in ['route_master', 'routemaster', 'routepath', 'schedule']):
        if any(k in fname for k in ['regional', 'feeder', '_rf']):
            return "ROUTE_MASTER_RF"
        return "ROUTE_MASTER"
    if any(k in fname for k in ['branch', 'ro_list', 'rolist', 'ro_branch']):
        return "BRANCH_MASTER"
    if any(k in fname for k in ['cpk', 'contractvehicle', 'util']):
        return "CPK_UTIL"
    if any(k in fname for k in ['lookup', 'route_lookup']):
        return "ROUTE_LOOKUP"
    if any(k in fname for k in ['mcd', 'vendor_mon', 'monitoring']):
        return "MCD_VENDOR"
    if any(k in fname for k in ['vehicle', 'onboarding']):
        if any(k in fname for k in ['regional', 'feeder', '_rf']):
            return "VEHICLE_MASTER_RF"
        return "VEHICLE_MASTER_NZ"
    return None

def load_data_meta():
    path = FILE_MAP.get("DATA_META", "")
    if path and os.path.exists(path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                d = json.load(f)
            if isinstance(d, dict):
                return d
        except Exception:
            pass
    return {}

def save_data_meta():
    now_ist = get_ist_now()
    valid_until = now_ist + datetime.timedelta(days=DATA_RETENTION_DAYS)
    meta = {
        "refreshed_at_ist": now_ist.strftime("%Y-%m-%d %H:%M:%S"),
        "valid_until_ist": valid_until.strftime("%Y-%m-%d %H:%M:%S"),
        "retention_days": DATA_RETENTION_DAYS,
        "files_present": [k for k in SLOT_LABELS if os.path.exists(FILE_MAP[k])],
    }
    try:
        with open(FILE_MAP["DATA_META"], 'w', encoding='utf-8') as f:
            json.dump(meta, f, indent=2)
    except Exception:
        pass
    return meta

SNAPSHOT_INCLUDE_FILES = [
    "Auto_Generated_Monitoring_Data.xlsx",
    ".monitoring_sheets_fast_cache.pkl",
    ".payment_norm_fast_cache.pkl",
    "payment_data.xlsx",
    "route_master.xlsx",
    "route_master_rf.xlsx",
    "branch_master.xlsx",
    "vehicle_master_nz.xlsx",
    "vehicle_master_rf.xlsx",
    "data_meta.json",
    "custom_branch_ro_map.json",
    "users_master.json",
    "vendor_category_mapping.json",
    "user_vendor_category_mappings.json",
    "user_tracked_vendors.json",
    "action_plans.json",
    "rate_corrections.json",
    "vendor_master.json",
    "activity_log.json",
    "admin_tasks.json",
    "ld_progress.json",
    "cpk_overrides.json",
]

def build_7day_snapshot_zip_bytes():
    """Bundle processed outputs, fast-caches, key masters, and JSON configs into 1 compressed .zip."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for fn in SNAPSHOT_INCLUDE_FILES:
            fp = os.path.join(DATA_DIR, fn)
            if os.path.exists(fp):
                zf.write(fp, arcname=fn)
    return buf.getvalue()

def restore_7day_snapshot_zip_bytes(zip_bytes):
    """Extract a 7-day snapshot zip safely into DATA_DIR."""
    restored = 0
    allowed = set(SNAPSHOT_INCLUDE_FILES)
    with zipfile.ZipFile(io.BytesIO(zip_bytes), 'r') as zf:
        for info in zf.infolist():
            base = os.path.basename(info.filename)
            if base in allowed and not info.is_dir():
                target = os.path.join(DATA_DIR, base)
                tmp_p = target + ".restore_tmp"
                with zf.open(info, 'r') as src_f, open(tmp_p, 'wb') as dst_f:
                    dst_f.write(src_f.read())
                os.replace(tmp_p, target)
                restored += 1
    return restored

def build_core_state_zip_bytes():
    """Build lightweight ZIP (<1 MB) of all Tasks, L&D, Users, Branch Mappings & Configs."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for fn in LIVE_STATE_JSON_FILES:
            fp = os.path.join(DATA_DIR, fn)
            if os.path.exists(fp):
                zf.write(fp, arcname=fn)
    return buf.getvalue()

def push_snapshot_to_github_release():
    """Permanent Cloud Backup via GitHub Release (Full Excel Snapshot + Live JSON State)."""
    token, repo = _get_github_sync_config()
    if not token or not repo:
        return False, "GITHUB_TOKEN not configured in Streamlit Secrets"
    try:
        import requests
        push_live_state_to_github_now(token, repo)
        rel_data, headers, err = _gh_get_or_create_release(token, repo)
        if err or not rel_data:
            return False, err or "Release error"
        asset_name = "trackon_7day_snapshot.zip"
        for asset in rel_data.get("assets", []):
            if asset.get("name") == asset_name:
                requests.delete(asset["url"], headers=headers, timeout=20)
        upload_url = rel_data["upload_url"].split("{")[0] + f"?name={asset_name}"
        zip_bytes = build_7day_snapshot_zip_bytes()
        up_headers = dict(headers)
        up_headers["Content-Type"] = "application/zip"
        ur = requests.post(upload_url, headers=up_headers, data=zip_bytes, timeout=120)
        if ur.status_code in (200, 201):
            return True, f"Synced {len(zip_bytes)/(1024*1024):.1f} MB permanently to GitHub Cloud!"
        return False, f"Upload HTTP {ur.status_code}"
    except Exception as exc:
        return False, str(exc)

def send_or_draft_backup_email(mode="send", recipient_override="", smtp_user_override="", smtp_pass_override=""):
    """
    Send full Dashboard Snapshot ZIP directly to `lh.fleetops@trackon.in` (mode='send')
    OR save directly into Gmail Drafts (mode='draft').
    Auto-falls back to Core State ZIP + Cloud link if full ZIP exceeds Gmail's 18 MB binary cap.
    """
    cfg = _get_backup_email_config()
    to_email = (recipient_override or cfg["to_email"] or DEFAULT_BACKUP_EMAIL_TO).strip()
    smtp_user = (smtp_user_override or cfg["smtp_user"] or to_email).strip()
    smtp_pass = (smtp_pass_override or cfg["smtp_pass"] or "").strip()
    if not smtp_pass:
        return False, "SMTP_APP_PASSWORD missing in Streamlit Secrets (Google App Password required)."

    now_ist = get_ist_now()
    full_zip = build_7day_snapshot_zip_bytes()
    max_attach_bytes = 18 * 1024 * 1024  # Safe under Gmail 25 MB base64 limit
    _, gh_repo = _get_github_sync_config()
    cloud_url = f"https://github.com/{gh_repo}/releases/tag/dashboard-7day-snapshot" if gh_repo else ""

    if len(full_zip) <= max_attach_bytes and len(full_zip) > 22:
        attach_bytes = full_zip
        attach_name = f"Trackon_Full_Backup_{now_ist:%d_%b_%Y}.zip"
        attach_note = f"Complete Dashboard Snapshot ZIP ({len(full_zip)/(1024*1024):.2f} MB — Excel data + Tasks + L&D + Users + Mappings) is attached."
    else:
        attach_bytes = build_core_state_zip_bytes()
        attach_name = f"Trackon_Tasks_Config_Backup_{now_ist:%d_%b_%Y}.zip"
        attach_note = (
            f"Full Excel Snapshot ({len(full_zip)/(1024*1024):.1f} MB) exceeds Gmail's 25 MB attachment limit, "
            f"so your Tasks, L&D, Users & Mappings ZIP ({len(attach_bytes)/1024:.1f} KB) is attached here.\n"
            f"Full Excel Snapshot is safely synced on GitHub Cloud: {cloud_url}"
        )

    # Include quick Task Hub count in email body
    t_store = _read_json_fast(FILE_MAP.get("ADMIN_TASKS", ""), dict)
    t_list = t_store.get("tasks", []) if isinstance(t_store, dict) else []
    open_cnt = sum(1 for t in t_list if t.get("status") != "Completed")
    done_today_cnt = sum(1 for t in t_list if t.get("status") == "Completed" and str(t.get("completed_at", "")).startswith(now_ist.date().isoformat()))

    msg = EmailMessage()
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg["Subject"] = f"Trackon Command Center Daily Backup — {now_ist:%d %b %Y (%I:%M %p IST)}"
    body_text = (
        f"Hi Ajay,\n\n"
        f"Your automated Trackon Command Center backup is ready ({now_ist:%A, %d %b %Y · %I:%M %p IST}).\n\n"
        f"• Backup Status: {attach_note}\n"
        f"• My Task & Focus Hub: {open_cnt} Open | {done_today_cnt} Completed Today\n"
        + (f"• Cloud Snapshot Link: {cloud_url}\n" if cloud_url else "")
        + "\nTo restore anytime: Open Trackon Command Center -> Sidebar -> 1-Click Restore Snapshot (.zip).\n\n"
        "— Trackon Command Center Auto-Backup"
    )
    msg.set_content(body_text)
    msg.add_attachment(attach_bytes, maintype="application", subtype="zip", filename=attach_name)

    try:
        ctx = ssl.create_default_context()
        if mode == "draft":
            with imaplib.IMAP4_SSL(cfg["imap_host"], cfg["imap_port"], ssl_context=ctx) as imap:
                imap.login(smtp_user, smtp_pass)
                draft_folder = "[Gmail]/Drafts"
                status_l, folders = imap.list()
                if status_l == "OK" and folders:
                    for raw_f in folders:
                        f_str = raw_f.decode("utf-8", errors="ignore")
                        if "\\Drafts" in f_str or "Drafts" in f_str:
                            m_q = re.search(r'"([^"]+)"\s*$', f_str)
                            if m_q:
                                draft_folder = m_q.group(1)
                                break
                res_ap = imap.append(draft_folder, "\\Draft", imaplib.Time2Internaldate(time.time()), msg.as_bytes())
                if res_ap[0] != "OK":
                    return False, f"IMAP Draft error: {res_ap}"
            return True, f"Saved `{attach_name}` directly into Gmail Drafts ({smtp_user})!"
        else:
            with smtplib.SMTP_SSL(cfg["smtp_host"], cfg["smtp_port"], context=ctx, timeout=45) as server:
                server.login(smtp_user, smtp_pass)
                server.send_message(msg)
            return True, f"Sent `{attach_name}` directly to {to_email}!"
    except Exception as exc:
        return False, f"Email Error: {exc}"

def _maybe_run_daily_6pm_backup_in_app():
    """Auto-trigger daily 6:00 PM IST backup email/draft once per day if app is open & SMTP configured."""
    if st.session_state.get("username") != "admin":
        return
    now_ist = get_ist_now()
    if now_ist.hour < 18:
        return
    cfg = _get_backup_email_config()
    if not cfg.get("smtp_pass"):
        return
    today_iso = now_ist.date().isoformat()
    meta = load_data_meta()
    if meta.get("last_6pm_email_date") == today_iso:
        return
    # Mark immediately to prevent duplicate sends across reruns
    meta["last_6pm_email_date"] = today_iso
    meta["last_6pm_email_mode"] = cfg["daily_mode"]
    _write_json_fast(FILE_MAP["DATA_META"], meta)
    def _bg_mail():
        try:
            push_live_state_to_github_now()
            send_or_draft_backup_email(mode=cfg["daily_mode"])
        except Exception as _ex:
            logging.warning(f"6 PM auto-backup mail error: {_ex}")
    threading.Thread(target=_bg_mail, daemon=True).start()

def _fast_excel_engine():
    try:
        import python_calamine  # noqa: F401
        return 'calamine'
    except Exception:
        return 'openpyxl'

def _read_excel_fast(path, sheet_name=0):
    eng = _fast_excel_engine()
    try:
        return pd.read_excel(path, sheet_name=sheet_name, engine=eng)
    except Exception:
        return pd.read_excel(path, sheet_name=sheet_name, engine='openpyxl')

def file_version(path):
    stat = os.stat(path)
    return (stat.st_mtime_ns, stat.st_size)

NEEDED_PAYMENT_COLS_LOWER = {
    'invoice id', 'invoiceid', 'invoice id no', 'invoice no',
    'bill no.', 'bill no', 'billno', 'bill number', 'billnumber',
    'invoice date', 'invoicedate',
    'start date', 'startdate', 'end date', 'enddate',
    'submitted at', 'submittedat',
    'ro name', 'ro_selection', 'roselection', 'ro',
    'vendor name', 'vendorname',
    'category', 'bill category',
    'amount', 'base amount', 'baseamount', 'net payable', 'net_payable',
    'status', 'invoice status',
    'pending with', 'pendingwith',
    'name', 'bill uploader', 'uploader name', 'uploadername',
    'finance name', 'financename',
    'last approved at', 'lastapprovedat',
    'finance revert remarks 1', 'financerevertremarks1',
    'approver revert remarks', 'approverrevertremarks',
    'hold.name', 'hold name', 'holdname',
    'hold-key', 'hold key', 'holdkey',
    'hold.time', 'hold time', 'holdtime',
    'approver_1_reverted_action', 'approver_2_reverted_action',
    'approver_3_reverted_action', 'approver_4_reverted_action',
    'approver_5_reverted_action',
    'partial payment', 'partialpayment',
    'balance payable amount', 'balancepayableamount',
    'branch_name', 'branch name', 'branch',
    'state_name', 'state name', 'state'
}

def _fast_read_xlsx_sheet_xml(path, preferred_sheet=None, needed_cols_lower=None):
    """Streaming stdlib XML XLSX reader: 2.5x faster & 5x less RAM than openpyxl on large files."""
    with zipfile.ZipFile(path, 'r') as zf:
        names = set(zf.namelist())
        shared_strings = []
        if 'xl/sharedStrings.xml' in names:
            with zf.open('xl/sharedStrings.xml') as ss_f:
                for _, elem in ET.iterparse(ss_f, events=('end',)):
                    if elem.tag.endswith('}si') or elem.tag == 'si':
                        shared_strings.append(''.join(t.text or '' for t in elem.iter() if t.tag.endswith('}t') or t.tag == 't'))
                        elem.clear()

        wb_xml = ET.fromstring(zf.read('xl/workbook.xml'))
        rels_xml = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
        rel_map = {}
        for rel in rels_xml:
            rid = rel.attrib.get('Id')
            target = rel.attrib.get('Target', '')
            if rid and target:
                rel_map[rid] = target.lstrip('/') if target.startswith('/') else ('xl/' + target if not target.startswith('xl/') else target)

        sheets_list = []
        for sh in wb_xml.iter():
            if sh.tag.endswith('}sheet') or sh.tag == 'sheet':
                s_name = sh.attrib.get('name', '')
                rid = next((v for k, v in sh.attrib.items() if k.endswith('}id') or k == 'r:id'), None)
                if rid in rel_map:
                    sheets_list.append((s_name, rel_map[rid]))

        target_path = None
        if preferred_sheet:
            for s_name, s_path in sheets_list:
                if s_name.lower() == preferred_sheet.lower():
                    target_path = s_path
                    break
        if not target_path and sheets_list:
            target_path = sheets_list[0][1]
        if not target_path or target_path not in names:
            return pd.DataFrame()

        def col_idx(ref):
            idx = 0
            for ch in ref:
                if 'A' <= ch <= 'Z':
                    idx = idx * 26 + (ord(ch) - 64)
                else:
                    break
            return idx - 1

        header = None
        keep_idx_set = None
        keep_idx_order = None
        keep_names = None
        rows_out = []

        with zf.open(target_path) as sh_f:
            for _, elem in ET.iterparse(sh_f, events=('end',)):
                if elem.tag.endswith('}row') or elem.tag == 'row':
                    row_dict = {}
                    for c in elem:
                        r_attr = c.attrib.get('r', '')
                        ci = col_idx(r_attr) if r_attr else len(row_dict)
                        if keep_idx_set is not None and ci not in keep_idx_set:
                            continue
                        t_attr = c.attrib.get('t', '')
                        val = None
                        if t_attr == 's':
                            for child in c:
                                if child.tag.endswith('}v') or child.tag == 'v':
                                    if child.text is not None:
                                        s_i = int(child.text)
                                        if 0 <= s_i < len(shared_strings):
                                            val = shared_strings[s_i]
                                    break
                        elif t_attr == 'inlineStr':
                            val = ''.join(t.text or '' for t in c.iter() if t.tag.endswith('}t') or t.tag == 't')
                        else:
                            for child in c:
                                if child.tag.endswith('}v') or child.tag == 'v':
                                    val = child.text
                                    break
                        row_dict[ci] = val
                    elem.clear()
                    if header is None:
                        max_c = max(row_dict.keys()) + 1 if row_dict else 0
                        header = [str(row_dict.get(i, '') or '').strip() for i in range(max_c)]
                        if needed_cols_lower is not None:
                            keep_idx_order = [i for i, h in enumerate(header) if h.lower() in needed_cols_lower]
                            keep_idx_set = set(keep_idx_order)
                            keep_names = [header[i] for i in keep_idx_order]
                        else:
                            keep_idx_order = list(range(len(header)))
                            keep_idx_set = set(keep_idx_order)
                            keep_names = header
                    else:
                        rows_out.append([row_dict.get(i) for i in keep_idx_order])

        return pd.DataFrame(rows_out, columns=keep_names)

def _load_disk_pkl_cache(cache_path, expected_sig):
    try:
        if os.path.exists(cache_path):
            with open(cache_path, 'rb') as f:
                payload = pickle.load(f)
            if isinstance(payload, tuple) and len(payload) == 2 and payload[0] == expected_sig:
                return payload[1]
    except Exception:
        pass
    return None

def _save_disk_pkl_cache(cache_path, sig, obj):
    tmp_p = None
    try:
        with tempfile.NamedTemporaryFile(dir=os.path.dirname(cache_path), suffix='.pkl', delete=False) as tf:
            tmp_p = tf.name
            pickle.dump((sig, obj), tf, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(tmp_p, cache_path)
    except Exception:
        if tmp_p and os.path.exists(tmp_p):
            try:
                os.remove(tmp_p)
            except Exception:
                pass


def read_payment_sheet_cached(path, signature, sheet_name):
    try:
        import python_calamine  # noqa: F401
        with pd.ExcelFile(path, engine='calamine') as workbook:
            selected_sheet = sheet_name if sheet_name in workbook.sheet_names else workbook.sheet_names[0]
            return workbook.parse(selected_sheet)
    except Exception:
        pass
    try:
        df_xml = _fast_read_xlsx_sheet_xml(path, preferred_sheet=sheet_name, needed_cols_lower=NEEDED_PAYMENT_COLS_LOWER)
        if not df_xml.empty:
            return df_xml
    except Exception as exc:
        logging.warning(f"Fast XML payment read fallback to openpyxl: {exc}")
    with pd.ExcelFile(path, engine='openpyxl') as workbook:
        selected_sheet = sheet_name if sheet_name in workbook.sheet_names else workbook.sheet_names[0]
        return workbook.parse(selected_sheet)


def _parse_mixed_date_series(series):
    """Parse mixed DD-MM-YYYY, ISO YYYY-MM-DD, datetime, and Excel serial dates with zero false NaTs or OutOfBounds crashes."""
    if series is None or len(series) == 0:
        return pd.Series(dtype='datetime64[ns]')

    def _safe_ns(dt_s):
        """Null out impossible years (<1900 or >2200) and safely cast to datetime64[ns] (pandas 2.x & 3.x safe)."""
        if dt_s is None or len(dt_s) == 0:
            return pd.Series(dtype='datetime64[ns]')
        try:
            yrs = dt_s.dt.year
            bad = yrs.notna() & ((yrs < 1900) | (yrs > 2200))
            if bad.any():
                dt_s = dt_s.mask(bad, pd.NaT)
            return dt_s.astype('datetime64[ns]')
        except Exception:
            return pd.to_datetime(dt_s.astype(str), errors='coerce').astype('datetime64[ns]')

    s = series.copy()
    if pd.api.types.is_datetime64_any_dtype(s):
        return _safe_ns(s)
    txt = s.fillna('').astype(str).str.strip()
    iso_mask = txt.str.match(r'^\d{4}-\d{2}-\d{2}')
    out = pd.Series(pd.NaT, index=s.index, dtype='datetime64[ns]')
    if iso_mask.any():
        try:
            parsed_iso = pd.to_datetime(txt.loc[iso_mask], format='mixed', yearfirst=True, errors='coerce')
        except TypeError:
            parsed_iso = pd.to_datetime(txt.loc[iso_mask], yearfirst=True, errors='coerce')
        out.loc[iso_mask] = _safe_ns(parsed_iso)
    rem = ~iso_mask & txt.ne('') & ~txt.str.lower().isin(['nan', 'none', 'nat'])
    if rem.any():
        try:
            parsed_rem = pd.to_datetime(txt.loc[rem], dayfirst=True, format='mixed', errors='coerce')
        except TypeError:
            parsed_rem = pd.to_datetime(txt.loc[rem], dayfirst=True, errors='coerce')
        out.loc[rem] = _safe_ns(parsed_rem)
    still_nat = out.isna() & rem
    if still_nat.any():
        num = pd.to_numeric(txt.loc[still_nat], errors='coerce')
        valid_num = num.between(20000, 80000)
        if valid_num.any():
            parsed_num = pd.to_datetime(num[valid_num], unit='D', origin='1899-12-30', errors='coerce')
            out.loc[num[valid_num].index] = _safe_ns(parsed_num)
    return out

def resolve_invoice_month_from_period(sd_s, ed_s, inv_s, sub_s):
    """
    Derive accurate Invoice Month (e.g. 'Jul-2026') from Start Date & End Date,
    with smart self-healing when one or both dates are typos, swapped, future-dated, or missing.
    """
    sd = _parse_mixed_date_series(sd_s)
    ed = _parse_mixed_date_series(ed_s)
    inv = _parse_mixed_date_series(inv_s)
    sub = _parse_mixed_date_series(sub_s)
    today_ts = pd.Timestamp(get_ist_now().date())

    months = []
    flags = []
    for s_d, e_d, i_d, sb_d in zip(sd, ed, inv, sub):
        s_ok = pd.notna(s_d) and (2020 <= s_d.year <= 2030)
        e_ok = pd.notna(e_d) and (2020 <= e_d.year <= 2030)
        i_ok = pd.notna(i_d) and (2020 <= i_d.year <= 2030)
        sb_ok = pd.notna(sb_d) and (2020 <= sb_d.year <= 2030)
        ref = i_d if i_ok else (sb_d if sb_ok else today_ts)

        def fmt(dt):
            return dt.strftime('%b-%Y') if pd.notna(dt) else 'UNKNOWN'

        # Case 1: Both Start & End are sane
        if s_ok and e_ok:
            s_ym = (s_d.year, s_d.month)
            e_ym = (e_d.year, e_d.month)
            if s_ym == e_ym:
                months.append(fmt(s_d))
                flags.append('OK' if e_d >= s_d else 'Swapped Same-Month')
                continue

            diff = (e_d - s_d).days
            s_fut = sb_ok and ((s_d - sb_d).days > 5)
            e_fut = sb_ok and ((e_d - sb_d).days > 5)

            # Subcase A: End < Start (reversed or 1 corrupt date)
            if diff < 0:
                if abs(diff) <= 45:
                    if abs(diff) <= 3:
                        months.append(fmt(e_d))
                        flags.append('Fixed (Reversed Start/End)')
                    else:
                        mid = e_d + pd.Timedelta(days=abs(diff) // 2)
                        months.append(fmt(mid))
                        flags.append('Fixed (Swapped Cross-Month)')
                else:
                    s_dist = abs((s_d - ref).days)
                    e_dist = abs((e_d - ref).days)
                    chosen = s_d if s_dist <= e_dist else e_d
                    months.append(fmt(chosen))
                    flags.append('Fixed (One Date Corrupt)')
                continue

            # Subcase B: One date is in the future beyond Submitted At (>5 days)
            if e_fut and not s_fut:
                months.append(fmt(s_d))
                flags.append('Fixed (Future End Date)')
                continue
            if s_fut and not e_fut:
                months.append(fmt(e_d))
                flags.append('Fixed (Future Start Date)')
                continue

            # Subcase C: Legitimate cross-month billing cycle (1-45 days) -> Majority days wins
            if diff <= 45:
                s_month_end = s_d + pd.offsets.MonthEnd(0)
                days_in_s = (s_month_end - s_d).days + 1
                days_in_e = e_d.day
                chosen = e_d if days_in_e >= days_in_s else s_d
                months.append(fmt(chosen))
                flags.append('OK (Cross-Month Majority)')
                continue

            # Subcase D: Multi-month span (>45 days, both <= Submitted At)
            if i_ok:
                i_ym = (i_d.year, i_d.month)
                if i_ym == s_ym:
                    months.append(fmt(s_d))
                    flags.append('Resolved via Start+Inv')
                elif i_ym == e_ym:
                    months.append(fmt(e_d))
                    flags.append('Resolved via End+Inv')
                else:
                    chosen = s_d if abs((s_d - i_d).days) <= abs((e_d - i_d).days) else e_d
                    months.append(fmt(chosen))
                    flags.append('Resolved via Closest to Inv')
            else:
                months.append(fmt(e_d))
                flags.append('Resolved via End Date')

        # Case 2: Only Start Date sane
        elif s_ok:
            months.append(fmt(s_d))
            flags.append('Fixed (Bad End Date)')
        # Case 3: Only End Date sane
        elif e_ok:
            months.append(fmt(e_d))
            flags.append('Fixed (Bad Start Date)')
        # Case 4: Both invalid/missing -> fallback to Invoice Date / Submitted At
        else:
            months.append(fmt(ref))
            flags.append('Fallback (Inv/Sub Date)')

    return pd.Series(months, index=sd_s.index), pd.Series(flags, index=sd_s.index)

def _sort_month_labels_desc(labels):
    """Sort 'Nov-2026', 'Oct-2026' chronologically newest first."""
    def _k(lbl):
        try:
            dt = pd.to_datetime(f"01-{lbl}", format="%d-%b-%Y", errors='coerce')
            if pd.notna(dt):
                return (1, dt.year, dt.month)
        except Exception:
            pass
        return (0, 0, 0)
    return sorted(labels, key=_k, reverse=True)

def get_col(df, possible_names):
    col_map = {str(c).replace(' ', '').replace('_', '').lower(): c for c in df.columns}
    for n in possible_names:
        clean_n = n.replace(' ', '').replace('_', '').lower()
        if clean_n in col_map:
            return col_map[clean_n]
    return None

def format_hrs_safe(hrs):
    if pd.isna(hrs):
        return ""
    sign = "-" if hrs < 0 else ""
    hrs = abs(hrs)
    h = int(hrs)
    m = int(round((hrs - h) * 60))
    if m == 60:
        h += 1
        m = 0
    return f"{sign}{h}:{m:02d}"

def extract_orig_dest(route_str):
    s = str(route_str).upper()
    parts = s.replace(' TO ', '-').split('-')
    if len(parts) >= 2:
        return parts[0].strip(), parts[-1].strip()
    return s.strip(), s.strip()

def get_route_pair(route_str):
    o, d = extract_orig_dest(route_str)
    return f"{min(o, d)}-{max(o, d)}"

def ensure_route_pair_col(df, route_col='Route Path'):
    """Ensure a clean canonical `Route Pair` column (e.g. DELAP-INDH) exists on any Ops/Vendor/Hub DataFrame."""
    if df is None or df.empty:
        return df
    out = df.copy()
    src_col = route_col if route_col in out.columns else ('Route Path' if 'Route Path' in out.columns else ('Route' if 'Route' in out.columns else None))
    if src_col is None:
        return out
    if 'Route Pair' not in out.columns or out['Route Pair'].fillna('').astype(str).str.strip().eq('').any():
        vals = out[src_col].fillna('').astype(str)
        mp = {v: get_route_pair(v) for v in vals.unique()}
        if 'Route Pair' not in out.columns:
            out['Route Pair'] = vals.map(mp)
        else:
            empty_m = out['Route Pair'].fillna('').astype(str).str.strip().eq('')
            out.loc[empty_m, 'Route Pair'] = vals.loc[empty_m].map(mp)
    return out

def extract_leg_num_val(series):
    return series.astype(str).str.extract(r'(\d+)')[0].astype(float).fillna(999)

def sort_by_route_and_leg(df):
    if df is None or df.empty:
        return df
    df_out = df.copy()
    sort_cols = []
    asc_flags = []
    if 'Route Path' in df_out.columns:
        sort_cols.append('Route Path'); asc_flags.append(True)
    elif 'Route' in df_out.columns:
        sort_cols.append('Route'); asc_flags.append(True)
    elif 'Route (UP/DOWN)' in df_out.columns:
        sort_cols.append('Route (UP/DOWN)'); asc_flags.append(True)

    if 'Legwise' in df_out.columns:
        df_out['_leg_sort_num_'] = extract_leg_num_val(df_out['Legwise'])
        sort_cols.extend(['_leg_sort_num_', 'Legwise'])
        asc_flags.extend([True, True])

    if 'VendorName' in df_out.columns:
        sort_cols.append('VendorName'); asc_flags.append(True)

    dt_col = 'Date' if 'Date' in df_out.columns else ('MCD_StartDate' if 'MCD_StartDate' in df_out.columns else None)
    if dt_col:
        df_out['_dt_sort_'] = pd.to_datetime(df_out[dt_col], dayfirst=True, errors='coerce')
        sort_cols.append('_dt_sort_'); asc_flags.append(False)

    if sort_cols:
        df_out = df_out.sort_values(by=sort_cols, ascending=asc_flags, kind='mergesort', na_position='last')
    df_out.drop(columns=['_leg_sort_num_', '_dt_sort_'], inplace=True, errors='ignore')
    return df_out

def time_to_hrs(t):
    if pd.isna(t):
        return np.nan
    t_str = str(t).strip()
    if t_str.lower() in ['', 'nan', 'nat']:
        return np.nan
    if hasattr(t, 'hour'):
        return t.hour + t.minute / 60.0
    if ':' in t_str:
        parts = t_str.split(':')
        if len(parts) >= 2:
            try:
                return float(parts[0]) + float(parts[1]) / 60.0
            except:
                return np.nan
    try:
        return float(t_str)
    except:
        return np.nan

def get_day_offset(day_val):
    try:
        if pd.isna(day_val):
            return np.nan
        return float(day_val) * 24
    except:
        return np.nan

def format_pct_cnt(count, total):
    if total == 0 or pd.isna(total):
        return "0.0% (0)"
    pct = (count / total) * 100
    return f"{pct:.1f}% ({int(count)})"

def format_ops_badge(x):
    if isinstance(x, str) and '%' in x and '(' in x:
        try:
            pct = x.split('%')[0].strip() + '%'
            count = x.split('(')[1].replace(')', '').strip()
            if count == '0':
                return "0%"
            return f"{pct} | 🚚 {count}"
        except:
            return x
    return x

def parse_pct_from_str(val):
    if isinstance(val, (int, float)) and not pd.isna(val):
        return float(val)
    if not isinstance(val, str) or '%' not in val:
        return None
    try:
        matches = re.findall(r'(-?\d+(?:\.\d+)?)\s*%', val)
        return float(matches[-1]) if matches else None
    except:
        return None

def load_action_plans():
    data = _read_json_fast(FILE_MAP["ACTION_PLANS"], dict)
    return dict(data) if isinstance(data, dict) else {}

def save_action_plans(data):
    _write_json_fast(FILE_MAP["ACTION_PLANS"], data)

def _lookup_key(value):
    if pd.isna(value):
        return ''
    return re.sub(r'[^A-Z0-9]+', '', str(value).replace('\u00a0', ' ').strip().upper())

def get_route_excel_sources():
    """Return uploaded Excel workbooks in lookup-first order, including extra uploaded files."""
    sources = []
    seen_paths = set()
    preferred_keys = ['BRANCH_MASTER', 'LEGWISE', 'MCD_VENDOR', 'ROUTE_MASTER', 'ROUTE_MASTER_RF', 'PAYMENT', 'CPK_UTIL', 'ROUTE_LOOKUP']
    for key in preferred_keys:
        path = FILE_MAP.get(key)
        if path and os.path.exists(path) and path.lower().endswith(('.xlsx', '.xlsm', '.xls')):
            normalized_path = os.path.normcase(os.path.abspath(path))
            if normalized_path not in seen_paths:
                sources.append((key, path))
                seen_paths.add(normalized_path)
    try:
        for filename in sorted(os.listdir(DATA_DIR)):
            path = os.path.join(DATA_DIR, filename)
            if not os.path.isfile(path) or not path.lower().endswith(('.xlsx', '.xlsm', '.xls')):
                continue
            normalized_path = os.path.normcase(os.path.abspath(path))
            if normalized_path not in seen_paths:
                sources.append((os.path.splitext(filename)[0], path))
                seen_paths.add(normalized_path)
    except Exception as exc:
        logging.warning(f"Uploaded workbook discovery warning: {exc}")
    return sources

def get_route_lookup_signature():
    signature = []
    for key, path in get_route_excel_sources():
        if os.path.exists(path):
            stat = os.stat(path)
            signature.append((key, stat.st_mtime_ns, stat.st_size))
    cb_path = FILE_MAP.get('CUSTOM_BRANCH_RO_MAP', '')
    if cb_path and os.path.exists(cb_path):
        st_c = os.stat(cb_path)
        signature.append(('CUSTOM_BRANCH_RO_MAP', st_c.st_mtime_ns, st_c.st_size))
    return tuple(signature)

def load_combined_route_master_df():
    """Merge National & Zonal (ROUTE_MASTER) and Regional & Feeder (ROUTE_MASTER_RF) into one clean deduplicated DataFrame."""
    frames = []
    sources_desc = []
    for slot_key, src_label in [('ROUTE_MASTER', 'National & Zonal'), ('ROUTE_MASTER_RF', 'Regional & Feeder')]:
        p = FILE_MAP.get(slot_key, '')
        if not p or not os.path.exists(p):
            continue
        try:
            with pd.ExcelFile(p, engine=_fast_excel_engine()) as wb:
                sheet_name = next(
                    (name for name in wb.sheet_names if _lookup_key(name) == 'ROUTEPATHREPORTMODEL'),
                    wb.sheet_names[0]
                )
                df_part = wb.parse(sheet_name)
        except Exception:
            with pd.ExcelFile(p, engine='openpyxl') as wb:
                sheet_name = next(
                    (name for name in wb.sheet_names if _lookup_key(name) == 'ROUTEPATHREPORTMODEL'),
                    wb.sheet_names[0]
                )
                df_part = wb.parse(sheet_name)
        df_part.columns = df_part.columns.astype(str).str.replace('\u00a0', ' ', regex=False).str.strip()
        df_part['_Schedule_Source'] = src_label
        frames.append(df_part)
        sources_desc.append(f"{src_label} ({len(df_part):,} rows)")
    if not frames:
        return pd.DataFrame(), ''
    combined = pd.concat(frames, ignore_index=True)
    # Prioritize IsActive == YES when deduplicating identical (Route Code, Route No, Route Branch Code) rows
    rc_col = get_col(combined, ['Route Code'])
    rn_col = get_col(combined, ['Route No', 'Route Number'])
    rb_col = get_col(combined, ['Route Branch Code', 'Branch Code'])
    act_col = get_col(combined, ['IsActive', 'Is Active'])
    if act_col:
        combined['_act_rank'] = combined[act_col].fillna('').astype(str).str.strip().str.upper().eq('YES').astype(int)
        combined = combined.sort_values(by='_act_rank', ascending=False, kind='mergesort').drop(columns=['_act_rank'])
    dedup_cols = [c for c in [rc_col, rn_col, rb_col] if c]
    if dedup_cols:
        for dc in dedup_cols:
            combined[dc] = combined[dc].fillna('').astype(str).str.strip()
        combined = combined.drop_duplicates(subset=dedup_cols, keep='first')
    return combined.reset_index(drop=True), ' + '.join(sources_desc)

@st.cache_data(show_spinner=False)
def get_route_branch_lookup_data(file_signature):
    """Read branch-to-RO labels and discover OnDemand Origin/Destination mappings."""
    branch_by_code = {}
    branch_by_name = {}
    ondemand_by_route = {}
    ondemand_by_pair = {}
    branch_source = ''
    ondemand_source = ''

    def find_column(frame, candidates):
        normalized = {_lookup_key(col): col for col in frame.columns}
        for candidate in candidates:
            match = normalized.get(_lookup_key(candidate))
            if match is not None:
                return match
        return None

    for source_key, branch_path in get_route_excel_sources():
        try:
            workbook = pd.ExcelFile(branch_path)
            for sheet_name in workbook.sheet_names:
                branches = workbook.parse(sheet_name)
                branches.columns = branches.columns.astype(str).str.strip()
                code_col = find_column(branches, ['RPTBranchcode', 'BranchCode', 'Branch Code', 'Route Branch Code'])
                ro_col = find_column(branches, ['RPTRO', 'RPTROCode', 'RO Name', 'RO Code', 'RO', 'Regional Office', 'Regional Office Name', 'RO Description'])
                if not code_col or not ro_col:
                    continue
                name_col = find_column(branches, [
                    'RPTBranchName', 'RPTBranchDescription', 'RPTBranchDesc',
                    'BranchName', 'Branch Name', 'Branch Description', 'Branch Desc', 'Branch Long Name', 'Branch Short Name'
                ])
                for _, row in branches.iterrows():
                    code = _lookup_key(row.get(code_col, ''))
                    if not code:
                        continue
                    branch_name = str(row.get(name_col, '')).strip() if name_col else ''
                    ro_name = str(row.get(ro_col, '')).strip() if ro_col else ''
                    if branch_name.lower() in ('nan', 'none'):
                        branch_name = ''
                    if ro_name.lower() in ('nan', 'none'):
                        ro_name = ''
                    record = {'code': str(row.get(code_col, '')).strip(), 'name': branch_name, 'ro': ro_name}
                    branch_by_code[code] = record
                    if branch_name:
                        branch_by_name[_lookup_key(branch_name)] = record
                source_label = 'RO & Branch List' if source_key == 'BRANCH_MASTER' else source_key
                branch_source = f"{source_label} · {sheet_name}"
                break
            if branch_source:
                break
        except Exception as exc:
            logging.warning(f"Branch-list lookup warning: {exc}")

    for key, path in get_route_excel_sources():
        try:
            workbook = pd.ExcelFile(path)
            ondemand_sheets = [
                name for name in workbook.sheet_names
                if 'ONDEMAND' in _lookup_key(name)
            ]
            for sheet_name in ondemand_sheets:
                frame = workbook.parse(sheet_name)
                frame.columns = frame.columns.astype(str).str.strip()
                origin_col = find_column(frame, [
                    'Origin', 'Origin Branch', 'Origin Branch Code', 'OriginBranchCode',
                    'From Branch', 'From Branch Code', 'FromBranch'
                ])
                destination_col = find_column(frame, [
                    'Destination', 'Destination Branch', 'Destination Branch Code', 'DestinationBranchCode',
                    'Dest', 'Dest Branch', 'Dest Branch Code', 'To Branch', 'To Branch Code', 'ToBranch'
                ])
                route_col = find_column(frame, ['Route Path', 'RoutePath', 'Route', 'Route Name'])
                leg_col = find_column(frame, ['Legwise', 'Leg', 'Leg No', 'Leg Number', 'Leg Name'])
                leg_path_col = find_column(frame, ['Legs', 'Leg Path', 'Leg Route', 'Leg Description'])
                if not origin_col or not destination_col:
                    continue
                for _, row in frame.iterrows():
                    origin = str(row.get(origin_col, '')).strip()
                    destination = str(row.get(destination_col, '')).strip()
                    origin_key, destination_key = _lookup_key(origin), _lookup_key(destination)
                    if not origin_key or not destination_key or origin_key in ('NAN', 'NONE') or destination_key in ('NAN', 'NONE'):
                        continue
                    ondemand_by_pair.setdefault((origin_key, destination_key), (origin, destination))
                    if route_col:
                        route_key = _lookup_key(row.get(route_col, ''))
                        if route_key:
                            ondemand_by_route.setdefault(route_key, (origin, destination))
                            for leg_identifier_col in [leg_col, leg_path_col]:
                                if leg_identifier_col:
                                    leg_identifier = _lookup_key(row.get(leg_identifier_col, ''))
                                    if leg_identifier:
                                        ondemand_by_route.setdefault(route_key + leg_identifier, (origin, destination))
                ondemand_source = f"{key} · {sheet_name}"
                break
            if ondemand_source:
                break
        except Exception as exc:
            logging.warning(f"OnDemand lookup warning in {key}: {exc}")

    # Overlay permanent user-defined Custom Branch -> RO overrides (persists even across new branch master uploads!)
    for c_code, c_info in load_custom_branch_ro_map().items():
        ck = _lookup_key(c_code)
        if not ck:
            continue
        existing = dict(branch_by_code.get(ck, {}))
        existing['code'] = existing.get('code') or c_code
        existing['ro'] = c_info.get('ro') or existing.get('ro', '')
        if c_info.get('name'):
            existing['name'] = c_info['name']
        branch_by_code[ck] = existing
        if existing.get('name'):
            branch_by_name[_lookup_key(existing['name'])] = existing
    return branch_by_code, branch_by_name, ondemand_by_route, ondemand_by_pair, branch_source, ondemand_source

@st.cache_data(show_spinner=False)
def get_scheduled_route_master(file_signature=()):
    """Build the route-leg view from the same RoutePathReportModel used by processing."""
    output_cols = [
        'Route Code', 'RO', 'Origin', 'Origin Branch', 'Destination',
        'Destination Branch', 'Destination RO', 'Route Path', 'Legwise', 'Legs',
        'From Branch', 'To Branch', 'Departure Route Day', 'Scheduled Departure Time',
        'Arrival Route Day', 'Scheduled Arrival Time', 'Scheduled Driving Hours',
        'Scheduled Halting', 'Scheduled TAT Till Destination'
    ]
    try:
        has_any_rm = os.path.exists(FILE_MAP.get('ROUTE_MASTER', '')) or os.path.exists(FILE_MAP.get('ROUTE_MASTER_RF', ''))
        if not has_any_rm:
            df = pd.read_csv(io.StringIO(SCHEDULED_ROUTE_MASTER_TSV), sep='\t', dtype=str, keep_default_na=False)
            df.columns = df.columns.astype(str).str.strip()
            df['Route Code'] = ''
            df['Departure Route Day'] = ''
            df['Arrival Route Day'] = ''
            endpoints = df['Legs'].astype(str).str.split(r'\s+to\s+', n=1, expand=True)
            df['From Branch'] = endpoints[0].fillna('').str.strip()
            df['To Branch'] = endpoints[1].fillna('').str.strip() if 1 in endpoints.columns else ''
            df['Scheduled Driving Hours'] = df.get('Given Driving Hours', pd.Series('', index=df.index)).replace('', '-')
            schedule_source = 'Bundled fallback schedule (upload National/Zonal and Regional/Feeder Route Masters)'
        else:
            source, combined_src_desc = load_combined_route_master_df()
            source = source.astype(str).replace({'nan': '', 'None': '', 'NaT': ''})
            sheet_name = 'RoutePathReportModel'
            schedule_path = FILE_MAP.get('ROUTE_MASTER', '') or FILE_MAP.get('ROUTE_MASTER_RF', '')

            column_map = {
                'Route Code': get_col(source, ['Route Code']),
                'Route Path': get_col(source, ['Route Path']),
                'Route No': get_col(source, ['Route No', 'Route Number']),
                'Route Branch Code': get_col(source, ['Route Branch Code', 'Branch Code']),
                'Route Day': get_col(source, ['Route Day']),
                'Schedule Departure Time': get_col(source, ['Schedule Departure Time', 'Scheduled Departure Time']),
                'Schedule Arrival Time': get_col(source, ['Schedule Arrival Time', 'Scheduled Arrival Time'])
            }
            missing_columns = [name for name, col in column_map.items() if col is None]
            if missing_columns:
                raise ValueError(f"RoutePathReportModel is missing required columns: {', '.join(missing_columns)}")

            route_rows = pd.DataFrame({
                name: source[col].fillna('').astype(str).str.replace('\u00a0', ' ', regex=False).str.strip()
                for name, col in column_map.items()
            })
            route_rows['_row_order'] = np.arange(len(route_rows))
            route_rows['_route_no_num'] = pd.to_numeric(route_rows['Route No'], errors='coerce')
            route_rows['_route_day_num'] = pd.to_numeric(route_rows['Route Day'], errors='coerce')
            route_rows['_dep_hours'] = route_rows['Schedule Departure Time'].map(time_to_hrs)
            route_rows['_arr_hours'] = route_rows['Schedule Arrival Time'].map(time_to_hrs)
            route_rows['_dep_abs'] = route_rows['_route_day_num'].map(get_day_offset) + route_rows['_dep_hours']
            route_rows['_arr_abs'] = route_rows['_route_day_num'].map(get_day_offset) + route_rows['_arr_hours']

            # Match the existing Vendor Performance TAT calculation exactly:
            # max scheduled arrival minus min scheduled departure per Route Code.
            route_tat = route_rows.groupby('Route Code').agg(
                _min_dep=('_dep_abs', 'min'), _max_arr=('_arr_abs', 'max')
            )
            route_tat['_tat'] = route_tat['_max_arr'] - route_tat['_min_dep']
            tat_by_route = route_tat['_tat'].map(format_hrs_safe).to_dict()

            def clock_label(value):
                text = str(value).strip()
                if not text or text.lower() in ('nan', 'nat', 'none'):
                    return '-'
                match = re.match(r'^(-?\d+):(\d{1,2})', text)
                if match:
                    return f"{int(match.group(1)):02d}:{int(match.group(2)):02d}"
                hours = time_to_hrs(value)
                return format_hrs_safe(hours) if not pd.isna(hours) else text

            def route_day_label(value):
                day = pd.to_numeric(value, errors='coerce')
                return f"Day {int(day)}" if not pd.isna(day) else '-'

            schedule_rows = []
            route_groups = route_rows[route_rows['Route Code'].ne('')].groupby('Route Code', sort=False)
            for route_code, group in route_groups:
                group = group.sort_values(['_route_no_num', '_row_order'], kind='mergesort', na_position='last').reset_index(drop=True)
                if len(group) < 2:
                    continue
                for leg_index in range(len(group) - 1):
                    origin_row = group.iloc[leg_index]
                    destination_row = group.iloc[leg_index + 1]
                    origin_code = origin_row['Route Branch Code']
                    destination_code = destination_row['Route Branch Code']
                    if not origin_code or not destination_code:
                        continue
                    driving_hours = destination_row['_arr_abs'] - origin_row['_dep_abs']
                    if leg_index == 0:
                        halting = 'Origin'
                    else:
                        halt_hours = origin_row['_dep_hours'] - origin_row['_arr_hours']
                        halting = f"{format_hrs_safe(halt_hours)} at {origin_code}" if not pd.isna(halt_hours) else '-'
                    schedule_rows.append({
                        'Route Code': route_code,
                        'Route Path': origin_row['Route Path'],
                        'Legwise': f"Leg{leg_index + 1}",
                        'Legs': f"{origin_code} to {destination_code}",
                        'From Branch': origin_code,
                        'To Branch': destination_code,
                        'Departure Route Day': route_day_label(origin_row['_route_day_num']),
                        'Scheduled Departure Time': clock_label(origin_row['Schedule Departure Time']),
                        'Arrival Route Day': route_day_label(destination_row['_route_day_num']),
                        'Scheduled Arrival Time': clock_label(destination_row['Schedule Arrival Time']),
                        'Scheduled Driving Hours': format_hrs_safe(driving_hours),
                        'Scheduled Halting': halting,
                        'Scheduled TAT Till Destination': tat_by_route.get(route_code, '-') or '-'
                    })
            df = pd.DataFrame(schedule_rows)
            schedule_source = f"{combined_src_desc} · {len(df):,} derived route legs"

        for col in output_cols:
            if col not in df.columns:
                df[col] = ''
        df['Origin'] = df['From Branch'].fillna('').astype(str).str.strip()
        df['Destination'] = df['To Branch'].fillna('').astype(str).str.strip()

        file_signature = file_signature or get_route_lookup_signature()
        branch_by_code, branch_by_name, _, _, branch_source, _ = get_route_branch_lookup_data(file_signature)

        def branch_record(value):
            key = _lookup_key(value)
            return branch_by_code.get(key) or branch_by_name.get(key) or {}

        origin_records = [branch_record(value) for value in df['Origin']]
        destination_records = [branch_record(value) for value in df['Destination']]
        df['RO'] = [record.get('ro', '') or 'RO NOT MAPPED' for record in origin_records]
        df['Destination RO'] = [record.get('ro', '') or 'RO NOT MAPPED' for record in destination_records]
        df['Origin Branch'] = [record.get('name', '') or record.get('code', '') or str(value) for record, value in zip(origin_records, df['Origin'])]
        df['Destination Branch'] = [record.get('name', '') or record.get('code', '') or str(value) for record, value in zip(destination_records, df['Destination'])]
        result = sort_by_route_and_leg(df.reindex(columns=output_cols).fillna('')).reset_index(drop=True)
        result.attrs['branch_source'] = branch_source
        result.attrs['ondemand_source'] = ''
        result.attrs['schedule_source'] = schedule_source
        return result
    except Exception as exc:
        logging.exception("Could not load scheduled route master from the shared route workbook")
        st.warning(f"Could not read the uploaded Scheduled Route Master workbook: {exc}")
        return pd.DataFrame(columns=output_cols)


def build_formatted_excel_bytes(df, sheet_name, report_title, percent_columns=None, width_overrides=None, paper_size=8, landscape=True):
    """Write a compact, styled Excel table with filters, frozen headers, and print setup."""
    buffer = io.BytesIO()
    df_out = df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()
    percent_columns = set(percent_columns or [])
    width_overrides = width_overrides or {}
    if df_out.empty:
        if len(df_out.columns) == 0:
            df_out = pd.DataFrame(columns=['Status'])
        placeholder = {col: '' for col in df_out.columns}
        placeholder[df_out.columns[0]] = 'No records for the selected filters.'
        df_out = pd.DataFrame([placeholder])
    safe_sheet = str(sheet_name)[:31] or 'Report'
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        workbook = writer.book
        worksheet = workbook.add_worksheet(safe_sheet)
        writer.sheets[safe_sheet] = worksheet
        ncols = max(len(df_out.columns), 1)
        title_fmt = workbook.add_format({'bold': True, 'font_size': 16, 'font_color': '#FFFFFF', 'bg_color': '#102B46', 'valign': 'vcenter'})
        subtitle_fmt = workbook.add_format({'font_color': '#42566B', 'italic': True, 'bg_color': '#EAF2F8', 'valign': 'vcenter'})
        header_fmt = workbook.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#155E75', 'border': 1, 'border_color': '#0E7490', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        base_even_fmt = workbook.add_format({'bg_color': '#F2F7FB', 'font_color': '#14283B', 'bottom': 1, 'bottom_color': '#D9E3EC', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        base_odd_fmt = workbook.add_format({'bg_color': '#FFFFFF', 'font_color': '#14283B', 'bottom': 1, 'bottom_color': '#D9E3EC', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        low_even_fmt = workbook.add_format({'bg_color': '#DDF3E8', 'font_color': '#14532D', 'bold': True, 'bottom': 1, 'bottom_color': '#B8DDC8', 'align': 'center', 'valign': 'vcenter'})
        low_odd_fmt = workbook.add_format({'bg_color': '#EAF8F0', 'font_color': '#14532D', 'bold': True, 'bottom': 1, 'bottom_color': '#B8DDC8', 'align': 'center', 'valign': 'vcenter'})
        high_even_fmt = workbook.add_format({'bg_color': '#FCE1E1', 'font_color': '#8A1C1C', 'bold': True, 'bottom': 1, 'bottom_color': '#E9BABA', 'align': 'center', 'valign': 'vcenter'})
        high_odd_fmt = workbook.add_format({'bg_color': '#FFF0E0', 'font_color': '#8A3B0A', 'bold': True, 'bottom': 1, 'bottom_color': '#E9CBAA', 'align': 'center', 'valign': 'vcenter'})
        numeric_even_fmt = workbook.add_format({'bg_color': '#F2F7FB', 'font_color': '#14283B', 'bottom': 1, 'bottom_color': '#D9E3EC', 'num_format': '#,##0.00'})
        numeric_odd_fmt = workbook.add_format({'bg_color': '#FFFFFF', 'font_color': '#14283B', 'bottom': 1, 'bottom_color': '#D9E3EC', 'num_format': '#,##0.00'})
        worksheet.merge_range(0, 0, 0, ncols - 1, report_title, title_fmt)
        worksheet.merge_range(1, 0, 1, ncols - 1, f"Generated {get_ist_now():%d %b %Y, %I:%M %p} IST · Trackon Command Center", subtitle_fmt)
        worksheet.set_row(0, 30)
        worksheet.set_row(1, 21)
        for col_idx, col_name in enumerate(df_out.columns):
            worksheet.write(2, col_idx, str(col_name), header_fmt)
        worksheet.set_row(2, 34)
        for row_idx, (_, row) in enumerate(df_out.iterrows(), start=3):
            is_even = (row_idx - 3) % 2 == 0
            for col_idx, col_name in enumerate(df_out.columns):
                value = row[col_name]
                if isinstance(value, np.generic):
                    value = value.item()
                if value is None or (not isinstance(value, (list, dict)) and pd.isna(value)):
                    value = ''
                fmt = base_even_fmt if is_even else base_odd_fmt
                if col_name in percent_columns:
                    pct = parse_pct_from_str(value)
                    if pct is not None:
                        fmt = (high_even_fmt if is_even else high_odd_fmt) if pct >= 50 else (low_even_fmt if is_even else low_odd_fmt)
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    fmt = numeric_even_fmt if is_even else numeric_odd_fmt
                    worksheet.write_number(row_idx, col_idx, value, fmt)
                else:
                    worksheet.write(row_idx, col_idx, str(value), fmt)
            worksheet.set_row(row_idx, 24)
        for col_idx, col_name in enumerate(df_out.columns):
            values = df_out[col_name].fillna('').astype(str).tolist()
            measured = max([len(str(col_name))] + [min(len(value), 60) for value in values]) + 2
            worksheet.set_column(col_idx, col_idx, width_overrides.get(col_name, min(max(measured, 12), 38)))
        last_data_row = len(df_out) + 2
        worksheet.autofilter(2, 0, last_data_row, len(df_out.columns) - 1)
        worksheet.freeze_panes(3, 0)
        worksheet.set_landscape() if landscape else worksheet.set_portrait()
        worksheet.set_paper(paper_size)
        worksheet.fit_to_pages(1, 0)
        worksheet.repeat_rows(2)
        worksheet.set_margins(0.25, 0.25, 0.4, 0.4)
        worksheet.set_header('&LTrackon Command Center&R&P')
        worksheet.set_footer('&LConfidential meeting report&RPage &P of &N')
    return buffer.getvalue()

def _clean_ro_series(series):
    return series.fillna('RO NOT MAPPED').astype(str).str.strip().str.upper().replace({'': 'RO NOT MAPPED', 'NAN': 'RO NOT MAPPED', 'NONE': 'RO NOT MAPPED'})


# ==========================================
# 3B. DYNAMIC SUMMARY CALCULATORS (With Vendor Grouping)
# ==========================================
@st.cache_data(show_spinner=False, max_entries=12)
def build_ops_summary_from_raw(df_group):
    if df_group is None or df_group.empty:
        return pd.DataFrame()
    df_valid = df_group.copy()
    if 'E2E_Pair' not in df_valid.columns and 'Route Path' in df_valid.columns:
        df_valid['E2E_Pair'] = df_valid['Route Path'].apply(get_route_pair)
    df_valid = ensure_route_pair_col(df_valid, 'Route Path')
    if 'Origin' not in df_valid.columns and 'Route Path' in df_valid.columns:
        df_valid[['Origin', 'Destination']] = df_valid['Route Path'].apply(lambda x: pd.Series(extract_orig_dest(x)))
    if 'Leg_Num' not in df_valid.columns and 'Legwise' in df_valid.columns:
        df_valid['Leg_Num'] = extract_leg_num_val(df_valid['Legwise'])
    if 'Zone' not in df_valid.columns:
        df_valid['Zone'] = 'UNKNOWN ZONE'
    if 'LH Type' not in df_valid.columns:
        df_valid['LH Type'] = 'National LH'

    trip_col = 'Total_Trips'
    remark_text = df_valid.get('Remark', pd.Series('', index=df_valid.index)).fillna('').astype(str)
    df_valid['OO_Cnt'] = remark_text.str.contains('Ontime Dep, Ontime Arr', case=False, regex=False).astype('int8')
    df_valid['LL_Cnt'] = remark_text.str.contains('Late Dep, Late Arr', case=False, regex=False).astype('int8')
    df_valid['LO_Cnt'] = remark_text.str.contains('Late Dep, Ontime Arr', case=False, regex=False).astype('int8')
    df_valid['OL_Cnt'] = remark_text.str.contains('Ontime Dep, Late Arr', case=False, regex=False).astype('int8')
    
    group_cols = ['Zone', 'LH Type', 'E2E_Pair', 'Origin RO', 'Route Pair', 'Route Path', 'Origin', 'Destination', 'Leg_Num', 'Legwise', 'Legs']
    existing_gcols = [c for c in group_cols if c in df_valid.columns]
    
    agg_dict = {
        'MasterCDNo': 'count',
        'OO_Cnt': 'sum',
        'LO_Cnt': 'sum',
        'OL_Cnt': 'sum',
        'LL_Cnt': 'sum',
    }
    summary = df_valid.groupby(existing_gcols).agg(agg_dict).reset_index()
    summary.rename(columns={'MasterCDNo': trip_col}, inplace=True)
    
    summary['Ontime Dep, Ontime Arr %'] = summary.apply(lambda r: format_pct_cnt(r['OO_Cnt'], r[trip_col]), axis=1)
    summary['Late Dep, Late Arr %'] = summary.apply(lambda r: format_pct_cnt(r['LL_Cnt'], r[trip_col]), axis=1)
    summary['Late Dep, Ontime Arr %'] = summary.apply(lambda r: format_pct_cnt(r['LO_Cnt'], r[trip_col]), axis=1)
    summary['Ontime Dep, Late Arr %'] = summary.apply(lambda r: format_pct_cnt(r['OL_Cnt'], r[trip_col]), axis=1)
    return sort_by_route_and_leg(summary)

OPS_REMARK_OUTCOME_LABELS = [
    ('Ontime Dep, Ontime Arr', 'green', '🟢'),
    ('Ontime Dep, Late Arr', 'soft_red', '🌸'),
    ('Late Dep, Late Arr', 'red', '🔴'),
    ('Late Dep, Ontime Arr', 'purple', '🟣'),
    ('Late Dep, In-Transit', 'yellow', '🟡'),
    ('Ontime Dep, In-Transit', 'yellow', '🟡'),
    ('Missing Schedule', 'yellow', '🟡'),
    ('No Departure', 'red', '🔴'),
    ('In-Transit', 'yellow', '🟡'),
    ('Other', 'muted', '⚪')
]

def ops_remark_outcome_series(df_raw):
    """Return one exclusive outcome per trip, based on Remark first."""
    if not isinstance(df_raw, pd.DataFrame) or df_raw.empty:
        return pd.Series(dtype=object)
    remark_col = get_col(df_raw, ['Remark'])
    dep_col = get_col(df_raw, ['Dep_Status'])
    arr_col = get_col(df_raw, ['Arr_Status'])
    remark = df_raw[remark_col].fillna('').astype(str) if remark_col else pd.Series('', index=df_raw.index)
    dep = df_raw[dep_col].fillna('').astype(str) if dep_col else pd.Series('', index=df_raw.index)
    arr = df_raw[arr_col].fillna('').astype(str) if arr_col else pd.Series('', index=df_raw.index)
    outcome = remark.where(remark.str.strip().ne(''), dep + ', ' + arr)
    outcome = outcome.str.casefold().str.replace(r'\s+', ' ', regex=True).str.strip()
    patterns = [
        ('Missing Schedule', r'missing\s+(?:sch|schedule)'),
        ('No Departure', r'no\s+dep(?:arture)?'),
        ('Late Dep, Late Arr', r'late\s+(?:dep|departure)\s*,\s*late\s+(?:arr|arrival)'),
        ('Ontime Dep, Late Arr', r'ontime\s+(?:dep|departure)\s*,\s*late\s+(?:arr|arrival)'),
        ('Late Dep, In-Transit', r'late\s+(?:dep|departure)\s*,\s*in-transit'),
        ('Ontime Dep, Ontime Arr', r'ontime\s+(?:dep|departure)\s*,\s*ontime\s+(?:arr|arrival)'),
        ('Late Dep, Ontime Arr', r'late\s+(?:dep|departure)\s*,\s*ontime\s+(?:arr|arrival)'),
        ('Ontime Dep, In-Transit', r'ontime\s+(?:dep|departure)\s*,\s*in-transit'),
        ('In-Transit', r'in-transit')
    ]
    buckets = pd.Series('Other', index=df_raw.index, dtype=object)
    unassigned = pd.Series(True, index=df_raw.index)
    for label, pattern in patterns:
        matched = unassigned & outcome.str.contains(pattern, regex=True, na=False)
        buckets.loc[matched] = label
        unassigned.loc[matched] = False
    return buckets

def summarize_ops_remark_outcomes(df_raw):
    """Count selected rows using their cached exclusive Remark outcome."""
    labels = OPS_REMARK_OUTCOME_LABELS
    if not isinstance(df_raw, pd.DataFrame) or df_raw.empty:
        return {label: 0 for label, _, _ in labels}, 0, labels
    outcomes = (
        df_raw['_OpsRemarkOutcome']
        if '_OpsRemarkOutcome' in df_raw.columns
        else ops_remark_outcome_series(df_raw)
    )
    counts = outcomes.value_counts().to_dict()
    return {label: int(counts.get(label, 0)) for label, _, _ in labels}, len(df_raw), labels

@st.cache_data(show_spinner=False, max_entries=8)
def build_vendor_summary_from_raw(df_vperf_raw):
    if df_vperf_raw is None or df_vperf_raw.empty:
        return pd.DataFrame()
    df_in = df_vperf_raw.copy()
    if 'VendorName' in df_in.columns:
        df_in['VendorName'] = df_in['VendorName'].apply(normalize_vendor_name)
    if 'Zone' not in df_in.columns:
        df_in['Zone'] = 'UNKNOWN ZONE'
    df_in = ensure_route_pair_col(df_in, 'Route Path')
    sum_cols = ['Zone', 'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'VendorName']
    existing_scols = [c for c in sum_cols if c in df_in.columns]
    
    perf_sum = df_in.groupby(existing_scols).agg(
        Total_Trips=('MasterCDNo', 'count'),
        Ontime_Cnt=('Remark with 15 min waiver', lambda x: (x == 'Ontime Arrival').sum()),
        Late_Cnt=('Remark with 15 min waiver', lambda x: (x == 'Late Arrival').sum()),
        Transit_Cnt=('Remark with 15 min waiver', lambda x: (x == 'In-Transit').sum()),
        Missing_Cnt=('Remark with 15 min waiver', lambda x: (x == 'Missing Schedule').sum())
    ).reset_index()
    
    perf_sum['Ontime Arrival'] = perf_sum.apply(lambda r: format_pct_cnt(r['Ontime_Cnt'], r['Total_Trips']), axis=1)
    perf_sum['Late Arrival'] = perf_sum.apply(lambda r: format_pct_cnt(r['Late_Cnt'], r['Total_Trips']), axis=1)
    perf_sum['In-Transit'] = perf_sum.apply(lambda r: format_pct_cnt(r['Transit_Cnt'], r['Total_Trips']), axis=1)
    perf_sum['Missing Schedule'] = perf_sum.apply(lambda r: format_pct_cnt(r['Missing_Cnt'], r['Total_Trips']), axis=1)
    
    perf_sum = perf_sum.drop(columns=['Ontime_Cnt', 'Late_Cnt', 'Transit_Cnt', 'Missing_Cnt'], errors='ignore')
    return sort_by_route_and_leg(perf_sum)

@st.cache_data(show_spinner=False, max_entries=8)
def build_cpk_tables_from_raw(df_updn_in):
    out = {
        'CPK_National_Zonal_UpDown': pd.DataFrame(),
        'CPK_National_Zonal_Master': pd.DataFrame(),
        'CPK_Feeder_Regional': pd.DataFrame(),
        'CPK_Coloader': pd.DataFrame()
    }
    if df_updn_in is None or df_updn_in.empty:
        return out
    df_updn = df_updn_in.copy()
    if 'VendorName' in df_updn.columns:
        df_updn['VendorName'] = df_updn['VendorName'].apply(normalize_vendor_name)
    df_updn['Trip_Rate'] = np.where(df_updn['Trips'] > 0, df_updn['Cost'] / df_updn['Trips'], 0).round(2)
    df_updn['Trip_Rate_Str'] = "₹" + df_updn['Trip_Rate'].astype(str)
    df_updn['Total_Cap_Raw'] = df_updn['Cap'] * df_updn['Trips']
    
    # 1. National & Zonal
    nz_mask = df_updn['Final_Type'].isin(['National LH', 'Zonal LH'])
    if nz_mask.any():
        agg_nz_updown = df_updn[nz_mask].groupby(['RO_Clean', 'Zone', 'Final_Route', 'Final_Type', 'Cap', 'SortKey', 'Trip_Rate']).agg(
            Total_Trips=('Trips', 'sum'),
            Total_Carried_Wt=('Wt', 'sum'),
            Total_Trip_Cost=('Cost', 'sum'),
            VendorName=('VendorName', lambda x: ', '.join(sorted(set(x.dropna().astype(str))))),
            Per_Trip_Cost=('Trip_Rate_Str', lambda x: ', '.join(sorted(set(x.dropna().astype(str)))))
        ).reset_index()
        agg_nz_updown['Total Capacity'] = agg_nz_updown['Cap'] * agg_nz_updown['Total_Trips']
        agg_nz_updown['Overall CPK'] = np.where(agg_nz_updown['Total_Carried_Wt'] > 0, agg_nz_updown['Total_Trip_Cost'] / agg_nz_updown['Total_Carried_Wt'], 0)
        agg_nz_updown['Overall Util %'] = np.where(agg_nz_updown['Total Capacity'] > 0, agg_nz_updown['Total_Carried_Wt'] / agg_nz_updown['Total Capacity'], 0)
        nz_updown_final = agg_nz_updown[['Zone', 'RO_Clean', 'Final_Route', 'Final_Type', 'Overall CPK', 'Overall Util %', 'Cap', 'Total Capacity', 'Total_Carried_Wt', 'Per_Trip_Cost', 'Total_Trip_Cost', 'Total_Trips', 'VendorName', 'SortKey']]
        nz_updown_final.columns = ["Zone", "VendorRO", "Route (UP/DOWN)", "Type", "Overall CPK", "Overall Util %", "VehCap (Base)", "Total Capacity", "Total Carried Wt", "Per Trip Cost", "Total Trip Cost", "Total Trips", "Vendor(s)", "SortKey"]
        out['CPK_National_Zonal_UpDown'] = nz_updown_final.sort_values(by=['Type', 'SortKey', 'Route (UP/DOWN)'])
        
        agg_nz_master = df_updn[nz_mask].groupby(['RO_Clean', 'Zone', 'SortKey', 'Final_Type']).agg(
            Total_Trips=('Trips', 'sum'),
            Total_Carried_Wt=('Wt', 'sum'),
            Total_Trip_Cost=('Cost', 'sum'),
            Total_Capacity=('Total_Cap_Raw', 'sum'),
            Unique_Vendors=('VendorName', lambda x: x.nunique()),
            VendorName=('VendorName', lambda x: ', '.join(sorted(set(x.dropna().astype(str))))),
            Route_Path=('Final_Route', lambda x: ', '.join(sorted(set(x.dropna().astype(str))))),
            Per_Trip_Cost=('Trip_Rate_Str', lambda x: ', '.join(sorted(set(x.dropna().astype(str)))))
        ).reset_index()
        agg_nz_master['Overall CPK'] = np.where(agg_nz_master['Total_Carried_Wt'] > 0, agg_nz_master['Total_Trip_Cost'] / agg_nz_master['Total_Carried_Wt'], 0)
        agg_nz_master['Overall Util %'] = np.where(agg_nz_master['Total_Capacity'] > 0, agg_nz_master['Total_Carried_Wt'] / agg_nz_master['Total_Capacity'], 0)
        nz_master_final = agg_nz_master[['Zone', 'RO_Clean', 'Route_Path', 'Final_Type', 'Overall CPK', 'Overall Util %', 'Total_Capacity', 'Total_Carried_Wt', 'Per_Trip_Cost', 'Total_Trip_Cost', 'Total_Trips', 'Unique_Vendors', 'VendorName', 'SortKey']]
        nz_master_final.columns = ["Zone", "VendorRO", "Route Path", "Type", "Overall CPK", "Overall Util %", "Total Capacity", "Total Carried Wt", "Per Trip Cost", "Total Trip Cost", "Total Trips", "Unique Vendors", "Vendor(s)", "Route Pair"]
        out['CPK_National_Zonal_Master'] = nz_master_final.sort_values(by=['Type', 'Overall Util %'])

    # 2. Feeder & Regional
    fr_mask = df_updn['Final_Type'].isin(['Regional LH', 'Feeder'])
    if fr_mask.any():
        agg_fr = df_updn[fr_mask].groupby(['RO_Clean', 'Zone', 'Vehicle No', 'Final_Type', 'Cap', 'Trip_Rate']).agg(
            Total_Trips=('Trips', 'sum'),
            Total_Carried_Wt=('Wt', 'sum'),
            Total_Trip_Cost=('Cost', 'sum'),
            VendorName=('VendorName', lambda x: ', '.join(sorted(set(x.dropna().astype(str))))),
            Per_Trip_Cost=('Trip_Rate_Str', lambda x: ', '.join(sorted(set(x.dropna().astype(str))))),
            Routes_Covered=('Final_Route', lambda x: ', '.join(sorted(set(x.dropna().astype(str)))))
        ).reset_index()
        agg_fr['Total Capacity'] = agg_fr['Cap'] * agg_fr['Total_Trips']
        agg_fr['Overall CPK'] = np.where(agg_fr['Total_Carried_Wt'] > 0, agg_fr['Total_Trip_Cost'] / agg_fr['Total_Carried_Wt'], 0)
        agg_fr['Overall Util %'] = np.where(agg_fr['Total Capacity'] > 0, agg_fr['Total_Carried_Wt'] / agg_fr['Total Capacity'], 0)
        fr_final = agg_fr[['Zone', 'RO_Clean', 'Vehicle No', 'Final_Type', 'Overall CPK', 'Overall Util %', 'Cap', 'Total Capacity', 'Total_Carried_Wt', 'Per_Trip_Cost', 'Total_Trip_Cost', 'Total_Trips', 'VendorName', 'Routes_Covered']]
        fr_final.columns = ["Zone", "VendorRO", "Vehicle No", "Type", "Overall CPK", "Overall Util %", "VehCap (Base)", "Total Capacity", "Total Carried Wt", "Per Trip Cost", "Total Trip Cost", "Total Trips", "Vendor(s)", "Routes Covered"]
        out['CPK_Feeder_Regional'] = fr_final.sort_values(by=['Type', 'VendorRO', 'Overall Util %'])
        
    # 3. Co-loader
    col_mask = df_updn['Final_Type'] == 'CO-LOADER'
    if col_mask.any():
        agg_col = df_updn[col_mask].groupby(['RO_Clean', 'Zone', 'VendorName', 'Final_Route', 'Vehicle No', 'Trip_Rate']).agg(
            Total_Trips=('Trips', 'sum'),
            Total_Carried_Wt=('Wt', 'sum'),
            Total_Trip_Cost=('Cost', 'sum'),
            Per_Trip_Cost=('Trip_Rate_Str', lambda x: ', '.join(sorted(set(x.dropna().astype(str)))))
        ).reset_index()
        agg_col['Cap'] = df_updn[col_mask].groupby(['RO_Clean', 'Zone', 'VendorName', 'Final_Route', 'Vehicle No', 'Trip_Rate'])['Cap'].max().values
        agg_col['Total Capacity'] = agg_col['Cap'] * agg_col['Total_Trips']
        agg_col['Overall CPK'] = np.where(agg_col['Total_Carried_Wt'] > 0, agg_col['Total_Trip_Cost'] / agg_col['Total_Carried_Wt'], 0)
        agg_col['Overall Util %'] = np.where(agg_col['Total Capacity'] > 0, agg_col['Total_Carried_Wt'] / agg_col['Total Capacity'], 0)
        col_final = agg_col[['Zone', 'RO_Clean', 'VendorName', 'Final_Route', 'Vehicle No', 'Overall CPK', 'Overall Util %', 'Cap', 'Total Capacity', 'Total_Carried_Wt', 'Per_Trip_Cost', 'Total_Trip_Cost', 'Total_Trips']]
        col_final.columns = ["Zone", "VendorRO", "Vendor(s)", "Route", "Vehicle No", "Overall CPK", "Overall Util %", "VehCap (Base)", "Total Capacity", "Total Carried Wt", "Per Trip Cost", "Total Trip Cost", "Total Trips"]
        out['CPK_Coloader'] = col_final.sort_values(by=['VendorRO', 'Overall Util %'])
        
    return out

# ==========================================
# 3C. EMAIL TEXT SUMMARY FORMATTER (Clean, Grouped & Aligned)
# ==========================================
def build_clean_email_message(recipient_title, duration_label, ops_sum_df=None, ven_sum_df=None, pay_df=None, cpk_df=None):
    clean_dur = str(duration_label).replace("((", "(").replace("))", ")")
    
    lines = []
    lines.append(f"Dear {recipient_title},")
    lines.append("")
    lines.append(f"Please find the performance summary for {clean_dur}:")
    lines.append("")

    # 1. VENDOR PERFORMANCE BLOCK (Grouped by Route & Vendor)
    if ven_sum_df is not None and not ven_sum_df.empty:
        df_v = sort_by_route_and_leg(ven_sum_df)
        tot_t = int(df_v['Total_Trips'].sum()) if 'Total_Trips' in df_v.columns else len(df_v)
        lines.append(f"📌 VENDOR PERFORMANCE SUMMARY (Total Leg Trips: {tot_t})")
        lines.append("==========================================================")
        
        for route_name, grp in df_v.groupby('Route Path', sort=False):
            _rp_v = str(grp['Route Pair'].iloc[0]).strip() if 'Route Pair' in grp.columns and not grp.empty else get_route_pair(route_name)
            lines.append(f"🚛 Route: {route_name}  [Pair: {_rp_v}]")
            for _, r in grp.iterrows():
                lg = str(r.get('Legwise', '')).strip()
                leg_nodes = str(r.get('Legs', '')).strip()
                v_name = str(r.get('VendorName', '')).strip()
                tr = int(r.get('Total_Trips', 0))
                ot = str(r.get('Ontime Arrival', '0%')).strip()
                lt = str(r.get('Late Arrival', '0%')).strip()
                it = str(r.get('In-Transit', '0%')).strip()
                
                it_str = f" | 🟡 In-Transit: {it}" if not it.startswith("0.0%") and not it.startswith("0%") else ""
                lines.append(f"   • {lg} ({leg_nodes}) [{v_name}] | Trips: {tr}  ➔  🟢 Ontime: {ot}  |  🔴 Late: {lt}{it_str}")
            lines.append("")

    # 2. OPERATIONS PERFORMANCE BLOCK
    if ops_sum_df is not None and not ops_sum_df.empty:
        df_o = sort_by_route_and_leg(ops_sum_df)
        tot_o = int(df_o['Total_Trips'].sum()) if 'Total_Trips' in df_o.columns else len(df_o)
        lines.append(f"📌 OPERATIONS PERFORMANCE SUMMARY (Total Leg Trips: {tot_o})")
        lines.append("==========================================================")
        
        for route_name, grp in df_o.groupby('Route Path', sort=False):
            _rp_o = str(grp['Route Pair'].iloc[0]).strip() if 'Route Pair' in grp.columns and not grp.empty else get_route_pair(route_name)
            lines.append(f"🛣️ Route: {route_name}  [Pair: {_rp_o}]")
            for _, r in grp.iterrows():
                lg = str(r.get('Legwise', '')).strip()
                leg_nodes = str(r.get('Legs', '')).strip()
                tr = int(r.get('Total_Trips', 0))
                oo = str(r.get('Ontime Dep, Ontime Arr %', '0%')).strip()
                ll = str(r.get('Late Dep, Late Arr %', '0%')).strip()
                ol = str(r.get('Ontime Dep, Late Arr %', '0%')).strip()
                lo = str(r.get('Late Dep, Ontime Arr %', '0%')).strip()
                
                lines.append(
                    f"   • {lg} ({leg_nodes}) | Trips: {tr}  ➔  "
                    f"🟢 Ontime Dep-Arr: {oo} | 🔴 Late Dep-Arr: {ll} | 🟡 OntimeDep-LateArr: {ol} | 🟣 LateDep-OntimeArr: {lo}"
                )
            lines.append("")

    # 3. CPK & UTILIZATION BLOCK
    if cpk_df is not None and not cpk_df.empty and 'Total Trips' in cpk_df.columns:
        tot_cpk_trips = int(cpk_df['Total Trips'].sum())
        tot_wt = cpk_df['Total Carried Wt'].sum() if 'Total Carried Wt' in cpk_df.columns else 0
        tot_cap = cpk_df['Total Capacity'].sum() if 'Total Capacity' in cpk_df.columns else 0
        tot_cost = cpk_df['Total Trip Cost'].sum() if 'Total Trip Cost' in cpk_df.columns else 0
        util_p = (tot_wt / tot_cap * 100) if tot_cap > 0 else 0
        cpk_v = (tot_cost / tot_wt) if tot_wt > 0 else 0
        lines.append("📌 NETWORK UTILIZATION & CPK SUMMARY")
        lines.append("==========================================================")
        lines.append(f"   • Total Trips: {tot_cpk_trips}  |  Overall Utilization: {util_p:.1f}%  |  Overall CPK: Rs.{cpk_v:.2f}")
        lines.append("")

    # 4. PAYMENT PENDING BLOCK
    if pay_df is not None and not pay_df.empty:
        lines.append(f"📌 PAYMENT RECORDS SUMMARY (Total Bills: {len(pay_df)})")
        lines.append("==========================================================")
        if 'Department Bucket' in pay_df.columns:
            b_counts = pay_df['Department Bucket'].value_counts()
            for b_name, b_cnt in b_counts.items():
                lines.append(f"   • {b_name}: {b_cnt} Bills")
        lines.append("")

    lines.append("Detailed Excel data is attached with this mail. Please check and take required action.")
    lines.append("")
    lines.append("Thanks,")
    lines.append("Ajay Singh Rawat")
    lines.append("Fleet Operation Executive")
    return "\n".join(lines)

# ==========================================
# 4. UI & EXCEL HIGHLIGHTING ENGINE
# ==========================================
# === [MODULE_START: Excel Styling & VIP Export Engine] ===
def clean_dataframe_for_excel(df_in, sheet_type="generic", preserve_order=False):
    if df_in is None or df_in.empty:
        return pd.DataFrame()
    df = df_in.copy()
    
    if 'VendorName' in df.columns:
        df['VendorName'] = df['VendorName'].apply(normalize_vendor_name)
        
    if not preserve_order:
        df = sort_by_route_and_leg(df)
    
    if sheet_type in ("late_dep", "zone_insights"):
        cols_to_remove = [c for c in JUNK_EXCEL_COLS if c in df.columns and c != 'Zone']
        df.drop(columns=cols_to_remove, inplace=True, errors='ignore')
        return df
    cols_to_remove = [c for c in JUNK_EXCEL_COLS if c in df.columns]
    df.drop(columns=cols_to_remove, inplace=True, errors='ignore')
    
    if sheet_type in ("ops_sum", "ops_raw", "ven_sum", "ven_raw") and 'Route Path' in df.columns:
        df = ensure_route_pair_col(df, 'Route Path')
    if sheet_type == "ops_sum":
        preferred = [
            'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'Total_Trips',
            'Ontime Dep, Ontime Arr %', 'Late Dep, Late Arr %',
            'Ontime Dep, Late Arr %', 'Late Dep, Ontime Arr %'
        ]
        df.drop(columns=['Ontime Dep, In-Transit', 'Late Dep, In-Transit'], errors='ignore', inplace=True)
        pct_cols = [c for c in df.columns if '%' in c]
        for c in pct_cols:
            df[c] = df[c].apply(format_ops_badge)
    elif sheet_type == "ops_raw":
        preferred = [
            'MCD_StartDate', 'Remark', 'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs',
            'Scheduled Departure Time', 'Actual Departure Time',
            'Scheduled Arrival Time', 'Actual Arrival Time',
            'Scheduled Halting', 'Actual Halting', 'VendorName',
            'VehicleNo', 'MasterCDNo', 'RouteCode'
        ]
    elif sheet_type == "ven_sum":
        preferred = [
            'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'VendorName',
            'Total_Trips', 'Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule'
        ]
    elif sheet_type == "ven_raw":
        preferred = [
            'Date', 'Remark with 15 min waiver', 'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs',
            'VendorName', 'VehicleNo', 'Actual Departure Time',
            'Actual Arrival Time', 'Given Driving Hours',
            'Actual Driving Hours', 'Delay Hours',
            'MasterCDNo', 'RouteCode'
        ]
    elif sheet_type == "cpk_raw":
        preferred = [
            'RO_Clean', 'Final_Route', 'Final_Type', 'VendorName',
            'Vehicle No', 'Date', 'Cap', 'Wt', 'Trips', 'Cost'
        ]
    else:
        preferred = [
            'Origin RO', 'VendorRO', 'RO Name', 'Route Path', 'Route',
            'Legwise', 'Legs', 'VendorName', 'Vendor(s)', 'VehicleNo',
            'Vehicle No', 'Total_Trips', 'Total Trips'
        ]
        
    front_cols = [c for c in preferred if c in df.columns]
    remaining_cols = [c for c in df.columns if c not in front_cols]
    df = df[front_cols + remaining_cols]
    return df

def style_ui_dataframe(df_in):
    """Applies Green (Achievement), Red (Failure), Yellow (Warning), Purple highlights to Streamlit UI tables."""
    if df_in is None or df_in.empty:
        return df_in

    def tone_css(tone):
        bg, fg = THEME_STATUS_PALETTE.get(tone, THEME_STATUS_PALETTE['muted'])
        return f'background-color: {bg}; color: {fg}; font-weight: bold;'

    def ui_cell_color(val, col_name):
        if pd.isna(val):
            return ''
        s_val = str(val).strip()
        s_lower = s_val.lower()
        c_lower = str(col_name).lower()
        pct = parse_pct_from_str(s_val)
        if 'util' in c_lower and pct is not None and pct <= 1:
            pct *= 100
        if not s_lower or s_lower in ('-', 'nan', 'none'):
            return ''

        if c_lower == 'payment pending / paid' or s_lower == 'payment pending / paid':
            return tone_css('green')
        if c_lower == 'finance hold' or s_lower == 'finance hold':
            return tone_css('red')
        if c_lower == 'finance pending' or s_lower == 'finance pending':
            return tone_css('yellow')
        if c_lower == 'other' or s_lower == 'other':
            return tone_css('yellow')
        if c_lower in ['draft', 'draft bills'] or s_lower == 'draft':
            return tone_css('red')
        if c_lower == 'underutilized routes':
            return tone_css('red')
        if c_lower == 'efficiently utilized routes':
            return tone_css('green')

        # Schedule outcomes follow the Remark pair first, before generic arrival/departure rules.
        if 'late dep, in-transit' in c_lower:
            return tone_css('yellow' if pct is None or pct > 0 else 'muted')
        if 'ontime dep, late arr' in c_lower:
            return tone_css('soft_red' if pct is None or pct > 0 else 'muted')
        if 'late dep, ontime arr' in c_lower:
            return tone_css('purple' if pct is None or pct > 0 else 'muted')
        if 'late dep, late arr' in c_lower:
            return tone_css('red' if pct is None or pct > 0 else 'muted')
        if 'ontime dep, ontime arr' in c_lower:
            return tone_css('green' if pct is None or pct > 0 else 'muted')
        if 'in-transit' in c_lower:
            return tone_css('yellow' if pct is None or pct > 0 else 'muted')
        if 'missing schedule' in c_lower:
            return tone_css('yellow' if pct is None or pct > 0 else 'muted')
        if 'no departure' in c_lower:
            return tone_css('red' if pct is None or pct > 0 else 'muted')
        if 'late arrival' in c_lower or 'late departure' in c_lower or 'late dep' in c_lower or 'late arr' in c_lower:
            return tone_css('red' if pct is None or pct > 0 else 'muted')
        if 'ontime arrival' in c_lower:
            return tone_css('green' if pct is None or pct > 0 else 'muted')
        if 'on-time' in c_lower and 'departure' not in c_lower and any(period in c_lower for period in ['previous 7 days', 'current 7 days', 'all available']):
            return tone_css('green' if pct is not None and pct > 0 else 'muted')
        if 'ontime departure' in c_lower or ('on-time' in c_lower and 'departure' in c_lower):
            if pct is not None:
                return tone_css('green' if pct >= 95 else ('yellow' if pct >= 80 else 'red'))

        # Status text rules also cover raw-trip and payment tables.
        if 'late dep, late arr' in s_lower:
            return tone_css('red')
        if 'ontime dep, late arr' in s_lower:
            return tone_css('soft_red')
        if 'late dep, in-transit' in s_lower:
            return tone_css('yellow')
        if 'ontime dep, ontime arr' in s_lower:
            return tone_css('green')
        if 'late dep, ontime arr' in s_lower:
            return tone_css('yellow')
        if 'missing sch' in s_lower or 'missing schedule' in s_lower:
            return tone_css('yellow')
        if 'ontime dep, in-transit' in s_lower or 'in-transit' in s_lower or 'finance pending' in s_lower or 'finance hold' in s_lower or 'cost control pending' in s_lower or 'pending' in s_lower:
            return tone_css('yellow')
        if any(k in s_lower for k in ['late arrival', 'late departure', 'no dep', 'no arrival', 'other', 'draft', 'disabled', 'underutilized']):
            return tone_css('red')
        if 'ontime arrival' in s_lower or 'ontime departure' in s_lower or s_lower == 'paid' or 'paid achievement' in s_lower or 'active' in s_lower or 'efficiently utilized' in s_lower:
            return tone_css('green')
        if 'payment pending / paid' in s_lower:
            return tone_css('green')

        if 'util' in c_lower and pct is not None:
            return tone_css('red') if pct < 60 else (tone_css('yellow') if pct < 80 else tone_css('green'))

        if any(word in c_lower for word in ['payment pending / paid', 'payment pending']):
            return tone_css('yellow') if pct is None or pct > 0 else tone_css('muted')
        if any(word in c_lower for word in ['other', 'draft']):
            return tone_css('red') if pct is None or pct > 0 else tone_css('green')
        if any(word in c_lower for word in ['finance pending', 'finance hold', 'cost control pending']):
            return tone_css('yellow') if pct is None or pct > 0 else tone_css('green')
        if 'underutilized' in c_lower:
            return tone_css('red') if pct is None or pct > 0 else tone_css('green')
        if 'efficiently utilized' in c_lower:
            return tone_css('green') if pct is None or pct > 0 else tone_css('muted')

        if c_lower == 'delay hours' and s_val not in ['', '-', '0:00']:
            if not s_val.startswith('-'):
                try:
                    parts = s_val.split(':')
                    if (int(parts[0]) + int(parts[1]) / 60.0) > 0.25:
                        return tone_css('red')
                except:
                    pass
            return tone_css('green')

        if pct is not None and 'late' in c_lower:
            return tone_css('red' if pct > 0 else 'muted')
        if pct is not None and ('previous 7 days' in c_lower or 'current 7 days' in c_lower or 'all available' in c_lower) and 'on-time' in c_lower:
            return tone_css('green' if pct > 0 else 'muted')

        if '%' in c_lower and pct is not None:
            if pct == 0:
                return tone_css('muted')
            if any(k in c_lower for k in ['achievement', 'ontime', 'on-time']):
                return tone_css('green' if pct >= 95 else ('yellow' if pct >= 80 else 'red'))
            return tone_css('muted')

        return ''

    styled = df_in.style.set_properties(**{
        'background-color': selected_theme['card1'],
        'color': selected_theme['text'],
        'border-color': selected_theme['line'],
        'font-size': '12px',
        'padding': '7px 9px',
        'text-align': 'center',
        'vertical-align': 'middle'
    }).set_table_styles([
        {'selector': 'th', 'props': [
            ('background-color', selected_theme['card2']), ('color', selected_theme['text']),
            ('font-weight', '700'), ('border-color', selected_theme['line']),
            ('padding', '8px 9px'), ('text-align', 'center')
        ]},
        {'selector': 'td', 'props': [('border-color', selected_theme['line']), ('text-align', 'center'), ('vertical-align', 'middle')]},
    ], overwrite=False)
    for col in df_in.columns:
        if hasattr(styled, 'map'):
            styled = styled.map(lambda x, c=col: ui_cell_color(x, c), subset=[col])
        else:
            styled = styled.applymap(lambda x, c=col: ui_cell_color(x, c), subset=[col])
    status_cols = [col for col in ['Payment Group', 'Operations Outcome', 'Remark with 15 min waiver', 'Remark', 'Dep_Status', 'Arr_Status'] if col in df_in.columns]
    status_text = df_in[status_cols].fillna('').astype(str).apply(lambda col: col.str.lower()) if status_cols else pd.DataFrame(index=df_in.index)
    def contains_status(pattern):
        if status_text.empty:
            return pd.Series(False, index=df_in.index)
        return status_text.apply(lambda col: col.str.contains(pattern, regex=True, na=False)).any(axis=1)
    row_tones = pd.Series('', index=df_in.index, dtype=object)
    payment_good = contains_status(r'^paid$|paid achievement|payment completed')
    row_tones.loc[payment_good] = 'green'
    row_tones.loc[contains_status(r'payment pending|finance pending|finance hold|cost control pending|in-transit')] = 'yellow'
    row_tones.loc[contains_status(r'late dep, ontime arr')] = 'yellow'
    row_tones.loc[contains_status(r'ontime dep, ontime arr|ontime arrival')] = 'green'
    row_tones.loc[contains_status(r'ontime dep, late arr')] = 'soft_red'
    # Apply exact paired Remark outcomes last, so a mixed row follows its actual trip result.
    row_tones.loc[contains_status(r'late dep, in-transit')] = 'yellow'
    row_tones.loc[contains_status(r'late dep, late arr|^draft$|late arrival|late departure|no dep|no arrival')] = 'red'
    row_tones.loc[contains_status(r'missing sch|missing schedule')] = 'yellow'
    row_tones.loc[contains_status(r'payment pending / paid')] = 'green'
    row_tones.loc[contains_status(r'finance hold')] = 'red'
    row_tones.loc[contains_status(r'^other$')] = 'yellow'
    if 'Utilization Class' in df_in.columns:
        util_class = df_in['Utilization Class'].fillna('').astype(str).str.lower()
        row_tones.loc[util_class.str.contains('efficiently', na=False)] = 'green'
        row_tones.loc[util_class.str.contains('underutilized', na=False)] = 'red'
    row_style = pd.DataFrame('', index=df_in.index, columns=df_in.columns)
    for tone in ['green', 'soft_red', 'red', 'yellow', 'purple', 'muted']:
        row_style.loc[row_tones.eq(tone), :] = tone_css(tone)
    styled = styled.apply(lambda col: row_style[col.name], axis=0)
    return styled

def write_styled_sheet_to_excel(writer, df_in, sheet_name, sheet_type="generic", preserve_order=False):
    df = clean_dataframe_for_excel(df_in, sheet_type=sheet_type, preserve_order=preserve_order)
    if not df.empty and df.columns.duplicated().any():
        df = df.loc[:, ~df.columns.duplicated()].copy()
    workbook = writer.book
    worksheet = workbook.add_worksheet(sheet_name)
    writer.sheets[sheet_name] = worksheet
    
    header_fmt = workbook.add_format({
        'bold': True, 'bg_color': '#1E3A8A', 'font_color': 'white',
        'border': 1, 'align': 'center', 'valign': 'vcenter', 'text_wrap': True
    })
    cell_fmt = workbook.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter'})
    center_fmt = workbook.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter'})
    muted_fmt = workbook.add_format({'border': 1, 'align': 'center', 'valign': 'vcenter', 'font_color': '#9CA3AF'})
    
    green_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#D4EDDA', 'font_color': '#155724',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    red_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#F8D7DA', 'font_color': '#721C24',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    soft_red_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#FFF1F2', 'font_color': '#9F1239',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    yellow_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#FFF3CD', 'font_color': '#856404',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    purple_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#E2D9F3', 'font_color': '#4A148C',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    blue_bold_fmt = workbook.add_format({
        'border': 1, 'bg_color': '#DBEAFE', 'font_color': '#1E3A8A',
        'bold': True, 'align': 'center', 'valign': 'vcenter'
    })
    total_row_fmt = workbook.add_format({
        'bold': True, 'bg_color': '#D9E8FB', 'font_color': '#0F172A',
        'border': 1, 'top': 2, 'bottom': 2, 'top_color': '#1E3A8A', 'bottom_color': '#1E3A8A',
        'align': 'center', 'valign': 'vcenter'
    })
    sub_row_fmt = workbook.add_format({
        'bold': True, 'bg_color': '#EAF2FB', 'font_color': '#0F172A',
        'border': 1, 'top': 1, 'bottom': 2, 'top_color': '#64748B', 'bottom_color': '#1E3A8A',
        'align': 'center', 'valign': 'vcenter'
    })
    row_green_fmt = workbook.add_format({'border': 1, 'bg_color': '#E2F0D9', 'font_color': '#1F4E2B', 'align': 'center', 'valign': 'vcenter'})
    row_red_fmt = workbook.add_format({'border': 1, 'bg_color': '#FCE4D6', 'font_color': '#7F1D1D', 'align': 'center', 'valign': 'vcenter'})
    row_soft_red_fmt = workbook.add_format({'border': 1, 'bg_color': '#FFF1F2', 'font_color': '#9F1239', 'align': 'center', 'valign': 'vcenter'})
    row_yellow_fmt = workbook.add_format({'border': 1, 'bg_color': '#FFF2CC', 'font_color': '#7F6000', 'align': 'center', 'valign': 'vcenter'})
    row_purple_fmt = workbook.add_format({'border': 1, 'bg_color': '#E4DFEC', 'font_color': '#4C2A69', 'align': 'center', 'valign': 'vcenter'})

    if df.empty:
        worksheet.write(0, 0, "No Data Available", header_fmt)
        return

    _num_fmt_cache = {}
    worksheet.set_row(0, 26)
    for col_idx, col_name in enumerate(df.columns):
        worksheet.write(0, col_idx, str(col_name), header_fmt)

    _sla_xl = get_sla_thresholds()
    _xl_u_cut = _sla_xl["util_red_pct"]
    _xl_cpk_cut = _sla_xl["high_cpk"]
    for row_idx, (_, row) in enumerate(df.iterrows(), start=1):
        _first_val_u = str(row.iloc[0]).strip().upper() if len(row) > 0 else ''
        _side_val_u = str(row.get('Side', '')).strip().upper()
        is_sub_row = _first_val_u.startswith('↳') or _side_val_u == 'UP+DOWN' or (_first_val_u.endswith(' TOTAL') and _first_val_u != 'GRAND TOTAL')
        is_total_row = (
            _first_val_u in ('TOTAL', 'GRAND TOTAL', 'TOTAL SAVINGS', 'NETWORK TOTAL')
            or any(str(row.get(k, '')).strip().upper() in ('TOTAL', 'GRAND TOTAL') for k in ('VendorRO', 'RO Name', 'Route Path', 'Origin RO', 'Route Pair', 'RO'))
        )
        row_labels = ' '.join(str(row.get(col, '')).strip().lower() for col in ['Payment Group', 'Operations Outcome', 'Remark with 15 min waiver', 'Remark', 'Status'] if col in row.index)
        if 'late dep, late arr' in row_labels or 'late arrival' in row_labels or 'no dep' in row_labels:
            row_status_fmt = row_red_fmt
        elif 'ontime dep, late arr' in row_labels:
            row_status_fmt = row_soft_red_fmt
        elif 'late dep, in-transit' in row_labels or 'ontime dep, in-transit' in row_labels or 'missing sch' in row_labels or 'missing schedule' in row_labels:
            row_status_fmt = row_yellow_fmt
        elif 'ontime dep, ontime arr' in row_labels or 'ontime arrival' in row_labels or 'payment pending / paid' in row_labels or 'paid' in row_labels:
            row_status_fmt = row_green_fmt
        elif 'other' in row_labels or 'draft' in row_labels or 'late departure' in row_labels or 'missing' in row_labels:
            row_status_fmt = row_red_fmt
        elif 'finance pending' in row_labels or 'finance hold' in row_labels or 'cost control pending' in row_labels or 'in-transit' in row_labels:
            row_status_fmt = row_yellow_fmt
        elif 'late dep, ontime arr' in row_labels:
            row_status_fmt = row_purple_fmt
        else:
            row_status_fmt = None
        for col_idx, col_name in enumerate(df.columns):
            val = row[col_name]
            if pd.isna(val):
                val_str = ""
            elif isinstance(val, float) and val.is_integer():
                val_str = int(val)
            else:
                val_str = val
                
            s_val = str(val_str).strip()
            s_lower = s_val.lower()
            c_lower = str(col_name).lower()
            
            chosen_fmt = total_row_fmt if is_total_row else (sub_row_fmt if is_sub_row else (row_status_fmt or cell_fmt))
            
            # Always highlight Util % (<60% Red, 60-80% Amber, >=80% Green), CPK (>cutoff Red), Priority & Underutil Status even on Subtotal rows
            if 'util' in c_lower and 'class' not in c_lower and 'status' not in c_lower:
                pct_u = parse_pct_from_str(s_val)
                if pct_u is None and isinstance(val_str, (int, float)) and not isinstance(val_str, bool):
                    pct_u = float(val_str) * 100.0 if float(val_str) <= 2.0 else float(val_str)
                if pct_u is not None:
                    chosen_fmt = red_fmt if pct_u < _xl_u_cut else (yellow_fmt if pct_u < 80.0 else green_fmt)
            elif 'underutil' in c_lower or c_lower in ('classification', 'priority'):
                if any(k in s_lower for k in ('round trip', 'round-trip', 'single side under', 'single-side <', 'fail', 'p1')):
                    chosen_fmt = red_fmt
                elif any(k in s_lower for k in ('one side', 'one-side', 'watch', 'p2')):
                    chosen_fmt = yellow_fmt
                elif any(k in s_lower for k in ('balanced', 'star', 'healthy', 'efficient')):
                    chosen_fmt = green_fmt
            elif 'cpk' in c_lower:
                _cpk_m = re.search(r'(\d+(?:\.\d+)?)', s_val.replace(',', ''))
                if _cpk_m and float(_cpk_m.group(1)) > _xl_cpk_cut:
                    chosen_fmt = red_fmt
                elif not is_total_row and not is_sub_row:
                    chosen_fmt = blue_bold_fmt
            elif not is_total_row:
                if any(k in c_lower for k in ['payment pending / paid', 'payment pending', 'paid achievement']):
                    chosen_fmt = green_fmt if (parse_pct_from_str(s_val) or 0) > 0 or (s_val.isdigit() and int(s_val) > 0) else muted_fmt
                elif 'other' in c_lower or 'draft' in c_lower:
                    chosen_fmt = red_fmt if (parse_pct_from_str(s_val) or 0) > 0 or (s_val.isdigit() and int(s_val) > 0) else muted_fmt
                elif 'cost control pending' in c_lower or 'finance pending' in c_lower or 'finance hold' in c_lower:
                    chosen_fmt = yellow_fmt if (parse_pct_from_str(s_val) or 0) > 0 or (s_val.isdigit() and int(s_val) > 0) else muted_fmt
                elif 'late dep, in-transit' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = yellow_fmt if pct > 0 else muted_fmt
                elif 'ontime dep, late arr' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = soft_red_fmt if pct > 0 else muted_fmt
                elif 'late dep, ontime arr' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = purple_fmt if pct > 0 else muted_fmt
                elif 'late dep, late arr' in c_lower or 'late arrival' in c_lower or 'late departure' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = red_fmt if pct > 0 else muted_fmt
                    elif c_lower == 'late departures':
                        try:
                            chosen_fmt = red_fmt if float(val_str) > 0 else muted_fmt
                        except Exception:
                            pass
                elif c_lower == 'severity':
                    if 'chronic' in s_lower or 'critical' in s_lower or 'action' in s_lower:
                        chosen_fmt = red_fmt
                    elif 'watch' in s_lower:
                        chosen_fmt = yellow_fmt
                    elif 'isolated' in s_lower or 'controlled' in s_lower or 'strong' in s_lower:
                        chosen_fmt = green_fmt
                elif 'ontime dep, ontime arr' in c_lower or 'ontime arrival' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = green_fmt if pct > 0 else muted_fmt
                elif 'missing schedule' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = yellow_fmt if pct > 0 else muted_fmt
                elif 'no departure' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = red_fmt if pct > 0 else muted_fmt
                elif 'on-time' in c_lower and 'departure' not in c_lower and any(period in c_lower for period in ['previous 7 days', 'current 7 days', 'all available']):
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = green_fmt if pct > 0 else muted_fmt
                elif 'ontime departure' in c_lower or ('on-time' in c_lower and 'departure' in c_lower):
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = green_fmt if pct >= 95 else (yellow_fmt if pct >= 80 else red_fmt)
                elif 'late' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = red_fmt if pct > 0 else muted_fmt
                elif 'in-transit' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None:
                        chosen_fmt = yellow_fmt if pct > 0 else muted_fmt
                elif 'remark' in c_lower:
                    if 'late dep, late arr' in s_lower or 'late arrival' in s_lower or 'no dep' in s_lower:
                        chosen_fmt = red_fmt
                    elif 'ontime dep, late arr' in s_lower:
                        chosen_fmt = soft_red_fmt
                    elif 'late dep, in-transit' in s_lower or 'ontime dep, in-transit' in s_lower or 'in-transit' in s_lower or 'missing sch' in s_lower:
                        chosen_fmt = yellow_fmt
                    elif 'ontime dep, ontime arr' in s_lower or 'ontime arrival' in s_lower:
                        chosen_fmt = green_fmt
                    elif 'late dep, ontime arr' in s_lower:
                        chosen_fmt = purple_fmt
                elif c_lower == 'delay hours' and s_val not in ['', '-', '0:00']:
                    if not s_val.startswith('-'):
                        try:
                            parts = s_val.split(':')
                            hrs_delay = int(parts[0]) + int(parts[1]) / 60.0
                            chosen_fmt = red_fmt if hrs_delay > 0.25 else green_fmt
                        except:
                            pass
                    else:
                        chosen_fmt = green_fmt
                elif 'overall util %' in c_lower:
                    pct = parse_pct_from_str(s_val)
                    if pct is not None and isinstance(val_str, (int, float)) and pct <= 1:
                        pct *= 100
                    if pct is not None:
                        chosen_fmt = red_fmt if pct < 60 else (yellow_fmt if pct < 80 else green_fmt)
                elif 'overall cpk' in c_lower:
                    chosen_fmt = blue_bold_fmt
                elif '1. user / draft pending' in c_lower:
                    try:
                        if float(val_str) > 0: chosen_fmt = red_fmt
                    except: pass
                elif '2. cost control pending' in c_lower or '3. finance pending' in c_lower:
                    try:
                        if float(val_str) > 0: chosen_fmt = yellow_fmt
                    except: pass
                elif c_lower in ['total_trips', 'total trips', 'legwise', 'date', 'mcd_startdate']:
                    chosen_fmt = center_fmt

            # Excel 2013 Friendly: store pure ₹ / % / numeric strings as real Excel numbers so SUM/Sort/Filter work natively
            _written_num = False
            if not is_total_row and isinstance(val_str, str) and s_val:
                _s_clean = s_val.replace(',', '').strip()
                if _s_clean.startswith('₹') and re.match(r'^₹-?\d+(?:\.\d+)?$', _s_clean):
                    try:
                        _num_v = float(_s_clean[1:])
                        _nf = '₹#,##0.00' if '.' in _s_clean else '₹#,##0'
                        _fk = (id(chosen_fmt), _nf)
                        if _fk not in _num_fmt_cache:
                            _props = {k: getattr(chosen_fmt, k) for k in ('bold', 'bg_color', 'font_color', 'border', 'align', 'valign') if hasattr(chosen_fmt, k)}
                            _props['num_format'] = _nf
                            _num_fmt_cache[_fk] = workbook.add_format(_props)
                        worksheet.write_number(row_idx, col_idx, _num_v, _num_fmt_cache[_fk])
                        _written_num = True
                    except Exception:
                        pass
                elif _s_clean.endswith('%') and re.match(r'^-?\d+(?:\.\d+)?%$', _s_clean):
                    try:
                        _num_v = float(_s_clean[:-1]) / 100.0
                        _nf = '0.0%'
                        _fk = (id(chosen_fmt), _nf)
                        if _fk not in _num_fmt_cache:
                            _props = {k: getattr(chosen_fmt, k) for k in ('bold', 'bg_color', 'font_color', 'border', 'align', 'valign') if hasattr(chosen_fmt, k)}
                            _props['num_format'] = _nf
                            _num_fmt_cache[_fk] = workbook.add_format(_props)
                        worksheet.write_number(row_idx, col_idx, _num_v, _num_fmt_cache[_fk])
                        _written_num = True
                    except Exception:
                        pass
            if not _written_num:
                worksheet.write(row_idx, col_idx, val_str, chosen_fmt)

    for i, col in enumerate(df.columns):
        if not df.empty:
            _s_len = df.iloc[:, i].fillna('').astype(str).str.len().max()
            max_val_len = int(_s_len) if pd.notna(_s_len) else 10
        else:
            max_val_len = 10
        col_len = max(max_val_len, len(str(col))) + 3
        worksheet.set_column(i, i, min(col_len, 42))
    _has_gt_tail = False
    if not df.empty:
        _tail_0 = str(df.iloc[-1, 0]).strip().upper()
        _has_gt_tail = _tail_0 in ('TOTAL', 'GRAND TOTAL', 'TOTAL SAVINGS', 'NETWORK TOTAL') or any(
            str(df.iloc[-1].get(k, '')).strip().upper() in ('TOTAL', 'GRAND TOTAL')
            for k in ('VendorRO', 'RO Name', 'Route Path', 'Origin RO', 'Route Pair', 'RO') if k in df.columns
        )
    worksheet.autofilter(0, 0, max(1, len(df) - 1) if _has_gt_tail else len(df), max(len(df.columns) - 1, 0))
    worksheet.freeze_panes(1, 0)
    worksheet.set_landscape()
    worksheet.fit_to_pages(1, 0)
    worksheet.repeat_rows(0)
    worksheet.set_margins(0.25, 0.25, 0.4, 0.4)

def get_selected_cell_from_event(event, displayed_df):
    """Return (row index, column name) from a Streamlit dataframe selection event."""
    try:
        selection = getattr(event, 'selection', {})
        if not isinstance(selection, dict):
            selection = {name: getattr(selection, name, None) for name in ['rows', 'columns', 'cells']}
        cells = selection.get('cells') or []
        if cells:
            cell = cells[-1]
            if isinstance(cell, (tuple, list)) and len(cell) >= 2:
                row_idx, col_ref = cell[0], cell[1]
            else:
                row_text, col_text = str(cell).replace(':', ',').split(',', 1)
                row_idx, col_ref = int(row_text), col_text
            col_name = col_ref if isinstance(col_ref, str) and col_ref in displayed_df.columns else displayed_df.columns[int(col_ref)]
            return int(row_idx), col_name
        rows = selection.get('rows') or []
        if rows:
            cols = selection.get('columns') or []
            col_name = cols[-1] if cols and cols[-1] in displayed_df.columns else None
            return int(rows[-1]), col_name
    except Exception:
        pass
    return None, None


def compact_detail_frame(frame, kind):
    if frame is None or frame.empty:
        return pd.DataFrame()
    if kind in ('ven_raw', 'ops_raw') and 'Route Path' in frame.columns:
        frame = ensure_route_pair_col(frame, 'Route Path')
    preferred_by_kind = {
        'ven_raw': ['Date', 'Remark with 15 min waiver', 'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'VendorName', 'Actual Arrival Time', 'Delay Hours', 'MasterCDNo'],
        'ops_raw': ['MCD_StartDate', 'Remark', 'Operations Outcome', 'Zone', 'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'CD_FromBranch', 'CD_ToBranch', 'MasterCDNo'],
        'pay_raw': ['Invoice Id', 'Bill No.', 'Invoice Month', 'Start Date', 'End Date', 'Invoice Date', 'Bill Uploader', 'RO Name', 'Zone', 'Vendor Name', 'Vendor Mapping Category', 'Category', 'Base Amount', 'Amount', 'Status', 'Payment Group', 'Pending With', 'Pending Since', 'Days Pending', 'Month Audit', 'Hold Key'],
        'cpk_raw': ['Date', 'RO_Clean', 'Final_Route', 'Final_Type', 'VendorName', 'Vehicle No', 'Cap', 'Wt', 'Trips', 'Cost']
    }
    cols = [col for col in preferred_by_kind.get(kind, list(frame.columns)) if col in frame.columns]
    out = frame.loc[:, cols].copy() if cols else frame.copy()
    for col in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[col]) or col in ['Date', 'Invoice Date', 'Start Date', 'End Date', 'Base Date', 'Last Approved At', 'MCD_StartDate']:
            parsed = pd.to_datetime(out[col], dayfirst=True, errors='coerce')
            if pd.api.types.is_datetime64_any_dtype(out[col]) or parsed.notna().sum() >= max(1, int(out[col].notna().sum() * 0.7)):
                out[col] = parsed.dt.strftime('%d-%b-%Y').fillna('')
    return out.reset_index(drop=True)


def render_summary_with_raw_drilldown(summary, raw, title, raw_kind, key, match_columns=None):
    """A compact, selectable summary that opens only the clicked row's raw records below."""
    if summary is None or summary.empty:
        st.info(f'No {title.lower()} summary is available for this selection.')
        return
    display = summary.reset_index(drop=True).copy()
    try:
        event = st.dataframe(
            style_ui_dataframe(display), width="stretch", hide_index=True,
            on_select='rerun', selection_mode='single-cell', key=key
        )
    except TypeError:
        st.dataframe(style_ui_dataframe(display), width="stretch", hide_index=True)
        st.caption('Select a summary cell to open its focused raw records.')
        return
    row_idx, selected_col = get_selected_cell_from_event(event, display)
    if row_idx is None or not (0 <= row_idx < len(display)):
        st.caption('Click a count or percentage above to open the matching raw records.')
        return
    selected = display.iloc[row_idx]
    detail = raw.copy() if isinstance(raw, pd.DataFrame) else pd.DataFrame()
    match_pairs = match_columns or [
        ('Origin RO', 'Origin RO'), ('RO Name', 'RO Name'), ('VendorRO', 'RO_Clean'),
        ('Route Path', 'Route Path'), ('Route (UP/DOWN)', 'Final_Route'), ('Final_Route', 'Final_Route'),
        ('Route Pair', 'Route_Pair'), ('Route', 'Final_Route'), ('Type', 'Final_Type'), ('Legwise', 'Legwise'),
        ('VendorName', 'VendorName'), ('Vendor(s)', 'VendorName'), ('Vendor Name', 'Vendor Name')
    ]
    for summary_col, raw_col in match_pairs:
        if summary_col in selected.index and raw_col in detail.columns:
            target = str(selected[summary_col]).strip()
            if target and target.casefold() not in ('nan', 'none', 'all', 'total', 'grand total'):
                detail = detail[detail[raw_col].fillna('').astype(str).str.strip().eq(target)].copy()
    clicked_metric = str(selected_col or '').strip().lower()
    if raw_kind == 'ven_raw':
        target_status = None
        if 'ontime arrival' in clicked_metric or 'on-time' in clicked_metric:
            target_status = 'Ontime Arrival'
        elif 'late arrival' in clicked_metric or clicked_metric.endswith(' late'):
            target_status = 'Late Arrival'
        elif 'in-transit' in clicked_metric:
            target_status = 'In-Transit'
        status_col = get_col(detail, ['Remark with 15 min waiver'])
        if target_status and status_col:
            detail = detail[detail[status_col].fillna('').astype(str).str.strip().str.casefold().eq(target_status.casefold())].copy()
    elif raw_kind == 'ops_raw':
        outcome_map = {
            'ontime dep, ontime arr': 'Ontime Dep, Ontime Arr',
            'ontime dep, late arr': 'Ontime Dep, Late Arr',
            'late dep, late arr': 'Late Dep, Late Arr',
            'late dep, ontime arr': 'Late Dep, Ontime Arr'
        }
        clicked_outcome = next((outcome for token, outcome in outcome_map.items() if token in clicked_metric), None)
        remark_col = get_col(detail, ['Remark'])
        if clicked_outcome and remark_col:
            detail = detail[detail[remark_col].fillna('').astype(str).str.contains(re.escape(clicked_outcome), case=False, na=False)].copy()
        elif clicked_outcome:
            dep_col, arr_col = get_col(detail, ['Dep_Status']), get_col(detail, ['Arr_Status'])
            if dep_col and arr_col:
                dep_wanted, arr_wanted = clicked_outcome.split(', ')
                detail = detail[
                    detail[dep_col].fillna('').astype(str).str.contains(dep_wanted.replace(' Dep', ''), case=False, na=False) &
                    detail[arr_col].fillna('').astype(str).str.contains(arr_wanted.replace(' Arr', ''), case=False, na=False)
                ].copy()
    st.markdown(f'#### {title} · {selected_col or "selected row"} detail · {len(detail):,} records')
    compact = compact_detail_frame(detail, raw_kind)
    if compact.empty:
        st.info('No matching raw rows were found for the selected summary line.')
        return
    render_centered_html_table(compact, height=580)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        write_styled_sheet_to_excel(writer, compact, 'Focused_Raw_Data', sheet_type=raw_kind)
    st.download_button(
        f'📥 Download {title} detail (formatted Excel)', data=buffer.getvalue(),
        file_name=f'{re.sub(r"[^A-Za-z0-9_-]+", "_", title)}_Detail.xlsx',
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        key=f'{key}_download'
    )


def add_total_row_cpk_df(df):
    if df is None or df.empty:
        return pd.DataFrame()
    df_c = df.copy()
    tot_trips = df_c['Total Trips'].sum() if 'Total Trips' in df_c.columns else 0
    tot_cap = df_c['Total Capacity'].sum() if 'Total Capacity' in df_c.columns else 0
    tot_wt = df_c['Total Carried Wt'].sum() if 'Total Carried Wt' in df_c.columns else 0
    tot_cost = df_c['Total Trip Cost'].sum() if 'Total Trip Cost' in df_c.columns else 0
    
    tot_cpk = tot_cost / tot_wt if tot_wt > 0 else 0
    tot_util = tot_wt / tot_cap if tot_cap > 0 else 0
    
    tot_dict = {c: '-' for c in df_c.columns}
    if 'VendorRO' in df_c.columns: tot_dict['VendorRO'] = 'TOTAL'
    if 'Route Path' in df_c.columns: tot_dict['Route Path'] = 'TOTAL'
    if 'Unique Vendors' in df_c.columns: tot_dict['Unique Vendors'] = df_c['Unique Vendors'].sum()
    if 'Total Trips' in df_c.columns: tot_dict['Total Trips'] = tot_trips
    if 'Total Capacity' in df_c.columns: tot_dict['Total Capacity'] = tot_cap
    if 'Total Carried Wt' in df_c.columns: tot_dict['Total Carried Wt'] = tot_wt
    if 'Total Trip Cost' in df_c.columns: tot_dict['Total Trip Cost'] = tot_cost
    if 'Overall CPK' in df_c.columns: tot_dict['Overall CPK'] = tot_cpk
    if 'Overall Util %' in df_c.columns: tot_dict['Overall Util %'] = tot_util
    if 'Route Pair' in df_c.columns: tot_dict['Route Pair'] = 'TOTAL'
    
    df_out = pd.concat([df_c, pd.DataFrame([tot_dict])], ignore_index=True)
    for col in ['Overall CPK', 'Total Trip Cost']:
        if col in df_out.columns:
            df_out[col] = df_out[col].apply(lambda x: f"₹{x:.2f}" if isinstance(x, (int, float)) else x)
    if 'Overall Util %' in df_out.columns:
        df_out['Overall Util %'] = df_out['Overall Util %'].apply(lambda x: f"{x * 100:.2f}%" if isinstance(x, (int, float)) else x)
    return df_out

def _max_consecutive_days(date_iterable):
    """Return longest consecutive-day streak of issues for repeat offender detection."""
    uniq = sorted({d for d in date_iterable if pd.notna(d)})
    if not uniq:
        return 0
    best = cur = 1
    for i in range(1, len(uniq)):
        try:
            if (uniq[i] - uniq[i - 1]).days == 1:
                cur += 1
                if cur > best:
                    best = cur
            else:
                cur = 1
        except Exception:
            cur = 1
    return best


def _delay_str_to_hrs(val):
    if pd.isna(val):
        return np.nan
    s = str(val).strip()
    if not s or s in ('-', 'nan', 'None'):
        return np.nan
    neg = s.startswith('-')
    s_abs = s[1:] if neg else s
    if ':' in s_abs:
        pts = s_abs.split(':')
        try:
            v = float(pts[0]) + float(pts[1]) / 60.0
            return -v if neg else v
        except Exception:
            return np.nan
    try:
        return float(s)
    except Exception:
        return np.nan


def build_vip_late_departures_sheet(ops_raw):
    """
    Build the dedicated, logically sorted `Late_Departures` sheet EXCLUSIVELY for
    Prepare VIP Executive Report (never shown as a confusing column in UI modules).
    Sorting order (worst-first & clean hierarchy):
      1. Severity Rank (Chronic Repeat -> Watchlist -> Isolated)
      2. Late Departures count (DESC)
      3. Late Departure % (DESC)
      4. Repeat Days (DESC)
      5. Avg Dep Delay Hrs (DESC)
      6. Zone (A->Z) -> Origin RO (A->Z) -> Origin Branch (A->Z) -> Route Path (A->Z) -> Leg_Num (1->N)
    """
    if not isinstance(ops_raw, pd.DataFrame) or ops_raw.empty:
        return pd.DataFrame()

    o = ops_raw.copy()
    if '_OpsRemarkOutcome' not in o.columns:
        o['_OpsRemarkOutcome'] = ops_remark_outcome_series(o)

    o['_zone'] = o.get('Zone', pd.Series('UNKNOWN ZONE', index=o.index)).fillna('UNKNOWN ZONE').astype(str).str.strip().str.upper()
    o['_ro'] = _clean_ro_series(o.get('Origin RO', pd.Series('', index=o.index)))
    o['_brn'] = o.get('CD_FromBranch', pd.Series('', index=o.index)).fillna('').astype(str).str.strip().str.upper()
    o.loc[o['_brn'].eq(''), '_brn'] = o['_ro']
    o['_route'] = o.get('Route Path', pd.Series('', index=o.index)).fillna('').astype(str).str.strip()
    o['_legwise'] = o.get('Legwise', pd.Series('', index=o.index)).fillna('').astype(str).str.strip()
    o['_legs'] = o.get('Legs', pd.Series('', index=o.index)).fillna('').astype(str).str.strip()
    o['_dt'] = pd.to_datetime(o.get('MCD_StartDate', pd.Series('', index=o.index)), dayfirst=True, errors='coerce').dt.date

    sch_dep = pd.to_datetime(o.get('Scheduled Departure Time', pd.Series('', index=o.index)), dayfirst=True, errors='coerce')
    act_dep = pd.to_datetime(o.get('Actual Departure Time', pd.Series('', index=o.index)), dayfirst=True, errors='coerce')
    o['_dep_delay_hrs'] = (act_dep - sch_dep).dt.total_seconds() / 3600.0

    out_s = o['_OpsRemarkOutcome'].fillna('Other').astype(str)
    o['_is_ld'] = out_s.str.contains('Late Dep|No Departure', case=False, regex=True, na=False).astype(int)
    o['_ll'] = out_s.eq('Late Dep, Late Arr').astype(int)
    o['_lo'] = out_s.eq('Late Dep, Ontime Arr').astype(int)
    o['_lit'] = out_s.eq('Late Dep, In-Transit').astype(int)
    o['_nd'] = out_s.eq('No Departure').astype(int)

    has_lit = bool(o['_lit'].sum() > 0)
    has_nd = bool(o['_nd'].sum() > 0)

    sla = get_sla_thresholds()
    chr_d = sla["chronic_days"]
    esc_pct = sla["late_dep_esc_pct"]

    g_cols = ['_zone', '_ro', '_brn', '_route', '_legwise', '_legs']
    rows = []
    for keys, grp in o.groupby(g_cols, dropna=False):
        ld_cnt = int(grp['_is_ld'].sum())
        if ld_cnt == 0:
            continue
        z_v, ro_v, brn_v, rt_v, lgw_v, lgs_v = keys
        tot = len(grp)
        ld_pct = (ld_cnt / tot * 100.0) if tot else 0.0
        ll_c = int(grp['_ll'].sum())
        lo_c = int(grp['_lo'].sum())
        lit_c = int(grp['_lit'].sum())
        nd_c = int(grp['_nd'].sum())

        ld_grp = grp[grp['_is_ld'] == 1]
        ld_dates = ld_grp['_dt'].dropna().tolist()
        rep_days = len(set(ld_dates))
        streak = _max_consecutive_days(ld_dates)

        valid_delays = ld_grp['_dep_delay_hrs'].dropna()
        pos_delays = valid_delays[valid_delays > 0]
        avg_d = float(pos_delays.mean()) if not pos_delays.empty else 0.0
        max_d = float(pos_delays.max()) if not pos_delays.empty else 0.0

        if rep_days >= chr_d or streak >= chr_d or (ld_cnt >= 5 and ld_pct >= esc_pct):
            sev_lbl = "🔴 Chronic Repeat"
            sev_rank = 0
        elif rep_days >= 2 or ld_cnt >= 2:
            sev_lbl = "🟡 Watchlist"
            sev_rank = 1
        else:
            sev_lbl = "🟢 Isolated"
            sev_rank = 2

        leg_num_m = re.search(r'(\d+)', str(lgw_v))
        leg_num_val = int(leg_num_m.group(1)) if leg_num_m else 999
        avg_str = format_hrs_safe(avg_d) if avg_d > 0 else "0:00"
        max_str = format_hrs_safe(max_d) if max_d > 0 else "0:00"

        rem = f"{brn_v} · {lgw_v} ({lgs_v}): {ld_cnt}/{tot} late dep ({ld_pct:.1f}%), {rep_days}d repeat, avg {avg_str}h"
        rec = {
            'Zone': z_v,
            'Origin RO': ro_v,
            'Origin Branch': brn_v,
            'Route Path': rt_v,
            'Legwise': lgw_v,
            'Legs': lgs_v,
            'Total Trips': tot,
            'Late Departures': ld_cnt,
            'Late Departure %': format_pct_cnt(ld_cnt, tot),
            'Late Dep, Late Arr': format_pct_cnt(ll_c, tot),
            'Late Dep, Ontime Arr': format_pct_cnt(lo_c, tot),
        }
        if has_lit:
            rec['Late Dep, In-Transit'] = format_pct_cnt(lit_c, tot)
        if has_nd:
            rec['No Departure'] = format_pct_cnt(nd_c, tot)
        rec.update({
            'Avg Dep Delay (Hrs)': avg_str,
            'Max Dep Delay (Hrs)': max_str,
            'Repeat Days': rep_days,
            'Max Streak': f"{streak}d",
            'Severity': sev_lbl,
            'Action Remark': rem,
            '_s_sev': sev_rank,
            '_s_cnt': ld_cnt,
            '_s_pct': ld_pct,
            '_s_rep': rep_days,
            '_s_avg': avg_d,
            '_s_leg': leg_num_val,
        })
        rows.append(rec)

    if not rows:
        return pd.DataFrame(columns=['Zone', 'Origin RO', 'Origin Branch', 'Route Path', 'Legwise', 'Legs', 'Total Trips', 'Late Departures', 'Late Departure %', 'Severity', 'Action Remark'])

    df_ld = pd.DataFrame(rows).sort_values(
        by=['_s_sev', '_s_cnt', '_s_pct', '_s_rep', '_s_avg', 'Zone', 'Origin RO', 'Origin Branch', 'Route Path', '_s_leg'],
        ascending=[True, False, False, False, False, True, True, True, True, True]
    ).drop(columns=['_s_sev', '_s_cnt', '_s_pct', '_s_rep', '_s_avg', '_s_leg']).reset_index(drop=True)

    # Grand Total row across ALL affected route-legs (and Pan-India reference note)
    tot_trips_all = int(len(o))
    tot_ld_all = int(o['_is_ld'].sum())
    tot_ll_all = int(o['_ll'].sum())
    tot_lo_all = int(o['_lo'].sum())
    tot_lit_all = int(o['_lit'].sum())
    tot_nd_all = int(o['_nd'].sum())
    all_pos_delays = o.loc[o['_is_ld'] == 1, '_dep_delay_hrs'].dropna()
    all_pos_delays = all_pos_delays[all_pos_delays > 0]
    g_avg = format_hrs_safe(float(all_pos_delays.mean())) if not all_pos_delays.empty else "0:00"
    g_max = format_hrs_safe(float(all_pos_delays.max())) if not all_pos_delays.empty else "0:00"

    gt = {
        'Zone': 'ALL ZONES',
        'Origin RO': 'GRAND TOTAL',
        'Origin Branch': f'{len(df_ld):,} Affected Legs',
        'Route Path': '-',
        'Legwise': '-',
        'Legs': '-',
        'Total Trips': tot_trips_all,
        'Late Departures': tot_ld_all,
        'Late Departure %': format_pct_cnt(tot_ld_all, tot_trips_all),
        'Late Dep, Late Arr': format_pct_cnt(tot_ll_all, tot_trips_all),
        'Late Dep, Ontime Arr': format_pct_cnt(tot_lo_all, tot_trips_all),
    }
    if has_lit:
        gt['Late Dep, In-Transit'] = format_pct_cnt(tot_lit_all, tot_trips_all)
    if has_nd:
        gt['No Departure'] = format_pct_cnt(tot_nd_all, tot_trips_all)
    gt.update({
        'Avg Dep Delay (Hrs)': g_avg,
        'Max Dep Delay (Hrs)': g_max,
        'Repeat Days': '-',
        'Max Streak': '-',
        'Severity': 'TOTAL',
        'Action Remark': f"Pan-India: {tot_ld_all:,}/{tot_trips_all:,} late departures ({(tot_ld_all/tot_trips_all*100):.1f}%) across {len(df_ld):,} route-legs" if tot_trips_all else "-"
    })
    return pd.concat([df_ld, pd.DataFrame([gt])], ignore_index=True)


def generate_vip_executive_report_to_disk(data_dict, output_path=None):
    """
    Generate the Decision-First, AI-Ready VIP Executive Master Report.
    Includes Executive Control Totals & Cross-Check Sheet, Zone/RO/Branch/Vendor-Leg
    Decision Insights, an embedded AI_Context_Guide sheet, plus all Summary & Raw tabs.
    """
    ops_raw = data_dict.get('Legwise_Processed_Data', pd.DataFrame()).copy()
    ven_raw = data_dict.get('Vendor_Perf_Raw', pd.DataFrame()).copy()
    if not ven_raw.empty and 'LH Type' in ven_raw.columns:
        _nz_v = ven_raw['LH Type'].astype(str).isin(['National LH', 'Zonal LH'])
        if _nz_v.any():
            ven_raw = ven_raw[_nz_v].copy()
    pay_raw = data_dict.get('Master_Database', pd.DataFrame()).copy()
    cpk_raw = data_dict.get('CPK_Raw_Data', pd.DataFrame()).copy()

    pack = build_daily_overall_issues_pack(ops_raw, ven_raw, pay_raw, cpk_raw, group_by_mode="RO-wise")

    # Build 0_Executive_Scorecard (Cross-Check Control Totals + Top Priority Decisions)
    ops_tot = len(ops_raw)
    ops_exc = len(pack.get("ops_raw_exc", pd.DataFrame()))
    ven_tot = len(ven_raw)
    ven_late = len(pack.get("ven_raw_exc", pd.DataFrame()))
    pay_tot = len(pay_raw)
    pay_stuck = len(pack.get("pay_raw_exc", pd.DataFrame()))
    pay_stuck_amt = float(pd.to_numeric(pack.get("pay_raw_exc", pd.DataFrame()).get("Amount", 0), errors="coerce").fillna(0).sum()) if pay_stuck else 0.0
    util_df = pack.get("utilization_summary", pd.DataFrame())
    util_under = int(util_df["Utilization Class"].astype(str).str.contains("Underutilized", na=False).sum()) if not util_df.empty else 0
    chronic_brn = int(pack.get("branch_repeat", pd.DataFrame()).get("Status", pd.Series(dtype=str)).astype(str).str.contains("Chronic", na=False).sum()) if not pack.get("branch_repeat", pd.DataFrame()).empty else 0

    late_dep_sheet_df = build_vip_late_departures_sheet(ops_raw)
    ld_total_cnt = int(late_dep_sheet_df.iloc[-1]['Late Departures']) if not late_dep_sheet_df.empty and str(late_dep_sheet_df.iloc[-1].get('Origin RO', '')) == 'GRAND TOTAL' else 0

    scorecard_df = pd.DataFrame([
        {"Metric / Control Check": "Operations Scheduled Trips (National + Zonal)", "Count / Value": ops_tot, "Exception / Red Flag": ops_exc, "Exception %": f"{(ops_exc/ops_tot*100):.1f}%" if ops_tot else "0.0%", "Cross-Check Sheet": "Operations_Raw"},
        {"Metric / Control Check": "Late Departures (Dedicated Sorted Audit)", "Count / Value": ops_tot, "Exception / Red Flag": ld_total_cnt, "Exception %": f"{(ld_total_cnt/ops_tot*100):.1f}%" if ops_tot else "0.0%", "Cross-Check Sheet": "Late_Departures"},
        {"Metric / Control Check": "Chronic Repeat Branches (3+ Repeat Days)", "Count / Value": len(pack.get("branch_repeat", pd.DataFrame())), "Exception / Red Flag": chronic_brn, "Exception %": f"{(chronic_brn/max(len(pack.get('branch_repeat', pd.DataFrame())),1)*100):.1f}%", "Cross-Check Sheet": "3_Branch_Insights"},
        {"Metric / Control Check": "Vendor Scheduled Trips (National + Zonal)", "Count / Value": ven_tot, "Exception / Red Flag": ven_late, "Exception %": f"{(ven_late/ven_tot*100):.1f}%" if ven_tot else "0.0%", "Cross-Check Sheet": "Vendor_Perf_Raw"},
        {"Metric / Control Check": "Active Payment Bills (Excl. Cancelled/Failed)", "Count / Value": pay_tot, "Exception / Red Flag": pay_stuck, "Exception %": f"₹{pay_stuck_amt/1e7:.2f} Cr stuck", "Cross-Check Sheet": "Payment_Raw"},
        {"Metric / Control Check": f"National & Zonal Routes (<{int(get_sla_thresholds()['util_red_pct'])}% Utilization)", "Count / Value": len(util_df), "Exception / Red Flag": util_under, "Exception %": f"{(util_under/len(util_df)*100):.1f}%" if len(util_df) else "0.0%", "Cross-Check Sheet": "CPK_Nat_Zon"},
    ])

    ai_guide_df = pd.DataFrame([
        {"Section": "1. AI Role & Output", "Rule / Verification Formula": "Act as Trackon Fleet Operations Decision Analyst. Always give crisp, worst-first insights for Pan-India, Zone, RO, Branch, or Vendor — zero fluff."},
        {"Section": "2. Cross-Check Rule", "Rule / Verification Formula": "Always verify every count/percentage against 0_Executive_Scorecard and Raw sheets (Operations_Raw, Vendor_Perf_Raw, Payment_Raw, Network_Raw) before stating numbers."},
        {"Section": "3. Operations SLA", "Rule / Verification Formula": "National + Zonal SCHEDULED primary trips only (Non-Scheduled/Manual excluded). Late Dep = Actual Dep > Scheduled Dep + 15 min waiver."},
        {"Section": "4. Vendor SLA", "Rule / Verification Formula": "Late Arrival = Actual Driving Hours > Given Driving Hours + 15 min waiver. Always report Vendor + Origin RO + Route + Legwise + Legs + Avg Delay (Hrs)."},
        {"Section": "5. Repeat Offender Rule", "Rule / Verification Formula": "Chronic Repeat = >=3 distinct late days or >=3d consecutive streak. Watchlist = 2 days. Pure branch accountability is on 3_Branch_Insights; Branch+Route on 4_Branch_Route_Insights."},
        {"Section": "6. Utilization & CPK", "Rule / Verification Formula": "Red Flag = Utilization < 60% or CPK > Rs 5.00. Review vehicle downsizing or load consolidation."},
        {"Section": "7. Payment Audit", "Rule / Verification Formula": "Stuck Bills = Draft + Cost Control Pending + Finance Pending + Finance Hold. Cancelled/Declined/Failed are excluded."},
        {"Section": "8. VBA Compatibility", "Rule / Verification Formula": "Any VBA macro requested for this workbook must be 100% Excel 2013 compatible (use Scripting.Dictionary / arrays, no XLOOKUP/LET/LAMBDA)."},
    ])

    with pd.ExcelWriter(output_path or FILE_MAP["EXECUTIVE_REPORT"], engine='xlsxwriter') as writer:
        # Decision-First Executive & AI-Ready Sheets at the front
        write_styled_sheet_to_excel(writer, scorecard_df, '0_Executive_Scorecard', sheet_type="generic", preserve_order=True)
        if not late_dep_sheet_df.empty:
            write_styled_sheet_to_excel(writer, late_dep_sheet_df, 'Late_Departures', sheet_type="late_dep", preserve_order=True)
        if not pack.get("top_actions", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["top_actions"], '0B_Top_Priority_Actions', sheet_type="generic", preserve_order=True)
        if not pack.get("zone_summary", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["zone_summary"], '1_Zone_Insights', sheet_type="zone_insights", preserve_order=True)
        if not pack.get("ro_summary", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["ro_summary"], '2_RO_Insights', sheet_type="generic", preserve_order=True)
        if not pack.get("branch_repeat", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["branch_repeat"], '3_Branch_Insights', sheet_type="generic", preserve_order=True)
        if not pack.get("branch_route_repeat", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["branch_route_repeat"], '4_Branch_Route_Insights', sheet_type="generic", preserve_order=True)
        if not pack.get("vendor_leg_repeat", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, pack["vendor_leg_repeat"], '5_Vendor_Leg_Insights', sheet_type="generic", preserve_order=True)
        write_styled_sheet_to_excel(writer, ai_guide_df, '6_AI_Context_Guide', sheet_type="generic", preserve_order=True)

        # Standard Module Summary & Raw Sheets (for 100% cross-checking)
        if 'Legwise_Route_Summary' in data_dict:
            write_styled_sheet_to_excel(writer, data_dict['Legwise_Route_Summary'], 'Operations_Summary', sheet_type="ops_sum")
        if 'Legwise_Processed_Data' in data_dict:
            write_styled_sheet_to_excel(writer, data_dict['Legwise_Processed_Data'], 'Operations_Raw', sheet_type="ops_raw")
        if 'Vendor_Perf_Summary' in data_dict:
            write_styled_sheet_to_excel(writer, data_dict['Vendor_Perf_Summary'], 'Vendor_Perf_Summary', sheet_type="ven_sum")
        if 'Vendor_Perf_Raw' in data_dict:
            write_styled_sheet_to_excel(writer, data_dict['Vendor_Perf_Raw'], 'Vendor_Perf_Raw', sheet_type="ven_raw")

        if not pay_raw.empty:
            df_pay = pay_raw.copy()
            pvt = pd.pivot_table(df_pay, values='Invoice Id', index='RO Name', columns='Department Bucket', aggfunc='count', fill_value=0, margins=True, margins_name='Grand Total')
            cols_order = ["1. USER / DRAFT PENDING", "2. COST CONTROL PENDING", "3. FINANCE PENDING", "4. PAYMENT PENDING", "5. OTHER PENDING", "Grand Total"]
            existing_cols = [c for c in cols_order if c in pvt.columns]
            pvt = pvt.reindex(columns=existing_cols).reset_index()
            write_styled_sheet_to_excel(writer, pvt, 'Payment_Summary', sheet_type="pay_sum")
            write_styled_sheet_to_excel(writer, df_pay, 'Payment_Raw', sheet_type="pay_raw")

        if 'CPK_National_Zonal_Master' in data_dict and not data_dict['CPK_National_Zonal_Master'].empty:
            df_cpk1 = add_total_row_cpk_df(data_dict['CPK_National_Zonal_Master'].sort_values(by='Overall Util %', ascending=True))
            write_styled_sheet_to_excel(writer, df_cpk1, 'CPK_Nat_Zon', sheet_type="cpk")
        if 'CPK_Feeder_Regional' in data_dict and not data_dict['CPK_Feeder_Regional'].empty:
            df_cpk2 = add_total_row_cpk_df(data_dict['CPK_Feeder_Regional'].sort_values(by='Overall Util %', ascending=True))
            write_styled_sheet_to_excel(writer, df_cpk2, 'CPK_Feed_Reg', sheet_type="cpk")
        if 'CPK_Coloader' in data_dict and not data_dict['CPK_Coloader'].empty:
            df_cpk3 = add_total_row_cpk_df(data_dict['CPK_Coloader'].sort_values(by='Overall Util %', ascending=True))
            write_styled_sheet_to_excel(writer, df_cpk3, 'CPK_Coloader', sheet_type="cpk")
        if not cpk_raw.empty:
            write_styled_sheet_to_excel(writer, cpk_raw, 'Network_Raw', sheet_type="cpk_raw")
# === [MODULE_END: Excel Styling & VIP Export Engine] ===

# ==========================================
# 5. MAIN DATA PROCESSING (With Caching, Missing RO Fix & Vendor Grouping)
# ==========================================
# Removed ttl=3600 so data never disappears automatically while browser is open
# === [MODULE_START: Data Processing Engine] ===
def get_processed_data_cached(file_timestamps):
    data_for_export = {}
    
    ro_zone_map = {}
    branch_to_ro_map = {}
    branch_to_zone_map = {}
    
    if os.path.exists(FILE_MAP["BRANCH_MASTER"]):
        try:
            xl_brn = pd.ExcelFile(FILE_MAP["BRANCH_MASTER"], engine=_fast_excel_engine())
            sheet_to_read = "Sheet1" if "Sheet1" in xl_brn.sheet_names else xl_brn.sheet_names[0]
            df_brn_master = xl_brn.parse(sheet_to_read)
            df_brn_master.columns = df_brn_master.columns.astype(str).str.strip()
            
            brn_col_m = next((c for c in df_brn_master.columns if 'branchcode' in c.lower().replace(' ', '')), 'RPTBranchcode')
            ro_col_m = next((c for c in df_brn_master.columns if 'rptro' in c.lower().replace(' ', '')), 'RPTRO')
            zone_col_m = next((c for c in df_brn_master.columns if 'zone' in c.lower().replace(' ', '')), 'Zone')
            
            df_brn_master['BRN_CLEAN'] = df_brn_master[brn_col_m].astype(str).str.strip().str.upper()
            df_brn_master['RO_CLEAN'] = df_brn_master[ro_col_m].astype(str).str.strip().str.upper()
            df_brn_master['ZONE_CLEAN'] = df_brn_master[zone_col_m].astype(str).str.strip().str.upper()
            
            valid_brn = df_brn_master[
                (~df_brn_master['RO_CLEAN'].isin(['', 'NAN', 'NONE']))
                & (~df_brn_master['BRN_CLEAN'].isin(['', 'NAN', 'NONE']))
            ]
            ro_zone_map = valid_brn.drop_duplicates(subset=['RO_CLEAN']).set_index('RO_CLEAN')['ZONE_CLEAN'].to_dict()
            
            unique_branches = valid_brn.drop_duplicates(subset=['BRN_CLEAN'])
            branch_to_ro_map = unique_branches.set_index('BRN_CLEAN')['RO_CLEAN'].to_dict()
            branch_to_zone_map = unique_branches.set_index('BRN_CLEAN')['ZONE_CLEAN'].to_dict()
        except Exception as e:
            logging.warning(f"Branch master read warning: {e}")

    # Overlay permanent website Custom Branch -> RO overrides (always persists across file refreshes)
    for c_brn, c_info in load_custom_branch_ro_map().items():
        c_ro = c_info.get('ro', '').strip().upper()
        c_zn = c_info.get('zone', '').strip().upper()
        if c_ro:
            branch_to_ro_map[c_brn] = c_ro
            if c_zn:
                branch_to_zone_map[c_brn] = c_zn
                ro_zone_map.setdefault(c_ro, c_zn)
            elif c_ro in ro_zone_map:
                branch_to_zone_map[c_brn] = ro_zone_map[c_ro]

    # --- MODULE 0: PAYMENT DATA ---
    if os.path.exists(FILE_MAP["PAYMENT"]):
        df_pay = read_payment_sheet_cached(FILE_MAP["PAYMENT"], file_version(FILE_MAP["PAYMENT"]), "Report")
        df_pay.columns = df_pay.columns.astype(str).str.strip().str.upper().str.replace(" ", "").str.replace("_", "")
        
        rename_dict = {}
        for col in df_pay.columns:
            if 'ROSELECTION' in col: rename_dict[col] = 'RO Name'
            elif 'CATEGORY' in col: rename_dict[col] = 'Category'
            elif 'VENDORNAME' in col: rename_dict[col] = 'Vendor Name'
            elif 'INVOICEID' in col: rename_dict[col] = 'Invoice Id'
            elif 'BILLNO' in col or 'BILLNUMBER' in col: rename_dict[col] = 'Bill No.'
            elif 'INVOICEDATE' in col: rename_dict[col] = 'Invoice Date'
            elif 'STARTDATE' in col: rename_dict[col] = 'Start Date'
            elif 'ENDDATE' in col: rename_dict[col] = 'End Date'
            elif 'SUBMITTEDAT' in col: rename_dict[col] = 'Submitted At'
            elif 'BASEAMOUNT' in col: rename_dict[col] = 'Base Amount'
            elif 'AMOUNT' == col: rename_dict[col] = 'Amount'
            elif 'STATUS' == col: rename_dict[col] = 'Status'
            elif 'PENDINGWITH' in col: rename_dict[col] = 'Pending With'
            elif 'LASTAPPROVEDAT' in col: rename_dict[col] = 'Last Approved At'
            elif 'FINANCEREVERTREMARKS1' in col: rename_dict[col] = 'Finance Revert Remarks 1'
            elif 'APPROVERREVERTREMARKS' in col: rename_dict[col] = 'Approver Revert Remarks'
            elif 'HOLD.KEY' in col or 'HOLDKEY' in col: rename_dict[col] = 'Hold Key'
            elif 'NAME' == col or 'UPLOADERNAME' in col or 'BILLUPLOADER' in col: rename_dict[col] = 'Bill Uploader'

        df_pay.rename(columns=rename_dict, inplace=True)
        
        required_cols = ['RO Name', 'Category', 'Vendor Name', 'Invoice Id', 'Bill No.', 'Invoice Date', 'Start Date', 'End Date', 'Submitted At', 'Base Amount', 'Amount', 'Status', 'Pending With', 'Last Approved At', 'Finance Revert Remarks 1', 'Approver Revert Remarks', 'Hold Key', 'Bill Uploader']
        for req in required_cols:
            if req not in df_pay.columns:
                df_pay[req] = ""
                
        df_pay['Vendor Name'] = df_pay['Vendor Name'].fillna('').apply(normalize_vendor_name)
        df_pay['Category'] = df_pay['Category'].fillna('').astype(str).str.strip()
        df_pay['Status'] = df_pay['Status'].fillna('').astype(str).str.upper()
        df_pay['Pending With'] = df_pay['Pending With'].fillna('').astype(str).str.upper()
        
        df_pay['RO Name Clean'] = df_pay['RO Name'].astype(str).str.strip().str.upper()
        df_pay['Zone'] = df_pay['RO Name Clean'].map(ro_zone_map).fillna('UNKNOWN ZONE')
        
        # Keep ALL categories, ALL vendors, and PAID/PAYMENT_PENDING bills.
        # Only exclude CANCELLED / DECLINED / FAILED so total bill count matches the uploaded file!
        df_pay = df_pay[~df_pay['Status'].str.contains('CANCEL|DECLIN|FAIL', na=False, regex=True)].copy()
        
        df_pay['Finance Revert Remarks 1'] = df_pay.get('Finance Revert Remarks 1', pd.Series(['']*len(df_pay))).fillna('')
        df_pay['Approver Revert Remarks'] = df_pay.get('Approver Revert Remarks', pd.Series(['']*len(df_pay))).fillna('')
        df_pay['Revert Remarks'] = np.where(df_pay['Finance Revert Remarks 1'] != '', df_pay['Finance Revert Remarks 1'], df_pay['Approver Revert Remarks'])
        
        conds = [
            (df_pay['Status'].str.contains('PAYMENT') | df_pay['Pending With'].str.contains('PAYMENT')),
            (df_pay['Status'].str.contains('FINANCE') | df_pay['Pending With'].str.contains('FINANCE|LEVEL 3') | df_pay['Status'].str.contains('HOLD')),
            (df_pay['Revert Remarks'] != '') | (df_pay['Status'].str.contains('DRAFT')) | (df_pay['Pending With'].str.contains('AJAY')),
            (df_pay['Status'].str.contains('PENDING') | df_pay['Pending With'].str.contains('COST CONTROL|OPSACCTS|ACC'))
        ]
        df_pay['Department Bucket'] = np.select(
            conds,
            ["4. PAYMENT PENDING", "3. FINANCE PENDING", "1. USER / DRAFT PENDING", "2. COST CONTROL PENDING"],
            "5. OTHER PENDING"
        )
        
        today = pd.to_datetime('today').normalize()
        df_pay['Last Approved At'] = pd.to_datetime(df_pay['Last Approved At'], dayfirst=True, errors='coerce').dt.normalize()
        df_pay['Invoice Date'] = pd.to_datetime(df_pay['Invoice Date'], dayfirst=True, errors='coerce').dt.normalize()
        df_pay['Base Date'] = df_pay['Last Approved At'].combine_first(df_pay['Invoice Date']).fillna(today)
        df_pay['Days Pending'] = (today - df_pay['Base Date']).dt.days
        df_pay['Aging Bucket'] = np.where(df_pay['Days Pending'] <= 5, "1. 0-5 Days", "2. >5 Days")
        df_pay['Base Date'] = df_pay['Base Date'].dt.strftime('%d-%b-%Y').fillna("")
        df_pay['Invoice Month'], df_pay['Month Audit'] = resolve_invoice_month_from_period(
            df_pay['Start Date'], df_pay['End Date'], df_pay['Invoice Date'], df_pay['Submitted At']
        )
        
        df_master = df_pay[["Zone", "RO Name", "Category", "Vendor Name", "Bill Uploader", "Invoice Id", "Bill No.", "Start Date", "End Date", "Invoice Month", "Month Audit", "Hold Key", "Aging Bucket", "Days Pending", "Status", "Pending With", "Revert Remarks", "Department Bucket", "Base Amount", "Amount", "Base Date"]]
        data_for_export['Master_Database'] = df_master
        del df_pay
        gc.collect()

    # --- MODULE 1: LEGWISE OPERATIONS, VENDOR PERFORMANCE & ALL TRIPS AUDIT ---
    has_any_route_master = os.path.exists(FILE_MAP["ROUTE_MASTER"]) or os.path.exists(FILE_MAP.get("ROUTE_MASTER_RF", ""))
    if os.path.exists(FILE_MAP["LEGWISE"]) and has_any_route_master and os.path.exists(FILE_MAP["BRANCH_MASTER"]):
        df_leg_all = _read_excel_fast(FILE_MAP["LEGWISE"], sheet_name="Sheet1")
        df_rte, _ = load_combined_route_master_df()
        
        df_rte_tat = df_rte.copy()
        df_rte_tat['Dep_Hrs'] = df_rte_tat['Schedule Departure Time'].apply(time_to_hrs)
        df_rte_tat['Arr_Hrs'] = df_rte_tat['Schedule Arrival Time'].apply(time_to_hrs)
        df_rte_tat['Day_Offset'] = df_rte_tat['Route Day'].apply(get_day_offset)
        df_rte_tat['Abs_Dep'] = df_rte_tat['Day_Offset'] + df_rte_tat['Dep_Hrs']
        df_rte_tat['Abs_Arr'] = df_rte_tat['Day_Offset'] + df_rte_tat['Arr_Hrs']
        
        route_tat_master = df_rte_tat.groupby('Route Code').agg(Min_Dep=('Abs_Dep', 'min'), Max_Arr=('Abs_Arr', 'max')).reset_index()
        route_tat_master['Master_Sch_E2E_Hrs'] = route_tat_master['Max_Arr'] - route_tat_master['Min_Dep']
        route_tat_master['Scheduled TAT Till Destination'] = route_tat_master['Master_Sch_E2E_Hrs'].apply(format_hrs_safe)

        df_leg_all.columns = df_leg_all.columns.str.strip()
        if 'VendorName' in df_leg_all.columns:
            df_leg_all['VendorName'] = df_leg_all['VendorName'].apply(normalize_vendor_name)
        df_leg_all['MCD_StartDate_DT'] = pd.to_datetime(df_leg_all['MCD_StartDate'], dayfirst=True, errors='coerce')
        df_leg_all['Leg_Num'] = df_leg_all['Legwise'].astype(str).str.extract(r'(\d+)')[0].astype(float).fillna(1)
        
        # Strictly prioritize SCHEDULED trips before Non-Scheduled/Manual so a manual vehicle can NEVER wipe out a Scheduled SLA trip!
        df_leg_all['_is_non_sched_sort'] = df_leg_all.get('MCD_Created_By', pd.Series('', index=df_leg_all.index)).fillna('').astype(str).str.strip().str.upper().ne('SCHEDULED').astype(int)
        df_leg_all['_min_dep_dt_sort'] = pd.to_datetime(df_leg_all.get('Min_CD_StartDatetime'), dayfirst=True, errors='coerce')
        df_leg_all = df_leg_all.sort_values(by=['RouteCode', 'MCD_StartDate_DT', '_is_non_sched_sort', '_min_dep_dt_sort'], na_position='last')
        _sched_only_src = df_leg_all[df_leg_all['_is_non_sched_sort'] == 0]
        dedup = _sched_only_src.groupby(['RouteCode', 'MCD_StartDate_DT'])['MasterCDNo'].first().reset_index() if not _sched_only_src.empty else df_leg_all.groupby(['RouteCode', 'MCD_StartDate_DT'])['MasterCDNo'].first().reset_index()
        dedup['_is_primary_trip'] = True
        df_leg_all.drop(columns=['_is_non_sched_sort', '_min_dep_dt_sort'], inplace=True, errors='ignore')

        # Build complete All_Trips_Audit (ALL raw rows — Scheduled Primary + Scheduled Additional + Non-Scheduled/Manual)
        df_audit = df_leg_all.merge(dedup, on=['RouteCode', 'MCD_StartDate_DT', 'MasterCDNo'], how='left')
        df_audit['_is_primary_trip'] = df_audit['_is_primary_trip'].fillna(False)
        _audit_cb = df_audit.get('MCD_Created_By', pd.Series('', index=df_audit.index)).fillna('').astype(str).str.strip().str.upper()
        df_audit['Trip Class'] = np.where(
            _audit_cb.eq('NON SCHEDULED'),
            'Non-Scheduled (Manual)',
            np.where(df_audit['_is_primary_trip'], 'Scheduled - Primary', 'Scheduled - Additional (2nd+)')
        )
        df_audit['Legs'] = df_audit['CD_FromBranch'].astype(str).str.strip() + " to " + df_audit['CD_ToBranch'].astype(str).str.strip()
        df_audit['From_Clean'] = df_audit['CD_FromBranch'].astype(str).str.strip().str.upper()
        df_audit['Origin RO'] = df_audit['From_Clean'].map(branch_to_ro_map).fillna('UNMAPPED')
        df_audit['Zone'] = df_audit['Origin RO'].map(ro_zone_map).fillna(
            df_audit['From_Clean'].map(branch_to_zone_map)
        ).fillna('NORTH')
        df_audit['Date'] = df_audit['MCD_StartDate_DT'].dt.strftime('%d-%m-%Y').fillna('')
        df_audit['Actual Departure Time'] = pd.to_datetime(df_audit.get('Min_CD_StartDatetime'), dayfirst=True, errors='coerce').dt.strftime('%d-%m-%Y %H:%M').fillna('-')
        df_audit['Actual Arrival Time'] = pd.to_datetime(df_audit.get('Max_CD_EndDatetime'), dayfirst=True, errors='coerce').dt.strftime('%d-%m-%Y %H:%M').fillna('-')
        df_audit['Trip Cost'] = pd.to_numeric(df_audit.get('tripcost', 0), errors='coerce').fillna(0.0)
        df_audit['Weight'] = pd.to_numeric(df_audit.get('Legwise_Route_Wt', 0), errors='coerce').fillna(0.0)
        df_audit['Vehcap'] = pd.to_numeric(df_audit.get('Vehcap', 0), errors='coerce').fillna(0.0)
        df_audit['Util %'] = pd.to_numeric(df_audit.get('Legwise_Route_Util_Percent', 0), errors='coerce').fillna(0.0)
        audit_rename = {'Route': 'Route Path', 'LH_Type': 'LH Type', 'CD_FromBranch': 'Origin Branch', 'CD_ToBranch': 'Dest Branch'}
        df_audit.rename(columns={k: v for k, v in audit_rename.items() if k in df_audit.columns}, inplace=True)
        audit_keep_cols = [
            'Date', 'Trip Class', 'MCD_Created_By', 'LH Type', 'Zone', 'Origin RO',
            'Origin Branch', 'Dest Branch', 'Route Path', 'Legwise', 'Legs',
            'VendorName', 'VehicleNo', 'MasterCDNo', 'RouteCode', 'MCD_Status',
            'Vehcap', 'Weight', 'Util %', 'Trip Cost',
            'Actual Departure Time', 'Actual Arrival Time'
        ]
        data_for_export['All_Trips_Audit'] = df_audit[[c for c in audit_keep_cols if c in df_audit.columns]].copy()
        del df_audit

        # Primary Scheduled/Deduped feed for Operations & Vendor SLA
        dedup_only = dedup.drop(columns=['_is_primary_trip'])
        df_leg_all = df_leg_all.merge(dedup_only, on=['RouteCode', 'MCD_StartDate_DT', 'MasterCDNo'])
        df_leg_all['Legs'] = df_leg_all['CD_FromBranch'].astype(str).str.strip() + " to " + df_leg_all['CD_ToBranch'].astype(str).str.strip()
        df_leg_all.rename(columns={'Min_CD_StartDatetime': 'Actual Departure Time', 'Max_CD_EndDatetime': 'Actual Arrival Time', 'Route': 'Route Path'}, inplace=True)
        
        df_leg_all[['Origin', 'Destination']] = df_leg_all['Route Path'].apply(lambda x: pd.Series(extract_orig_dest(x)))
        df_leg_all['CD_FromBranch_Clean'] = df_leg_all['CD_FromBranch'].astype(str).str.strip().str.upper()
        df_leg_all['CD_ToBranch_Clean'] = df_leg_all['CD_ToBranch'].astype(str).str.strip().str.upper()
        df_leg_all['Origin_Clean'] = df_leg_all['Origin'].astype(str).str.strip().str.upper()

        # Each leg belongs to the RO mapped to that row's origin branch.
        df_leg_all['Origin RO'] = (
            df_leg_all['CD_FromBranch_Clean'].map(branch_to_ro_map).fillna('UNMAPPED')
        )

        def resolve_zone(row):
            ro_val = row['Origin RO']
            if ro_val in ro_zone_map and ro_zone_map[ro_val]:
                return ro_zone_map[ro_val]
            for code in [row['Origin_Clean'], row['CD_FromBranch_Clean'], row['CD_ToBranch_Clean']]:
                if code in branch_to_zone_map and branch_to_zone_map[code]:
                    return branch_to_zone_map[code]
            return "NORTH"

        df_leg_all['Zone'] = df_leg_all.apply(resolve_zone, axis=1)
        df_leg_all.drop(columns=['CD_ToBranch_Clean', 'Origin_Clean'], inplace=True, errors='ignore')
        
        df_leg_all['E2E_Pair'] = df_leg_all['Route Path'].apply(get_route_pair)
        df_leg_all.rename(columns={'LH_Type': 'LH Type'}, inplace=True)
        df_leg_all = df_leg_all.merge(route_tat_master[['Route Code', 'Scheduled TAT Till Destination']], left_on='RouteCode', right_on='Route Code', how='left')
        
        def get_sch_time(r, day_c, time_c):
            try:
                if pd.isna(r['MCD_StartDate_DT']) or pd.isna(r[day_c]):
                    return pd.NaT
                day_offset = float(r[day_c])
                d = r['MCD_StartDate_DT'] + pd.to_timedelta(day_offset, unit='D')
                t_str = str(r[time_c]).strip()
                if t_str == 'nan' or not t_str:
                    return pd.NaT
                return pd.to_datetime(d.strftime('%Y-%m-%d') + ' ' + str(pd.to_datetime(t_str).time()))
            except:
                return pd.NaT

        df_rte['Route Branch Code'] = df_rte['Route Branch Code'].astype(str).str.strip()
        df_rte['Route Code'] = df_rte['Route Code'].astype(str).str.strip()
        _rte_rp_lookup = df_rte.copy()
        df_rte = df_rte[['Route Code', 'Route Branch Code', 'Route Day', 'Schedule Departure Time', 'Schedule Arrival Time']].drop_duplicates(subset=['Route Code', 'Route Branch Code'], keep='first')
        df_leg_all['RouteCode'] = df_leg_all['RouteCode'].astype(str).str.strip()
        df_leg_all['CD_FromBranch'] = df_leg_all['CD_FromBranch'].astype(str).str.strip()
        df_leg_all['CD_ToBranch'] = df_leg_all['CD_ToBranch'].astype(str).str.strip()

        df_leg_all = df_leg_all.merge(df_rte, left_on=['RouteCode', 'CD_FromBranch'], right_on=['Route Code', 'Route Branch Code'], how='left')
        df_leg_all.rename(columns={'Route Day': 'Dep_Route_Day', 'Schedule Departure Time': 'Sch_Dep_Time_Raw'}, inplace=True)
        df_leg_all.drop(columns=['Schedule Arrival Time'], inplace=True, errors='ignore')
        
        df_leg_all = df_leg_all.merge(df_rte[['Route Code', 'Route Branch Code', 'Route Day', 'Schedule Arrival Time']], left_on=['RouteCode', 'CD_ToBranch'], right_on=['Route Code', 'Route Branch Code'], how='left')
        df_leg_all.rename(columns={'Route Day': 'Arr_Route_Day', 'Schedule Arrival Time': 'Sch_Arr_Time_Raw'}, inplace=True)

        # Smart Fallback: When RouteCode changed in master, recover schedule via (Route Path + Branch)
        if 'Route Path' in _rte_rp_lookup.columns and (df_leg_all['Dep_Route_Day'].isna().any() or df_leg_all['Arr_Route_Day'].isna().any()):
            _rp_sub = _rte_rp_lookup[['Route Path', 'Route Branch Code', 'Route Day', 'Schedule Departure Time', 'Schedule Arrival Time']].copy()
            _rp_sub['_RP_KEY'] = _rp_sub['Route Path'].fillna('').astype(str).str.strip().str.upper()
            _rp_sub['_BR_KEY'] = _rp_sub['Route Branch Code'].fillna('').astype(str).str.strip().str.upper()
            _rp_sub = _rp_sub.drop_duplicates(subset=['_RP_KEY', '_BR_KEY'], keep='first')
            _rp_dep_map = _rp_sub.set_index(['_RP_KEY', '_BR_KEY'])[['Route Day', 'Schedule Departure Time']].to_dict('index')
            _rp_arr_map = _rp_sub.set_index(['_RP_KEY', '_BR_KEY'])[['Route Day', 'Schedule Arrival Time']].to_dict('index')
            _miss_dep = df_leg_all['Dep_Route_Day'].isna()
            if _miss_dep.any():
                _keys_d = list(zip(df_leg_all.loc[_miss_dep, 'Route Path'].fillna('').astype(str).str.strip().str.upper(),
                                   df_leg_all.loc[_miss_dep, 'CD_FromBranch'].str.upper()))
                df_leg_all.loc[_miss_dep, 'Dep_Route_Day'] = [(_rp_dep_map.get(k) or {}).get('Route Day', np.nan) for k in _keys_d]
                df_leg_all.loc[_miss_dep, 'Sch_Dep_Time_Raw'] = [(_rp_dep_map.get(k) or {}).get('Schedule Departure Time', np.nan) for k in _keys_d]
            _miss_arr = df_leg_all['Arr_Route_Day'].isna()
            if _miss_arr.any():
                _keys_a = list(zip(df_leg_all.loc[_miss_arr, 'Route Path'].fillna('').astype(str).str.strip().str.upper(),
                                   df_leg_all.loc[_miss_arr, 'CD_ToBranch'].str.upper()))
                df_leg_all.loc[_miss_arr, 'Arr_Route_Day'] = [(_rp_arr_map.get(k) or {}).get('Route Day', np.nan) for k in _keys_a]
                df_leg_all.loc[_miss_arr, 'Sch_Arr_Time_Raw'] = [(_rp_arr_map.get(k) or {}).get('Schedule Arrival Time', np.nan) for k in _keys_a]

        df_leg_all['Scheduled Departure Time'] = df_leg_all.apply(lambda r: get_sch_time(r, 'Dep_Route_Day', 'Sch_Dep_Time_Raw'), axis=1)
        df_leg_all['Scheduled Arrival Time'] = df_leg_all.apply(lambda r: get_sch_time(r, 'Arr_Route_Day', 'Sch_Arr_Time_Raw'), axis=1)
        df_leg_all['Actual Departure Time'] = pd.to_datetime(df_leg_all['Actual Departure Time'], dayfirst=True, errors='coerce')
        df_leg_all['Actual Arrival Time'] = pd.to_datetime(df_leg_all['Actual Arrival Time'], dayfirst=True, errors='coerce')
        
        # VENDOR PERFORMANCE (Strictly SCHEDULED trips only — Non-Scheduled/Manual excluded!)
        df_vperf = df_leg_all[df_leg_all['MCD_Created_By'].fillna('').astype(str).str.strip().str.upper() == 'SCHEDULED'].copy()
        df_vperf['Given_Secs'] = (df_vperf['Scheduled Arrival Time'] - df_vperf['Scheduled Departure Time']).dt.total_seconds()
        df_vperf['Actual_Secs'] = (df_vperf['Actual Arrival Time'] - df_vperf['Actual Departure Time']).dt.total_seconds()
        
        df_vperf['Given Driving Hours_Raw'] = df_vperf['Given_Secs'] / 3600.0
        df_vperf['Actual Driving Hours_Raw'] = df_vperf['Actual_Secs'] / 3600.0
        df_vperf['Delay Hours_Raw'] = df_vperf['Actual Driving Hours_Raw'] - df_vperf['Given Driving Hours_Raw']
        
        vendor_arrival_missing = df_vperf['Actual Arrival Time'].isna()
        vendor_schedule_missing = df_vperf['Delay Hours_Raw'].isna()
        vendor_within_waiver = df_vperf['Delay Hours_Raw'].le(0.25)
        df_vperf['Remark with 15 min waiver'] = np.select(
            [vendor_arrival_missing, vendor_schedule_missing, vendor_within_waiver],
            ['In-Transit', 'Missing Schedule', 'Ontime Arrival'],
            default='Late Arrival'
        )
        df_vperf['Given Driving Hours'] = df_vperf['Given Driving Hours_Raw'].apply(format_hrs_safe)
        df_vperf['Actual Driving Hours'] = df_vperf['Actual Driving Hours_Raw'].apply(format_hrs_safe)
        df_vperf['Delay Hours'] = df_vperf['Delay Hours_Raw'].apply(format_hrs_safe)
        
        df_vperf['Actual Departure Time'] = df_vperf['Actual Departure Time'].dt.strftime('%d-%m-%Y %H:%M').fillna('-')
        df_vperf['Actual Arrival Time'] = df_vperf['Actual Arrival Time'].dt.strftime('%d-%m-%Y %H:%M').fillna('-')
        
        df_vperf['Route Pair'] = df_vperf['Route Path'].apply(get_route_pair)
        perf_cols = [
            'Route Pair', 'Route Path', 'Legwise', 'Legs', 'CD_FromBranch', 'CD_ToBranch', 'LH Type',
            'Actual Departure Time', 'Actual Arrival Time',
            'Given Driving Hours', 'Actual Driving Hours', 'Delay Hours',
            'Remark with 15 min waiver', 'VendorName', 'VehicleNo', 'MasterCDNo',
            'RouteCode', 'Zone', 'Origin RO'
        ]
        df_vperf_raw = df_vperf[perf_cols + ['MCD_StartDate_DT']].copy()
        df_vperf_raw['Date'] = df_vperf_raw['MCD_StartDate_DT'].dt.strftime('%d-%m-%Y')
        df_vperf_raw = df_vperf_raw.drop(columns=['MCD_StartDate_DT'])
        df_vperf_raw = sort_by_route_and_leg(df_vperf_raw)
        
        perf_sum = build_vendor_summary_from_raw(df_vperf_raw)
        
        data_for_export['Vendor_Perf_Summary'] = perf_sum
        data_for_export['Vendor_Perf_Raw'] = df_vperf_raw
        del df_vperf, df_vperf_raw, perf_sum
        
        # OPERATIONS EXCEPTION
        df_leg = df_leg_all[(df_leg_all['MCD_Created_By'] == 'SCHEDULED') & (df_leg_all['LH Type'].isin(['National LH', 'Zonal LH']))].copy()
        
        def calc_status_series(actual, scheduled, mode):
            delay_minutes = (actual - scheduled).dt.total_seconds() / 60
            missing_actual_status = f"No {mode}" if mode == 'Dep' else "In-Transit"
            return pd.Series(np.select(
                [actual.isna(), scheduled.isna(), delay_minutes.le(15)],
                [missing_actual_status, 'Missing Sch', f"Ontime {mode}"],
                default=f"Late {mode}"
            ), index=actual.index)

        df_leg['Dep_Status'] = calc_status_series(
            df_leg['Actual Departure Time'], df_leg['Scheduled Departure Time'], 'Dep'
        )
        df_leg['Arr_Status'] = calc_status_series(
            df_leg['Actual Arrival Time'], df_leg['Scheduled Arrival Time'], 'Arr'
        )
        df_leg['Remark'] = df_leg['Dep_Status'] + ", " + df_leg['Arr_Status']

        df_leg['Late Dep'] = df_leg['Remark'].str.contains('Late Dep', case=False, na=False).astype(int)
        df_leg['Late Arr'] = df_leg['Remark'].str.contains('Late Arr', case=False, na=False).astype(int)
        df_leg['Missing'] = df_leg['Remark'].str.contains('No Dep|Missing', case=False, na=False, regex=True).astype(int)

        leg_sum = build_ops_summary_from_raw(df_leg)
        data_for_export['Legwise_Route_Summary'] = leg_sum
        
        dt_cols = ['Scheduled Departure Time', 'Actual Departure Time', 'Scheduled Arrival Time', 'Actual Arrival Time']
        for c in dt_cols:
            df_leg[c] = df_leg[c].dt.strftime('%d-%m-%Y %H:%M').fillna('')
        df_leg['Route Pair'] = df_leg['Route Path'].apply(get_route_pair)
        df_leg['MCD_StartDate'] = pd.to_datetime(df_leg['MCD_StartDate_DT']).dt.strftime('%d-%m-%Y')
        df_leg_final = df_leg.drop(columns=['MCD_StartDate_DT'], errors='ignore')
        df_leg_final = sort_by_route_and_leg(df_leg_final)
        data_for_export['Legwise_Processed_Data'] = df_leg_final
        
        del df_leg, df_leg_all, df_rte, route_tat_master
        gc.collect()

    # --- MODULE 2: CPK AND UTILIZATION (Fast Streaming Engine + Route-Only Lookup + DailyReport Hybrid) ---
    if os.path.exists(FILE_MAP["CPK_UTIL"]) and os.path.exists(FILE_MAP["ROUTE_LOOKUP"]):
        cpk_path = FILE_MAP["CPK_UTIL"]
        lkp_path = FILE_MAP["ROUTE_LOOKUP"]

        # Ultra-fast reader: calamine -> streaming stdlib XML -> openpyxl fallback (handles 70MB+ files in ~10s)
        def _fast_cpk_sheet(fpath, sheet_name):
            try:
                import python_calamine  # noqa: F401
                return pd.read_excel(fpath, sheet_name=sheet_name, engine='calamine')
            except Exception:
                pass
            try:
                df_x = _fast_read_xlsx_sheet_xml(fpath, preferred_sheet=sheet_name)
                if df_x is not None and not df_x.empty:
                    return df_x
            except Exception as _xe:
                logging.warning(f"XML fast read fallback for {sheet_name}: {_xe}")
            try:
                return pd.read_excel(fpath, sheet_name=sheet_name, engine='openpyxl')
            except Exception:
                return pd.read_excel(fpath, engine='openpyxl')

        df_raw = _fast_cpk_sheet(cpk_path, 'ContractVehicle_DetailReport')
        df_daily_src = _fast_cpk_sheet(cpk_path, 'ContractVehicle_DailyReport')
        df_lookup = _fast_cpk_sheet(lkp_path, 'Sheet1')

        df_raw.columns = df_raw.columns.astype(str).str.strip()
        df_lookup.columns = df_lookup.columns.astype(str).str.strip()
        if isinstance(df_daily_src, pd.DataFrame) and not df_daily_src.empty:
            df_daily_src.columns = df_daily_src.columns.astype(str).str.strip()

        if 'VehicleUsageType' in df_raw.columns:
            df_raw = df_raw[df_raw['VehicleUsageType'].astype(str).str.strip() != 'VehicleUsageType'].copy()

        # Vectorized vendor & vehicle normalization (merges case duplicates like HR68C1561 / hr68c1561)
        if 'VendorName' in df_raw.columns:
            _v_u = df_raw['VendorName'].fillna('').astype(str)
            df_raw['VendorName'] = _v_u.map({val: normalize_vendor_name(val) for val in _v_u.unique()})

        vno_col = get_col(df_raw, ['vehicleno', 'vehicle']) or 'VehicleNo'
        df_raw['Vehicle No'] = df_raw.get(vno_col, pd.Series('UNLISTED', index=df_raw.index)).fillna('UNLISTED').astype(str).str.strip().str.upper()
        date_col = get_col(df_raw, ['date', 'mcd_startdate']) or 'Date'
        df_raw['Date'] = df_raw.get(date_col, pd.Series('', index=df_raw.index)).fillna('').astype(str).str.strip()

        raw_key_col = get_col(df_raw, ['refnumber', 'mastercdno', 'mcdno']) or 'RefNumber'
        lkp_key_col = get_col(df_lookup, ['mastercdno', 'mcdno']) or 'MasterCDNo'
        lkp_route_col = get_col(df_lookup, ['route', 'routepath', 'routes'])

        # STRICT RULE: Bring ONLY Route from Data for Route lookup (RefNumber <-> MasterCDNo)
        # Strip Excel numeric '.0' suffix and drop blank lookup routes before deduplication so valid routes are never overwritten.
        df_raw['RefNumber'] = (
            df_raw.get(raw_key_col, pd.Series('', index=df_raw.index))
            .fillna('').astype(str).str.strip().str.upper()
            .str.replace(r'\.0$', '', regex=True)
        )
        raw_fallback_rt_col = get_col(df_raw, ['route', 'routepath', 'routes'])
        _raw_fb_rt = (
            df_raw[raw_fallback_rt_col].fillna('').astype(str).str.strip().str.upper()
            if raw_fallback_rt_col else pd.Series('', index=df_raw.index)
        )
        if lkp_key_col in df_lookup.columns and lkp_route_col:
            _lkp_k = (
                df_lookup[lkp_key_col].fillna('').astype(str).str.strip().str.upper()
                .str.replace(r'\.0$', '', regex=True)
            )
            _lkp_r = df_lookup[lkp_route_col].fillna('').astype(str).str.strip().str.upper()
            _lkp_df = pd.DataFrame({'_k': _lkp_k, '_r': _lkp_r})
            _lkp_df = _lkp_df[_lkp_df['_k'].ne('') & _lkp_df['_r'].ne('') & ~_lkp_df['_r'].isin(['NAN', 'NONE', 'NA'])]
            _route_dict = _lkp_df.drop_duplicates(subset=['_k'], keep='first').set_index('_k')['_r'].to_dict()
            _mapped_rt = df_raw['RefNumber'].map(_route_dict).fillna('')
            df_raw['Final_Route'] = _mapped_rt.where(_mapped_rt.ne(''), _raw_fb_rt)
        else:
            df_raw['Final_Route'] = _raw_fb_rt

        # Keep Type strictly from ALL RO CPK AND UTIL FILE (MCD-National LH, MCD-Zonal LH, MCD-Regional LH, MCD-Feeder, CO-LOADER, OFD, PickUp)
        raw_type_col = get_col(df_raw, ['type']) or 'Type'
        df_raw['Raw_Type'] = df_raw.get(raw_type_col, pd.Series('Unlisted Type', index=df_raw.index)).fillna('Unlisted Type').astype(str).str.strip()
        df_raw['ContractType'] = df_raw.get(get_col(df_raw, ['contracttype']) or 'ContractType', pd.Series('', index=df_raw.index)).fillna('').astype(str).str.strip()
        df_raw['VehicleUsageType'] = df_raw.get(get_col(df_raw, ['vehicleusagetype']) or 'VehicleUsageType', pd.Series('', index=df_raw.index)).fillna('').astype(str).str.strip().str.upper()
        df_raw['VendorBranch'] = df_raw.get(get_col(df_raw, ['vendorbranch']) or 'VendorBranch', pd.Series('', index=df_raw.index)).fillna('').astype(str).str.strip().str.upper()

        cost_col = get_col(df_raw, ['contractcost', 'totalcost', 'amount'])
        wt_col = get_col(df_raw, ['weight', 'totalwt', 'mcdwt'])
        cap_col = get_col(df_raw, ['vehiclecapacity', 'capacity', 'vehcap'])
        trips_col = get_col(df_raw, ['nooftrips', 'trips'])

        df_raw['Trips'] = pd.to_numeric(df_raw[trips_col], errors='coerce').fillna(1) if trips_col else 1
        df_raw['ContractCost_Raw'] = pd.to_numeric(df_raw[cost_col], errors='coerce').fillna(0.0) if cost_col else 0.0
        df_raw['Wt'] = pd.to_numeric(df_raw[wt_col], errors='coerce').fillna(0.0) if wt_col else 0.0
        df_raw['Cap'] = pd.to_numeric(df_raw[cap_col], errors='coerce').fillna(0.0) if cap_col else 0.0

        # Clean Origin / Dest / Origin_RO / Dest_RO / Route_Pair / Direction from Route's start & end branch
        _v_ro_col = get_col(df_raw, ['vendorro', 'ro']) or 'VendorRO'
        df_raw['RO_Clean'] = df_raw.get(_v_ro_col, pd.Series('UNKNOWN', index=df_raw.index)).fillna('UNKNOWN').astype(str).str.strip().str.upper()

        def _extract_route_fields(route_s, vbrn_s):
            r = re.sub(r'\s+', ' ', str(route_s or '').strip().upper())
            if r and r not in ('NAN', 'NONE', 'NA', 'MANUAL'):
                pts = [p.strip() for p in re.split(r'\s*(?:-|→|->|\bTO\b)\s*', r) if p.strip()]
                if len(pts) >= 2:
                    o, d = pts[0], pts[-1]
                    clean_r = "-".join(pts)
                    return clean_r, o, d, f"{min(o, d)}-{max(o, d)}", f"{o} → {d}"
                return r, r, r, r, r
            b_clean = str(vbrn_s or '').strip().upper()
            b_code = b_clean.split(' - ')[0].strip() if ' - ' in b_clean else b_clean
            lbl = (b_code + " (Local)") if b_code else "Local Operations"
            return lbl, b_code or 'LOCAL', b_code or 'LOCAL', lbl, lbl

        _rf = [_extract_route_fields(r, b) for r, b in zip(df_raw['Final_Route'], df_raw['VendorBranch'])]
        df_raw['Final_Route'] = [x[0] for x in _rf]
        df_raw['Origin'] = [x[1] for x in _rf]
        df_raw['Dest'] = [x[2] for x in _rf]
        df_raw['SortKey'] = [x[3] for x in _rf]
        df_raw['Route_Pair'] = df_raw['SortKey']
        df_raw['Direction'] = [x[4] for x in _rf]

        df_raw['Origin_RO'] = df_raw['Origin'].map(branch_to_ro_map).fillna(df_raw['RO_Clean'])
        df_raw['Dest_RO'] = df_raw['Dest'].map(branch_to_ro_map).fillna(df_raw['RO_Clean'])
        df_raw['Zone'] = df_raw['Origin_RO'].map(ro_zone_map).fillna(df_raw['RO_Clean'].map(ro_zone_map)).fillna('UNKNOWN ZONE')

        # Effective Trip Cost (Prorates Fixed Per Month / Fixed Per Day cleanly so NO 68x inflation!)
        _ovr_cfg = load_cpk_overrides()
        _d30_set = set(_ovr_cfg.get("divisor_30_vehicles", ["KL07CW8170", "KL63K6145"]))
        _div_series = np.where(df_raw['Vehicle No'].isin(_d30_set), 30.0, 26.0)
        _ct_up = df_raw['ContractType'].str.upper()

        # Keep MCD + CO-LOADER rows for CPK_Raw_Data (keeps file compact & instant while DailyReport holds full OFD/PickUp/Coloader!)
        df_updn = df_raw[~df_raw['Raw_Type'].str.upper().str.contains('OFD|PICKUP', na=False)].copy()
        df_updn['Final_Type'] = df_updn['Raw_Type'].replace({
            'MCD-National LH': 'National LH',
            'MCD-Zonal LH': 'Zonal LH',
            'MCD-Regional LH': 'Regional LH',
            'MCD-Feeder': 'Feeder'
        })

        _u_ct = df_updn['ContractType'].str.upper()
        _u_div = np.where(df_updn['Vehicle No'].isin(_d30_set), 30.0, 26.0)
        _u_day_trips = df_updn.groupby(['Vehicle No', 'Date'])['Trips'].transform('sum').clip(lower=1)
        df_updn['Cost'] = np.where(
            _u_ct.eq('FIXED PER MONTH'),
            ((df_updn['ContractCost_Raw'] / _u_div) * df_updn['Trips']) / _u_day_trips,
            np.where(
                _u_ct.eq('FIXED PER DAY'),
                (df_updn['ContractCost_Raw'] * df_updn['Trips']) / _u_day_trips,
                df_updn['ContractCost_Raw'] * df_updn['Trips']
            )
        ).round(2)

        # Apply legacy sidebar rate corrections if present
        if os.path.exists(FILE_MAP["RATE_CORRECTIONS"]):
            try:
                _d_dt = pd.to_datetime(df_updn['Date'], errors='coerce', dayfirst=True)
                with open(FILE_MAP["RATE_CORRECTIONS"], 'r') as f:
                    for corr in json.load(f):
                        mask = (
                            df_updn['Final_Route'].astype(str).str.upper().eq(str(corr['route']).strip().upper())
                            & pd.to_numeric(df_updn['Cap'], errors='coerce').eq(float(corr['capacity']))
                            & (_d_dt >= pd.to_datetime(corr['eff_date']))
                        )
                        df_updn.loc[mask, 'Cost'] = float(corr['new_cost']) * df_updn.loc[mask, 'Trips']
                        df_updn.loc[mask, 'ContractCost_Raw'] = float(corr['new_cost'])
            except Exception:
                pass

        df_updn = enrich_vehicle_type_column(df_updn, route_col='Final_Route', pair_col='Route_Pair', vno_col='Vehicle No', cap_col='Cap', type_col='Final_Type')
        # Keep clean, zero-junk columns in CPK_Raw_Data
        raw_keep = [
            'Date', 'RefNumber', 'Final_Type', 'Zone', 'RO_Clean', 'Origin_RO', 'Dest_RO',
            'VendorBranch', 'Origin', 'Dest', 'Route_Pair', 'Direction', 'Final_Route', 'SortKey',
            'VendorName', 'Vehicle No', 'ContractType', 'VehicleUsageType',
            'Cap', 'VehType', 'Wt', 'Trips', 'ContractCost_Raw', 'Cost'
        ]
        df_updn_save = df_updn[[c for c in raw_keep if c in df_updn.columns]].copy()
        data_for_export['CPK_Raw_Data'] = df_updn_save

        # Prepare clean CPK_Daily_Data (Day-wise Regional, Feeder, Co-Loader, OFD, PickUp + Primary Type per vehicle!)
        if isinstance(df_daily_src, pd.DataFrame) and not df_daily_src.empty:
            dd = df_daily_src.copy()
            dd_vno_c = get_col(dd, ['vehicleno', 'vehicle']) or 'VehicleNo'
            dd['Vehicle No'] = dd.get(dd_vno_c, pd.Series('', index=dd.index)).fillna('').astype(str).str.strip().str.upper()
            if 'VendorName' in dd.columns:
                _dv = dd['VendorName'].fillna('').astype(str)
                dd['VendorName'] = _dv.map({val: normalize_vendor_name(val) for val in _dv.unique()})
            dd['RO_Clean'] = dd.get(get_col(dd, ['vendorro', 'ro']) or 'VendorRO', pd.Series('UNKNOWN', index=dd.index)).fillna('UNKNOWN').astype(str).str.strip().str.upper()
            dd['Zone'] = dd['RO_Clean'].map(ro_zone_map).fillna('UNKNOWN ZONE')
            dd['VendorBranch'] = dd.get(get_col(dd, ['vendorbranch']) or 'VendorBranch', pd.Series('', index=dd.index)).fillna('').astype(str).str.strip().str.upper()
            dd['ContractType'] = dd.get(get_col(dd, ['contracttype']) or 'ContractType', pd.Series('', index=dd.index)).fillna('').astype(str).str.strip()
            dd['Date'] = dd.get(get_col(dd, ['date']) or 'Date', pd.Series('', index=dd.index)).fillna('').astype(str).str.strip()
            for num_c, alias_list in [
                ('Cap', ['vehiclecapacity', 'capacity']),
                ('ContractCost', ['contractcost']),
                ('NoOftrips', ['nooftrips', 'trips']),
                ('ColoaderWt', ['coloaderwt']),
                ('OFDWt', ['ofdwt']),
                ('MCDWt', ['mcdwt']),
                ('PickupWt', ['pickupwt']),
                ('TotalWt', ['totalwt']),
                ('TotalCost', ['totalcost']),
            ]:
                src_c = get_col(dd, alias_list)
                dd[num_c] = pd.to_numeric(dd[src_c], errors='coerce').fillna(0.0) if src_c else 0.0

            # Map each VehicleNo -> Primary Type & Active MCD Types from DetailReport (so Regional / Feeder / OFD / Coloader filters are 100% exact!)
            _prio = {'MCD-National LH': 1, 'MCD-Zonal LH': 2, 'MCD-Regional LH': 3, 'MCD-Feeder': 4, 'CO-LOADER': 5, 'PickUp': 6, 'OFD': 7}
            _vt_df = df_raw[['Vehicle No', 'Raw_Type', 'Final_Route']].copy()
            _vt_df['_p'] = _vt_df['Raw_Type'].map(_prio).fillna(9)
            _veh_primary = _vt_df.sort_values('_p').drop_duplicates('Vehicle No').set_index('Vehicle No')['Raw_Type'].replace({
                'MCD-National LH': 'National LH', 'MCD-Zonal LH': 'Zonal LH',
                'MCD-Regional LH': 'Regional LH', 'MCD-Feeder': 'Feeder'
            }).to_dict()
            _veh_all_types = _vt_df.groupby('Vehicle No')['Raw_Type'].apply(
                lambda s: ', '.join(sorted(set(s.replace({
                    'MCD-National LH': 'National LH', 'MCD-Zonal LH': 'Zonal LH',
                    'MCD-Regional LH': 'Regional LH', 'MCD-Feeder': 'Feeder'
                }))))
            ).to_dict()
            _veh_routes = df_updn.groupby('Vehicle No')['Final_Route'].apply(
                lambda s: ', '.join(sorted(set(x for x in s.dropna().astype(str) if x and '(Local)' not in x))[:6])
            ).to_dict()

            dd['Primary_Type'] = dd['Vehicle No'].map(_veh_primary).fillna('OFD')
            dd['All_Types'] = dd['Vehicle No'].map(_veh_all_types).fillna(dd['Primary_Type'])
            dd['Routes_Covered'] = dd['Vehicle No'].map(_veh_routes).fillna('')

            dd = enrich_vehicle_type_column(dd, route_col='Routes_Covered', pair_col='Routes_Covered', vno_col='Vehicle No', cap_col='Cap', type_col='Primary_Type')
            daily_keep = [
                'Date', 'Zone', 'RO_Clean', 'VendorBranch', 'VendorName', 'Vehicle No',
                'Primary_Type', 'All_Types', 'ContractType', 'Cap', 'VehType', 'ContractCost',
                'NoOftrips', 'MCDWt', 'OFDWt', 'PickupWt', 'ColoaderWt', 'TotalWt', 'TotalCost', 'Routes_Covered'
            ]
            data_for_export['CPK_Daily_Data'] = dd[[c for c in daily_keep if c in dd.columns]].copy()

        cpk_tables = build_cpk_tables_from_raw(df_updn_save)
        for k_cpk, v_cpk in cpk_tables.items():
            if not v_cpk.empty:
                data_for_export[k_cpk] = v_cpk

        del df_raw, df_lookup
        if 'df_daily_src' in locals():
            del df_daily_src
        gc.collect()

    return data_for_export

def process_all_data():
    progress = st.progress(0)
    status_text = st.empty()
    temp_output = None
    data_for_export = None
    try:
        status_text.text("⚙️ Aggregating & Processing all files (Fast Low-RAM Engine)...")
        progress.progress(15)
        file_timestamps = {}
        for k, v in FILE_MAP.items():
            if os.path.exists(v):
                file_timestamps[k] = os.path.getmtime(v)

        data_for_export = get_processed_data_cached(file_timestamps)
        progress.progress(70)

        if not data_for_export:
            status_text.warning("No datasets were processed. Check the uploaded files.")
            return False

        # Pre-compute _OpsRemarkOutcome once so dashboard loads instantly
        if 'Legwise_Processed_Data' in data_for_export and not data_for_export['Legwise_Processed_Data'].empty:
            if '_OpsRemarkOutcome' not in data_for_export['Legwise_Processed_Data'].columns:
                data_for_export['Legwise_Processed_Data']['_OpsRemarkOutcome'] = ops_remark_outcome_series(
                    data_for_export['Legwise_Processed_Data']
                )

        status_text.text("⚙️ Saving Master Database (Streaming Low-RAM Mode)...")
        with tempfile.NamedTemporaryFile(dir=DATA_DIR, suffix='.xlsx', delete=False) as tmp:
            temp_output = tmp.name
        try:
            with pd.ExcelWriter(temp_output, engine='xlsxwriter', engine_kwargs={'options': {'constant_memory': True}}) as writer:
                for k, v in data_for_export.items():
                    v.to_excel(writer, sheet_name=k, index=False)
        except TypeError:
            with pd.ExcelWriter(temp_output, engine='xlsxwriter') as writer:
                for k, v in data_for_export.items():
                    v.to_excel(writer, sheet_name=k, index=False)
        os.replace(temp_output, FILE_MAP["FINAL_OUTPUT"])
        progress.progress(90)

        # Save instant binary pickle cache so switching modules is <0.1s with zero Excel re-read!
        status_text.text("⚙️ Saving Instant Fast-Cache...")
        mon_sig = ("mon_sheets_v5", file_version(FILE_MAP["FINAL_OUTPUT"]))
        _save_disk_pkl_cache(os.path.join(DATA_DIR, ".monitoring_sheets_fast_cache.pkl"), mon_sig, data_for_export)
        save_sheets_to_parquet(data_for_export, DATA_DIR)

        # Clear stale caches
        st.session_state.pop('_dashboard_cache', None)
        st.session_state.pop('_dashboard_page_cache', None)
        st.session_state.pop('_pay_prepared_frame_cache_v5', None)
        st.session_state.pop('_download_version', None)
        st.session_state.pop('_vip_exec_report_ready', None)
        try:
            st.cache_data.clear()
            st.cache_resource.clear()
        except Exception:
            pass

        del data_for_export
        data_for_export = None
        gc.collect()

        save_data_meta()
        log_user_activity(st.session_state.get('username'), "Process & Refresh Data", "Master workbook rebuilt")
        gh_ok, gh_msg = push_snapshot_to_github_release()
        progress.progress(100)
        if gh_ok:
            status_text.success(f"✅ All Data Processed & {gh_msg}!")
        else:
            status_text.success(f"✅ All Data Processed Successfully! (Valid for {DATA_RETENTION_DAYS} days)")
        return True
    except Exception as e:
        logging.exception("Dashboard processing failed")
        status_text.error(f"Error during processing: {e}")
        st.exception(e)
        return False
    finally:
        if data_for_export is not None:
            del data_for_export
        if temp_output and os.path.exists(temp_output):
            try:
                os.remove(temp_output)
            except Exception:
                pass
        gc.collect()
# === [MODULE_END: Data Processing Engine] ===

# ==========================================
# 6. SIDEBAR: ADMIN PANEL & RATE CORRECTIONS
# ==========================================
st.sidebar.markdown(f"### Welcome, **{st.session_state.get('user_label', st.session_state['role'])}**")
st.sidebar.caption(f"ID: `{st.session_state.get('username')}` | Role: `{st.session_state.get('role')}`")
if st.sidebar.button("Logout", key="logout_btn", width="stretch"):
    log_user_activity(st.session_state.get('username'), "Logout", "Session closed")
    rotate_overall_issue_link_key()
    st.session_state['logged_in'] = False
    st.session_state['role'] = None
    st.session_state['username'] = None
    st.session_state['allowed_vendors'] = []
    st.session_state['allowed_modules'] = []
    st.rerun()

st.sidebar.markdown("---")

if st.session_state['role'] == 'Admin':
    st.sidebar.header("🛠 Data Management")
    
    # -------------------------------------------------------------
    # BRAND NEW ADMIN BUTTON TO REMOVE ALL EXCEL FILES
    # -------------------------------------------------------------
    if st.sidebar.button("🗑️ Remove Data", width="stretch"):
        # Delete only uploaded/generated Excel files, preserve json configurations
        preserve_keys = ["USERS_DB", "ACTION_PLANS", "VENDOR_MASTER", "RATE_CORRECTIONS", "CUSTOM_BRANCH_RO_MAP", "VENDOR_CATEGORY_MAP", "USER_VENDOR_CATEGORY_MAP", "USER_TRACKED_VENDORS", "ACTIVITY_LOG", "ADMIN_TASKS", "LD_PROGRESS", "CPK_OVERRIDES"]
        for k, v in FILE_MAP.items():
            if k not in preserve_keys:
                if os.path.exists(v):
                    try:
                        os.remove(v)
                    except:
                        pass
        
        # Clear specific uploader session states to show them empty again
        for key in list(st.session_state.keys()):
            if key.startswith("saved_upload_"):
                del st.session_state[key]
                
        for _cp in (".monitoring_sheets_fast_cache.pkl", ".payment_norm_fast_cache.pkl"):
            _fp = os.path.join(DATA_DIR, _cp)
            if os.path.exists(_fp):
                try: os.remove(_fp)
                except Exception: pass
        st.session_state.pop('_pay_prepared_frame_cache_v5', None)
        st.session_state.pop('_dashboard_cache', None)
        st.session_state.pop('_dashboard_page_cache', None)
        try:
            st.cache_data.clear()
            st.cache_resource.clear()
        except Exception:
            pass
        st.sidebar.success("Old Data Removed! You can paste new data now.")
        st.rerun()
        
    with st.sidebar.expander("📂 Upload Raw Files (1-Click Folder Bulk)", expanded=False):
        st.markdown("**⚡ Bulk Upload from Folder**")
        st.caption("Apne folder se saari updated .xlsx files ek saath select karo (Ctrl+A / Ctrl+Click) — app har file ko uske sheet & columns se auto-detect karke sahi slot mein save kar dega!")
        bulk_files = st.file_uploader(
            "Select All Updated Raw Files Together:",
            type=['xlsx'],
            accept_multiple_files=True,
            key="bulk_folder_uploader"
        )
        if bulk_files:
            matched_msgs = []
            unmatched_names = []
            for bf in bulk_files:
                slot = detect_raw_file_slot(bf)
                if slot:
                    saved_now = save_file(bf, slot)
                    tag = "Saved ✅" if saved_now else "Already Up-to-Date ✓"
                    matched_msgs.append(f"**{bf.name}** → `{SLOT_LABELS[slot]}` ({tag})")
                else:
                    unmatched_names.append(bf.name)
            if matched_msgs:
                st.success("\n\n".join(matched_msgs))
            if unmatched_names:
                st.warning(f"Auto-detect nahi hua: {', '.join(unmatched_names)} — neeche Manual Upload se daal do.")

        st.markdown("---")
        _present_slots = [k for k in SLOT_LABELS if os.path.exists(FILE_MAP[k])]
        _core_req = [k for k in ("LEGWISE", "ROUTE_MASTER", "BRANCH_MASTER") if k not in _present_slots]
        if not _core_req:
            st.success(f"✅ Pre-Flight Ready: {len(_present_slots)}/{len(SLOT_LABELS)} files uploaded (Core Ops/Vendor ready).")
        else:
            st.warning(f"⚠️ Core files missing: {', '.join(SLOT_LABELS[k] for k in _core_req)}")
        st.caption("📋 **Current Files Status:**")
        for s_k, s_lbl in SLOT_LABELS.items():
            st.caption(f"• {s_lbl}: `{get_file_time(s_k)}`")

        st.markdown("---")
        if st.checkbox("🔧 Show Manual Individual File Uploaders", value=False, key="show_manual_uploaders"):
            f1 = st.file_uploader("1. Payment Data", type=['xlsx'], key="man_f1")
            if save_file(f1, "PAYMENT"): st.success("Saved!")
            f2 = st.file_uploader("2. Legwise Report", type=['xlsx'], key="man_f2")
            if save_file(f2, "LEGWISE"): st.success("Saved!")
            f3 = st.file_uploader("3A. Scheduled Route Master (National & Zonal)", type=['xlsx'], key="man_f3")
            if save_file(f3, "ROUTE_MASTER"): st.success("Saved!")
            f3b = st.file_uploader("3B. Scheduled Route Master (Regional & Feeder)", type=['xlsx'], key="man_f3b")
            if save_file(f3b, "ROUTE_MASTER_RF"): st.success("Saved!")
            f4 = st.file_uploader("4. RO & Branch List", type=['xlsx'], key="man_f4")
            if save_file(f4, "BRANCH_MASTER"): st.success("Saved!")
            f5 = st.file_uploader("5. MCD Vendor Monitoring", type=['xlsx'], key="man_f5")
            if save_file(f5, "MCD_VENDOR"): st.success("Saved!")
            f6 = st.file_uploader("6. CPK & Util Raw File", type=['xlsx'], key="man_f6")
            if save_file(f6, "CPK_UTIL"): st.success("Saved!")
            f7 = st.file_uploader("7. Route Lookup File", type=['xlsx'], key="man_f7")
            if save_file(f7, "ROUTE_LOOKUP"): st.success("Saved!")
            f8a = st.file_uploader("8A. Vehicle Onboarding Master (National & Zonal)", type=['xlsx'], key="man_f8a")
            if save_file(f8a, "VEHICLE_MASTER_NZ"): st.success("Saved!")
            f8b = st.file_uploader("8B. Vehicle Onboarding Master (Regional & Feeder)", type=['xlsx'], key="man_f8b")
            if save_file(f8b, "VEHICLE_MASTER_RF"): st.success("Saved!")

    with st.sidebar.expander("🛡️ Permanent Backup & 6 PM Mail", expanded=False):
        meta_now = load_data_meta()
        gh_tok, gh_rep = _get_github_sync_config()
        mail_cfg = _get_backup_email_config()
        if meta_now.get("refreshed_at_ist"):
            st.success(f"🛡️ Permanent Data Active · Last Refreshed: **{meta_now['refreshed_at_ist']} IST** (stays until new upload)")
        if gh_tok:
            _sync_txt = f" · Last live sync: `{_LAST_LIVE_SYNC_STATUS['at']}`" if _LAST_LIVE_SYNC_STATUS.get("at") else ""
            st.caption(f"☁️ **Live Cloud Auto-Sync: ON** (`{gh_rep}`){_sync_txt} — Tasks, L&D & Settings auto-save on every edit!")
            sc_a, sc_b = st.columns(2)
            if sc_a.button("☁️ Sync All Now", key="manual_gh_sync_btn", width="stretch"):
                with st.spinner("Syncing full snapshot + tasks to Cloud..."):
                    ok_s, msg_s = push_snapshot_to_github_release()
                if ok_s:
                    st.success(msg_s)
                else:
                    st.error(f"Sync failed: {msg_s}")
            if sc_b.button("♻️ Pull Cloud", key="manual_gh_pull_btn", width="stretch", help="Pull latest Tasks, L&D & Configs from GitHub Cloud"):
                with st.spinner("Restoring latest state from Cloud..."):
                    cnt_l, msg_l = restore_live_state_from_github_now()
                if cnt_l > 0:
                    st.success(msg_l)
                    st.rerun()
                else:
                    st.warning(msg_l)
        else:
            st.warning("⚠️ `GITHUB_TOKEN` missing in Streamlit Secrets — add it for permanent cloud auto-restore.")

        st.markdown("---")
        st.caption(f"📧 **Daily 6:00 PM IST Auto-Mail / Draft** → `{mail_cfg['to_email']}`")
        if mail_cfg.get("smtp_pass"):
            st.caption(f"✅ Email Connected (`{mail_cfg['smtp_user']}` · Auto mode: `{mail_cfg['daily_mode'].upper()}`)")
            em_c1, em_c2 = st.columns(2)
            if em_c1.button("📧 Mail ZIP Now", key="sb_send_mail_now", width="stretch"):
                with st.spinner(f"Mailing backup to {mail_cfg['to_email']}..."):
                    ok_m, msg_m = send_or_draft_backup_email(mode="send")
                (st.success(msg_m) if ok_m else st.error(msg_m))
            if em_c2.button("📝 Draft ZIP Now", key="sb_draft_mail_now", width="stretch"):
                with st.spinner("Saving backup ZIP to Gmail Drafts..."):
                    ok_d, msg_d = send_or_draft_backup_email(mode="draft")
                (st.success(msg_d) if ok_d else st.error(msg_d))
        else:
            st.caption("🔑 1-Time Setup: Streamlit Secrets mein `SMTP_USER` aur `SMTP_APP_PASSWORD` (Google App Password) add karo — daily 6 PM automatically mail/draft aa jayega!")

        st.markdown("---")
        if os.path.exists(FILE_MAP["FINAL_OUTPUT"]) or os.path.exists(FILE_MAP["ADMIN_TASKS"]):
            if st.button("📦 Prepare Local Snapshot (.zip)", key="prep_snap_zip_btn", width="stretch"):
                st.session_state["_snap_zip_bytes"] = build_7day_snapshot_zip_bytes()
            if st.session_state.get("_snap_zip_bytes"):
                st.download_button(
                    "⬇️ Download Backup Snapshot (.zip)",
                    data=st.session_state["_snap_zip_bytes"],
                    file_name=f"Trackon_Backup_Snapshot_{get_ist_now():%d_%b_%Y}.zip",
                    mime="application/zip",
                    width="stretch",
                    key="dl_snap_zip_btn"
                )
        restore_up = st.file_uploader("♻️ 1-Click Restore Snapshot (.zip)", type=['zip'], key="restore_snap_zip_up")
        if restore_up is not None:
            r_dig = hashlib.sha256(restore_up.getbuffer()).hexdigest()
            if st.session_state.get("_last_restored_zip_dig") != r_dig:
                cnt_r = restore_7day_snapshot_zip_bytes(bytes(restore_up.getbuffer()))
                st.session_state["_last_restored_zip_dig"] = r_dig
                push_live_state_to_github_now()
                st.session_state.pop('_dashboard_page_cache', None)
                st.session_state.pop('_pay_prepared_frame_cache_v5', None)
                try:
                    st.cache_data.clear()
                    st.cache_resource.clear()
                except Exception:
                    pass
                st.success(f"✅ Restored {cnt_r} files! Reloading dashboard...")
                st.rerun()

    with st.sidebar.expander("🗺️ Custom Branch → RO Mapping", expanded=False):
        st.caption("Agar kisi Branch (e.g. DELSP, SRTKDH) ka RO sheet mein nahi hai toh yahan map karo — ye permanently save rahega, agli Ro & Branch list mein na bhi ho tab bhi yahi RO uthega!")
        _cb_map = load_custom_branch_ro_map()

        # Auto-detect currently UNMAPPED branches (cached per workbook version — 0ms on module switch!)
        _unmapped_hint = []
        try:
            if os.path.exists(FILE_MAP["FINAL_OUTPUT"]):
                _um_sig = (file_version(FILE_MAP["FINAL_OUTPUT"]), tuple(sorted(_cb_map.keys())))
                _um_cached = st.session_state.get("_cached_unmapped_branches_v1")
                if isinstance(_um_cached, tuple) and _um_cached[0] == _um_sig:
                    _unmapped_hint = _um_cached[1]
                else:
                    _all_s_hint = _load_disk_pkl_cache(
                        os.path.join(DATA_DIR, ".monitoring_sheets_fast_cache.pkl"),
                        ("mon_sheets_v5", file_version(FILE_MAP["FINAL_OUTPUT"]))
                    ) or {}
                    _um_set = set()
                    for _sh_k, _b_col, _r_col in [
                        ('All_Trips_Audit', 'Origin Branch', 'Origin RO'),
                        ('Legwise_Processed_Data', 'CD_FromBranch', 'Origin RO'),
                        ('Vendor_Perf_Raw', 'CD_FromBranch', 'Origin RO'),
                    ]:
                        _df_h = _all_s_hint.get(_sh_k, pd.DataFrame())
                        if not _df_h.empty and _b_col in _df_h.columns and _r_col in _df_h.columns:
                            _um = _df_h[_df_h[_r_col].fillna('').astype(str).str.upper().isin(['UNMAPPED', 'RO NOT MAPPED', ''])][_b_col].dropna().astype(str).str.strip().str.upper().unique().tolist()
                            for _u in _um:
                                if _u and _u not in _cb_map:
                                    _um_set.add(_u)
                    _unmapped_hint = sorted(_um_set)
                    st.session_state["_cached_unmapped_branches_v1"] = (_um_sig, _unmapped_hint)
        except Exception:
            pass
        if _unmapped_hint:
            st.warning(f"Unmapped branches found ({len(_unmapped_hint)}): `{', '.join(sorted(_unmapped_hint)[:12])}`")

        with st.form("custom_branch_ro_form"):
            cb_pick = st.selectbox(
                "Pick Unmapped Branch (or type below):",
                ["-- Type Manually --"] + sorted(_unmapped_hint),
                key="cb_pick_unmapped"
            )
            cb_code_in = st.text_input("Branch Code*", placeholder="e.g. DELSP or SRTKDH").strip().upper()
            cb_ro_in = st.text_input("Map to RO Code*", placeholder="e.g. DELRO or AMDRO").strip().upper()
            cb_zone_in = st.selectbox("Zone (optional):", ["", "NORTH", "WEST", "SOUTH", "EAST", "CENTRAL", "NORTH EAST"])
            cb_name_in = st.text_input("Branch Name (optional):", placeholder="e.g. Delhi SP Hub").strip()
            cb_sub = st.form_submit_button("💾 Save Permanent Mapping", width="stretch", type="primary")
            if cb_sub:
                final_bcode = cb_code_in or (cb_pick if cb_pick != "-- Type Manually --" else "")
                if not final_bcode or not cb_ro_in:
                    st.error("Branch Code aur RO Code dono daalo.")
                else:
                    _cb_map[final_bcode] = {"ro": cb_ro_in, "zone": cb_zone_in, "name": cb_name_in}
                    save_custom_branch_ro_map(_cb_map)
                    st.session_state.pop('_dashboard_page_cache', None)
                    st.session_state.pop('_overall_issues_summary_cache', None)
                    try:
                        st.cache_data.clear()
                        st.cache_resource.clear()
                    except Exception:
                        pass
                    log_user_activity(st.session_state.get('username'), "Branch->RO Map", f"{final_bcode} -> {cb_ro_in} ({cb_zone_in or 'Auto'})")
                    st.success(f"✅ `{final_bcode}` → `{cb_ro_in}` saved permanently!")
                    st.rerun()

        if _cb_map:
            st.caption(f"Saved Overrides ({len(_cb_map)}):")
            for _bk, _bv in sorted(_cb_map.items()):
                _z_tag = f" · {_bv['zone']}" if _bv.get('zone') else ""
                st.caption(f"• `{_bk}` → **{_bv['ro']}**{_z_tag}")
            _del_cb = st.selectbox("Remove an override:", ["-- Select --"] + sorted(_cb_map.keys()), key="cb_del_sel")
            if _del_cb != "-- Select --" and st.button("🗑️ Delete Override", key="cb_del_btn", width="stretch"):
                _cb_map.pop(_del_cb, None)
                save_custom_branch_ro_map(_cb_map)
                st.session_state.pop('_dashboard_page_cache', None)
                try:
                    st.cache_data.clear()
                    st.cache_resource.clear()
                except Exception:
                    pass
                st.success(f"Removed `{_del_cb}`.")
                st.rerun()

    with st.sidebar.expander("💸 Rate Correction Master"):
        st.caption("Fix raw Vendor Rates dynamically before dashboard processes data.")
        with st.form("rate_form"):
            rc_route = st.text_input("Route (e.g. DELAP-PKLH-KLKH)")
            rc_cap = st.number_input("Vehicle Capacity", min_value=0)
            rc_cost = st.number_input("Corrected Trip Cost (₹)", min_value=0.0)
            rc_date = st.date_input("Effective From Date")
            submitted = st.form_submit_button("Save Rate Correction")
            
            if submitted:
                rate_file = FILE_MAP["RATE_CORRECTIONS"]
                rates = []
                if os.path.exists(rate_file):
                    try:
                        with open(rate_file, 'r') as f:
                            rates = json.load(f)
                    except:
                        pass
                rates.append({
                    "route": rc_route.strip(),
                    "capacity": rc_cap,
                    "new_cost": rc_cost,
                    "eff_date": rc_date.strftime('%Y-%m-%d')
                })
                _write_json_fast(rate_file, rates)
                log_user_activity(st.session_state.get('username'), "Rate Correction", f"{rc_route.strip()} | Cap {rc_cap} -> ₹{rc_cost}")
                st.success("✅ Correction Saved! Press Process & Refresh below.")

    st.sidebar.markdown("---")
    if st.sidebar.button("🚀 PROCESS & REFRESH DATA", width="stretch", type="primary"):
        st.session_state.pop('_dashboard_cache', None)
        st.session_state.pop('_dashboard_page_cache', None)
        try:
            st.cache_data.clear()
            st.cache_resource.clear()
        except Exception:
            pass
        for _cp in (".monitoring_sheets_fast_cache.pkl", ".payment_norm_fast_cache.pkl"):
            _fp = os.path.join(DATA_DIR, _cp)
            if os.path.exists(_fp):
                try: os.remove(_fp)
                except Exception: pass
        st.session_state.pop('_pay_prepared_frame_cache_v5', None)
        gc.collect()
        if process_all_data():
            try:
                _keep_sid = _get_qp_str('sid', ''); st.query_params.clear(); (_keep_sid and st.query_params.__setitem__('sid', _keep_sid))
            except Exception:
                pass
            st.session_state["ops_win_hide_sidebar"] = False
            st.session_state["ven_win_hide_sidebar"] = False
            st.session_state['_processing_success'] = True
            st.rerun()
        st.stop()

# ==========================================
# 7. DASHBOARD NAVIGATION & DATA LOADER
# ==========================================
MENU_SHEETS = {
    "🏠 Executive Pulse": ('Legwise_Processed_Data', 'Vendor_Perf_Raw', 'Master_Database', 'CPK_Raw_Data'),
    "📊 Operations Summary": ('Legwise_Route_Summary', 'Legwise_Processed_Data'),
    "🚚 Vendor Performance": ('Vendor_Perf_Summary', 'Vendor_Perf_Raw'),
    "💳 Payment Dashboard": ('Master_Database',),
    "📱 Communication Hub": (
        'Legwise_Route_Summary', 'Legwise_Processed_Data',
        'Vendor_Perf_Summary', 'Vendor_Perf_Raw',
        'Master_Database',
        'CPK_National_Zonal_Master', 'CPK_National_Zonal_UpDown',
        'CPK_Feeder_Regional', 'CPK_Coloader', 'CPK_Raw_Data'
    ),
    "💰 Network Utilization": (
        'CPK_National_Zonal_Master', 'CPK_National_Zonal_UpDown',
        'CPK_Feeder_Regional', 'CPK_Coloader', 'CPK_Raw_Data', 'CPK_Daily_Data'
    ),
    "🧭 Scheduled Route Master": (),
    "🗂️ All Trips & Additional/Manual Audit": ('All_Trips_Audit',),
    "📝 Today's Call Action Plan": (
        'Legwise_Route_Summary', 'Vendor_Perf_Summary',
        'CPK_National_Zonal_Master', 'CPK_Feeder_Regional', 'CPK_Coloader'
    ),
    # Access control only needs distinct vendor names. Read those columns below
    # instead of loading both full raw sheets on every rerun.
    "🎯 My Task & Focus Hub": (),
    "🤖 AI Analyst & Learning Hub": ('Legwise_Processed_Data', 'Vendor_Perf_Raw', 'Master_Database', 'CPK_Raw_Data', 'CPK_Daily_Data'),
    "🔐 User & Access Control": (),
    "🧩 Module Code Manager": ()
}

# Dynamically filter Navigation menu based on user's allowed_modules
user_allowed_mods = st.session_state.get('allowed_modules', [])
is_master_admin = st.session_state.get('username') == 'admin'
menu = [
    m for m in MENU_SHEETS.keys()
    if m in user_allowed_mods and (is_master_admin or m not in ADMIN_ONLY_MODULES)
]

# LOCK Master Admin-only modules explicitly to 'admin' username only
if is_master_admin:
    if "🎯 My Task & Focus Hub" not in menu:
        menu.insert(1 if len(menu) > 0 else 0, "🎯 My Task & Focus Hub")
    if "🤖 AI Analyst & Learning Hub" not in menu:
        menu.insert(2 if len(menu) > 1 else len(menu), "🤖 AI Analyst & Learning Hub")
    if "🔐 User & Access Control" not in menu:
        menu.append("🔐 User & Access Control")
    if "🧩 Module Code Manager" not in menu:
        menu.append("🧩 Module Code Manager")
if not menu:
    menu = ["🚚 Vendor Performance"]

def read_ops_remark_query_params():
    return {key: _get_qp_str(key, '') for key in [
        'ops_raw', 'ops_auth', 'ops_outcome', 'ops_start', 'ops_end',
        'ops_zone', 'ops_ro', 'ops_vendor', 'ops_route', 'ops_leg', 'ops_search'
    ]}

def read_vendor_perf_query_params():
    return {key: _get_qp_str(key, '') for key in [
        'ven_raw', 'ven_auth', 'ven_status', 'ven_start', 'ven_end',
        'ven_zone', 'ven_ro', 'ven_vendor', 'ven_route', 'ven_leg', 'ven_search', 'ven_lh'
    ]}

ops_remark_query = read_ops_remark_query_params()
ops_remark_raw_view = ops_remark_query.get('ops_raw') == '1'
ven_perf_query = read_vendor_perf_query_params()
ven_perf_raw_view = ven_perf_query.get('ven_raw') == '1'

if ops_remark_raw_view and "_ops_win_nav_init" not in st.session_state:
    st.session_state["_ops_win_nav_init"] = True
    if "📊 Operations Summary" in menu:
        st.session_state["main_nav_radio"] = "📊 Operations Summary"
elif ven_perf_raw_view and "_ven_win_nav_init" not in st.session_state:
    st.session_state["_ven_win_nav_init"] = True
    if "🚚 Vendor Performance" in menu:
        st.session_state["main_nav_radio"] = "🚚 Vendor Performance"

choice = st.sidebar.radio("Navigation:", menu, key="main_nav_radio")

if st.session_state.get('all_vendors', True):
    with st.sidebar.expander("🎛️ Dynamic SLA Thresholds", expanded=False):
        st.caption("Live sliders — instantly updates Executive Pulse, Ops, Utilization & VIP Report.")
        st.slider("Underutilized Route Cutoff (%)", 30, 85, int(st.session_state.get("cfg_util_red_pct", 60)), 5, key="cfg_util_red_pct")
        st.slider("Chronic Repeat Offender (Days)", 2, 10, int(st.session_state.get("cfg_chronic_days", 3)), 1, key="cfg_chronic_days")
        st.slider("Late Dep Escalation Cutoff (%)", 10, 60, int(st.session_state.get("cfg_late_dep_esc_pct", 25)), 5, key="cfg_late_dep_esc_pct")
        st.slider("High CPK Alert (₹/kg)", 2.0, 15.0, float(st.session_state.get("cfg_high_cpk", 5.0)), 0.5, key="cfg_high_cpk")

if ops_remark_raw_view and choice != "📊 Operations Summary":
    try:
        _keep_sid = _get_qp_str('sid', ''); st.query_params.clear(); (_keep_sid and st.query_params.__setitem__('sid', _keep_sid))
    except Exception:
        pass
    st.session_state.pop("_ops_win_nav_init", None)
    st.session_state["ops_win_hide_sidebar"] = False
    ops_remark_raw_view = False
    st.rerun()

if ven_perf_raw_view and choice != "🚚 Vendor Performance":
    try:
        _keep_sid = _get_qp_str('sid', ''); st.query_params.clear(); (_keep_sid and st.query_params.__setitem__('sid', _keep_sid))
    except Exception:
        pass
    st.session_state.pop("_ven_win_nav_init", None)
    st.session_state["ven_win_hide_sidebar"] = False
    ven_perf_raw_view = False
    st.rerun()

if ops_remark_raw_view:
    if st.session_state.get('role') != 'Admin' and "📊 Operations Summary" not in st.session_state.get('allowed_modules', []):
        st.error('Your account does not have access to Operations Summary details.')
        st.stop()
    choice = "📊 Operations Summary"
elif ven_perf_raw_view:
    if st.session_state.get('role') != 'Admin' and "🚚 Vendor Performance" not in st.session_state.get('allowed_modules', []):
        st.error('Your account does not have access to Vendor Performance details.')
        st.stop()
    choice = "🚚 Vendor Performance"

def get_overall_issue_ro_zone_lookup(data=None):
    """Build RO-to-zone labels from the uploaded branch master and processed data."""
    lookup = {}
    for key in ['Master_Database', 'Legwise_Processed_Data', 'CPK_Raw_Data']:
        frame = (data or {}).get(key, pd.DataFrame())
        ro_col = get_col(frame, ['RO Name', 'Origin RO', 'VendorRO', 'RO_Clean', 'RO'])
        zone_col = get_col(frame, ['Zone'])
        if ro_col and zone_col:
            pairs = zip(_clean_ro_series(frame[ro_col]), frame[zone_col].fillna('').astype(str).str.strip().str.upper())
            for ro, zone in pairs:
                if ro and zone and zone not in ('NAN', 'NONE', 'UNKNOWN ZONE'):
                    lookup.setdefault(ro, zone)

    branch_path = FILE_MAP.get('BRANCH_MASTER')
    if branch_path and os.path.exists(branch_path):
        try:
            with pd.ExcelFile(branch_path, engine='openpyxl') as workbook:
                for sheet in workbook.sheet_names:
                    frame = workbook.parse(sheet)
                    ro_col = get_col(frame, ['RPTRO', 'RPTROCode', 'RO Name', 'RO Code', 'RO', 'Regional Office'])
                    zone_col = get_col(frame, ['Zone', 'Zone Name', 'Region'])
                    if not ro_col or not zone_col:
                        continue
                    for ro_value, zone_value in zip(frame[ro_col], frame[zone_col]):
                        ro = _clean_ro_series(pd.Series([ro_value])).iloc[0]
                        zone = str(zone_value).strip().upper() if pd.notna(zone_value) else ''
                        if ro and zone and zone not in ('NAN', 'NONE', 'UNKNOWN ZONE'):
                            lookup[ro] = zone
                    break
        except Exception as exc:
            logging.warning(f"Overall Issues branch-zone lookup warning: {exc}")
    return lookup

def normalize_overall_payment_raw(raw, data=None):
    """Keep all payment source fields needed for accurate buckets, Pending With, and Days Pending."""
    if raw is None or raw.empty:
        return pd.DataFrame(columns=[
            'Invoice Id', 'Bill No.', 'Invoice Date', 'Start Date', 'End Date', 'Invoice Month', 'Month Audit',
            'Base Date', 'RO Name', 'Zone', 'Vendor Name',
            'Category', 'Base Amount', 'Amount', 'Status', 'Pending With', 'Bill Uploader', 'Hold Name', 'Hold Time'
        ])
    source = raw.copy()
    source.columns = source.columns.astype(str).str.strip()
    aliases = {
        'Invoice Id': ['Invoice Id', 'InvoiceID', 'Invoice Id No', 'Invoice No'],
        'Bill No.': ['Bill No.', 'Bill No', 'BillNo', 'Bill Number', 'BillNumber'],
        'Invoice Date': ['Invoice Date', 'InvoiceDate'],
        'Start Date': ['start date', 'Start Date', 'StartDate', 'start_date'],
        'End Date': ['end date', 'End Date', 'EndDate', 'end_date'],
        'Submitted At': ['Submitted At', 'SubmittedAt'],
        'RO Name': ['RO Name', 'ro_selection', 'ROSelection', 'RO'],
        'Vendor Name': ['Vendor Name', 'VendorName'],
        'Category': ['Category', 'Bill Category'],
        'Base Amount': ['Base Amount', 'BaseAmount', 'Base_Amount'],
        'Amount': ['Amount', 'Net Payable', 'net_payable'],
        'Status': ['Status', 'Invoice Status'],
        'Pending With': ['Pending With', 'PendingWith'],
        'Bill Uploader': ['Name', 'Bill Uploader', 'Uploader Name', 'UploaderName'],
        'Finance Name': ['Finance Name', 'FinanceName'],
        'Last Approved At': ['Last Approved At', 'LastApprovedAt'],
        'Finance Revert Remarks 1': ['Finance Revert Remarks 1', 'FinanceRevertRemarks1'],
        'Approver Revert Remarks': ['Approver Revert Remarks', 'ApproverRevertRemarks'],
        'Hold Name': ['hold.name', 'Hold Name', 'HoldName'],
        'Hold Key': ['hold-key', 'Hold Key', 'HoldKey'],
        'Hold Time': ['hold.time', 'Hold Time', 'HoldTime'],
        'Rev Action 1': ['approver_1_reverted_action'],
        'Rev Action 2': ['approver_2_reverted_action'],
        'Rev Action 3': ['approver_3_reverted_action'],
        'Rev Action 4': ['approver_4_reverted_action'],
        'Rev Action 5': ['approver_5_reverted_action'],
        'Partial Payment': ['Partial Payment', 'PartialPayment'],
        'Balance Payable Amount': ['Balance Payable Amount', 'BalancePayableAmount'],
        'Branch': ['branch_name', 'Branch Name', 'Branch'],
        'State': ['state_name', 'State Name', 'State']
    }
    normalized = pd.DataFrame(index=source.index)
    for target, candidates in aliases.items():
        col = get_col(source, candidates)
        if col:
            normalized[target] = source[col]
    for col in ['Invoice Date', 'Start Date', 'End Date', 'Submitted At', 'Last Approved At', 'Hold Time',
                'Rev Action 1', 'Rev Action 2', 'Rev Action 3', 'Rev Action 4', 'Rev Action 5']:
        if col in normalized.columns:
            normalized[col] = _parse_mixed_date_series(normalized[col])
    normalized['Invoice Month'], normalized['Month Audit'] = resolve_invoice_month_from_period(
        normalized.get('Start Date', pd.Series(pd.NaT, index=normalized.index)),
        normalized.get('End Date', pd.Series(pd.NaT, index=normalized.index)),
        normalized.get('Invoice Date', pd.Series(pd.NaT, index=normalized.index)),
        normalized.get('Submitted At', pd.Series(pd.NaT, index=normalized.index)),
    )
    invoice_date = normalized.get('Invoice Date', pd.Series(pd.NaT, index=normalized.index))
    submitted_date = normalized.get('Submitted At', pd.Series(pd.NaT, index=normalized.index))
    approved_date = normalized.get('Last Approved At', pd.Series(pd.NaT, index=normalized.index))
    normalized['Base Date'] = approved_date.combine_first(submitted_date).combine_first(invoice_date).fillna(pd.Timestamp(get_ist_now().date()))
    for col in ['Bill No.', 'RO Name', 'Vendor Name', 'Category', 'Status', 'Pending With', 'Bill Uploader', 'Hold Name', 'Finance Name']:
        if col not in normalized.columns:
            normalized[col] = ''
    normalized['RO Name'] = _clean_ro_series(normalized['RO Name'])
    normalized['Bill No.'] = normalized['Bill No.'].fillna('').astype(str).str.strip().replace({'nan': '', 'None': '', 'NAN': '', 'NONE': ''})
    normalized['Status'] = normalized['Status'].fillna('').astype(str).str.strip().str.upper().str.replace(' ', '_', regex=False)
    _v_src = normalized['Vendor Name'].fillna('').astype(str)
    _v_map = {v: normalize_vendor_name(v) for v in _v_src.unique()}
    normalized['Vendor Name'] = _v_src.map(_v_map)
    if 'Base Amount' in normalized.columns:
        normalized['Base Amount'] = pd.to_numeric(normalized['Base Amount'], errors='coerce').fillna(0.0)
    else:
        normalized['Base Amount'] = 0.0
    if 'Amount' in normalized.columns:
        normalized['Amount'] = pd.to_numeric(normalized['Amount'], errors='coerce').fillna(0.0)
    normalized['Category'] = normalized['Category'].fillna('').astype(str).str.strip()
    ro_zone = get_overall_issue_ro_zone_lookup(data)
    normalized['Zone'] = normalized['RO Name'].map(ro_zone).fillna('UNKNOWN ZONE')
    return normalized.reset_index(drop=True)


def prepare_payment_dashboard_frame(raw_frame):
    """Keep all categories, exclude CANCELLED/DECLINED/FAILED, and compute exact buckets, Pending With, and Days Pending."""
    if not isinstance(raw_frame, pd.DataFrame) or raw_frame.empty:
        return pd.DataFrame()
    _pay_p = FILE_MAP.get('PAYMENT', '')
    _pay_sig = file_version(_pay_p) if _pay_p and os.path.exists(_pay_p) else None
    _vcm_p = FILE_MAP.get('VENDOR_CATEGORY_MAP', '')
    _vcm_sig = os.stat(_vcm_p).st_mtime_ns if _vcm_p and os.path.exists(_vcm_p) else 0
    _uvcm_p = FILE_MAP.get('USER_VENDOR_CATEGORY_MAP', '')
    _uvcm_sig = os.stat(_uvcm_p).st_mtime_ns if _uvcm_p and os.path.exists(_uvcm_p) else 0
    _cache_key = (id(raw_frame), len(raw_frame), _pay_sig, st.session_state.get('username', ''), _vcm_sig, _uvcm_sig)
    _hit = st.session_state.get('_pay_prepared_frame_cache_v5')
    if isinstance(_hit, tuple) and _hit[0] == _cache_key:
        return _hit[1]
    frame = raw_frame.copy()

    status = frame.get('Status', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip().str.upper().str.replace(' ', '_', regex=False)

    # Exclude CANCELLED, DECLINED, FAILED completely from all calculations
    drop_mask = status.str.contains(r'CANCEL|DECLIN|FAIL', regex=True, na=False)
    frame = frame[~drop_mask].copy()
    if frame.empty:
        return frame

    status = frame.get('Status', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip().str.upper().str.replace(' ', '_', regex=False)
    pending_with_raw = frame.get('Pending With', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip()
    pending_with_up = pending_with_raw.str.upper()
    hold_name = frame.get('Hold Name', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip()
    uploader = frame.get('Bill Uploader', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip()
    fin_name = frame.get('Finance Name', pd.Series('', index=frame.index)).fillna('').astype(str).str.strip()

    is_paid = status.isin(['PAID', 'PROCESSED'])
    is_payment_pending = status.str.contains('PAYMENT', na=False) | pending_with_up.str.contains('PAYMENT', na=False)
    is_finance_hold = status.str.contains('HOLD', na=False) | (hold_name.ne('') & ~is_paid & ~is_payment_pending)
    is_finance_pending = (status.str.contains('FINANCE', na=False) | pending_with_up.str.contains(r'FINANCE|LEVEL\s*3', regex=True, na=False)) & ~is_finance_hold & ~is_paid & ~is_payment_pending
    is_draft = status.str.contains('DRAFT', na=False) & ~is_finance_hold & ~is_finance_pending & ~is_paid & ~is_payment_pending
    is_cost_control = (status.str.contains('PENDING', na=False) | pending_with_up.str.contains(r'COST\s*CONTROL|OPSACCTS|ACC', regex=True, na=False)) & ~is_finance_hold & ~is_finance_pending & ~is_paid & ~is_payment_pending & ~is_draft

    frame['Payment Group'] = np.select(
        [is_paid | is_payment_pending, is_draft, is_cost_control, is_finance_pending, is_finance_hold],
        ['Payment Pending / Paid', 'Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold'],
        default='Cost Control Pending'
    )
    frame['Department Bucket'] = frame['Payment Group'].map({
        'Payment Pending / Paid': '1. PAYMENT PENDING / PAID',
        'Draft': '2. DRAFT',
        'Cost Control Pending': '3. COST CONTROL PENDING',
        'Finance Pending': '4. FINANCE PENDING',
        'Finance Hold': '5. FINANCE HOLD'
    })

    # Exact Pending With logic:
    # 1. Draft -> Uploader (Name)
    # 2. Finance Hold -> hold.name (fallback Pending With / Finance Name)
    # 3. Paid -> Paid
    # 4. Others -> Pending With (fallback Finance Name / Uploader)
    fallback_pw = pending_with_raw.where(pending_with_raw.ne(''), fin_name.where(fin_name.ne(''), uploader))
    hold_pw = hold_name.where(hold_name.ne(''), fallback_pw)
    draft_pw = uploader.where(uploader.ne(''), fallback_pw)
    frame['Pending With'] = np.select(
        [is_paid, frame['Payment Group'].eq('Finance Hold'), frame['Payment Group'].eq('Draft')],
        ['Paid', hold_pw, draft_pw],
        default=fallback_pw
    )

    # Exact Days Pending calculation:
    # - Finance Hold: Today - hold.time
    # - Draft: Today - latest approver_*_reverted_action
    # - Paid: 0
    # - Others: Today - Last Approved At (fallback Submitted At -> Invoice Date)
    today_ts = pd.Timestamp(get_ist_now().date())
    inv_dt = pd.to_datetime(frame.get('Invoice Date', pd.Series(pd.NaT, index=frame.index)), dayfirst=True, errors='coerce')
    sub_dt = pd.to_datetime(frame.get('Submitted At', pd.Series(pd.NaT, index=frame.index)), dayfirst=True, errors='coerce')
    app_dt = pd.to_datetime(frame.get('Last Approved At', pd.Series(pd.NaT, index=frame.index)), dayfirst=True, errors='coerce')
    hold_dt = pd.to_datetime(frame.get('Hold Time', pd.Series(pd.NaT, index=frame.index)), dayfirst=True, errors='coerce')

    rev_cols = [c for c in ['Rev Action 1', 'Rev Action 2', 'Rev Action 3', 'Rev Action 4', 'Rev Action 5'] if c in frame.columns]
    if rev_cols:
        rev_df = pd.DataFrame({c: pd.to_datetime(frame[c], dayfirst=True, errors='coerce') for c in rev_cols}, index=frame.index)
        latest_rev_dt = rev_df.max(axis=1)
    else:
        latest_rev_dt = pd.Series(pd.NaT, index=frame.index)

    general_dt = app_dt.combine_first(sub_dt).combine_first(inv_dt)
    eff_pending_dt = general_dt.copy()
    hold_mask = frame['Payment Group'].eq('Finance Hold')
    draft_mask = frame['Payment Group'].eq('Draft')
    eff_pending_dt.loc[hold_mask] = hold_dt.loc[hold_mask].combine_first(general_dt.loc[hold_mask])
    eff_pending_dt.loc[draft_mask] = latest_rev_dt.loc[draft_mask].combine_first(general_dt.loc[draft_mask])

    days_series = (today_ts - eff_pending_dt.dt.normalize()).dt.days
    days_series = days_series.where(~is_paid, 0).fillna(0).clip(lower=0).astype(int)
    frame['Days Pending'] = days_series
    frame['Pending Since'] = eff_pending_dt.dt.strftime('%d-%b-%Y').fillna('')
    frame.loc[is_paid, 'Pending Since'] = 'Paid'

    # Apply Vendor Category Mapping (Admin Permanent + Logged-in User Personal)
    admin_cat_map = load_vendor_category_mapping()
    curr_user_id = st.session_state.get('username', '')
    user_cat_map = load_user_vendor_category_mapping(curr_user_id) if curr_user_id else {}
    cat_to_group = {}
    for grp_name, cat_list in user_cat_map.items():
        for c_item in (cat_list or []):
            cat_to_group[str(c_item).strip().lower()] = f"{grp_name} (My Mapping)"
    for grp_name, cat_list in admin_cat_map.items():
        for c_item in (cat_list or []):
            cat_to_group[str(c_item).strip().lower()] = grp_name
    frame['Vendor Mapping Category'] = (
        frame.get('Category', pd.Series('', index=frame.index))
        .fillna('').astype(str).str.strip().str.lower()
        .map(cat_to_group).fillna('Unmapped')
    )
    if 'Bill No.' not in frame.columns:
        frame['Bill No.'] = ''
    if 'Base Amount' not in frame.columns:
        frame['Base Amount'] = 0.0
    else:
        frame['Base Amount'] = pd.to_numeric(frame['Base Amount'], errors='coerce').fillna(0.0)
    if 'Invoice Month' not in frame.columns or frame['Invoice Month'].fillna('').astype(str).eq('').all():
        frame['Invoice Month'], frame['Month Audit'] = resolve_invoice_month_from_period(
            frame.get('Start Date', pd.Series(pd.NaT, index=frame.index)),
            frame.get('End Date', pd.Series(pd.NaT, index=frame.index)),
            frame.get('Invoice Date', pd.Series(pd.NaT, index=frame.index)),
            frame.get('Submitted At', pd.Series(pd.NaT, index=frame.index)),
        )
    if 'Month Audit' not in frame.columns:
        frame['Month Audit'] = 'OK'
    _res_pay = frame.reset_index(drop=True)
    st.session_state['_pay_prepared_frame_cache_v5'] = (_cache_key, _res_pay)
    return _res_pay


def build_daily_overall_issues_pack(ops_df, ven_df, pay_df, cpk_df, group_by_mode="Branch-wise"):
    """
    Decision-first Escalation & Overall Issues Engine.
    Short, punchy half-sentence English remarks + worst-first sorting across
    Zone, RO, Pure Branch, Branch+Route, Vendor+Leg, Payments, and Utilization.
    """
    pack = {
        "top_actions": pd.DataFrame(),
        "zone_summary": pd.DataFrame(),
        "ro_summary": pd.DataFrame(),
        "branch_repeat": pd.DataFrame(),
        "branch_route_repeat": pd.DataFrame(),
        "vendor_leg_repeat": pd.DataFrame(),
        "vendor_rollup": pd.DataFrame(),
        "payment_summary": pd.DataFrame(),
        "utilization_summary": pd.DataFrame(),
        "ops_raw_exc": pd.DataFrame(),
        "ven_raw_exc": pd.DataFrame(),
        "pay_raw_exc": pd.DataFrame(),
    }
    priority_rows = []

    # --- 1. OPERATIONS: PURE BRANCH, BRANCH+ROUTE, RO, AND ZONE ---
    if isinstance(ops_df, pd.DataFrame) and not ops_df.empty:
        o = ops_df.copy()
        if '_OpsRemarkOutcome' not in o.columns:
            o['_OpsRemarkOutcome'] = ops_remark_outcome_series(o)
        o['_dt'] = pd.to_datetime(o.get('MCD_StartDate', pd.Series('', index=o.index)), dayfirst=True, errors='coerce').dt.date
        o['_ro'] = _clean_ro_series(o.get('Origin RO', pd.Series('', index=o.index)))
        o['_zone'] = o.get('Zone', pd.Series('UNKNOWN ZONE', index=o.index)).fillna('UNKNOWN ZONE').astype(str).str.strip().str.upper()
        o['_brn'] = o.get('CD_FromBranch', pd.Series('', index=o.index)).fillna('').astype(str).str.strip().str.upper()
        o.loc[o['_brn'].eq(''), '_brn'] = o['_ro']
        o['_route'] = o.get('Route Path', pd.Series('', index=o.index)).fillna('').astype(str).str.strip()

        out_s = o['_OpsRemarkOutcome'].fillna('Other').astype(str)
        o['_oo'] = out_s.eq('Ontime Dep, Ontime Arr').astype(int)
        o['_ol'] = out_s.eq('Ontime Dep, Late Arr').astype(int)
        o['_ll'] = out_s.eq('Late Dep, Late Arr').astype(int)
        o['_lo'] = out_s.eq('Late Dep, Ontime Arr').astype(int)
        o['_ld'] = out_s.str.contains('Late Dep|No Departure', case=False, regex=True, na=False).astype(int)
        o['_la'] = out_s.str.contains('Late Arr', case=False, regex=True, na=False).astype(int)

        def _agg_ops_level(frame, g_cols, ren_map, level_kind):
            rows = []
            for keys, grp in frame.groupby(g_cols, dropna=False):
                if not isinstance(keys, tuple):
                    keys = (keys,)
                tot = len(grp)
                oo, ol, ll, lo = int(grp['_oo'].sum()), int(grp['_ol'].sum()), int(grp['_ll'].sum()), int(grp['_lo'].sum())
                ld = int(grp['_ld'].sum())
                if level_kind in ("branch_repeat", "branch_route") and ld == 0 and ll == 0:
                    continue
                ld_dates = grp.loc[grp['_ld'] == 1, '_dt'].dropna().tolist()
                rep_days = len(set(ld_dates))
                streak = _max_consecutive_days(ld_dates)
                ld_pct = (ld / tot * 100.0) if tot else 0.0
                _sla_t = get_sla_thresholds()
                _chr_d = _sla_t["chronic_days"]
                if rep_days >= _chr_d or streak >= _chr_d or (ld >= 5 and ld_pct >= _sla_t["late_dep_esc_pct"]):
                    status = "🔴 Chronic Repeat"
                elif rep_days >= 2 or ld >= 2:
                    status = "🟡 Watchlist"
                else:
                    status = "🟢 Controlled"

                rd = {ren_map[k]: v for k, v in zip(g_cols, keys)}
                if level_kind == "branch_repeat":
                    remark_en = f"{rd['Origin Branch']}: {ld}/{tot} late dep ({ld_pct:.1f}%), {rep_days}d repeat"
                elif level_kind == "branch_route":
                    remark_en = f"{rd['Origin Branch']} → {rd['Route Path']}: {ld}/{tot} late ({ld_pct:.1f}%), {streak}d streak"
                elif level_kind == "ro":
                    bad_brn = grp.loc[grp['_ld'] == 1, '_brn'].value_counts().head(1)
                    b_tag = f" · Worst: {bad_brn.index[0]} ({int(bad_brn.iloc[0])})" if not bad_brn.empty else ""
                    remark_en = f"{rd['RO Name']}: {ld}/{tot} late dep ({ld_pct:.1f}%){b_tag}" if ld > 0 else f"{rd['RO Name']}: 0 late dep ({oo}/{tot} on-time)"
                else:
                    bad_ro = grp.loc[grp['_ld'] == 1, '_ro'].value_counts().head(1)
                    r_tag = f" · Worst: {bad_ro.index[0]} ({int(bad_ro.iloc[0])})" if not bad_ro.empty else ""
                    remark_en = f"{rd['Zone']}: {ld}/{tot} late dep ({ld_pct:.1f}%){r_tag}" if ld > 0 else f"{rd['Zone']}: 0 late dep ({tot} trips)"

                rd.update({
                    'Total Trips': tot,
                    'Ontime Dep, Ontime Arr': format_pct_cnt(oo, tot),
                    'Late Dep, Late Arr': format_pct_cnt(ll, tot),
                    'Ontime Dep, Late Arr': format_pct_cnt(ol, tot),
                    'Late Dep, Ontime Arr': format_pct_cnt(lo, tot),
                    'Repeat Days': rep_days,
                    'Max Streak': f"{streak}d",
                    'Status': status,
                    'Escalation Remark': remark_en,
                    '_s1': rep_days, '_s2': ld, '_s3': ld_pct
                })
                rows.append(rd)
            df_out = pd.DataFrame(rows)
            if not df_out.empty:
                df_out = df_out.sort_values(by=['_s1', '_s2', '_s3', 'Total Trips'], ascending=[False, False, False, False]).drop(columns=['_s1', '_s2', '_s3']).reset_index(drop=True)
            return df_out

        pack["branch_repeat"] = _agg_ops_level(o, ['_brn', '_ro', '_zone'], {'_brn': 'Origin Branch', '_ro': 'RO Name', '_zone': 'Zone'}, "branch_repeat")
        pack["branch_route_repeat"] = _agg_ops_level(o, ['_brn', '_ro', '_zone', '_route'], {'_brn': 'Origin Branch', '_ro': 'RO Name', '_zone': 'Zone', '_route': 'Route Path'}, "branch_route")
        pack["ro_summary"] = _agg_ops_level(o, ['_zone', '_ro'], {'_zone': 'Zone', '_ro': 'RO Name'}, "ro")
        pack["zone_summary"] = _agg_ops_level(o, ['_zone'], {'_zone': 'Zone'}, "zone")
        pack["ops_raw_exc"] = o[(o['_ld'] == 1) | (o['_la'] == 1)].drop(columns=['_dt', '_ro', '_zone', '_brn', '_route', '_oo', '_ol', '_ll', '_lo', '_ld', '_la'], errors='ignore').copy()

        for _, r in pack["branch_repeat"].head(6).iterrows():
            priority_rows.append({
                "Priority": "P1 - Ops",
                "Module": "Operations",
                "Entity": f"{r['Origin Branch']} ({r['RO Name']})",
                "Repeat Days": int(r['Repeat Days']),
                "Impact": r['Late Dep, Late Arr'],
                "Status": r['Status'],
                "Escalation Remark": r['Escalation Remark']
            })

    # --- 2. VENDOR REPEAT DELAY TRACKER (WITH LEGWISE & LEGS) ---
    if isinstance(ven_df, pd.DataFrame) and not ven_df.empty:
        v = ven_df.copy()
        st_col = 'Remark with 15 min waiver'
        v_st = v.get(st_col, pd.Series('', index=v.index)).fillna('').astype(str).str.strip()
        v['_dt'] = pd.to_datetime(v.get('Date', pd.Series('', index=v.index)), dayfirst=True, errors='coerce').dt.date
        v['_ot'] = v_st.eq('Ontime Arrival').astype(int)
        v['_lt'] = v_st.eq('Late Arrival').astype(int)
        v['_it'] = v_st.eq('In-Transit').astype(int)
        v['_delay_hrs'] = v.get('Delay Hours', pd.Series('', index=v.index)).apply(_delay_str_to_hrs)

        vl_cols = [c for c in ['VendorName', 'Origin RO', 'Route Path', 'Legwise', 'Legs'] if c in v.columns]
        vl_rows = []
        if vl_cols:
            for keys, grp in v.groupby(vl_cols, dropna=False):
                lt = int(grp['_lt'].sum())
                if lt == 0:
                    continue
                if not isinstance(keys, tuple):
                    keys = (keys,)
                tot = len(grp)
                ot, it = int(grp['_ot'].sum()), int(grp['_it'].sum())
                lt_grp = grp[grp['_lt'] == 1]
                lt_dates = lt_grp['_dt'].dropna().tolist()
                lt_days = len(set(lt_dates))
                streak = _max_consecutive_days(lt_dates)
                avg_d = float(lt_grp['_delay_hrs'].dropna().clip(lower=0).mean()) if lt_grp['_delay_hrs'].notna().any() else 0.0
                lt_pct = (lt / tot * 100.0) if tot else 0.0
                _chr_d = get_sla_thresholds()["chronic_days"]
                tag = "🔴 Chronic Repeat" if (lt_days >= _chr_d or streak >= _chr_d or lt >= 4) else ("🟡 Watchlist" if (lt_days >= 2 or lt >= 2) else "🟢 Isolated")
                rd = dict(zip(vl_cols, keys))
                v_lbl = str(rd.pop('VendorName', 'Unknown')).strip()
                lg_lbl = str(rd.get('Legwise', '')).strip()
                lgs_lbl = str(rd.get('Legs', '')).strip()
                avg_str = format_hrs_safe(avg_d) if avg_d > 0 else '0:00'
                rem_en = f"{v_lbl} · {lg_lbl} ({lgs_lbl}): {lt}/{tot} late, avg {avg_str}h"
                row_out = {'Vendor': v_lbl}
                row_out.update(rd)
                row_out.update({
                    'Total Trips': tot,
                    'Ontime Arrival': format_pct_cnt(ot, tot),
                    'Late Arrival': format_pct_cnt(lt, tot),
                    'In-Transit': format_pct_cnt(it, tot),
                    'Late Days': lt_days,
                    'Max Streak': f"{streak}d",
                    'Avg Delay (Hrs)': avg_str,
                    'Status': tag,
                    'Escalation Remark': rem_en,
                    '_s1': lt_days, '_s2': lt, '_s3': lt_pct
                })
                vl_rows.append(row_out)
        df_vl = pd.DataFrame(vl_rows)
        if not df_vl.empty:
            if 'Legwise' in df_vl.columns and 'Route Path' in df_vl.columns:
                df_vl['_leg_n'] = extract_leg_num_val(df_vl['Legwise'])
                _vl_gk = [c for c in ['Vendor', 'Route Path'] if c in df_vl.columns]
                df_vl['_grp_s1'] = df_vl.groupby(_vl_gk)['_s1'].transform('max')
                df_vl['_grp_s2'] = df_vl.groupby(_vl_gk)['_s2'].transform('sum')
                df_vl = df_vl.sort_values(
                    by=['_grp_s1', '_grp_s2'] + _vl_gk + ['_leg_n'],
                    ascending=[False, False] + [True] * len(_vl_gk) + [True],
                    kind='mergesort'
                ).drop(columns=['_s1', '_s2', '_s3', '_leg_n', '_grp_s1', '_grp_s2'], errors='ignore').reset_index(drop=True)
            else:
                df_vl = df_vl.sort_values(by=['_s1', '_s2', '_s3', 'Total Trips'], ascending=[False, False, False, False], kind='mergesort').drop(columns=['_s1', '_s2', '_s3']).reset_index(drop=True)
        pack["vendor_leg_repeat"] = df_vl

        vr_rows = []
        for v_name, grp in v.groupby('VendorName', dropna=False):
            tot = len(grp)
            ot, lt, it = int(grp['_ot'].sum()), int(grp['_lt'].sum()), int(grp['_it'].sum())
            lt_grp = grp[grp['_lt'] == 1]
            lt_dates = lt_grp['_dt'].dropna().tolist()
            lt_days = len(set(lt_dates))
            streak = _max_consecutive_days(lt_dates)
            avg_d = float(lt_grp['_delay_hrs'].dropna().clip(lower=0).mean()) if not lt_grp.empty and lt_grp['_delay_hrs'].notna().any() else 0.0
            ot_pct = (ot / tot * 100.0) if tot else 0.0
            lt_pct = (lt / tot * 100.0) if tot else 0.0
            tag = "🔴 Action Needed" if (lt_days >= 3 or ot_pct < 70) else ("🟡 Watch" if (lt_days >= 2 or ot_pct < 85) else "🟢 Strong")
            worst_leg = "—"
            if not lt_grp.empty and {'Route Path', 'Legwise', 'Legs'}.issubset(lt_grp.columns):
                wl_s = (lt_grp['Route Path'].astype(str) + " | " + lt_grp['Legwise'].astype(str) + " (" + lt_grp['Legs'].astype(str) + ")").value_counts()
                if not wl_s.empty:
                    worst_leg = f"{wl_s.index[0]} ({int(wl_s.iloc[0])})"
            avg_str = format_hrs_safe(avg_d) if avg_d > 0 else '0:00'
            rem_v = f"{v_name}: {lt}/{tot} late ({lt_pct:.1f}%), avg {avg_str}h" if lt > 0 else f"{v_name}: 0 late arrivals ({tot} trips)"
            vr_rows.append({
                'Vendor': str(v_name).strip() or 'Unknown',
                'ROs': int(grp['Origin RO'].nunique()) if 'Origin RO' in grp.columns else 0,
                'Total Trips': tot,
                'Ontime Arrival': format_pct_cnt(ot, tot),
                'Late Arrival': format_pct_cnt(lt, tot),
                'In-Transit': format_pct_cnt(it, tot),
                'Late Days': lt_days,
                'Max Streak': f"{streak}d",
                'Avg Delay (Hrs)': avg_str,
                'Worst Route & Leg': worst_leg,
                'Status': tag,
                'Escalation Remark': rem_v,
                '_s1': lt, '_s2': lt_days
            })
        df_vr = pd.DataFrame(vr_rows)
        if not df_vr.empty:
            df_vr = df_vr.sort_values(by=['_s1', '_s2', 'Total Trips'], ascending=[False, False, False]).drop(columns=['_s1', '_s2']).reset_index(drop=True)
        pack["vendor_rollup"] = df_vr
        pack["ven_raw_exc"] = v[v['_lt'] == 1].drop(columns=['_dt', '_ot', '_lt', '_it', '_delay_hrs'], errors='ignore').copy()

        for _, r in pack["vendor_leg_repeat"].head(6).iterrows():
            priority_rows.append({
                "Priority": "P1 - Vendor",
                "Module": "Vendor Delays",
                "Entity": f"{r['Vendor']} · {r.get('Legwise','')}",
                "Repeat Days": int(r['Late Days']),
                "Impact": f"{r['Late Arrival']} · {r['Avg Delay (Hrs)']}h",
                "Status": r['Status'],
                "Escalation Remark": r['Escalation Remark']
            })

    # --- 3. PAYMENT STUCK BILLS AUDIT ---
    if isinstance(pay_df, pd.DataFrame) and not pay_df.empty:
        p = pay_df.copy()
        if 'Payment Group' not in p.columns:
            p = prepare_payment_dashboard_frame(p)
        if not p.empty:
            p['_ro'] = _clean_ro_series(p.get('RO Name', pd.Series('', index=p.index)))
            p['_zone'] = p.get('Zone', pd.Series('UNKNOWN ZONE', index=p.index)).fillna('UNKNOWN ZONE').astype(str).str.strip().str.upper()
            p['_amt'] = pd.to_numeric(p.get('Amount', 0), errors='coerce').fillna(0.0)
            p['_days'] = pd.to_numeric(p.get('Days Pending', 0), errors='coerce').fillna(0)
            p_grp_col = '_zone' if group_by_mode == "Zone-wise" else '_ro'
            p_lbl = 'Zone' if group_by_mode == "Zone-wise" else 'RO Name'
            b_names = ['Payment Pending / Paid', 'Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold']
            p_rows = []
            for gv, grp in p.groupby(p_grp_col, dropna=False):
                tot = len(grp)
                stuck_m = grp['Payment Group'].isin(['Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold'])
                stuck_cnt = int(stuck_m.sum())
                stuck_amt = float(grp.loc[stuck_m, '_amt'].sum())
                avg_dp = int(round(grp.loc[stuck_m, '_days'].mean())) if stuck_m.any() else 0
                dr_c = int(grp['Payment Group'].eq('Draft').sum())
                fh_c = int(grp['Payment Group'].eq('Finance Hold').sum())
                rd = {p_lbl: gv, 'Total Bills': tot}
                for bn in b_names:
                    rd[bn] = format_pct_cnt(int(grp['Payment Group'].eq(bn).sum()), tot)
                rd['Stuck Amount'] = f"₹{stuck_amt:,.2f}"
                rd['Avg Pending Days'] = avg_dp
                amt_short = f"₹{stuck_amt/1e7:.2f}Cr" if stuck_amt >= 1e7 else f"₹{stuck_amt/1e5:.1f}L"
                rd['Escalation Remark'] = f"{gv}: {stuck_cnt} stuck ({amt_short}) · Draft {dr_c}, Hold {fh_c}" if stuck_cnt > 0 else f"{gv}: 0 stuck bills"
                rd['_s'] = stuck_cnt
                p_rows.append(rd)
            df_ps = pd.DataFrame(p_rows)
            if not df_ps.empty:
                df_ps = df_ps.sort_values(by=['_s', 'Total Bills'], ascending=[False, False]).drop(columns=['_s']).reset_index(drop=True)
            pack["payment_summary"] = df_ps
            pack["pay_raw_exc"] = p[p['Payment Group'].isin(['Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold'])].drop(columns=['_ro', '_zone', '_amt', '_days'], errors='ignore').copy()

            for _, r in df_ps.head(4).iterrows():
                if r.get('Avg Pending Days', 0) > 0 or '0 stuck' not in str(r.get('Escalation Remark', '')):
                    priority_rows.append({
                        "Priority": "P2 - Payment",
                        "Module": "Payments",
                        "Entity": str(r[p_lbl]),
                        "Repeat Days": int(r.get('Avg Pending Days', 0)),
                        "Impact": r['Stuck Amount'],
                        "Status": "🟡 Watchlist",
                        "Escalation Remark": r['Escalation Remark']
                    })

    # --- 4. UTILIZATION RED FLAGS (<60% ROUTES) ---
    if isinstance(cpk_df, pd.DataFrame) and not cpk_df.empty:
        try:
            rm_u = build_cpk_tables_from_raw(cpk_df).get('CPK_National_Zonal_UpDown', pd.DataFrame()).copy()
            if not rm_u.empty:
                rm_u['_util_val'] = pd.to_numeric(rm_u.get('Overall Util %', 0), errors='coerce').fillna(0.0)
                _sla_u = get_sla_thresholds()
                _u_cut = _sla_u["util_red_pct"] / 100.0
                _u_lbl = int(_sla_u["util_red_pct"])
                _cpk_cut = _sla_u["high_cpk"]
                rm_u['Utilization Class'] = np.where(rm_u['_util_val'] < _u_cut, f'Underutilized (<{_u_lbl}%)', f'Efficiently Utilized ({_u_lbl}%+)')
                rm_u['_cpk_num'] = pd.to_numeric(rm_u.get('Overall CPK', 0), errors='coerce').fillna(0.0)
                rm_u['Escalation Remark'] = [
                    (f"{rt}: {uv*100:.1f}% util, CPK ₹{cpk_v:.2f} — downsize" if uv < _u_cut else (f"{rt}: CPK ₹{cpk_v:.2f} (>₹{_cpk_cut:.1f}) — rate review" if cpk_v > _cpk_cut else f"{rt}: {uv*100:.1f}% util (OK)"))
                    for rt, uv, cpk_v in zip(rm_u.get('Route (UP/DOWN)', ''), rm_u['_util_val'], rm_u['_cpk_num'])
                ]
                rm_u['Overall Util %'] = rm_u['_util_val'].apply(lambda x: f"{x * 100:.1f}%")
                rm_u['Overall CPK'] = rm_u['_cpk_num'].apply(lambda x: f"₹{x:.2f}")
                if 'Total Trip Cost' in rm_u.columns:
                    rm_u['Total Trip Cost'] = pd.to_numeric(rm_u['Total Trip Cost'], errors='coerce').fillna(0.0)
                keep_u = ['Zone', 'VendorRO', 'Route (UP/DOWN)', 'Type', 'Total Trips', 'Overall Util %', 'Overall CPK', 'Total Trip Cost', 'Vendor(s)', 'Utilization Class', 'Escalation Remark']
                rm_u = rm_u.sort_values(by='_util_val', ascending=True)[[c for c in keep_u if c in rm_u.columns]].reset_index(drop=True)
                pack["utilization_summary"] = rm_u

                for _, r in rm_u[rm_u['Utilization Class'].astype(str).str.contains('Underutilized', na=False)].head(4).iterrows():
                    priority_rows.append({
                        "Priority": "P2 - Util",
                        "Module": "Utilization",
                        "Entity": f"{r.get('VendorRO','')} · {r.get('Route (UP/DOWN)','')}",
                        "Repeat Days": int(r.get('Total Trips', 0)),
                        "Impact": f"{r.get('Overall Util %','')} · {r.get('Overall CPK','')}",
                        "Status": "🔴 Action Needed",
                        "Escalation Remark": r['Escalation Remark']
                    })
        except Exception as exc:
            logging.warning(f"Utilization issues build warning: {exc}")

    pack["top_actions"] = pd.DataFrame(priority_rows)
    return pack


@st.cache_resource(show_spinner=False, max_entries=1)
def _get_normalized_payment_cached(path, payment_signature, branch_signature, processed_signature):
    """Ultra-fast payment loader: disk pickle -> streaming XML -> openpyxl fallback."""
    pkl_path = os.path.join(DATA_DIR, ".payment_norm_fast_cache.pkl")
    sig = ("pay_norm_v6", payment_signature, branch_signature, processed_signature)
    hit = _load_disk_pkl_cache(pkl_path, sig)
    if isinstance(hit, pd.DataFrame) and not hit.empty:
        return hit
    payment_raw = read_payment_sheet_cached(path, payment_signature, 'Report')
    normalized = normalize_overall_payment_raw(payment_raw, None)
    _save_disk_pkl_cache(pkl_path, sig, normalized)
    return normalized

def get_normalized_overall_payment(path, data=None, processed_signature=None):
    if not path or not os.path.exists(path):
        return pd.DataFrame()
    payment_signature = file_version(path)
    branch_path = FILE_MAP.get('BRANCH_MASTER', '')
    branch_signature = file_version(branch_path) if branch_path and os.path.exists(branch_path) else None
    return _get_normalized_payment_cached(path, payment_signature, branch_signature, processed_signature)

@st.cache_resource(show_spinner=False, max_entries=1)
def _read_all_dashboard_sheets_once(path, signature):
    """Read and pre-normalize the master workbook ONCE with disk pickle cache so every switch is <0.1s."""
    pkl_path = os.path.join(DATA_DIR, ".monitoring_sheets_fast_cache.pkl")
    sig = ("mon_sheets_v5", signature)
    hit = _load_disk_pkl_cache(pkl_path, sig)
    if isinstance(hit, dict) and hit:
        return hit
    engine = 'openpyxl'
    try:
        import python_calamine  # noqa: F401
        engine = 'calamine'
    except Exception:
        engine = 'openpyxl'
    with pd.ExcelFile(path, engine=engine) as workbook:
        sheets = {name: workbook.parse(name) for name in workbook.sheet_names}
    if 'Vendor_Perf_Raw' in sheets and not sheets['Vendor_Perf_Raw'].empty:
        if 'VendorName' in sheets['Vendor_Perf_Raw'].columns:
            sheets['Vendor_Perf_Raw'] = normalize_vendor_column_cached(sheets['Vendor_Perf_Raw'], 'VendorName')
        sheets['Vendor_Perf_Summary'] = build_vendor_summary_from_raw(sheets['Vendor_Perf_Raw'])
    elif 'Vendor_Perf_Summary' in sheets and not sheets['Vendor_Perf_Summary'].empty:
        if 'VendorName' in sheets['Vendor_Perf_Summary'].columns:
            sheets['Vendor_Perf_Summary'] = normalize_vendor_column_cached(sheets['Vendor_Perf_Summary'], 'VendorName')
    if 'Legwise_Processed_Data' in sheets and not sheets['Legwise_Processed_Data'].empty:
        if 'VendorName' in sheets['Legwise_Processed_Data'].columns:
            sheets['Legwise_Processed_Data'] = normalize_vendor_column_cached(sheets['Legwise_Processed_Data'], 'VendorName')
        if '_OpsRemarkOutcome' not in sheets['Legwise_Processed_Data'].columns:
            sheets['Legwise_Processed_Data']['_OpsRemarkOutcome'] = ops_remark_outcome_series(sheets['Legwise_Processed_Data'])
    _save_disk_pkl_cache(pkl_path, sig, sheets)
    return sheets

def read_dashboard_sheets_cached(path, signature, sheet_names):
    """Serve requested module sheets instantaneously from the single cached workbook."""
    all_sheets = _read_all_dashboard_sheets_once(path, signature)
    return {name: all_sheets[name] for name in sheet_names if name in all_sheets}

@st.cache_resource(show_spinner=False, max_entries=2)
def read_binary_asset_cached(path, signature):
    """Reuse report bytes across Streamlit reruns until the report file changes."""
    with open(path, 'rb') as source_file:
        return source_file.read()

@st.cache_data(show_spinner=False, max_entries=8)
def read_access_vendor_options_cached(path, signature):
    """Read only vendor-name columns for the access editor, not both full raw sheets."""
    vendor_names = set()
    try:
        with pd.ExcelFile(path, engine='openpyxl') as workbook:
            for sheet_name in ('Vendor_Perf_Raw', 'CPK_Raw_Data'):
                if sheet_name not in workbook.sheet_names:
                    continue
                header = workbook.parse(sheet_name, nrows=0)
                if 'VendorName' not in header.columns:
                    continue
                values = workbook.parse(sheet_name, usecols=['VendorName'])['VendorName'].dropna().unique()
                vendor_names.update(
                    clean_name for clean_name in (normalize_vendor_name(value) for value in values)
                    if clean_name
                )
    except Exception as exc:
        logging.warning(f"Could not load access-control vendor options: {exc}")
    return sorted(vendor_names)

def load_dashboard_data(page):
    if page == "🧭 Scheduled Route Master":
        return {'Scheduled_Route_Master': get_scheduled_route_master(get_route_lookup_signature())}
    path = FILE_MAP["FINAL_OUTPUT"]
    if not os.path.exists(path):
        if page in ["🏠 Executive Pulse", "🎯 My Task & Focus Hub", "🤖 AI Analyst & Learning Hub", "📝 Today's Call Action Plan", "🔐 User & Access Control", "💳 Payment Dashboard", "📱 Communication Hub"]:
            data = {"dummy": pd.DataFrame()}
            if page in ["🏠 Executive Pulse", "💳 Payment Dashboard", "📱 Communication Hub"] and os.path.exists(FILE_MAP.get('PAYMENT', '')):
                try:
                    data['Payment_Raw'] = get_normalized_overall_payment(FILE_MAP['PAYMENT'], data)
                except Exception as exc:
                    logging.warning(f"Could not load raw payment data for Overall Issues: {exc}")
            return data
        return {}
    try:
        processed_signature = file_version(path)
        payment_path = FILE_MAP.get('PAYMENT', '')
        payment_signature = file_version(payment_path) if payment_path and os.path.exists(payment_path) else None
        branch_path = FILE_MAP.get('BRANCH_MASTER', '')
        branch_signature = file_version(branch_path) if branch_path and os.path.exists(branch_path) else None
        cb_path = FILE_MAP.get('CUSTOM_BRANCH_RO_MAP', '')
        cb_signature = file_version(cb_path) if cb_path and os.path.exists(cb_path) else None
        
        if page in ("🎯 My Task & Focus Hub", "🧩 Module Code Manager"):
            return {'Admin_Tasks_Ready': True}
        if page == "🔐 User & Access Control":
            return {'Vendor_Options': read_access_vendor_options_cached(path, processed_signature)}
        data = load_sheets_from_parquet(DATA_DIR, MENU_SHEETS[page])
        if not data:
            data = read_dashboard_sheets_cached(path, processed_signature, MENU_SHEETS[page])
        if page in ["🏠 Executive Pulse", "💳 Payment Dashboard", "📱 Communication Hub"] and os.path.exists(FILE_MAP.get('PAYMENT', '')):
            try:
                data['Payment_Raw'] = get_normalized_overall_payment(FILE_MAP['PAYMENT'], data, processed_signature)
            except Exception as exc:
                logging.warning(f"Could not load raw payment data for Overall Issues: {exc}")
        if page in ["📝 Today's Call Action Plan", "🔐 User & Access Control"] and not data:
            data = {"dummy": pd.DataFrame()}
        # Apply live Custom Branch -> RO overrides immediately so website edits show without full re-upload
        for _df_k, _b_c, _r_c in [
            ('Legwise_Processed_Data', 'CD_FromBranch', 'Origin RO'),
            ('Vendor_Perf_Raw', 'CD_FromBranch', 'Origin RO'),
            ('All_Trips_Audit', 'Origin Branch', 'Origin RO'),
        ]:
            if _df_k in data and isinstance(data[_df_k], pd.DataFrame) and not data[_df_k].empty:
                data[_df_k] = apply_custom_branch_ro_overrides_live(data[_df_k], _b_c, _r_c, 'Zone')
        return data
    except Exception as exc:
        logging.exception("Cannot read dashboard workbook")
        st.error(f"Cannot read the processed Excel file: {exc}")
        if st.session_state['role'] == 'Admin':
            st.exception(exc)
        st.stop()

if _BOOT_RESTORE_RESULT.get("ran") and (_BOOT_RESTORE_RESULT.get("zip_files", 0) > 0 or _BOOT_RESTORE_RESULT.get("state_files", 0) > 0) and not st.session_state.get("_boot_notice_shown"):
    st.session_state["_boot_notice_shown"] = True
    st.toast(f"♻️ Cloud Auto-Restore: {_BOOT_RESTORE_RESULT['zip_files']} data files + {_BOOT_RESTORE_RESULT['state_files']} live state files restored!")
if st.session_state.pop('_processing_success', False):
    st.success("Data refreshed successfully. Your Executive Report is ready to download!")

# 📥 EXPORT REPORT - ON-DEMAND GENERATION (Zero RAM overhead during processing!)
if st.session_state.get('all_vendors', True) and os.path.exists(FILE_MAP["FINAL_OUTPUT"]):
    st.sidebar.markdown("---")
    st.sidebar.header("📥 Export Reports")
    if st.sidebar.button("⚙️ Prepare VIP Executive Report", key="prep_vip_exec_btn", width="stretch"):
        with st.spinner("Generating VIP Executive Report..."):
            try:
                all_s = _read_all_dashboard_sheets_once(FILE_MAP["FINAL_OUTPUT"], file_version(FILE_MAP["FINAL_OUTPUT"]))
                generate_vip_executive_report_to_disk(all_s)
                st.session_state['_vip_exec_report_ready'] = True
                gc.collect()
            except Exception as exc:
                st.sidebar.error(f"Could not generate report: {exc}")
    if os.path.exists(FILE_MAP["EXECUTIVE_REPORT"]):
        try:
            report_path = FILE_MAP["EXECUTIVE_REPORT"]
            report_bytes = read_binary_asset_cached(report_path, file_version(report_path))
            st.sidebar.download_button(
                "📄 Download VIP Executive Report",
                data=report_bytes,
                file_name=f"Trackon_Executive_Master_Report_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                type="primary"
            )
        except Exception as exc:
            st.sidebar.error(f"Could not load download: {exc}")

    ts = os.path.getmtime(FILE_MAP["FINAL_OUTPUT"])
    ist = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
    dt_obj = datetime.datetime.fromtimestamp(ts, tz=ist)
    dt = dt_obj.strftime('%d %b %Y, %I:%M %p')
    st.sidebar.caption(f"📊 Refreshed: {dt} (IST) · 🛡️ Permanent until next upload")

data = load_dashboard_data(choice)
if not data and choice not in ["🎯 My Task & Focus Hub", "🤖 AI Analyst & Learning Hub", "🔐 User & Access Control", "🧭 Scheduled Route Master", "🧩 Module Code Manager"]:
    if ops_remark_raw_view or ven_perf_raw_view:
        try:
            _keep_sid = _get_qp_str('sid', ''); st.query_params.clear(); (_keep_sid and st.query_params.__setitem__('sid', _keep_sid))
        except Exception:
            pass
        st.session_state["ops_win_hide_sidebar"] = False
        st.session_state["ven_win_hide_sidebar"] = False
        st.rerun()
    st.warning("No processed data for this page. Admin must upload the relevant files and process data.")
    st.stop()

_tb_c1, _tb_c2, _tb_c3 = st.columns([6.4, 1.8, 1.6])
with _tb_c1:
    st.markdown(f"""
    <div class="app-topline" style="margin:0;">
      <div>
        <div class="app-eyebrow">Trackon • Fleet Operations</div>
        <div class="app-brandline">Command Center <span class="app-subline">Full-Screen Pro View</span></div>
      </div>
      <div class="app-chip">{html_module.escape(selected_theme_name)} &nbsp;·&nbsp; {html_module.escape(choice)}</div>
    </div>
    """, unsafe_allow_html=True)
with _tb_c2:
    _is_hidden_sb = st.session_state.get("trackon_hide_sidebar", False)
    _sb_lbl = "☰ Show Left Pane" if _is_hidden_sb else "⛶ Full Screen (Hide Pane)"
    if st.button(_sb_lbl, key="toggle_left_pane_btn", use_container_width=True, type="primary" if _is_hidden_sb else "secondary"):
        st.session_state["trackon_hide_sidebar"] = not _is_hidden_sb
        st.rerun()
with _tb_c3:
    _is_lean = st.session_state.get("trackon_lean_mode", True)
    _lean_lbl = "🧹 Lean View: ON" if _is_lean else "📊 Show All Cards"
    if st.button(_lean_lbl, key="toggle_lean_mode_btn", use_container_width=True):
        st.session_state["trackon_lean_mode"] = not _is_lean
        st.rerun()

_extra_ui_css = """
<style>
[data-testid="stElementToolbar"] button[title*="CSV"],
[data-testid="stElementToolbar"] button[aria-label*="CSV"],
[data-testid="stElementToolbar"] button[title*="Download"] { display: none !important; }
"""
if st.session_state.get("trackon_hide_sidebar", False):
    _extra_ui_css += """
[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] { display: none !important; }
"""
if st.session_state.get("trackon_lean_mode", True):
    _extra_ui_css += """
.outcome-grid { display: none !important; }
"""
_extra_ui_css += "</style>"
st.markdown(_extra_ui_css, unsafe_allow_html=True)

def _default_admin_tasks_store():
    return {"seq": 1, "active_focus_id": "", "bonus_bank": {}, "shifts": {}, "parking_lot": [], "tasks": []}

SHIFT_PRESETS_MINS = {
    "Normal Shift (8h 30m)": 510,
    "Half Day (4h 30m)": 270,
    "Sat/Sun Extra (4h)": 240,
    "Sat/Sun Extra (6h)": 360,
    "Long Day (10h)": 600,
    "Custom": -1
}

def _get_today_shift_window(store, now_ist):
    """Compute today's dynamic shift start, duration, and wrap-up datetime (supports late arrival & Sat/Sun)."""
    today_iso = now_ist.date().isoformat()
    shifts = store.get("shifts") or {}
    rec = shifts.get(today_iso)
    punched_in = isinstance(rec, dict) and bool(rec.get("start_hhmm"))
    if punched_in:
        start_hhmm = str(rec.get("start_hhmm", "10:00"))
        dur_mins = int(rec.get("duration_mins", 510) or 510)
        mode_lbl = str(rec.get("mode", "Normal Shift (8h 30m)"))
    else:
        start_hhmm = str(store.get("default_start_hhmm", "10:00"))
        dur_mins = int(store.get("default_shift_mins", 510) or 510)
        mode_lbl = "Sat/Sun Extra" if now_ist.weekday() >= 5 else "Normal Shift (8h 30m)"
    try:
        sh, sm = [int(x) for x in start_hhmm.split(":")[:2]]
    except Exception:
        sh, sm = 10, 0
    start_dt = datetime.datetime(now_ist.year, now_ist.month, now_ist.day, sh, sm, 0)
    end_dt = start_dt + datetime.timedelta(minutes=dur_mins)
    rem_secs = int((end_dt - now_ist).total_seconds())
    return {
        "start_dt": start_dt,
        "end_dt": end_dt,
        "start_hhmm": f"{sh:02d}:{sm:02d}",
        "dur_mins": dur_mins,
        "rem_secs": rem_secs,
        "punched_in": punched_in,
        "mode": mode_lbl,
        "is_weekend": now_ist.weekday() >= 5
    }

def _fmt_bonus_secs(total_secs):
    s = max(0, int(total_secs or 0))
    h, rem = divmod(s, 3600)
    m, sec = divmod(rem, 60)
    if h > 0:
        return f"+{h}h {m}m"
    if m > 0:
        return f"+{m}m {sec}s" if m < 10 else f"+{m}m"
    return f"+{sec}s" if sec > 0 else "0m"

def _fmt_hm_secs(total_secs):
    s = max(0, int(total_secs or 0))
    h, rem = divmod(s, 3600)
    m = rem // 60
    return f"{h}h {m}m" if h > 0 else f"{m}m"

def _award_early_finish_bonus(store, task_obj, now_ist, today_iso):
    """If task completed before its active deadline (running or paused), bank saved time into Today's Bonus Bank."""
    saved_secs = 0
    if task_obj.get("is_paused"):
        saved_secs = int(task_obj.get("paused_rem_secs", 0) or 0)
    else:
        dl_s = str(task_obj.get("focus_deadline_ist", "") or "").strip()
        if dl_s:
            try:
                dl_dt = datetime.datetime.strptime(dl_s, "%Y-%m-%d %H:%M:%S")
                saved_secs = int((dl_dt - now_ist).total_seconds())
            except Exception:
                saved_secs = 0
    if saved_secs > 0:
        bank = store.setdefault("bonus_bank", {})
        bank[today_iso] = int(bank.get(today_iso, 0) or 0) + saved_secs
        task_obj["bonus_earned_secs"] = int(task_obj.get("bonus_earned_secs", 0) or 0) + saved_secs
        task_obj["is_paused"] = False
        task_obj["paused_rem_secs"] = 0
        return saved_secs
    return 0

def _start_task_countdown(store, task_obj, now_ist, hrs_override=None):
    """Start (or restart) live countdown timer on a task using its deadline_hrs."""
    hrs = float(hrs_override if hrs_override is not None else (task_obj.get("deadline_hrs", 1.0) or 1.0))
    dl_dt = now_ist + datetime.timedelta(hours=hrs)
    task_obj["deadline_hrs"] = hrs
    task_obj["focus_target_hrs"] = hrs
    task_obj["focus_deadline_ist"] = dl_dt.strftime("%Y-%m-%d %H:%M:%S")
    task_obj["is_paused"] = False
    task_obj["paused_rem_secs"] = 0
    if task_obj.get("status") == "Not Started":
        task_obj["status"] = "In Progress"
    task_obj["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
    store["active_focus_id"] = task_obj["id"]

def _pause_task_countdown(task_obj, now_ist):
    """Pause active countdown (e.g. during an urgent RO/Vendor call) so time is not lost unfairly."""
    dl_s = str(task_obj.get("focus_deadline_ist", "") or "").strip()
    rem = 0
    if dl_s:
        try:
            dl_dt = datetime.datetime.strptime(dl_s, "%Y-%m-%d %H:%M:%S")
            rem = int((dl_dt - now_ist).total_seconds())
        except Exception:
            rem = 0
    task_obj["is_paused"] = True
    task_obj["paused_rem_secs"] = rem
    task_obj["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")

def _resume_task_countdown(task_obj, now_ist):
    """Resume paused countdown from the exact remaining seconds."""
    rem = int(task_obj.get("paused_rem_secs", 0) or 0)
    new_dl = now_ist + datetime.timedelta(seconds=rem)
    task_obj["focus_deadline_ist"] = new_dl.strftime("%Y-%m-%d %H:%M:%S")
    task_obj["is_paused"] = False
    task_obj["paused_rem_secs"] = 0
    task_obj["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")

def render_global_admin_live_focus_bar():
    """Renders Big Live IST Clock + Active Focus Countdown + Dynamic 8:30 Shift Left + Bonus Bank + Task Count at top of EVERY tab (Admin only)."""
    if st.session_state.get('username') != 'admin':
        return
    try:
        store = load_admin_tasks_store()
        tasks = store.get("tasks", [])
        now_ist = get_ist_now()
        today_d = now_ist.date()
        today_iso = today_d.isoformat()

        open_t = [t for t in tasks if t.get("status") != "Completed"]
        done_today = [t for t in tasks if t.get("status") == "Completed" and str(t.get("completed_at", "")).startswith(today_iso)]
        open_sorted = sorted(open_t, key=lambda t: (int(t.get("order_no", 9999) or 9999), 0 if t.get("pinned") else 1))
        active_id = store.get("active_focus_id", "")
        focus_t = next((t for t in open_t if t.get("id") == active_id), None) or (open_sorted[0] if open_sorted else None)

        sh = _get_today_shift_window(store, now_ist)
        end_dt = sh["end_dt"]
        end_epoch_ms = int((end_dt - datetime.timedelta(hours=5, minutes=30)).replace(tzinfo=datetime.timezone.utc).timestamp() * 1000)
        shift_hdr = f"🏠 SHIFT LEFT (In {sh['start_dt']:%I:%M%p} → {end_dt:%I:%M%p})"
        bonus_today_secs = int((store.get("bonus_bank") or {}).get(today_iso, 0) or 0)
        bonus_lbl = _fmt_bonus_secs(bonus_today_secs)

        ft_title = html_module.escape(str(focus_t.get("title", ""))[:46]) if focus_t else "Koi Task Select Nahi Hai"
        ft_ord = f"#{int(focus_t.get('order_no', 1) or 1)}" if focus_t else "—"
        ft_paused = bool(focus_t.get("is_paused", False)) if focus_t else False
        ft_paused_secs = int(focus_t.get("paused_rem_secs", 0) or 0) if focus_t else 0
        ft_dl_str = str(focus_t.get("focus_deadline_ist", "") or "").strip() if focus_t else ""
        ft_dl_epoch_ms = 0
        ft_tgt_lbl = "⏸️ PAUSED" if ft_paused else "Timer Off"
        if not ft_paused and ft_dl_str:
            try:
                _dl_p = datetime.datetime.strptime(ft_dl_str, "%Y-%m-%d %H:%M:%S")
                ft_dl_epoch_ms = int((_dl_p - datetime.timedelta(hours=5, minutes=30)).replace(tzinfo=datetime.timezone.utc).timestamp() * 1000)
                ft_tgt_lbl = f"Deadline {_dl_p:%I:%M %p}"
            except Exception:
                pass

        c_bg1 = selected_theme['card1']
        c_bg2 = selected_theme['card2']
        c_blue = selected_theme['blue']
        c_fg = selected_theme['text']
        c_mu = selected_theme['muted']
        c_ln = selected_theme['line']
        paused_txt = f"⏸️ PAUSED ({_fmt_hm_secs(abs(ft_paused_secs))} {'left' if ft_paused_secs >= 0 else 'overdue'})" if ft_paused else ""

        st.components.v1.html(
            f"""
            <div style="font-family:Inter,system-ui,-apple-system,sans-serif;display:grid;grid-template-columns:1.25fr 1.65fr 1.2fr 1.0fr;gap:10px;
                        padding:10px 14px;border-radius:14px;border:1.5px solid {c_blue};
                        background:linear-gradient(115deg,{c_bg1},{c_bg2});color:{c_fg};box-shadow:0 6px 18px rgba(15,23,42,.08);align-items:center;">
              <div style="border-right:1px solid {c_ln};padding-right:10px;">
                <div style="font-size:10px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:{c_mu};">🕒 CURRENT TIME (IST)</div>
                <div id="glbIstTime" style="font-size:27px;font-weight:900;line-height:1.1;letter-spacing:-.02em;color:{c_fg};">--:--:--</div>
                <div id="glbIstDate" style="font-size:11px;font-weight:600;color:{c_mu};margin-top:2px;">--</div>
              </div>
              <div style="border-right:1px solid {c_ln};padding-right:10px;min-width:0;">
                <div style="font-size:10px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:{c_blue};">🎯 FOCUS {ft_ord} · {ft_tgt_lbl}</div>
                <div style="font-size:13px;font-weight:750;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:{c_fg};margin:2px 0;" title="{ft_title}">{ft_title}</div>
                <div id="glbFocusRem" style="font-size:19px;font-weight:900;color:#16a34a;">--</div>
              </div>
              <div style="border-right:1px solid {c_ln};padding-right:10px;">
                <div style="font-size:10px;font-weight:800;letter-spacing:.05em;text-transform:uppercase;color:{c_mu};">{shift_hdr}</div>
                <div id="glbWrapRem" style="font-size:18px;font-weight:850;color:{c_blue};margin-top:3px;">--</div>
                <div style="font-size:11px;font-weight:700;color:#15803d;margin-top:2px;">🏆 Bonus Saved: {bonus_lbl}</div>
              </div>
              <div style="text-align:center;">
                <div style="font-size:10px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:{c_mu};">📋 TODAY'S TASKS</div>
                <div style="font-size:21px;font-weight:900;color:{c_fg};margin-top:2px;">{len(open_t)} <span style="font-size:12px;font-weight:700;color:{c_mu};">Left</span></div>
                <div style="font-size:11px;font-weight:700;color:#16a34a;">✅ {len(done_today)} Done Today</div>
              </div>
            </div>
            <script>
            (function(){{
              const focusTgt = {ft_dl_epoch_ms};
              const shiftEnd = {end_epoch_ms};
              const isPaused = {'true' if ft_paused else 'false'};
              const pausedText = {json.dumps(paused_txt)};
              function pad(n){{ return String(n).padStart(2,'0'); }}
              function tick(){{
                const now = new Date();
                document.getElementById('glbIstTime').textContent = now.toLocaleTimeString('en-IN', {{timeZone:'Asia/Kolkata', hour:'2-digit', minute:'2-digit', second:'2-digit', hour12:true}});
                document.getElementById('glbIstDate').textContent = now.toLocaleDateString('en-IN', {{timeZone:'Asia/Kolkata', weekday:'short', day:'2-digit', month:'short', year:'numeric'}});

                // Dynamic Shift countdown (Arrival + 8h30m / Sat-Sun custom)
                const wRem = Math.floor((shiftEnd - Date.now()) / 1000);
                const wEl = document.getElementById('glbWrapRem');
                if(wRem > 0){{
                  const wh = Math.floor(wRem/3600), wm = Math.floor((wRem%3600)/60), ws = wRem%60;
                  wEl.textContent = '⏳ ' + wh + 'h ' + wm + 'm ' + ws + 's';
                  wEl.style.color = wRem <= 1800 ? '#d97706' : '{c_blue}';
                }} else {{
                  wEl.textContent = '🏠 Ghar Jaane Ka Time!';
                  wEl.style.color = '#dc2626';
                }}

                // Active Focus Task Ulti Ginti
                const fEl = document.getElementById('glbFocusRem');
                if(isPaused){{
                  fEl.textContent = pausedText;
                  fEl.style.fontSize = '15px';
                  fEl.style.color = '#d97706';
                }} else if(!focusTgt){{
                  fEl.textContent = '⏱️ Task select karo Focus Hub mein';
                  fEl.style.fontSize = '13px';
                  fEl.style.color = '{c_mu}';
                }} else {{
                  const diff = Math.floor((focusTgt - Date.now()) / 1000);
                  if(diff > 0){{
                    const fh = Math.floor(diff/3600), fm = Math.floor((diff%3600)/60), fs = diff%60;
                    fEl.textContent = '⏳ ' + pad(fh) + ':' + pad(fm) + ':' + pad(fs) + ' left';
                    fEl.style.color = diff <= 900 ? '#d97706' : '#16a34a';
                  }} else {{
                    const ov = Math.abs(diff);
                    const fh = Math.floor(ov/3600), fm = Math.floor((ov%3600)/60), fs = ov%60;
                    fEl.textContent = '🔴 -' + pad(fh) + ':' + pad(fm) + ':' + pad(fs) + ' OVERDUE';
                    fEl.style.color = '#dc2626';
                  }}
                }}
              }}
              tick();
              setInterval(tick, 1000);
            }})();
            </script>
            """,
            height=96,
            scrolling=False
        )
    except Exception:
        pass


def load_admin_tasks_store():
    path = FILE_MAP.get("ADMIN_TASKS", "")
    raw = _read_json_fast(path, None)
    if not (isinstance(raw, dict) and isinstance(raw.get("tasks"), list)) and path:
        raw = _read_json_fast(path + ".bak", None)
    if isinstance(raw, dict) and isinstance(raw.get("tasks"), list):
        raw.setdefault("seq", len(raw["tasks"]) + 1)
        raw.setdefault("active_focus_id", "")
        return raw
    return _default_admin_tasks_store()

def save_admin_tasks_store(store):
    path = FILE_MAP.get("ADMIN_TASKS", "")
    if not path:
        return
    _write_json_fast(path, store)
    try:
        _write_json_fast(path + ".bak", store)
    except Exception:
        pass


if st.session_state.get('username') == 'admin':
    _maybe_run_daily_6pm_backup_in_app()

try:
    import plotly.express as px
    PLOTLY_AVAILABLE = True
except ImportError:
    PLOTLY_AVAILABLE = False

# ==========================================
# 7B. UNIFIED FILTER BAR, DATE PRESETS & CROSS-FILTER ENGINE
# ==========================================
def _clamp_date(val, min_d, max_d):
    if val is None or val < min_d:
        return min_d
    if val > max_d:
        return max_d
    return val

def _set_date_preset(key_prefix, start_val, end_val):
    st.session_state[f"{key_prefix}_sd"] = start_val
    st.session_state[f"{key_prefix}_ed"] = end_val

def _reset_unified_filters(key_prefix, min_d=None, max_d=None):
    if min_d is not None and max_d is not None:
        st.session_state[f"{key_prefix}_sd"] = min_d
        st.session_state[f"{key_prefix}_ed"] = max_d
    for suffix in ("zone", "ro", "vendor", "route_pair", "route", "leg"):
        st.session_state[f"{key_prefix}_{suffix}"] = "ALL"
    st.session_state[f"{key_prefix}_search"] = ""

def render_duration_selector(df_raw, date_col_name, key_prefix):
    """Upgraded date selector with Power BI presets (Last 7D, Last 14D, MTD, All)."""
    if df_raw is None or df_raw.empty or date_col_name not in df_raw.columns:
        return df_raw, False, "All Available Days"

    parsed_dates = pd.to_datetime(df_raw[date_col_name], dayfirst=True, errors='coerce')
    valid_dates = parsed_dates.dropna()
    if valid_dates.empty:
        return df_raw, False, "All Available Days"

    min_d = valid_dates.min().date()
    max_d = valid_dates.max().date()

    sd_key, ed_key = f"{key_prefix}_sd", f"{key_prefix}_ed"
    st.session_state[sd_key] = _clamp_date(st.session_state.get(sd_key, min_d), min_d, max_d)
    st.session_state[ed_key] = _clamp_date(st.session_state.get(ed_key, max_d), min_d, max_d)

    last_7_start = max(min_d, max_d - datetime.timedelta(days=6))
    last_14_start = max(min_d, max_d - datetime.timedelta(days=13))
    mtd_start = max(min_d, max_d.replace(day=1))

    p1, p2, p3, p4, dc1, dc2 = st.columns([0.75, 0.8, 0.7, 0.7, 1.25, 1.25])
    p1.button("Last 7D", key=f"{key_prefix}_p7", width="stretch",
              on_click=_set_date_preset, args=(key_prefix, last_7_start, max_d))
    p2.button("Last 14D", key=f"{key_prefix}_p14", width="stretch",
              on_click=_set_date_preset, args=(key_prefix, last_14_start, max_d))
    p3.button("MTD", key=f"{key_prefix}_pmtd", width="stretch",
              on_click=_set_date_preset, args=(key_prefix, mtd_start, max_d))
    p4.button("All", key=f"{key_prefix}_pall", width="stretch",
              on_click=_set_date_preset, args=(key_prefix, min_d, max_d))

    start_d = dc1.date_input("Start Date", min_value=min_d, max_value=max_d, key=sd_key, label_visibility="collapsed")
    end_d = dc2.date_input("End Date", min_value=min_d, max_value=max_d, key=ed_key, label_visibility="collapsed")
    if start_d > end_d:
        start_d, end_d = end_d, start_d

    days_cnt = (end_d - start_d).days + 1
    is_custom = (start_d != min_d) or (end_d != max_d)
    mask = (parsed_dates.dt.date >= start_d) & (parsed_dates.dt.date <= end_d)
    filtered_df = df_raw[mask].copy()
    dur_label = f"{start_d.strftime('%d %b %Y')} to {end_d.strftime('%d %b %Y')} ({days_cnt} Days)"
    return filtered_df, is_custom, dur_label

def render_unified_filter_bar(
    df_raw,
    key_prefix,
    date_col=None,
    zone_col=None,
    ro_col=None,
    vendor_col=None,
    route_pair_col=None,
    route_col=None,
    leg_col=None,
    search_placeholder="Search Route, Vendor, Invoice..."
):
    """Sticky Power BI-style filter strip with Date Presets, cascading dropdowns & Active Filter Chips."""
    state = {
        "is_date_filtered": False,
        "dur_label": "All Available Days",
        "zone": "ALL",
        "ro": "ALL",
        "vendor": "ALL",
        "route_pair": "ALL",
        "route": "ALL",
        "leg": "ALL",
        "search": ""
    }
    if df_raw is None or df_raw.empty:
        return df_raw, state

    for suffix in ("zone", "ro", "vendor", "route_pair", "route", "leg"):
        pending_key = f"_pending_{key_prefix}_{suffix}"
        if pending_key in st.session_state:
            st.session_state[f"{key_prefix}_{suffix}"] = st.session_state.pop(pending_key)

    df_work = df_raw.copy()
    min_d = max_d = None

    with st.container():
        st.markdown('<div class="pbi-sticky-anchor"></div>', unsafe_allow_html=True)

        if date_col and date_col in df_work.columns:
            if pd.api.types.is_datetime64_any_dtype(df_work[date_col]):
                parsed_dates = df_work[date_col]
            else:
                parsed_dates = pd.to_datetime(df_work[date_col], dayfirst=True, errors='coerce')
            valid_dates = parsed_dates.dropna()
            if not valid_dates.empty:
                min_d = valid_dates.min().date()
                max_d = valid_dates.max().date()
                sd_key, ed_key = f"{key_prefix}_sd", f"{key_prefix}_ed"
                st.session_state[sd_key] = _clamp_date(st.session_state.get(sd_key, min_d), min_d, max_d)
                st.session_state[ed_key] = _clamp_date(st.session_state.get(ed_key, max_d), min_d, max_d)

                last_7_start = max(min_d, max_d - datetime.timedelta(days=6))
                last_14_start = max(min_d, max_d - datetime.timedelta(days=13))
                mtd_start = max(min_d, max_d.replace(day=1))

                r1c1, r1c2, r1c3, r1c4, r1c5, r1c6, r1c7 = st.columns([0.65, 0.7, 0.6, 0.6, 1.1, 1.1, 0.85])
                r1c1.button("Last 7D", key=f"{key_prefix}_u7", width="stretch",
                            on_click=_set_date_preset, args=(key_prefix, last_7_start, max_d))
                r1c2.button("Last 14D", key=f"{key_prefix}_u14", width="stretch",
                            on_click=_set_date_preset, args=(key_prefix, last_14_start, max_d))
                r1c3.button("MTD", key=f"{key_prefix}_umtd", width="stretch",
                            on_click=_set_date_preset, args=(key_prefix, mtd_start, max_d))
                r1c4.button("All", key=f"{key_prefix}_uall", width="stretch",
                            on_click=_set_date_preset, args=(key_prefix, min_d, max_d))

                start_d = r1c5.date_input("Start Date", min_value=min_d, max_value=max_d, key=sd_key, label_visibility="collapsed")
                end_d = r1c6.date_input("End Date", min_value=min_d, max_value=max_d, key=ed_key, label_visibility="collapsed")
                r1c7.button("↺ Reset", key=f"{key_prefix}_reset", width="stretch",
                            on_click=_reset_unified_filters, args=(key_prefix, min_d, max_d))

                if start_d > end_d:
                    start_d, end_d = end_d, start_d
                days_cnt = (end_d - start_d).days + 1
                state["is_date_filtered"] = (start_d != min_d) or (end_d != max_d)
                state["dur_label"] = f"{start_d.strftime('%d %b %Y')} to {end_d.strftime('%d %b %Y')} ({days_cnt} Days)"
                df_work = df_work[(parsed_dates.dt.date >= start_d) & (parsed_dates.dt.date <= end_d)].copy()
        else:
            _, reset_col = st.columns([5.2, 0.8])
            reset_col.button("↺ Reset", key=f"{key_prefix}_reset_nodate", width="stretch",
                             on_click=_reset_unified_filters, args=(key_prefix, None, None))

        active_controls = []
        if zone_col and zone_col in df_work.columns:
            active_controls.append(("zone", "Zone", zone_col))
        if ro_col and ro_col in df_work.columns:
            active_controls.append(("ro", "RO", ro_col))
        if vendor_col and vendor_col in df_work.columns:
            active_controls.append(("vendor", "Vendor", vendor_col))
        if route_pair_col and route_pair_col in df_work.columns:
            active_controls.append(("route_pair", "Route Pair", route_pair_col))
        if route_col and route_col in df_work.columns:
            active_controls.append(("route", "Route", route_col))
        if leg_col and leg_col in df_work.columns:
            active_controls.append(("leg", "Legwise", leg_col))

        col_weights = [1.0] * len(active_controls) + [1.35]
        row2_cols = st.columns(col_weights)

        for idx, (suffix, label, col_name) in enumerate(active_controls):
            raw_vals = [
                v for v in df_work[col_name].dropna().astype(str).str.strip().unique().tolist()
                if v and v.upper() not in ("NAN", "NONE")
            ]
            if suffix == "leg":
                raw_vals = sorted(raw_vals, key=lambda x: (int(re.search(r'(\d+)', x).group(1)) if re.search(r'(\d+)', x) else 999, x))
            else:
                raw_vals = sorted(raw_vals)
            opts = ["ALL"] + raw_vals
            w_key = f"{key_prefix}_{suffix}"
            if st.session_state.get(w_key) not in opts:
                st.session_state[w_key] = "ALL"
            chosen = row2_cols[idx].selectbox(label, opts, key=w_key)
            state[suffix] = chosen
            if chosen != "ALL":
                df_work = df_work[df_work[col_name].fillna('').astype(str).str.strip().eq(chosen)].copy()

        search_key = f"{key_prefix}_search"
        search_val = row2_cols[-1].text_input("🔍 Quick Search", placeholder=search_placeholder, key=search_key)
        state["search"] = search_val.strip()
        if state["search"]:
            q = state["search"]
            mask = df_work.astype(str).apply(lambda c: c.str.contains(q, case=False, regex=False, na=False)).any(axis=1)
            df_work = df_work[mask].copy()

        chips = [f'<span class="pbi-chip">📅 {html_module.escape(state["dur_label"])}</span>']
        for label_name, key_name in [("Zone", "zone"), ("RO", "ro"), ("Vendor", "vendor"), ("Route Pair", "route_pair"), ("Route", "route"), ("Legwise", "leg")]:
            if state[key_name] != "ALL":
                chips.append(f'<span class="pbi-chip">{label_name}: {html_module.escape(str(state[key_name]))}</span>')
        if state["search"]:
            chips.append(f'<span class="pbi-chip">🔍 “{html_module.escape(state["search"])}”</span>')
        if len(chips) == 1 and not state["is_date_filtered"]:
            chips.append('<span class="pbi-chip pbi-chip-muted">All records active · Click any chart bar/point to cross-filter</span>')

        st.markdown(
            f'<div class="pbi-chip-bar"><span class="pbi-chip-title">Active Filters</span>{"".join(chips)}</div>',
            unsafe_allow_html=True
        )

    return df_work, state


def render_powerbi_insights(title, metrics, insights, period_note=None):
    """Render a consistent, filter-aware insight strip for each dashboard module."""
    st.markdown(f"#### ✨ {title}")
    if period_note:
        st.caption(period_note)
    metric_list = list(metrics or [])
    for metric_start in range(0, len(metric_list), 4):
        metric_specs = metric_list[metric_start:metric_start + 4]
        metric_columns = st.columns(len(metric_specs))
        for metric_column, metric_spec in zip(metric_columns, metric_specs):
            label, value = metric_spec[:2]
            delta = metric_spec[2] if len(metric_spec) > 2 else None
            metric_column.metric(label, value, delta=delta)
    insight_list = [str(item).strip() for item in (insights or []) if str(item).strip()]
    if insight_list:
        st.caption("Key signals")
        for insight in insight_list:
            st.markdown(f"- {insight}")

# === [MODULE_START: Scheduled Route Master] ===
def render_scheduled_route_master(data):
    st.markdown("## 🧭 Scheduled Route Master")
    st.caption("Each row is mapped to its own leg origin, destination, branch names, and ROs · Download a print-ready Excel poster")
    df_master = data.get('Scheduled_Route_Master', pd.DataFrame()).copy()
    if df_master.empty:
        st.warning("The supplied scheduled route table could not be loaded.")
        return

    lookup_info = df_master.attrs
    st.caption(f"Route legs, departure/arrival times, TAT, and halting are derived from the uploaded RoutePathReportModel. Branch and RO labels: {lookup_info.get('branch_source') or 'branch list not available'}.")
    schedule_source = lookup_info.get('schedule_source', '')
    if schedule_source:
        if 'Bundled fallback schedule' in schedule_source:
            st.warning(f"Schedule source: {schedule_source}. Upload the latest National/Zonal Scheduled Route Master workbook in Data Management to refresh these rows.")
        else:
            st.caption(f"Schedule source: {schedule_source}")
    unmapped_count = int(df_master.get('RO', pd.Series(dtype=str)).astype(str).str.upper().eq('RO NOT MAPPED').sum())
    unmapped_count += int(df_master.get('Destination RO', pd.Series(dtype=str)).astype(str).str.upper().eq('RO NOT MAPPED').sum())
    if unmapped_count:
        st.warning(f"{unmapped_count} leg endpoints have no matching RO in the uploaded branch list. Check the branch codes or the RO & Branch List workbook.")

    branch_columns = ['From Branch', 'To Branch', 'Origin', 'Origin Branch', 'Destination', 'Destination Branch']
    branch_values = sorted({
        str(value).strip() for col in branch_columns if col in df_master.columns
        for value in df_master[col].dropna().tolist() if str(value).strip() and str(value).strip() not in ('-', 'nan', 'None')
    })
    filter_col, search_col = st.columns([1, 2])
    selected_branch = filter_col.selectbox("Branch", ["ALL BRANCHES"] + branch_values, key="schedule_branch_filter")
    search_route = search_col.text_input("Find a route", placeholder="Type a route path or branch code", key="schedule_route_search")

    visible = df_master.copy()
    if selected_branch != "ALL BRANCHES":
        branch_mask = pd.Series(False, index=visible.index)
        for col in branch_columns:
            if col in visible.columns:
                branch_mask |= visible[col].astype(str).str.casefold().eq(selected_branch.casefold())
        visible = visible[branch_mask].copy()
    if search_route.strip():
        q = search_route.strip()
        visible = visible[visible.astype(str).apply(
            lambda col: col.str.contains(q, case=False, regex=False, na=False)
        ).any(axis=1)].copy()

    route_path_col = get_col(visible, ['Route Path', 'Route'])
    origin_branch_col = get_col(visible, ['Origin Branch', 'From Branch', 'Origin'])
    origin_ro_col = get_col(visible, ['RO', 'Origin RO'])
    destination_ro_col = get_col(visible, ['Destination RO'])
    route_count = int(visible[route_path_col].nunique()) if route_path_col else 0
    branch_count = int(visible[origin_branch_col].nunique()) if origin_branch_col else 0
    unmapped_endpoints = 0
    for ro_col in [origin_ro_col, destination_ro_col]:
        if ro_col:
            unmapped_endpoints += int(
                visible[ro_col].fillna('').astype(str).str.strip().str.upper().isin(['RO NOT MAPPED', 'UNMAPPED']).sum()
            )
    schedule_fields = [col for col in ['Scheduled Departure Time', 'Scheduled Arrival Time'] if col in visible.columns]
    complete_schedule_rows = 0
    if schedule_fields:
        schedule_present = pd.DataFrame({
            col: visible[col].fillna('').astype(str).str.strip().str.upper().ne('')
            & ~visible[col].fillna('').astype(str).str.strip().str.upper().isin(['-', 'NAN', 'NONE'])
            for col in schedule_fields
        }, index=visible.index)
        complete_schedule_rows = int(schedule_present.all(axis=1).sum())
    schedule_insights = []
    if route_path_col and not visible.empty:
        route_counts = visible[route_path_col].dropna().astype(str).value_counts()
        if not route_counts.empty:
            top_route = route_counts.index[0].replace('`', '')
            schedule_insights.append(f"Highest leg volume: `{top_route}` has {int(route_counts.iloc[0]):,} visible legs.")
    if unmapped_endpoints:
        schedule_insights.append(f"{unmapped_endpoints:,} visible endpoints have no RO mapping and need a branch-list review.")
    elif not visible.empty:
        schedule_insights.append("All visible route endpoints have an RO mapping.")
    if schedule_fields:
        schedule_insights.append(
            f"{complete_schedule_rows:,} of {len(visible):,} visible legs have all available scheduled time fields filled."
        )
    render_powerbi_insights(
        'Scheduled Network Snapshot',
        [('Visible route legs', f'{len(visible):,}'), ('Route paths', f'{route_count:,}'),
         ('Origin branches', f'{branch_count:,}'), ('Unmapped endpoints', f'{unmapped_endpoints:,}')],
        schedule_insights,
        period_note='Signals follow the selected branch and route search.'
    )

    branch_label = selected_branch if selected_branch != "ALL BRANCHES" else "All Branches"
    safe_branch = re.sub(r'[^A-Za-z0-9_-]+', '_', branch_label).strip('_') or 'all_branches'

    poster_specs = [
        {
            'key': 'departure', 'tab': '🚚 Departure Poster', 'label': 'Scheduled Departure Poster',
            'columns': ['Route Code', 'Route Path', 'Legwise', 'Legs', 'RO', 'Origin Branch', 'Departure Route Day', 'Scheduled Departure Time'],
            'scope_columns': ['Origin', 'Origin Branch', 'From Branch'],
            'caption': 'Departure schedule from each route branch. Route Day is the same offset used by Vendor Performance.',
            'widths': {'Route Code': 12, 'Route Path': 28, 'Legwise': 11, 'Legs': 24, 'Origin RO': 16, 'Origin Branch': 28, 'Departure Route Day': 18, 'Scheduled Departure Time': 24},
            'paper_size': 8, 'landscape': True
        },
        {
            'key': 'arrival', 'tab': '🏁 Arrival Poster', 'label': 'Scheduled Arrival Poster',
            'columns': ['Route Code', 'Route Path', 'Legwise', 'Legs', 'Origin Branch', 'RO', 'Destination Branch', 'Destination RO', 'Arrival Route Day', 'Scheduled Arrival Time', 'Scheduled Driving Hours'],
            'scope_columns': ['Destination', 'Destination Branch', 'To Branch'],
            'caption': 'Arrival schedule at each destination branch, with route day and scheduled leg hours.',
            'widths': {'Route Code': 12, 'Route Path': 26, 'Legwise': 10, 'Legs': 21, 'Origin Branch': 22, 'Origin RO': 15, 'Destination Branch': 25, 'Destination RO': 18, 'Arrival Route Day': 18, 'Scheduled Arrival Time': 22, 'Scheduled Leg Hours': 20},
            'paper_size': 8, 'landscape': True
        },
        {
            'key': 'halting', 'tab': '⏱️ Halting Poster', 'label': 'Scheduled Halting Poster',
            'columns': ['Route Code', 'Route Path', 'Legwise', 'Legs', 'Origin Branch', 'RO', 'Departure Route Day', 'Scheduled Departure Time', 'Arrival Route Day', 'Scheduled Arrival Time', 'Scheduled Halting', 'Scheduled TAT Till Destination'],
            'scope_columns': ['Origin', 'Origin Branch', 'From Branch', 'Scheduled Halting'],
            'caption': 'Halting is the scheduled departure minus scheduled arrival at the origin branch; route TAT follows the existing processing calculation.',
            'widths': {'Route Code': 12, 'Route Path': 25, 'Legwise': 10, 'Legs': 20, 'Origin Branch': 21, 'Origin RO': 15, 'Departure Route Day': 18, 'Scheduled Departure Time': 22, 'Arrival Route Day': 18, 'Scheduled Arrival Time': 22, 'Scheduled Halting': 20, 'Scheduled TAT Till Destination': 24},
            'paper_size': 8, 'landscape': True
        }
    ]
    poster_tabs = st.tabs([spec['tab'] for spec in poster_specs])
    selected_key = _lookup_key(selected_branch)
    for poster_tab, spec in zip(poster_tabs, poster_specs):
        with poster_tab:
            poster_source = visible.copy()
            if selected_branch != 'ALL BRANCHES':
                branch_mask = pd.Series(False, index=poster_source.index)
                for col in spec['scope_columns']:
                    if col in poster_source.columns:
                        branch_mask |= poster_source[col].fillna('').astype(str).apply(_lookup_key).eq(selected_key)
                poster_source = poster_source[branch_mask].copy()

            poster = poster_source.reindex(columns=spec['columns']).fillna('')
            poster = poster.rename(columns={'RO': 'Origin RO', 'Scheduled Driving Hours': 'Scheduled Leg Hours'})
            st.caption(spec['caption'])
            if poster.empty:
                st.info(f"No {spec['label'].lower()} rows for {branch_label} with these filters.")
                continue
            render_centered_html_table(poster, height=400)
            file_stem = f"Scheduled_{spec['key'].title()}_Poster_{safe_branch}"
            _p_sig = (spec['key'], safe_branch, len(poster))
            _pc1, _pc2 = st.columns([1.6, 3.4])
            if _pc1.button(f"📥 Prepare {spec['label']} (Excel)", key=f"prep_srm_{spec['key']}_{safe_branch}", width="stretch", type="primary"):
                with st.spinner(f"Building {spec['label']}..."):
                    st.session_state[f"_srm_xl_{spec['key']}"] = (
                        _p_sig,
                        build_formatted_excel_bytes(
                            poster, spec['label'], f"{spec['label']} · {branch_label}",
                            width_overrides=spec['widths'], paper_size=spec['paper_size'], landscape=spec['landscape']
                        )
                    )
            if st.session_state.get(f"_srm_xl_{spec['key']}") and st.session_state[f"_srm_xl_{spec['key']}"][0] == _p_sig:
                _pc2.download_button(
                    f"⬇️ Download {spec['label']} (Excel)",
                    data=st.session_state[f"_srm_xl_{spec['key']}"][1],
                    file_name=f"{file_stem}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"schedule_poster_{spec['key']}_{safe_branch}"
                )

    master_columns = [
        'Route Code', 'RO', 'Origin', 'Origin Branch', 'Destination', 'Destination Branch', 'Destination RO',
        'Route Path', 'Legwise', 'Legs', 'Departure Route Day', 'Scheduled Departure Time',
        'Arrival Route Day', 'Scheduled Arrival Time',
        'Scheduled Driving Hours', 'Scheduled Halting', 'Scheduled TAT Till Destination'
    ]
    with st.expander("Full leg-wise route master preview", expanded=False):
        render_centered_html_table(visible.reindex(columns=master_columns).fillna(''), height=460)
# === [MODULE_END: Scheduled Route Master] ===

def get_overall_issue_query_url():
    try:
        return str(st.context.url)
    except Exception:
        return ''

# --------------------- Overall Issues: in-session drill-down and export ---------------------












def build_daily_overall_issues_excel_bytes(pack, report_title, focus="All Modules"):
    """Build styled, worst-first Escalation Excel Workbook scoped to the selected focus."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        sheets_plan = []
        if focus == "All Modules":
            sheets_plan.append(("1_Top_Priority_Actions", pack.get("top_actions", pd.DataFrame()), "generic"))
        if focus in ("All Modules", "Operations Only"):
            sheets_plan.extend([
                ("2_Zone_Escalations", pack.get("zone_summary", pd.DataFrame()), "generic"),
                ("3_RO_Escalations", pack.get("ro_summary", pd.DataFrame()), "generic"),
                ("4_Branch_Chronic_Repeats", pack.get("branch_repeat", pd.DataFrame()), "generic"),
                ("5_Branch_Route_Escalations", pack.get("branch_route_repeat", pd.DataFrame()), "generic"),
            ])
        if focus in ("All Modules", "Vendor Delays Only"):
            sheets_plan.extend([
                ("6_Vendor_Leg_Delays", pack.get("vendor_leg_repeat", pd.DataFrame()), "generic"),
                ("7_Vendor_Rollup", pack.get("vendor_rollup", pd.DataFrame()), "generic"),
            ])
        if focus in ("All Modules", "Payments Only"):
            sheets_plan.append(("8_Payment_Stuck_Audit", pack.get("payment_summary", pd.DataFrame()), "generic"))
        if focus in ("All Modules", "Utilization Only"):
            sheets_plan.append(("9_Utilization_Red_Flags", pack.get("utilization_summary", pd.DataFrame()), "generic"))

        written_any = False
        for sh_name, df_sh, stype in sheets_plan:
            if isinstance(df_sh, pd.DataFrame) and not df_sh.empty:
                write_styled_sheet_to_excel(writer, df_sh, sh_name, sheet_type=stype, preserve_order=True)
                written_any = True
        if focus in ("All Modules", "Operations Only") and not pack.get("ops_raw_exc", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, compact_detail_frame(pack["ops_raw_exc"], "ops_raw"), "10_Raw_Ops_Exceptions", sheet_type="ops_raw", preserve_order=True)
            written_any = True
        if focus in ("All Modules", "Vendor Delays Only") and not pack.get("ven_raw_exc", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, compact_detail_frame(pack["ven_raw_exc"], "ven_raw"), "11_Raw_Vendor_Delays", sheet_type="ven_raw", preserve_order=True)
            written_any = True
        if focus == "Payments Only" and not pack.get("pay_raw_exc", pd.DataFrame()).empty:
            write_styled_sheet_to_excel(writer, compact_detail_frame(pack["pay_raw_exc"], "pay_raw"), "12_Raw_Stuck_Bills", sheet_type="pay_raw", preserve_order=True)
            written_any = True
        if not written_any:
            write_styled_sheet_to_excel(writer, pd.DataFrame({"Status": ["No exceptions found for the selected filter."]}), "Summary", sheet_type="generic")
    return buf.getvalue()


def build_daily_overall_issues_email_text(pack, scope_label, dur_label, focus="All Modules"):
    """Ultra-crisp, 1-line-per-item English Escalation Brief for Email / WhatsApp."""
    lines = [f"Trackon Escalation Brief — {scope_label} ({dur_label})", ""]
    if focus in ("All Modules", "Operations Only"):
        br = pack.get("branch_repeat", pd.DataFrame())
        if not br.empty:
            lines.append("1. Top Branch Late Departures:")
            for _, r in br.head(5).iterrows():
                lines.append(f"  • {r['Escalation Remark']}")
            lines.append("")
        brr = pack.get("branch_route_repeat", pd.DataFrame())
        if not brr.empty:
            lines.append("2. Top Branch + Route Delays:")
            for _, r in brr.head(5).iterrows():
                lines.append(f"  • {r['Escalation Remark']}")
            lines.append("")
    if focus in ("All Modules", "Vendor Delays Only"):
        vl = pack.get("vendor_leg_repeat", pd.DataFrame())
        if not vl.empty:
            lines.append("3. Top Vendor Leg Delays:")
            for _, r in vl.head(5).iterrows():
                lines.append(f"  • {r['Escalation Remark']}")
            lines.append("")
    if focus in ("All Modules", "Payments Only"):
        ps = pack.get("payment_summary", pd.DataFrame())
        if not ps.empty:
            lines.append("4. Stuck Payment Bills:")
            for _, r in ps.head(5).iterrows():
                lines.append(f"  • {r['Escalation Remark']}")
            lines.append("")
    lines.append("Detailed Excel attached for immediate action.")
    lines.append("— Ajay Singh Rawat | Fleet Operations")
    return "\n".join(lines)






# === [MODULE_START: Executive Pulse] ===
def render_executive_pulse(data):
    """Morning 9 AM Command View: Data Freshness, Latest Day vs 7D Trend, Top Urgent Red Flags & 1-Click Brief."""
    st.markdown("## 🏠 Executive Morning Pulse")
    st.caption("Pan-India snapshot with live data freshness, Latest Day vs Last 7D trend, and top urgent red flags.")

    sla = get_sla_thresholds()
    ops_raw = data.get('Legwise_Processed_Data', pd.DataFrame()).copy()
    ven_raw = data.get('Vendor_Perf_Raw', pd.DataFrame()).copy()
    pay_raw = data.get('Payment_Raw', data.get('Master_Database', pd.DataFrame())).copy()
    cpk_raw = data.get('CPK_Raw_Data', pd.DataFrame()).copy()

    if not st.session_state.get('all_vendors', True):
        ops_raw = filter_df_by_user_vendors(ops_raw, 'VendorName')
        ven_raw = filter_df_by_user_vendors(ven_raw, 'VendorName')
        pay_raw = filter_df_by_user_vendors(pay_raw, 'Vendor Name')
        cpk_raw = filter_df_by_user_vendors(cpk_raw, 'VendorName')

    if not ven_raw.empty and 'LH Type' in ven_raw.columns:
        _nz_m = ven_raw['LH Type'].astype(str).isin(['National LH', 'Zonal LH'])
        if _nz_m.any():
            ven_raw = ven_raw[_nz_m].copy()
    pay_df = prepare_payment_dashboard_frame(pay_raw) if not pay_raw.empty else pd.DataFrame()

    if ops_raw.empty and ven_raw.empty and pay_df.empty and cpk_raw.empty:
        st.info("No processed data loaded yet. Upload raw Excel files in Data Management and press **🚀 PROCESS & REFRESH DATA**.")
        return

    today_d = get_ist_now().date()
    def _fresh_badge(frame, col_cands, label):
        if frame is None or frame.empty:
            return f"⚪ {label}: No Data"
        dc = get_col(frame, col_cands)
        if not dc:
            return f"🟡 {label}: {len(frame):,} rows"
        d_s = pd.to_datetime(frame[dc], dayfirst=True, errors='coerce').dropna()
        if d_s.empty:
            return f"🟡 {label}: {len(frame):,} rows"
        mx = d_s.max().date()
        age = max(0, (today_d - mx).days)
        ico = "🟢" if age <= 1 else ("🟡" if age <= 3 else "🔴")
        return f"{ico} **{label}:** till `{mx:%d %b %Y}` ({age}d old · {len(frame):,} rows)"

    f_cols = st.columns(4)
    f_cols[0].markdown(_fresh_badge(ops_raw, ['MCD_StartDate', 'Date'], "Operations"))
    f_cols[1].markdown(_fresh_badge(ven_raw, ['Date'], "Vendor SLA"))
    f_cols[2].markdown(_fresh_badge(pay_df, ['Base Date', 'Invoice Date'], "Payments"))
    f_cols[3].markdown(_fresh_badge(cpk_raw, ['Date'], "Utilization"))

    health_warns = []
    if not ops_raw.empty and 'Origin RO' in ops_raw.columns:
        _unm_ops = int(ops_raw['Origin RO'].fillna('').astype(str).str.upper().isin(['UNMAPPED', 'RO NOT MAPPED', '']).sum())
        if _unm_ops > 0:
            health_warns.append(f"**{_unm_ops:,}** Ops rows have unmapped Branch→RO (fix in sidebar *Custom Branch → RO Mapping*)")
    if not ops_raw.empty and '_OpsRemarkOutcome' in ops_raw.columns:
        _ms_ops = int(ops_raw['_OpsRemarkOutcome'].astype(str).eq('Missing Schedule').sum())
        if _ms_ops > 0:
            health_warns.append(f"**{_ms_ops:,}** Ops trips have Missing Schedule (update Route Master)")
    if health_warns:
        st.warning("⚠️ **Data Health Alert:** " + "  |  ".join(health_warns))

    st.markdown("---")

    ops_ot_all = ops_ot_last = ops_ld_all = ops_delta = 0.0
    ops_latest_lbl = "All Days"
    if not ops_raw.empty:
        if '_OpsRemarkOutcome' not in ops_raw.columns:
            ops_raw['_OpsRemarkOutcome'] = ops_remark_outcome_series(ops_raw)
        o_dt = pd.to_datetime(ops_raw.get('MCD_StartDate', pd.Series('', index=ops_raw.index)), dayfirst=True, errors='coerce').dt.date
        o_max = o_dt.dropna().max() if o_dt.notna().any() else None
        ops_ot_all = float(ops_raw['_OpsRemarkOutcome'].eq('Ontime Dep, Ontime Arr').mean() * 100.0)
        ops_ld_all = float(ops_raw['_OpsRemarkOutcome'].str.contains('Late Dep|No Departure', case=False, regex=True, na=False).mean() * 100.0)
        if o_max is not None:
            o_l7 = ops_raw[o_dt >= (o_max - datetime.timedelta(days=6))]
            o_1d = ops_raw[o_dt == o_max]
            ops_ot_last = float(o_1d['_OpsRemarkOutcome'].eq('Ontime Dep, Ontime Arr').mean() * 100.0) if not o_1d.empty else ops_ot_all
            o_l7_ot = float(o_l7['_OpsRemarkOutcome'].eq('Ontime Dep, Ontime Arr').mean() * 100.0) if not o_l7.empty else ops_ot_all
            ops_delta = ops_ot_last - o_l7_ot
            ops_latest_lbl = f"{o_max:%d %b}"
        else:
            ops_ot_last = ops_ot_all

    ven_ot_all = ven_delta = 0.0
    if not ven_raw.empty and 'Remark with 15 min waiver' in ven_raw.columns:
        v_dt = pd.to_datetime(ven_raw.get('Date', pd.Series('', index=ven_raw.index)), dayfirst=True, errors='coerce').dt.date
        v_max = v_dt.dropna().max() if v_dt.notna().any() else None
        ven_ot_all = float(ven_raw['Remark with 15 min waiver'].astype(str).eq('Ontime Arrival').mean() * 100.0)
        if v_max is not None:
            v_1d = ven_raw[v_dt == v_max]
            v_l7 = ven_raw[v_dt >= (v_max - datetime.timedelta(days=6))]
            v_1d_ot = float(v_1d['Remark with 15 min waiver'].astype(str).eq('Ontime Arrival').mean() * 100.0) if not v_1d.empty else ven_ot_all
            v_l7_ot = float(v_l7['Remark with 15 min waiver'].astype(str).eq('Ontime Arrival').mean() * 100.0) if not v_l7.empty else ven_ot_all
            ven_delta = v_1d_ot - v_l7_ot

    _ep_sig = (
        len(ops_raw), len(ven_raw), len(pay_df), len(cpk_raw),
        sla["util_red_pct"], sla["chronic_days"], sla["high_cpk"], sla["late_dep_esc_pct"],
        st.session_state.get('username', ''), st.session_state.get('all_vendors', True)
    )
    _ep_hit = st.session_state.get("_exec_pulse_pack_cache_v2")
    if isinstance(_ep_hit, tuple) and _ep_hit[0] == _ep_sig:
        pack = _ep_hit[1]
    else:
        pack = build_daily_overall_issues_pack(ops_raw, ven_raw, pay_df, cpk_raw, group_by_mode="RO-wise")
        st.session_state["_exec_pulse_pack_cache_v2"] = (_ep_sig, pack)
    pay_stuck_df = pack.get("pay_raw_exc", pd.DataFrame())
    pay_stuck_amt = float(pd.to_numeric(pay_stuck_df.get("Amount", 0), errors="coerce").fillna(0).sum()) if not pay_stuck_df.empty else 0.0
    util_df = pack.get("utilization_summary", pd.DataFrame())
    util_under = int(util_df["Utilization Class"].astype(str).str.contains("Underutilized", na=False).sum()) if not util_df.empty else 0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric(f"Ops On-Time ({ops_latest_lbl})", f"{ops_ot_last:.1f}%" if not ops_raw.empty else "—", delta=f"{ops_delta:+.1f}% vs 7D avg" if not ops_raw.empty else None)
    ops_ll_all = float(ops_raw['_OpsRemarkOutcome'].eq('Late Dep, Late Arr').mean() * 100.0) if not ops_raw.empty else 0.0
    k2.metric("Late Dep, Late Arr", f"{ops_ll_all:.1f}%" if not ops_raw.empty else "—", delta=f"{len(pack.get('branch_repeat', pd.DataFrame()))} branches affected", delta_color="off")
    k3.metric("Vendor On-Time SLA", f"{ven_ot_all:.1f}%" if not ven_raw.empty else "—", delta=f"{ven_delta:+.1f}% latest vs 7D" if not ven_raw.empty else None)
    k4.metric("Stuck Payment Bills", f"{len(pay_stuck_df):,}", delta=f"₹{pay_stuck_amt/1e7:.2f} Cr pending", delta_color="off")
    k5.metric(f"Routes < {int(sla['util_red_pct'])}% Util", f"{util_under:,}", delta=f"of {len(util_df):,} routes", delta_color="off")

    st.markdown(f"### 🚨 Top Urgent Actions Today (Chronic ≥{sla['chronic_days']}d · Util <{int(sla['util_red_pct'])}% · CPK >₹{sla['high_cpk']:.1f})")
    render_centered_html_table(pack.get("top_actions", pd.DataFrame()), height=380, show_grand_total=False, csv_filename="Morning_Pulse_Urgent_Actions.csv")

    p_c1, p_c2 = st.columns(2)
    with p_c1:
        st.markdown("### 🏢 Worst ROs (Ops Exceptions)")
        render_centered_html_table(pack.get("ro_summary", pd.DataFrame()).head(10), height=340, csv_filename="Pulse_Worst_ROs.csv")
    with p_c2:
        st.markdown("### 🚚 Worst Vendor Legs (Delays)")
        render_centered_html_table(pack.get("vendor_leg_repeat", pd.DataFrame()).head(10), height=340, csv_filename="Pulse_Worst_Vendor_Legs.csv")

    with st.expander("📲 1-Click Copy Morning WhatsApp Brief", expanded=False):
        brief_txt = build_daily_overall_issues_email_text(pack, "Pan-India Pulse", f"As of {get_ist_now():%d %b %Y}", focus="All Modules")
        st.text_area("Copy for Morning Leadership Group:", value=brief_txt, height=230, key="pulse_wa_brief")
# === [MODULE_END: Executive Pulse] ===




# ==========================================
# 7C. ADMIN-ONLY LIFETIME FOCUS & TASK PROGRESS HUB
# ==========================================
ADMIN_TASK_CATEGORIES = [
    "📡 GPS & FleetX",
    "🚛 Linehaul Placement",
    "💰 Billing & Held Invoices",
    "📋 MCD Compliance",
    "🔥 Vendor Escalation",
    "📉 CPK / Util & Cost Opt",
    "💻 Dashboard & Automation",
    "📞 RO / Leadership Call",
    "📌 General / Personal"
]

ADMIN_TASK_PRIORITIES = [
    "🔴 P1 - Urgent",
    "🟠 P2 - High",
    "🟡 P3 - Medium",
    "🟢 P4 - Low"
]

ADMIN_TASK_STATUSES = [
    "Not Started",
    "In Progress",
    "Waiting on RO/Vendor",
    "Blocked",
    "Completed"
]

ADMIN_TASK_SLOTS = [
    "🌅 Morning (9-12)",
    "☀️ Afternoon (12-4)",
    "🌆 Evening (4-8)",
    "⏰ Anytime"
]

ADMIN_TASK_RECURRENCES = [
    "One-Time",
    "Daily",
    "Weekly (Mon)",
    "Weekly (Tue)",
    "Weekly (Mon & Tue)",
    "Weekly (Fri)",
    "Monthly"
]

ADMIN_ROUTINE_PACKS = {
    "🌅 Daily Transport & GPS Morning Pack": [
        {"title": "FleetX & GPS Offline Vehicles Audit (All 4 Accounts)", "category": "📡 GPS & FleetX", "priority": "🔴 P1 - Urgent", "slot": "🌅 Morning (9-12)", "recurrence": "Daily", "entity": "Pan-India Fleet", "next_action": "Flag offline GPS vehicles & share list with vendors/ROs"},
        {"title": "Scheduled Linehaul Vehicle Placement & Dispatch Check", "category": "🚛 Linehaul Placement", "priority": "🔴 P1 - Urgent", "slot": "🌅 Morning (9-12)", "recurrence": "Daily", "entity": "National & Zonal LH", "next_action": "Verify 100% scheduled placements & escalate gaps"},
        {"title": "Yesterday Late Departures & Chronic Branch Review", "category": "🔥 Vendor Escalation", "priority": "🟠 P2 - High", "slot": "🌅 Morning (9-12)", "recurrence": "Daily", "entity": "Chronic Branches", "next_action": "Send crisp escalation brief to worst ROs & vendors"},
        {"title": "Pending MCD Creation & Closure Compliance Check", "category": "📋 MCD Compliance", "priority": "🟠 P2 - High", "slot": "☀️ Afternoon (12-4)", "recurrence": "Daily", "entity": "All Hubs", "next_action": "Chase hubs with open/missing MCD entries before billing lock"}
    ],
    "📞 Mon/Tue Regional Billing & Payment Pack": [
        {"title": "Regional Billing Call (West / South / East / North Zones)", "category": "📞 RO / Leadership Call", "priority": "🔴 P1 - Urgent", "slot": "☀️ Afternoon (12-4)", "recurrence": "Weekly (Mon & Tue)", "entity": "All Zones ROs", "next_action": "Review held bills, MCD gaps & clear revert remarks"},
        {"title": "Vendor Held Invoices & Draft / Finance Hold Reconciliation", "category": "💰 Billing & Held Invoices", "priority": "🔴 P1 - Urgent", "slot": "☀️ Afternoon (12-4)", "recurrence": "Weekly (Mon & Tue)", "entity": "Transport Vendors", "next_action": "Resolve Draft & Finance Hold bills >5 days pending"},
        {"title": "Deduction / Penalty Credit Note Verification", "category": "💰 Billing & Held Invoices", "priority": "🟡 P3 - Medium", "slot": "🌆 Evening (4-8)", "recurrence": "Weekly (Tue)", "entity": "Cost Control", "next_action": "Verify SLA penalty / missing MCD deductions before approval"}
    ],
    "📉 Weekly CPK, Utilization & Automation Pack": [
        {"title": "Underutilized Routes (<60%) & High CPK Audit", "category": "📉 CPK / Util & Cost Opt", "priority": "🟠 P2 - High", "slot": "☀️ Afternoon (12-4)", "recurrence": "Weekly (Fri)", "entity": "National & Zonal", "next_action": "Identify downsizing / route consolidation savings for leadership"},
        {"title": "Upload Latest Raw Files & Sync 7-Day Cloud Snapshot", "category": "💻 Dashboard & Automation", "priority": "🟠 P2 - High", "slot": "🌅 Morning (9-12)", "recurrence": "Daily", "entity": "Trackon Command Center", "next_action": "Bulk upload raw files, refresh & verify Cloud Sync green tick"}
    ]
}

# === [MODULE_START: Admin Task & Focus Hub] ===
def _next_recurrence_due_date(curr_due_str, recurrence_label, today_d):
    try:
        base_d = datetime.date.fromisoformat(str(curr_due_str)[:10])
    except Exception:
        base_d = today_d
    ref_d = max(base_d, today_d)
    if recurrence_label == "Daily":
        return (ref_d + datetime.timedelta(days=1)).isoformat()
    if recurrence_label == "Weekly (Mon)":
        days_ahead = (0 - ref_d.weekday()) % 7 or 7
        return (ref_d + datetime.timedelta(days=days_ahead)).isoformat()
    if recurrence_label == "Weekly (Tue)":
        days_ahead = (1 - ref_d.weekday()) % 7 or 7
        return (ref_d + datetime.timedelta(days=days_ahead)).isoformat()
    if recurrence_label == "Weekly (Mon & Tue)":
        if ref_d.weekday() == 0:
            return (ref_d + datetime.timedelta(days=1)).isoformat()
        days_ahead = (0 - ref_d.weekday()) % 7 or 7
        return (ref_d + datetime.timedelta(days=days_ahead)).isoformat()
    if recurrence_label == "Weekly (Fri)":
        days_ahead = (4 - ref_d.weekday()) % 7 or 7
        return (ref_d + datetime.timedelta(days=days_ahead)).isoformat()
    if recurrence_label == "Monthly":
        y, m = ref_d.year, ref_d.month + 1
        if m > 12:
            y, m = y + 1, 1
        day = min(ref_d.day, 28)
        return datetime.date(y, m, day).isoformat()
    return None

def _spawn_recurring_task_if_needed(store, completed_task, today_d):
    rec = str(completed_task.get("recurrence", "One-Time")).strip()
    if not rec or rec == "One-Time":
        return False
    next_due = _next_recurrence_due_date(completed_task.get("due_date", today_d.isoformat()), rec, today_d)
    if not next_due:
        return False
    t_low = str(completed_task.get("title", "")).strip().lower()
    for existing in store["tasks"]:
        if existing.get("status") != "Completed" and str(existing.get("title", "")).strip().lower() == t_low and str(existing.get("due_date", "")) == next_due:
            return False
    seq = int(store.get("seq", len(store["tasks"]) + 1))
    new_task = {
        "id": f"T-{seq:04d}",
        "title": completed_task.get("title", ""),
        "category": completed_task.get("category", ADMIN_TASK_CATEGORIES[0]),
        "priority": completed_task.get("priority", "🟠 P2 - High"),
        "status": "Not Started",
        "progress": 0,
        "due_date": next_due,
        "time_slot": completed_task.get("time_slot", ADMIN_TASK_SLOTS[0]),
        "entity": completed_task.get("entity", ""),
        "follow_up_with": completed_task.get("follow_up_with", ""),
        "recurrence": rec,
        "pinned": bool(completed_task.get("pinned", False)),
        "next_action": completed_task.get("next_action", ""),
        "remarks": "",
        "created_at": get_ist_now().strftime("%Y-%m-%d %H:%M"),
        "updated_at": get_ist_now().strftime("%Y-%m-%d %H:%M"),
        "completed_at": ""
    }
    store["tasks"].insert(0, new_task)
    store["seq"] = seq + 1
    return True

def _compute_admin_task_streak(tasks, today_d):
    done_dates = set()
    for t in tasks:
        if t.get("status") == "Completed" and t.get("completed_at"):
            try:
                done_dates.add(datetime.date.fromisoformat(str(t["completed_at"])[:10]))
            except Exception:
                pass
    if not done_dates:
        return 0
    cursor = today_d if today_d in done_dates else (today_d - datetime.timedelta(days=1))
    streak = 0
    while cursor in done_dates:
        streak += 1
        cursor -= datetime.timedelta(days=1)
    return streak

def build_admin_tasks_summary_df(tasks, group_mode, today_d):
    """Build dynamic grouped summary (Category / Status / Priority / Entity / Month) with worst-first sorting."""
    if not tasks:
        return pd.DataFrame()
    df = pd.DataFrame(tasks)
    df['_due'] = pd.to_datetime(df.get('due_date', ''), errors='coerce').dt.date
    df['_is_done'] = df['status'].eq('Completed').astype(int)
    df['_is_open'] = (~df['status'].eq('Completed')).astype(int)
    df['_is_over'] = ((df['_is_open'] == 1) & df['_due'].notna() & (df['_due'] < today_d)).astype(int)
    df['_is_today'] = ((df['_is_open'] == 1) & df['_due'].notna() & (df['_due'] == today_d)).astype(int)
    df['_is_wait'] = df['status'].isin(['Waiting on RO/Vendor', 'Blocked']).astype(int)
    df['_prog'] = pd.to_numeric(df.get('progress', 0), errors='coerce').fillna(0).clip(0, 100)

    if group_mode == "Category-wise":
        g_col, lbl = "category", "Category"
    elif group_mode == "Priority-wise":
        g_col, lbl = "priority", "Priority"
    elif group_mode == "Status-wise":
        g_col, lbl = "status", "Status"
    elif group_mode == "RO / Vendor / Entity-wise":
        df['_ent_clean'] = df.get('entity', pd.Series('', index=df.index)).fillna('').astype(str).str.strip().replace({'': 'Unassigned'})
        g_col, lbl = "_ent_clean", "RO / Vendor / Entity"
    else:
        df['_month'] = pd.to_datetime(df.get('due_date', ''), errors='coerce').dt.strftime('%b-%Y').fillna('No Date')
        g_col, lbl = "_month", "Month"

    rows = []
    for key_v, grp in df.groupby(g_col, dropna=False):
        tot = len(grp)
        done_c = int(grp['_is_done'].sum())
        open_c = int(grp['_is_open'].sum())
        over_c = int(grp['_is_over'].sum())
        tod_c = int(grp['_is_today'].sum())
        wait_c = int(grp['_is_wait'].sum())
        avg_p = float(grp['_prog'].mean()) if tot else 0.0
        health = "🔴 Overdue" if over_c > 0 else ("🟡 Active" if open_c > 0 else "🟢 All Done")
        rows.append({
            lbl: str(key_v),
            "Total Tasks": tot,
            "Open": open_c,
            "Overdue": over_c,
            "Due Today": tod_c,
            "Waiting / Blocked": wait_c,
            "Completed": format_pct_cnt(done_c, tot),
            "Avg Progress %": f"{avg_p:.0f}%",
            "Health": health,
            "_s1": over_c, "_s2": tod_c, "_s3": open_c
        })
    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values(by=['_s1', '_s2', '_s3', 'Total Tasks'], ascending=[False, False, False, False]).drop(columns=['_s1', '_s2', '_s3']).reset_index(drop=True)
    return out

def build_admin_tasks_excel_bytes(tasks, today_d):
    """Generate a polished 5-sheet lifetime Task & Progress Excel Workbook."""
    buf = io.BytesIO()
    cat_sum = build_admin_tasks_summary_df(tasks, "Category-wise", today_d)
    pri_sum = build_admin_tasks_summary_df(tasks, "Priority-wise", today_d)
    df_all = pd.DataFrame(tasks) if tasks else pd.DataFrame()

    display_cols = [
        'id', 'priority', 'category', 'title', 'status', 'progress',
        'due_date', 'time_slot', 'entity', 'follow_up_with', 'recurrence',
        'next_action', 'remarks', 'completed_at', 'updated_at'
    ]
    rename_map = {
        'id': 'Task ID', 'priority': 'Priority', 'category': 'Category',
        'title': 'Task Title', 'status': 'Status', 'progress': 'Progress %',
        'due_date': 'Due Date', 'time_slot': 'Time Slot', 'entity': 'RO / Vendor / Vehicle',
        'follow_up_with': 'Follow-Up With', 'recurrence': 'Recurrence',
        'next_action': 'Next Action', 'remarks': 'Remarks',
        'completed_at': 'Completed At', 'updated_at': 'Last Updated'
    }

    def _clean_sub(sub):
        if sub.empty:
            return pd.DataFrame(columns=list(rename_map.values()))
        cols = [c for c in display_cols if c in sub.columns]
        return sub[cols].rename(columns=rename_map).reset_index(drop=True)

    active_df = _clean_sub(df_all[~df_all['status'].eq('Completed')]) if not df_all.empty else _clean_sub(pd.DataFrame())
    waiting_df = _clean_sub(df_all[df_all['status'].isin(['Waiting on RO/Vendor', 'Blocked'])]) if not df_all.empty else _clean_sub(pd.DataFrame())
    done_df = _clean_sub(df_all[df_all['status'].eq('Completed')]) if not df_all.empty else _clean_sub(pd.DataFrame())

    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        write_styled_sheet_to_excel(writer, cat_sum, '1_Category_Summary', sheet_type="generic", preserve_order=True)
        write_styled_sheet_to_excel(writer, pri_sum, '2_Priority_Summary', sheet_type="generic", preserve_order=True)
        write_styled_sheet_to_excel(writer, active_df, '3_Active_Tasks', sheet_type="generic", preserve_order=True)
        write_styled_sheet_to_excel(writer, waiting_df, '4_Waiting_Followups', sheet_type="generic", preserve_order=True)
        write_styled_sheet_to_excel(writer, done_df, '5_Completed_Archive', sheet_type="generic", preserve_order=True)
    return buf.getvalue()

def build_admin_eod_brief_text(tasks, today_d):
    """Crisp EOD / Morning Status Brief for WhatsApp or Email."""
    today_iso = today_d.isoformat()
    done_today = [t for t in tasks if t.get("status") == "Completed" and str(t.get("completed_at", "")).startswith(today_iso)]
    in_prog = [t for t in tasks if t.get("status") == "In Progress"]
    waiting = [t for t in tasks if t.get("status") in ("Waiting on RO/Vendor", "Blocked")]
    overdue = []
    for t in tasks:
        if t.get("status") != "Completed":
            try:
                if datetime.date.fromisoformat(str(t.get("due_date", ""))[:10]) < today_d:
                    overdue.append(t)
            except Exception:
                pass

    lines = [f"Trackon Fleet Ops — Daily Task Update ({today_d:%d %b %Y})", ""]
    lines.append(f"✅ Completed Today ({len(done_today)}):")
    if done_today:
        for t in done_today[:10]:
            ent = f" [{t['entity']}]" if t.get("entity") else ""
            lines.append(f"  • {t['title']}{ent}")
    else:
        lines.append("  • (None logged yet today)")
    lines.append("")

    lines.append(f"⚡ In Progress ({len(in_prog)}):")
    if in_prog:
        for t in in_prog[:8]:
            ent = f" [{t['entity']}]" if t.get("entity") else ""
            lines.append(f"  • {t['title']}{ent} — {int(t.get('progress', 0))}% | Next: {t.get('next_action') or 'Continue'}")
    else:
        lines.append("  • None")
    lines.append("")

    if waiting:
        lines.append(f"⏳ Waiting on RO / Vendor ({len(waiting)}):")
        for t in waiting[:8]:
            fw = f" (Pending with: {t['follow_up_with']})" if t.get("follow_up_with") else ""
            lines.append(f"  • {t['title']}{fw}")
        lines.append("")

    if overdue:
        lines.append(f"🔴 Overdue Priority Items ({len(overdue)}):")
        for t in overdue[:6]:
            lines.append(f"  • {t['title']} (Due: {t.get('due_date', '')})")
        lines.append("")

    lines.append("— Ajay Singh Rawat | Fleet Operations")
    return "\n".join(lines)



LD_MICRO_LESSON_LIBRARY = {
    "Practice 5 concise status-update sentences (No filler words, direct numbers first)": {
        "mins": 10,
        "hinglish_concept": "Senior leadership (CEO/AVP) ko lambi kahani nahi, pehle exact number aur action chahiye. 'Actually sir, basically...' jaise filler words hata kar **Number → Root Cause → Action → Timeline** bolna seekh.",
        "trackon_example": (
            "❌ Weak: 'Sir actually yesterday some vehicles got delayed in North because of loading issue, we are checking.'\n"
            "✅ Crisp Leadership Style:\n"
            "1. 'Sir, National Linehaul on-time departure was 88% yesterday; 4 trips delayed at DELAP due to late bag handover.'\n"
            "2. 'Cost per kg dropped from ₹4.85 to ₹4.62 after consolidating Attibele into Makali hub.'\n"
            "3. 'Three Fleetx GPS units are offline since 14 Nov; escalation mail is sent to Vivek with a 4 PM deadline.'\n"
            "4. 'Payment hold of ₹14,380 for KA09D1386 is reconciled and submitted for one-time approval by 30 Nov.'\n"
            "5. 'Bhiwandi SXL placement is 50% done; vehicle number will be confirmed by 5:30 PM today.'"
        ),
        "practice_drill": "Aaj ke apne kisi bhi 1 pending task (e.g. Bhiwandi SXL ya SDS Transport) par neeche **1 crisp English line** likh (Number + Status + Timeline) aur 2 baar zor se bol.",
        "cheat_sheet": "Formula: [Metric/Entity] + [Exact Number/Status] + [Reason in 4 words] + [Next Action & Time]."
    },
    "Rehearse 2-minute National Linehaul cost & utilization review pitch for CEO/AVP": {
        "mins": 15,
        "hinglish_concept": "2-minute CEO review pitch hamesha 3 parts mein honi chahiye: **1) Headline (30s)** — total cost, weight, CPK, util %; **2) Top 2 Wins + Top 2 Leakages (60s)**; **3) Next Week Action Plan (30s)**.",
        "trackon_example": (
            "🎤 2-Min Script Template:\n"
            "• Headline: 'Sir, this month we ran [X] National trips carrying [Y] MT at [Z]% utilization and ₹[CPK]/kg.'\n"
            "• Win: 'Hub consolidation and route clubbing saved ₹[Amount] Lakhs on [Route].'\n"
            "• Leakage: 'Two corridors ([Route A], [Route B]) are below 60% utilization; we are evaluating downsizing from 22 ft to 19 ft.'\n"
            "• Close: 'By Friday, we will share revised vendor quotes and close pending GPS billing recoveries.'"
        ),
        "practice_drill": "Apne pichhle executive review ka 1 win aur 1 leakage yaad kar, aur neeche 4 bullet lines mein English pitch likh kar 90 seconds mein padh.",
        "cheat_sheet": "Never read raw Excel rows to CEO. Always lead with: Headline → Variance → Action."
    },
    "Learn 10 polite escalation phrases for RO & Vendor calls (e.g. 'Could you please expedite...')": {
        "mins": 10,
        "hinglish_concept": "RO ya Vendor se kaam jaldi nikalwana ho toh gusse ki jagah **firm + polite** English phrases use karne se response fast aata hai aur mail trail professional lagta hai.",
        "trackon_example": (
            "📞 10 Ready-to-Use Phrases:\n"
            "1. 'Could you please expedite this by 5 PM today?'\n"
            "2. 'Requesting your urgent confirmation on vehicle placement.'\n"
            "3. 'This is impacting our National Linehaul SLA; kindly prioritize.'\n"
            "4. 'As discussed on call, please share the revised invoice by EOD.'\n"
            "5. 'Gentle reminder — this has been pending since [Date].'\n"
            "6. 'Kindly help us close this on priority to avoid billing hold.'\n"
            "7. 'Could you confirm the exact ETA so I can update leadership?'\n"
            "8. 'We noticed a variance of [X] km; please verify and revert.'\n"
            "9. 'Appreciate your quick support on this.'\n"
            "10. 'Let us align on a concrete timeline today.'"
        ),
        "practice_drill": "Inmein se 3 phrases choose kar aur apne aaj ke `Waiting on RO/Vendor` task (e.g. Vivek / MUMRO) ke liye ek 2-line polite follow-up message likh.",
        "cheat_sheet": "Polite + Specific Time ('by 5 PM today') = 3x faster replies than 'ASAP'."
    },
    "Record a 60-second voice summary of today's Fleet Exceptions & review clarity": {
        "mins": 10,
        "hinglish_concept": "Roz sirf 60 second apni awaaz mein aaj ka ops update bol kar sunne se confidence aur fluency dono 2 hafte mein visibly improve ho jate hain.",
        "trackon_example": (
            "🎙️ 60-Second Structure:\n"
            "• 0–15s: 'Good evening, quick update on today's fleet operations.'\n"
            "• 15–35s: Top 2 exceptions (e.g. 'Late departure at DELAP, GPS offline on 2 vehicles').\n"
            "• 35–50s: Action taken ('Called vendor, backup vehicle arranged').\n"
            "• 50–60s: 'Will share final closure by 10 AM tomorrow. Thank you.'"
        ),
        "practice_drill": "Phone ka voice recorder khol, upar ke 4 points 60 second mein bol, aur sun kar note kar: speed theek thi? 'umm/actually' kitni baar aaya?",
        "cheat_sheet": "Slow down by 15% when speaking numbers — clarity beats speed every time."
    },
    "Master crisp email replies (Acknowledge -> Verify -> Action -> Timeline)": {
        "mins": 10,
        "hinglish_concept": "Har corporate email ka 4-step golden structure hota hai: **Acknowledge** (noted) → **Verify** (checked data) → **Action** (kya kiya) → **Timeline** (kab tak close hoga).",
        "trackon_example": (
            "✉️ Sample 4-Line Email:\n"
            "Hi Sir,\n"
            "Noted. We cross-verified GPS vs odometer logs for KA09D1386 across Aug–Oct 2026 (1,438 extra km, ₹14,380).\n"
            "Power-disconnect issue has been escalated to Fleetx team for resolution.\n"
            "Requesting one-time approval by 30 Nov 2026 to clear the pending invoice.\n"
            "Regards, Ajay"
        ),
        "practice_drill": "Apne inbox ka koi 1 pending mail soch aur uska 4-line reply (Acknowledge → Verify → Action → Timeline) neeche practice box mein likh.",
        "cheat_sheet": "Ideal corporate email = 4 to 6 lines max. Details go in table/attachment."
    },
    "Build 1 in-memory Scripting.Dictionary VBA lookup macro (zero VLOOKUP lag)": {
        "mins": 15,
        "hinglish_concept": "4 Lakh rows par Excel 2013 mein `VLOOKUP` sheet ko hang kar deta hai. `Scripting.Dictionary` + Variant Array use karne par wahi lookup **2 second** mein ho jata hai!",
        "trackon_example": (
            '```vba\n'
            'Sub FastDictLookup()\n'
            '    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")\n'
            '    Dim arrM As Variant, arrD As Variant, i As Long\n'
            '    arrM = Sheets("Master").Range("A2:B10000").Value\n'
            '    For i = 1 To UBound(arrM, 1)\n'
            '        dict(UCase(Trim(arrM(i, 1)))) = arrM(i, 2)\n'
            '    Next i\n'
            '    arrD = Sheets("Data").Range("A2:C400000").Value\n'
            '    For i = 1 To UBound(arrD, 1)\n'
            '        If dict.Exists(UCase(Trim(arrD(i, 1)))) Then arrD(i, 3) = dict(UCase(Trim(arrD(i, 1))))\n'
            '    Next i\n'
            '    Sheets("Data").Range("A2:C400000").Value = arrD\n'
            'End Sub\n'
            '```'
        ),
        "practice_drill": "Upar ke 3 steps yaad kar: (1) Master range ko Array mein load → Dictionary banao, (2) Data range ko Array mein loop karo, (3) Ek hi line mein wapas sheet par write karo.",
        "cheat_sheet": "Rule: Never read/write cells inside a 400k loop. Always use Variant Arrays + Scripting.Dictionary."
    },
    "Use Power Query to clean & append 3 monthly CSV/Excel exports in 1 click": {
        "mins": 15,
        "hinglish_concept": "Har mahine 3 files manually copy-paste karne ki jagah Power Query ka **From Folder → Combine & Transform** use kar — agle mahine bas nayi file folder mein daal aur **Refresh All** daba!",
        "trackon_example": (
            "Steps in Excel 2013 (Power Query Add-in):\n"
            "1. Power Query → From File → From Folder → apna monthly folder select kar.\n"
            "2. Filter `.xlsx` files → Combine Files par click kar.\n"
            "3. Clean steps lagao: Trim/Uppercase VehicleNo, Change Type (Date, Decimal), Remove Blank Rows.\n"
            "4. Close & Load To → Only Create Connection / PivotTable Report."
        ),
        "practice_drill": "Apne agle 3-month CPK/Billing folder ke liye 4 cleaning steps list kar jo tu Power Query mein automate karega.",
        "cheat_sheet": "Power Query steps record once, replay forever on 1 click Refresh."
    },
    "Master SUMIFS / IFERROR / dynamic Named Ranges compatible with Excel 2013": {
        "mins": 10,
        "hinglish_concept": "Excel 2013 mein `XLOOKUP` ya `FILTER` nahi chalta, isliye `SUMIFS`, `COUNTIFS`, `INDEX/MATCH` aur `IFERROR` sabse reliable aur fast formulas hain.",
        "trackon_example": (
            "• Weighted CPK (Zero Div/0 Error): `=IFERROR(SUMIFS(CostCol, ROCol, A2) / SUMIFS(WtCol, ROCol, A2), 0)`\n"
            "• Utilization %: `=IFERROR(SUMIFS(WtCol, RouteCol, A2) / SUMIFS(CapCol, RouteCol, A2), 0)`\n"
            '• Safe Lookup (Excel 2013): `=IFERROR(INDEX(Master!$B$2:$B$5000, MATCH(A2, Master!$A$2:$A$5000, 0)), "UNMAPPED")`'
        ),
        "practice_drill": "CPK aur Util % ke liye upar wala `IFERROR(SUMIFS(...)/SUMIFS(...), 0)` formula neeche practice box mein bina dekhe likh kar verify kar.",
        "cheat_sheet": "Always wrap division in IFERROR(..., 0) so Pivot/Charts never break on 0 weight."
    },
    "Practice Conditional Formatting rules (<60% Red, 60-80% Amber, >=80% Green)": {
        "mins": 10,
        "hinglish_concept": "Management sheet par aankh padte hi problem dikhni chahiye: **<60% Red** (action needed), **60–80% Amber** (watch), **>=80% Green** (healthy).",
        "trackon_example": (
            "Excel 2013 → Home → Conditional Formatting → Highlight Cell Rules:\n"
            "1. Less Than `0.60` → Light Red Fill, Dark Red Text (`#FCE1E1` / `#8A1C1C`)\n"
            "2. Between `0.60` and `0.799` → Soft Yellow Fill (`#FFF3CD` / `#856404`)\n"
            "3. Greater Than or Equal To `0.80` → Soft Green Fill (`#D4EDDA` / `#155724`)"
        ),
        "practice_drill": "Yaad rakhna: agar cell `%` formatted hai toh Excel mein 60% = `0.6`, `60` nahi! Is mistake ko avoid karna hai.",
        "cheat_sheet": "Percentage cells store 0.60, not 60. Always test rule on 59%, 60%, and 80%."
    },
    "Write a clean Pandas groupby + agg pipeline with weighted utilization & CPK": {
        "mins": 15,
        "hinglish_concept": "Kabhi bhi Utilization % ya CPK ka simple `.mean()` mat lena — hamesha **Weighted** nikalo: `Total_Wt / Total_Cap` aur `Total_Cost / Total_Wt`!",
        "trackon_example": (
            "```python\n"
            "summary = (\n"
            "    df.groupby(['Origin_RO', 'Route_Pair'], as_index=False)\n"
            "      .agg(Trips=('Trips', 'sum'), Wt=('Wt', 'sum'), Cap=('Cap', 'sum'), Cost=('Cost', 'sum'))\n"
            "      .assign(\n"
            "          Util_Pct=lambda d: (d['Wt'] / d['Cap'].replace(0, np.nan) * 100).fillna(0).round(1),\n"
            "          CPK=lambda d: (d['Cost'] / d['Wt'].replace(0, np.nan)).fillna(0).round(2)\n"
            "      )\n"
            "      .sort_values('Util_Pct', ascending=True)\n"
            ")\n"
            "```"
        ),
        "practice_drill": "Soch: agar Trip 1 mein 100kg/1000kg (10%) aur Trip 2 mein 9000kg/10000kg (90%) hai, toh simple average 50% galat hai — asli weighted util `(9100/11000)=82.7%` hai!",
        "cheat_sheet": "Weighted Ratio = Sum(Numerator) / Sum(Denominator). Never average percentages."
    },
    "Automate a repetitive Excel report using XlsxWriter with native formulas": {
        "mins": 15,
        "hinglish_concept": "XlsxWriter mein static values ki jagah `write_formula()` se real Excel SUM/division formulas daalne par CEO/Finance sheet mein number edit karte hi totals live update hote hain.",
        "trackon_example": (
            "```python\n"
            "ws.write_formula(last_row, 3, f'=SUM(D2:D{last_row})', total_fmt)\n"
            "ws.write_formula(last_row, 4, f'=IFERROR(C{last_row+1}/B{last_row+1}, 0)', pct_fmt)\n"
            "ws.autofilter(0, 0, last_row - 1, ncols - 1)\n"
            "ws.freeze_panes(1, 0)\n"
            "```"
        ),
        "practice_drill": "Apne kisi 1 daily Excel report ka naam soch aur note kar ki usmein kaunse 3 columns mein live Excel formulas hone chahiye.",
        "cheat_sheet": "Always add autofilter + freeze_panes + fit_to_pages(1, 0) for print-ready reports."
    },
    "Understand GitHub Actions cron jobs & Streamlit Secrets management": {
        "mins": 10,
        "hinglish_concept": "GitHub Actions **UTC time** par chalta hai (IST = UTC + 5:30). Aur API keys / tokens kabhi code mein nahi likhte — hamesha `st.secrets` ya GitHub Repo Secrets mein rakhte hain.",
        "trackon_example": (
            "⏰ IST → UTC Cron Cheat Sheet:\n"
            "• 9:00 AM IST  → `30 3 * * *`\n"
            "• 2:00 PM IST  → `30 8 * * *`\n"
            "• 6:00 PM IST  → `30 12 * * *`\n"
            "• Safe Read in Python: `token = st.secrets.get('GITHUB_TOKEN', '')`"
        ),
        "practice_drill": "Calculate kar: agar subah **8:30 AM IST** par scraper chalana ho toh UTC cron kya hoga? (Answer: `0 3 * * *`).",
        "cheat_sheet": "IST minus 5 hrs 30 mins = UTC. Always add `workflow_dispatch:` for manual test button."
    },
    "Practice Playwright / PDFPlumber scraping error handling & retries": {
        "mins": 15,
        "hinglish_concept": "Fleetx jaise portals kabhi slow load hote hain — `wait_for_selector(timeout=30000)` + 3-attempt `for attempt in range(3): try ... except` loop lagane se scraper kabhi beech mein crash nahi hota.",
        "trackon_example": (
            "```python\n"
            "for attempt in range(1, 4):\n"
            "    try:\n"
            "        page.goto(url, wait_until='networkidle', timeout=45000)\n"
            "        break\n"
            "    except Exception as e:\n"
            "        if attempt == 3: raise\n"
            "        time.sleep(5 * attempt)\n"
            "```"
        ),
        "practice_drill": "Yaad kar: agar 4 accounts mein se 1 account fail ho jaye toh `try/except` har account ke andar lagao taaki baaki 3 accounts ka data save ho jaye!",
        "cheat_sheet": "Isolate failures per account + exponential backoff (5s, 10s, 15s)."
    },
    "Design a 1-page executive scorecard (Trips, MT, Cost, Util %, CPK)": {
        "mins": 15,
        "hinglish_concept": "Executive scorecard ka rule hai **5-Second Readability**: Top par 5 KPI Cards (Trips, Weight MT, Total Cost, Util %, CPK), beech mein Worst-5 Routes bar chart, neeche Action Table.",
        "trackon_example": (
            "Power BI DAX Measures (Weighted):\n"
            "• `Total MT = SUM(Trips[Weight_Kg]) / 1000`\n"
            "• `Weighted Util % = DIVIDE(SUM(Trips[Weight_Kg]), SUM(Trips[Capacity_Kg]), 0)`\n"
            "• `Weighted CPK = DIVIDE(SUM(Trips[Trip_Cost]), SUM(Trips[Weight_Kg]), 0)`"
        ),
        "practice_drill": "Power BI mein `DIVIDE(a, b, 0)` kyun use karte hain `/` ki jagah? Kyunki `DIVIDE` automatically divide-by-zero error handle karta hai!",
        "cheat_sheet": "Top = 5 KPIs | Middle = Visual Variance | Bottom = Worst-First Action Table."
    },
    "Analyze Round-Trip vs One-Side underutilization & backhaul load clubbing": {
        "mins": 15,
        "hinglish_concept": "Har corridor par UP aur DOWN dono side dekho: agar **dono side <60%** hai toh **vehicle downsize** (e.g. 22ft → 19ft); agar **sirf 1 side <60%** hai toh **backhaul/return load clubbing** karo.",
        "trackon_example": (
            "Decision Matrix:\n"
            "• UP 45% + DOWN 48% → Round-Trip Underutilized → Downsize truck immediately (saves 15–25% cost).\n"
            "• UP 92% + DOWN 38% → One-Side Underutilized → Keep truck size, add en-route hub pickup on return leg.\n"
            "• UP 88% + DOWN 85% → Balanced Star Route → Protect SLA & rate."
        ),
        "practice_drill": "Apne Network Utilization tab ka koi 1 red route soch — wo Round-Trip underutilized hai ya One-Side?",
        "cheat_sheet": "Both sides low = Downsize. Only one side low = Backhaul clubbing."
    },
    "Audit Fixed-Per-Month (/26 vs /30) vs Fixed-Per-Trip cost parity across branches": {
        "mins": 10,
        "hinglish_concept": "Fixed-Per-Month vehicles ka daily cost `Monthly_Cost / 26` (ya 30-day contract par `/30`) hota hai. Agar gaadi mahine mein sirf 18 din chali, toh effective per-trip cost jump ho jati hai!",
        "trackon_example": (
            "Quick Audit Math:\n"
            "• Monthly Fixed = ₹78,000 → Standard Daily (26d) = ₹3,000/day.\n"
            "• If vehicle ran only 18 days → True Cost/Run = ₹78,000 / 18 = ₹4,333/day (+44% leakage!).\n"
            "• Action: Shift low-frequency routes (<20 days/month) from Fixed Monthly to Per-Trip hiring."
        ),
        "practice_drill": "Check rule: jis Fixed-Monthly vehicle ke monthly trips < 20 hain, usko Per-Trip rate se compare karke savings nikalo.",
        "cheat_sheet": "Fixed Monthly only wins when vehicle runs >= 22–24 days/month."
    }
}

def _get_ld_micro_lesson_detail(track_name, topic_title):
    """Return structured 10-15 min lesson content for any default or custom L&D item."""
    if topic_title in LD_MICRO_LESSON_LIBRARY:
        d = dict(LD_MICRO_LESSON_LIBRARY[topic_title])
        d["track"] = track_name
        d["title"] = topic_title
        return d
    return {
        "track": track_name,
        "title": topic_title,
        "mins": 12,
        "hinglish_concept": f"Aaj ka 10–15 min micro-focus: **{topic_title}**. Chhote daily steps se 30 din mein solid mastery banti hai — bina office kaam disturb kiye.",
        "trackon_example": f"• Trackon Fleet Ops mein is skill ko apply karo: apne current Pan-India Linehaul, Billing ya Automation workflow ka 1 real case uthao aur `{topic_title}` apply karke dekho.",
        "practice_drill": "5 minute mein is topic ke 3 key points ya 1 practical example neeche practice box mein likh kar save karo.",
        "cheat_sheet": "10 min daily consistency > 3 hours once a month."
    }

def _build_ld_study_card_html(lesson):
    """Printable clean HTML study card (1-click Open -> Print / Save as PDF)."""
    ex_html = html_module.escape(str(lesson.get("trackon_example", ""))).replace("\n", "<br>")
    return f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>{html_module.escape(lesson['title'])}</title>
<style>
body{{font-family:Inter,Segoe UI,Arial,sans-serif;max-width:780px;margin:24px auto;padding:24px;color:#0f172a;background:#f8fafc;line-height:1.6;}}
.card{{background:#fff;border:2px solid #0f6cbd;border-radius:14px;padding:24px 28px;box-shadow:0 8px 24px rgba(15,23,42,.08);}}
.tag{{display:inline-block;background:#e0f2fe;color:#0369a1;font-weight:700;font-size:12px;padding:4px 10px;border-radius:999px;margin-bottom:8px;}}
h1{{font-size:21px;margin:6px 0 14px;color:#0f172a;}}
h3{{font-size:14px;text-transform:uppercase;letter-spacing:.05em;color:#0f6cbd;margin:18px 0 6px;}}
.box{{background:#f1f5f9;border-left:4px solid #0f6cbd;padding:12px 14px;border-radius:8px;font-size:13.5px;}}
.cheat{{background:#dcfce7;border-left:4px solid #16a34a;padding:10px 14px;border-radius:8px;font-weight:600;color:#14532d;margin-top:14px;}}
@media print{{body{{background:#fff;margin:0;}} .no-print{{display:none;}}}}
</style></head><body>
<div class="card">
  <div class="tag">🎓 Trackon L&amp;D Micro-Lesson · {html_module.escape(str(lesson.get('track','')))} · ⏱️ {lesson.get('mins',10)} Mins</div>
  <h1>{html_module.escape(lesson['title'])}</h1>
  <h3>1. Simple Concept (Hinglish)</h3>
  <div class="box">{html_module.escape(str(lesson.get('hinglish_concept','')))}</div>
  <h3>2. Trackon Real Example / Script / Code</h3>
  <div class="box" style="font-family:Consolas,monospace;font-size:12.5px;">{ex_html}</div>
  <h3>3. 5-Minute Practice Drill</h3>
  <div class="box">{html_module.escape(str(lesson.get('practice_drill','')))}</div>
  <div class="cheat">💡 Key Takeaway: {html_module.escape(str(lesson.get('cheat_sheet','')))}</div>
  <p class="no-print" style="margin-top:18px;font-size:12px;color:#64748b;">Tip: Press <b>Ctrl + P</b> → <b>Save as PDF</b> to save this study sheet anytime.</p>
</div></body></html>"""

def _build_ld_study_excel_bytes(lesson, practice_text=""):
    """Build a crisp 1-sheet Excel practice workbook for the active L&D micro-lesson."""
    rows = [
        {"Section": "Track", "Content": str(lesson.get("track", ""))},
        {"Section": "Lesson Topic", "Content": str(lesson.get("title", ""))},
        {"Section": "Suggested Time", "Content": f"{lesson.get('mins', 10)} Minutes (Optional Daily Micro-Learning)"},
        {"Section": "Simple Concept", "Content": str(lesson.get("hinglish_concept", ""))},
        {"Section": "Trackon Example / Code", "Content": str(lesson.get("trackon_example", ""))},
        {"Section": "5-Min Practice Drill", "Content": str(lesson.get("practice_drill", ""))},
        {"Section": "Key Takeaway", "Content": str(lesson.get("cheat_sheet", ""))},
        {"Section": "My Practice / Notes", "Content": str(practice_text or "")},
    ]
    return build_formatted_excel_bytes(
        pd.DataFrame(rows),
        sheet_name="LD_Micro_Lesson",
        report_title=f"L&D Micro-Lesson: {lesson['title'][:60]}",
        width_overrides={"Section": 24, "Content": 88}
    )

def render_inline_ld_micro_coach(store, tasks, open_tasks, now_ist, today_d, today_iso, is_eod_time):
    """
    Optional, Dynamic 10-15 Min L&D Micro-Coach embedded right inside `My Task & Focus Hub`.
    Auto-picks 1-2 pending topics from L&D Hub based on date & time slot (Morning / After Lunch / After Office),
    lets Ajay study right in place with timer + PDF/Excel export, and close in 1 click!
    """
    ld_store = load_ld_progress()
    done_set = set(ld_store.get("completed", []))

    all_ld_items = []
    for tr_name, tr_items in DEFAULT_LD_TRACKS.items():
        for it in tr_items:
            all_ld_items.append((tr_name, it, f"{tr_name}::{it}"))
    for ci in ld_store.get("custom_items", []):
        if isinstance(ci, dict) and ci.get("title"):
            tr_c = ci.get("track", "Custom L&D")
            all_ld_items.append((tr_c, ci["title"], f"CUSTOM::{ci['title']}"))

    pending_ld = [x for x in all_ld_items if x[2] not in done_set]
    total_ld = len(all_ld_items)
    done_ld = total_ld - len(pending_ld)

    # Smart Time-Slot Label (Morning / After Lunch / After Office / Quick Break)
    hr = now_ist.hour
    if is_eod_time or hr >= 17:
        slot_badge = "🏠 Office Khatam / Ghar Jaate Time Slot (10–15 min)"
    elif 13 <= hr < 16:
        slot_badge = "🍽️ Lunch Ke Baad Fresh Reset Slot (10–15 min)"
    elif hr < 12:
        slot_badge = "🌅 Aate Time Morning Warm-Up Slot (10 min)"
    else:
        slot_badge = "☕ Quick Break Micro-Learning Slot (10–15 min)"

    pool = pending_ld if pending_ld else all_ld_items
    if not pool:
        return

    # Deterministic daily rotation + user Next Topic offset
    day_seed = today_d.toordinal()
    rot_off = int(st.session_state.get("adm_ld_rot_offset", 0) or 0)
    pick_idx1 = (day_seed + rot_off) % len(pool)
    pick1 = pool[pick_idx1]
    pick2 = pool[(pick_idx1 + 1) % len(pool)] if len(pool) > 1 else None

    lesson1 = _get_ld_micro_lesson_detail(pick1[0], pick1[1])
    lesson2 = _get_ld_micro_lesson_detail(pick2[0], pick2[1]) if pick2 else None

    reader_open_key = "adm_ld_reader_active_key"
    active_reader = st.session_state.get(reader_open_key, "")

    with st.expander(
        f"🎓 Aaj Ka Optional 10–15 Min L&D Micro-Coach · {slot_badge} ({done_ld}/{total_ld} L&D Done)",
        expanded=bool(active_reader)
    ):
        st.caption("💡 **Zaroori nahi (Zero Pressure):** Jab free time mile — aate time, lunch ke baad, ya office khatam hone par — 1 click mein yahin 10–15 min padh le aur kaam aate hi turant **❌ Band Karo** daba de.")

        c_l1, c_l2 = st.columns(2)
        with c_l1:
            st.markdown(
                f"<div style='border:1px solid {selected_theme['line']};border-radius:12px;padding:10px 13px;background:{selected_theme['card1']};'>"
                f"<div style='font-size:11px;font-weight:800;color:{selected_theme['blue']};'>{html_module.escape(lesson1['track'])} · ⏱️ {lesson1['mins']} min</div>"
                f"<div style='font-size:13.5px;font-weight:750;margin-top:4px;color:{selected_theme['text']};'>{html_module.escape(lesson1['title'])}</div>"
                f"</div>",
                unsafe_allow_html=True
            )
            b1a, b1b = st.columns([1.3, 1.0])
            if b1a.button("📖 Yahin Padho", key="adm_ld_open_1", type="primary", width="stretch"):
                st.session_state[reader_open_key] = pick1[2]
                st.session_state["adm_ld_reader_meta"] = pick1
                st.rerun()
            if b1b.button("➕ Task Queue", key="adm_ld_addt_1", width="stretch", help="Optional 15-min task ke roop mein aaj ki list mein add karo"):
                seq = int(store.get("seq", len(store["tasks"]) + 1))
                store["tasks"].insert(0, {
                    "id": f"T-{seq:04d}",
                    "order_no": len(open_tasks) + 1,
                    "deadline_hrs": round(lesson1["mins"] / 60.0, 2),
                    "title": f"🎓 L&D ({lesson1['mins']}m): {lesson1['title']}",
                    "category": "📌 General / Personal",
                    "priority": "🟢 P4 - Low",
                    "status": "Not Started",
                    "progress": 0,
                    "due_date": today_iso,
                    "time_slot": "🌆 Evening (4-8)" if hr >= 16 else "☀️ Afternoon (12-4)",
                    "entity": "L&D Optional",
                    "follow_up_with": "",
                    "recurrence": "One-Time",
                    "pinned": False,
                    "next_action": lesson1["practice_drill"][:140],
                    "remarks": f"Optional L&D ({lesson1['track']})",
                    "created_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                    "updated_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                    "completed_at": ""
                })
                store["seq"] = seq + 1
                save_admin_tasks_store(store)
                st.success("✅ Optional L&D task aaj ki list mein add ho gaya!")
                st.rerun()

        with c_l2:
            if lesson2:
                st.markdown(
                    f"<div style='border:1px solid {selected_theme['line']};border-radius:12px;padding:10px 13px;background:{selected_theme['card1']};'>"
                    f"<div style='font-size:11px;font-weight:800;color:{selected_theme['accent']};'>{html_module.escape(lesson2['track'])} · ⏱️ {lesson2['mins']} min</div>"
                    f"<div style='font-size:13.5px;font-weight:750;margin-top:4px;color:{selected_theme['text']};'>{html_module.escape(lesson2['title'])}</div>"
                    f"</div>",
                    unsafe_allow_html=True
                )
                b2a, b2b = st.columns([1.3, 1.0])
                if b2a.button("📖 Yahin Padho", key="adm_ld_open_2", width="stretch"):
                    st.session_state[reader_open_key] = pick2[2]
                    st.session_state["adm_ld_reader_meta"] = pick2
                    st.rerun()
                if b2b.button("🔄 Dusra Topic", key="adm_ld_next_rot", width="stretch"):
                    st.session_state["adm_ld_rot_offset"] = rot_off + 2
                    st.rerun()

        # --- IN-PLACE INTERACTIVE STUDY READER (Opens right here & closes in 1 click!) ---
        if active_reader:
            meta_r = st.session_state.get("adm_ld_reader_meta") or pick1
            cur_lesson = _get_ld_micro_lesson_detail(meta_r[0], meta_r[1])
            st.markdown("---")
            rh1, rh2 = st.columns([3.8, 1.0])
            rh1.markdown(f"### 📖 Live Micro-Lesson ({cur_lesson['mins']} Mins): {cur_lesson['title']}")
            if rh2.button("❌ Band Karo", key="adm_ld_close_reader_top", type="primary", width="stretch"):
                st.session_state[reader_open_key] = ""
                st.rerun()

            # Mini live 10/15-min study countdown inside the reader
            _mins_int = int(cur_lesson.get("mins", 10))
            st.components.v1.html(
                f"""<div style="font-family:Inter,sans-serif;display:flex;justify-content:space-between;align-items:center;
                padding:8px 14px;border-radius:10px;background:{selected_theme['card2']};border:1px solid {selected_theme['blue']};color:{selected_theme['text']};">
                  <span style="font-size:12.5px;font-weight:700;">🎓 {html_module.escape(cur_lesson['track'])} · Focused Study Mode</span>
                  <span id="ldStudyTmr" style="font-size:16px;font-weight:900;color:#16a34a;">⏳ {_mins_int:02d}:00</span>
                </div>
                <script>
                (function(){{
                  let rem = {_mins_int * 60};
                  const el = document.getElementById('ldStudyTmr');
                  setInterval(function(){{
                    if(rem > 0) rem--;
                    const m = String(Math.floor(rem/60)).padStart(2,'0');
                    const s = String(rem%60).padStart(2,'0');
                    el.textContent = rem > 0 ? ('⏳ ' + m + ':' + s + ' left') : '✅ Session Complete!';
                  }}, 1000);
                }})();
                </script>""",
                height=48,
                scrolling=False
            )

            st.info(f"**1️⃣ Simple Concept (Hinglish):**\n\n{cur_lesson['hinglish_concept']}")
            st.markdown("**2️⃣ Real Trackon Example / Ready Script / Code:**")
            if "```" in cur_lesson["trackon_example"]:
                st.markdown(cur_lesson["trackon_example"])
            else:
                st.code(cur_lesson["trackon_example"], language="text")
            st.success(f"**3️⃣ 5-Min Practice Drill:** {cur_lesson['practice_drill']}\n\n**💡 Cheat Sheet:** {cur_lesson['cheat_sheet']}")

            # Optional live AI deep-dive if GEMINI_API_KEY is configured
            _gem_key = ""
            try:
                _gem_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
            except Exception:
                _gem_key = ""
            if _gem_key:
                if st.button("🤖 AI Tutor Se Aur Examples / Q&A Lo", key="adm_ld_ai_boost"):
                    with st.spinner("AI Tutor tayar kar raha hai..."):
                        try:
                            _ai_ans, _ = _call_gemini_rest_api(
                                _gem_key,
                                f"Teach me '{cur_lesson['title']}' in 8-10 crisp bullet points in natural Hinglish with 2 practical Indian logistics/Trackon fleet operations examples and 1 quick quiz question.",
                                system_instruction="You are a warm, direct Indian peer coach for a Fleet Operations Executive.",
                                use_google_search=False
                            )
                            st.session_state["adm_ld_ai_extra"] = (active_reader, _ai_ans)
                        except Exception as _ae:
                            st.warning(f"AI Tutor note: {_ae}")
                _ai_saved = st.session_state.get("adm_ld_ai_extra")
                if isinstance(_ai_saved, tuple) and _ai_saved[0] == active_reader:
                    st.markdown(_ai_saved[1])

            prac_note = st.text_area(
                "✍️ Apni 2-Min Practice / Note Likho (L&D Hub mein auto-save hoga):",
                value="",
                height=85,
                placeholder="Yahan apna English sentence, formula, ya takeaway likh de...",
                key=f"adm_ld_prac_box_{active_reader[:24]}"
            )

            # Action Row: Complete | Download PDF-Print HTML | Download Excel | Close
            ac1, ac2, ac3, ac4 = st.columns([1.3, 1.2, 1.2, 0.9])
            if ac1.button("✅ Done & Sync to L&D Hub", key="adm_ld_mark_done", type="primary", width="stretch"):
                if active_reader not in ld_store["completed"]:
                    ld_store["completed"].append(active_reader)
                if prac_note.strip():
                    prev_n = str(ld_store.get("notes", "") or "").strip()
                    stamp = f"[{now_ist:%d-%b %I:%M %p} · {cur_lesson['title'][:36]}]\n{prac_note.strip()}"
                    ld_store["notes"] = (stamp + "\n\n" + prev_n).strip() if prev_n else stamp
                save_ld_progress(ld_store)
                st.session_state[reader_open_key] = ""
                st.session_state["adm_ld_rot_offset"] = rot_off + 1
                st.success("🎉 L&D Micro-Lesson complete aur cloud par sync ho gaya!")
                st.rerun()

            _html_card_bytes = _build_ld_study_card_html(cur_lesson).encode("utf-8")
            ac2.download_button(
                "📄 Study Card (PDF/Print)",
                data=_html_card_bytes,
                file_name=f"LD_Study_Card_{now_ist:%d_%b}.html",
                mime="text/html",
                width="stretch",
                key="adm_ld_dl_html_pdf"
            )

            if ac3.button("📊 Prepare Excel (.xlsx)", key="adm_ld_prep_xlsx", width="stretch"):
                st.session_state["_adm_ld_xl_ready"] = (active_reader, _build_ld_study_excel_bytes(cur_lesson, prac_note))
            _ld_xl_hit = st.session_state.get("_adm_ld_xl_ready")
            if isinstance(_ld_xl_hit, tuple) and _ld_xl_hit[0] == active_reader:
                ac3.download_button(
                    "⬇️ Download Practice (.xlsx)",
                    data=_ld_xl_hit[1],
                    file_name=f"LD_Practice_{now_ist:%d_%b}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key="adm_ld_dl_xlsx"
                )

            if ac4.button("❌ Band Karo", key="adm_ld_close_reader_bot", width="stretch"):
                st.session_state[reader_open_key] = ""
                st.rerun()


def render_admin_task_hub(data):
    """Master Admin-only Lifetime Focus & Task Progress Command Center."""
    if st.session_state.get('username') != 'admin':
        st.error("🚫 Access Denied. This personal Task & Focus Hub is strictly restricted to Master Admin.")
        st.stop()

    now_ist = get_ist_now()
    today_d = now_ist.date()
    today_iso = today_d.isoformat()

    store = load_admin_tasks_store()
    tasks = store.get("tasks", [])

    pri_rank = {p: i for i, p in enumerate(ADMIN_TASK_PRIORITIES)}
    def _task_due(t):
        try:
            return datetime.date.fromisoformat(str(t.get("due_date", ""))[:10])
        except Exception:
            return datetime.date(2099, 12, 31)

    open_tasks = [t for t in tasks if t.get("status") != "Completed"]
    done_tasks = [t for t in tasks if t.get("status") == "Completed"]
    done_today = [t for t in done_tasks if str(t.get("completed_at", "")).startswith(today_iso)]
    overdue_tasks = [t for t in open_tasks if _task_due(t) < today_d]
    today_tasks = [t for t in open_tasks if _task_due(t) == today_d]
    waiting_tasks = [t for t in open_tasks if t.get("status") in ("Waiting on RO/Vendor", "Blocked")]
    in_prog_tasks = [t for t in open_tasks if t.get("status") == "In Progress"]
    streak_days = _compute_admin_task_streak(tasks, today_d)

    # Ensure every open task has a clean numeric `order_no` (1, 2, 3...)
    _max_ord = max([int(t.get("order_no", 0) or 0) for t in tasks] + [0])
    _ord_changed = False
    for t in open_tasks:
        if not t.get("order_no") or int(t.get("order_no", 0) or 0) <= 0:
            _max_ord += 1
            t["order_no"] = _max_ord
            _ord_changed = True
    if _ord_changed:
        save_admin_tasks_store(store)

    open_sorted = sorted(
        open_tasks,
        key=lambda t: (
            int(t.get("order_no", 9999) or 9999),
            0 if t.get("pinned") else 1,
            0 if _task_due(t) < today_d else (1 if _task_due(t) == today_d else 2),
            pri_rank.get(t.get("priority", ""), 9),
            _task_due(t)
        )
    )

    hdr_c1, hdr_c2 = st.columns([3.8, 1.4])
    hdr_c1.markdown("## 🎯 My Task & Focus Hub (Admin Only)")
    hdr_c1.caption(f"Daily kaam, priority order, live shift timer aur time chart · 📅 {now_ist:%A, %d %b %Y} · 🔥 {streak_days}-Day Streak")
    focus_shield = hdr_c2.toggle("🎯 Sirf Focus Dikhao", value=st.session_state.get("adm_focus_shield", False), key="adm_focus_shield")

    # Live Big IST Clock + Active Focus Ulti Ginti + 08:30 Shift Countdown (Strictly Admin & ONLY in My Task & Focus Hub!)
    render_global_admin_live_focus_bar()

    # =========================================================
    # 0A. DYNAMIC SHIFT & CUSTOM ARRIVAL PUNCH-IN (Jitne Baje Aao + 08:30 Poore)
    # =========================================================
    sh = _get_today_shift_window(store, now_ist)
    is_eod_time = sh["rem_secs"] <= 0
    pending_today_list = [t for t in open_sorted if _task_due(t) <= today_d]
    queued_hrs_today = sum(float(t.get("deadline_hrs", t.get("focus_target_hrs", 1.0)) or 1.0) for t in pending_today_list)
    shift_rem_hrs = max(0.0, sh["rem_secs"] / 3600.0)
    total_shift_secs = max(60, int(sh["dur_mins"]) * 60)
    elapsed_secs = max(0, min(total_shift_secs, int((now_ist - sh["start_dt"]).total_seconds())))
    rem_clamped_secs = max(0, total_shift_secs - elapsed_secs)
    shift_pct = (elapsed_secs / total_shift_secs) * 100.0

    with st.expander(
        f"🕒 Aaj Ki Shift (Jitne Baje Aao + {sh['dur_mins']//60:02d}:{sh['dur_mins']%60:02d} Poore): "
        f"In {sh['start_dt']:%I:%M %p} → Out {sh['end_dt']:%I:%M %p} "
        f"({'Punched In ✅' if sh['punched_in'] else 'Default — Apna Exact Aane Ka Time Set Karo'})",
        expanded=(not sh["punched_in"] and not focus_shield)
    ):
        sc1, sc2, sc3, sc4 = st.columns([1.15, 1.25, 1.45, 1.15])
        sc1.markdown("<div style='height:1.68rem'></div>", unsafe_allow_html=True)
        if sc1.button("🟢 Punch In Now", key="adm_punch_in_now_btn", type="primary", width="stretch", help="Abhi office pahunche ho toh 1 click mein abhi ka exact time + 08:30 set karo"):
            _dur_now = 510 if not sh["is_weekend"] else sh["dur_mins"]
            store.setdefault("shifts", {})[today_iso] = {
                "start_hhmm": now_ist.strftime("%H:%M"),
                "duration_mins": _dur_now,
                "mode": "Normal Shift (8h 30m)" if _dur_now == 510 else sh["mode"]
            }
            save_admin_tasks_store(store)
            st.success(f"✅ Punch-in: {now_ist:%I:%M %p} IST → Exact Out Time (+{_dur_now//60:02d}:{_dur_now%60:02d}): {(now_ist + datetime.timedelta(minutes=_dur_now)):%I:%M %p} IST")
            st.rerun()

        _def_t_obj = datetime.time(sh["start_dt"].hour, sh["start_dt"].minute)
        picked_in_t = sc2.time_input("Exact Office Aane Ka Time (Custom):", value=_def_t_obj, step=60, key="adm_shift_in_time")
        preset_keys = list(SHIFT_PRESETS_MINS.keys())
        cur_p_idx = preset_keys.index(sh["mode"]) if sh["mode"] in preset_keys else (2 if sh["is_weekend"] else 0)
        picked_mode = sc3.selectbox("Kitne Ghante Poore Karne Hain:", preset_keys, index=cur_p_idx, key="adm_shift_mode_sel")
        if picked_mode == "Custom":
            ch_c1, ch_c2 = st.columns(2)
            c_hr = ch_c1.number_input("Custom Hours:", min_value=0, max_value=16, value=int(sh["dur_mins"] // 60), step=1, key="adm_shift_custom_h")
            c_mn = ch_c2.number_input("Custom Minutes:", min_value=0, max_value=55, value=int(sh["dur_mins"] % 60), step=5, key="adm_shift_custom_m")
            final_dur_mins = max(30, int(c_hr) * 60 + int(c_mn))
        else:
            final_dur_mins = SHIFT_PRESETS_MINS[picked_mode]

        _preview_in_dt = datetime.datetime(now_ist.year, now_ist.month, now_ist.day, picked_in_t.hour, picked_in_t.minute)
        _preview_out_dt = _preview_in_dt + datetime.timedelta(minutes=final_dur_mins)
        sc4.markdown("<div style='height:1.68rem'></div>", unsafe_allow_html=True)
        if sc4.button("💾 Save Shift Time", key="adm_save_shift_btn", width="stretch"):
            store.setdefault("shifts", {})[today_iso] = {
                "start_hhmm": picked_in_t.strftime("%H:%M"),
                "duration_mins": final_dur_mins,
                "mode": picked_mode
            }
            save_admin_tasks_store(store)
            st.rerun()
        st.caption(f"📌 Preview: Aana **{_preview_in_dt:%I:%M %p}** + **{final_dur_mins//60:02d}h {final_dur_mins%60:02d}m** = Ghar Jaana **{_preview_out_dt:%I:%M %p} IST**")

    # Dynamic Visual Time & Shift Charts (STRICTLY Admin Only & Inside My Task & Focus Hub!)
    if not focus_shield and PLOTLY_AVAILABLE:
        _bonus_hrs_today = round(int((store.get("bonus_bank") or {}).get(today_iso, 0) or 0) / 3600.0, 2)
        _el_hrs = round(elapsed_secs / 3600.0, 2)
        _rm_hrs = round(rem_clamped_secs / 3600.0, 2)
        _ch_c1, _ch_c2 = st.columns([1.0, 1.45])
        with _ch_c1:
            _donut_df = pd.DataFrame({
                "Part": ["Kaam Ho Gaya (Elapsed)", "Shift Bacha Time"],
                "Hours": [max(0.01, _el_hrs), max(0.0, _rm_hrs)]
            })
            _fig_sh = px.pie(
                _donut_df,
                names="Part",
                values="Hours",
                hole=0.62,
                color="Part",
                color_discrete_map={
                    "Kaam Ho Gaya (Elapsed)": selected_theme['blue'],
                    "Shift Bacha Time": "#16a34a" if not is_eod_time else "#dc2626"
                },
                title=f"⏱️ Aaj Ki Shift ({sh['start_dt']:%I:%M %p} → {sh['end_dt']:%I:%M %p})"
            )
            _fig_sh.update_traces(textinfo="label+percent", hovertemplate="%{label}: %{value:.2f} hrs<extra></extra>")
            _fig_sh.update_layout(
                height=270,
                margin=dict(t=42, b=10, l=10, r=10),
                showlegend=False,
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color=selected_theme['text'], size=11),
                annotations=[dict(
                    text=f"<b>{shift_pct:.0f}%</b><br>{_fmt_hm_secs(rem_clamped_secs)} left" if not is_eod_time else "<b>100%</b><br>Shift Done!",
                    x=0.5, y=0.5, font_size=13, showarrow=False, font=dict(color=selected_theme['text'])
                )]
            )
            st.plotly_chart(_fig_sh, width="stretch", key="adm_shift_donut_chart")

        with _ch_c2:
            _bar_rows = [
                {"Item": "🏠 Shift Bacha Time", "Hours": round(shift_rem_hrs, 2), "Color": selected_theme['blue']},
                {"Item": f"📋 Aaj Ke {len(pending_today_list)} Pending Tasks", "Hours": round(queued_hrs_today, 2), "Color": "#dc2626" if (queued_hrs_today > shift_rem_hrs + 0.25 and not is_eod_time) else "#16a34a"},
            ]
            if _bonus_hrs_today > 0:
                _bar_rows.append({"Item": "🏆 Bonus Time Saved", "Hours": _bonus_hrs_today, "Color": "#10b981"})
            for _t_top in pending_today_list[:5]:
                _t_h = float(_t_top.get("deadline_hrs", _t_top.get("focus_target_hrs", 1.0)) or 1.0)
                _t_ord = int(_t_top.get("order_no", 1) or 1)
                _bar_rows.append({
                    "Item": f"#{_t_ord} {str(_t_top.get('title',''))[:26]}",
                    "Hours": round(_t_h, 2),
                    "Color": "#f59e0b" if _t_top.get("status") == "In Progress" else "#64748b"
                })
            _bar_df = pd.DataFrame(_bar_rows)
            _fig_tm = px.bar(
                _bar_df,
                x="Hours",
                y="Item",
                orientation="h",
                text=_bar_df["Hours"].apply(lambda h: f"{h:g}h"),
                title="📊 Bacha Time vs Aaj Ka Kaam (Hours Breakdown)"
            )
            _fig_tm.update_traces(marker_color=_bar_df["Color"].tolist(), textposition="outside")
            _fig_tm.update_layout(
                height=270,
                margin=dict(t=42, b=10, l=10, r=30),
                yaxis=dict(autorange="reversed", title=""),
                xaxis=dict(title="Hours"),
                paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)",
                font=dict(color=selected_theme['text'], size=11)
            )
            st.plotly_chart(_fig_tm, width="stretch", key="adm_time_workload_bar")

    # Psychological & Logical Workload Reality Check
    if pending_today_list and not is_eod_time:
        if queued_hrs_today > shift_rem_hrs + 0.25:
            st.warning(
                f"⚖️ **Time Check:** Office mein **{_fmt_hm_secs(sh['rem_secs'])}** bache hain, par aaj ke **{len(pending_today_list)}** tasks ka total time **{queued_hrs_today:.1f}h** hai. "
                f"Low-priority tasks abhi kal par shift kar le — bina pressure ke kaam niklega."
            )
        else:
            st.caption(
                f"✅ **Time Check:** Shift mein **{_fmt_hm_secs(sh['rem_secs'])}** bache hain aur aaj ke **{len(pending_today_list)}** tasks **{queued_hrs_today:.1f}h** ke hain — aaram se complete ho jayega!"
            )

    today_scope_total = len(overdue_tasks) + len(today_tasks) + len(done_today)
    today_done_pct = (len(done_today) / today_scope_total * 100.0) if today_scope_total else (100.0 if done_today else 0.0)

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("📌 Open Tasks", f"{len(open_tasks):,}")
    k2.metric("🔴 Overdue", f"{len(overdue_tasks):,}", delta="Pehle karo!" if overdue_tasks else "Clean ✓", delta_color="inverse" if overdue_tasks else "off")
    k3.metric("📅 Due Today", f"{len(today_tasks):,}")
    k4.metric("⚡ Chal Raha Hai", f"{len(in_prog_tasks):,}")
    k5.metric("⏳ RO/Ven Wait", f"{len(waiting_tasks):,}")
    k6.metric("✅ Done Today", f"{len(done_today):,}", delta=f"{today_done_pct:.0f}% done", delta_color="off")

    st.progress(min(1.0, max(0.0, today_done_pct / 100.0)), text=f"Aaj Ki Progress: {len(done_today)}/{today_scope_total} tasks done ({today_done_pct:.0f}%) · 🔥 {streak_days}-Day Streak")

    # =========================================================
    # 0B. EOD "GHAR JAANE KA TIME!" WRAP-UP & KAL KE LIYE MOVE
    # =========================================================
    if is_eod_time:
        st.warning(
            f"🏠 **Ghar jaane ka time ho gaya bhai!** ({now_ist:%I:%M %p} IST · Shift complete) — "
            f"Aaj tune **{len(done_today)}/{today_scope_total}** tasks complete kar diye! "
            f"Ab **{len(pending_today_list)}** pending task(s) kal ke liye move karke unko 1, 2, 3 priority number de dete hain."
        )

    with st.expander(
        f"🏠 Din Khatam / Pending Tasks Kal Par Shift Karo ({len(pending_today_list)} pending today · Shift Out: {sh['end_dt']:%I:%M %p} IST)",
        expanded=is_eod_time and bool(pending_today_list)
    ):

        st.info(
            f"📊 **Aaj Ka Report Card:** ✅ **{len(done_today)}** Done Today · "
            f"⏳ **{len(pending_today_list)}** Pending/Overdue · 🔥 **{streak_days}-Day Streak**"
        )
        if not pending_today_list:
            st.success("🎉 Saare aaj ke tasks complete! Mast ghar jaa bhai!")
        else:
            tmrw_d = today_d + datetime.timedelta(days=1)
            st.caption(f"Neeche har pending task ko **Tomorrow Serial # (1, 2, 3...)** de do aur 1 click mein **{tmrw_d:%d %b %Y}** par shift kar do:")
            wrap_rows = []
            for idx_w, tw in enumerate(pending_today_list, start=1):
                wrap_rows.append({
                    "Move to Tomorrow": True,
                    "Tomorrow Serial #": idx_w,
                    "ID": tw["id"],
                    "Task Title": tw.get("title", ""),
                    "Priority": tw.get("priority", "🟡 P3 - Medium"),
                    "Current Due": tw.get("due_date", today_iso),
                    "Next Action": tw.get("next_action", "")
                })
            wrap_ed = st.data_editor(
                pd.DataFrame(wrap_rows),
                width="stretch",
                hide_index=True,
                num_rows="fixed",
                disabled=["ID", "Task Title", "Current Due"],
                column_config={
                    "Move to Tomorrow": st.column_config.CheckboxColumn("Move? 📅", width="small"),
                    "Tomorrow Serial #": st.column_config.NumberColumn("Tomorrow # (1,2,3)", min_value=1, max_value=999, step=1, width="small"),
                    "Priority": st.column_config.SelectboxColumn("Priority", options=ADMIN_TASK_PRIORITIES, required=True),
                },
                key=f"adm_wrap_editor_{len(pending_today_list)}"
            )
            if st.button(f"📅 Move Checked Tasks to Tomorrow ({tmrw_d:%d %b}) with New Serial #", key="adm_move_tmrw_btn", type="primary", width="stretch"):
                t_map_w = {t["id"]: t for t in store["tasks"]}
                moved_n = 0
                for _, wr in wrap_ed.iterrows():
                    if bool(wr["Move to Tomorrow"]):
                        tobj = t_map_w.get(str(wr["ID"]))
                        if tobj:
                            tobj["due_date"] = tmrw_d.isoformat()
                            tobj["order_no"] = int(wr["Tomorrow Serial #"] or 1)
                            tobj["priority"] = str(wr["Priority"])
                            tobj["next_action"] = str(wr["Next Action"] or "").strip()
                            tobj["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            moved_n += 1
                save_admin_tasks_store(store)
                st.success(f"✅ {moved_n} pending task(s) kal ({tmrw_d:%d %b}) ke liye shift ho gaye with your exact 1, 2, 3 serial order! Good night bhai 🏠")
                st.rerun()

    # =========================================================
    # 1. ANTI-DISTRACTION "RIGHT NOW" FOCUS LOCK CARD
    # =========================================================
    active_id = store.get("active_focus_id", "")
    focus_task = next((t for t in open_tasks if t.get("id") == active_id), None)
    if focus_task is None and open_sorted:
        focus_task = open_sorted[0]

    if focus_task is not None:
        ft_due = _task_due(focus_task)
        ft_due_tag = "🔴 OVERDUE" if ft_due < today_d else ("📅 TODAY" if ft_due == today_d else f"📆 {focus_task.get('due_date','')}")
        ft_prog = int(focus_task.get("progress", 0))
        _ft_meta_parts = [
            f"<b>{html_module.escape(str(focus_task.get('id','')))}</b>",
            html_module.escape(str(focus_task.get('priority',''))),
            html_module.escape(str(focus_task.get('category',''))),
            ft_due_tag,
            html_module.escape(str(focus_task.get('time_slot','')))
        ]
        if focus_task.get('entity'):
            _ft_meta_parts.append('🏷️ ' + html_module.escape(str(focus_task.get('entity',''))))
        if focus_task.get('follow_up_with'):
            _ft_meta_parts.append('👤 ' + html_module.escape(str(focus_task.get('follow_up_with',''))))
        _ft_meta_html = " &nbsp;·&nbsp; ".join(p for p in _ft_meta_parts if p)
        _ft_next_html = html_module.escape(str(focus_task.get('next_action') or 'Execute & update progress'))
        _ft_card_html = (
            f'<div style="border:2px solid {selected_theme["blue"]};border-radius:14px;padding:14px 18px;margin:8px 0 12px;'
            f'background:linear-gradient(120deg,{selected_theme["card1"]},{selected_theme["card2"]});">'
            f'<div style="font-size:11px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:{selected_theme["blue"]};">'
            f'🎯 ABHI SIRF YE EK KAAM KARNA HAI (PRIORITY #{int(focus_task.get("order_no", 1) or 1)})</div>'
            f'<div style="font-size:19px;font-weight:800;margin:4px 0;color:{selected_theme["text"]};">'
            f'{html_module.escape(str(focus_task.get("title","")))}</div>'
            f'<div style="font-size:12.5px;color:{selected_theme["muted"]};">{_ft_meta_html}</div>'
            f'<div style="margin-top:6px;font-size:13px;color:{selected_theme["text"]};">'
            f'<b>Next Step:</b> {_ft_next_html} &nbsp;|&nbsp; <b>Progress:</b> {ft_prog}%</div>'
            f'</div>'
        )
        st.markdown(_ft_card_html, unsafe_allow_html=True)
        # --- FOCUS DEADLINE HOURS SELECTOR, ULTI GINTI & BONUS TIME CONTROLS ---
        _dl_choices = [0.25, 0.5, 1.0, 1.5, 2.0, 3.0, 4.0, 6.0]
        _cur_hrs = float(focus_task.get("deadline_hrs", focus_task.get("focus_target_hrs", 1.0)) or 1.0)
        _cur_dl_idx = _dl_choices.index(_cur_hrs) if _cur_hrs in _dl_choices else 2
        dl_c1, dl_c2, dl_c2p, dl_c3, dl_c4 = st.columns([1.15, 1.15, 1.0, 0.85, 0.85])
        _dl_hrs_opt = dl_c1.selectbox(
            "⏱️ Deadline Hours:",
            _dl_choices,
            index=_cur_dl_idx,
            format_func=lambda x: f"{int(x*60)} mins" if x < 1 else f"{x:g} Hr(s)",
            key=f"focus_dl_hrs_{focus_task['id']}"
        )
        dl_c2.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        if dl_c2.button("⏱️ Start / Reset", key=f"focus_set_dl_btn_{focus_task['id']}", width="stretch"):
            _start_task_countdown(store, focus_task, now_ist, hrs_override=float(_dl_hrs_opt))
            save_admin_tasks_store(store)
            st.rerun()

        dl_c2p.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        _is_p = bool(focus_task.get("is_paused", False))
        if _is_p:
            if dl_c2p.button("▶️ Resume", key=f"focus_resume_{focus_task['id']}", type="primary", width="stretch"):
                _resume_task_countdown(focus_task, now_ist)
                save_admin_tasks_store(store)
                st.rerun()
        else:
            if dl_c2p.button("⏸️ Pause (Call)", key=f"focus_pause_{focus_task['id']}", width="stretch", help="Urgent RO/Vendor call aa jaye toh timer rok do"):
                _pause_task_countdown(focus_task, now_ist)
                save_admin_tasks_store(store)
                st.rerun()

        dl_c3.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        if dl_c3.button("➕ +15m", key=f"focus_bonus15_{focus_task['id']}", width="stretch", help="15 min bonus buffer add karo"):
            if focus_task.get("is_paused"):
                focus_task["paused_rem_secs"] = int(focus_task.get("paused_rem_secs", 0) or 0) + 900
            else:
                _base_dl = now_ist
                try:
                    _p_dl = datetime.datetime.strptime(str(focus_task.get("focus_deadline_ist", "")), "%Y-%m-%d %H:%M:%S")
                    _base_dl = max(_p_dl, now_ist)
                except Exception:
                    pass
                focus_task["focus_deadline_ist"] = (_base_dl + datetime.timedelta(minutes=15)).strftime("%Y-%m-%d %H:%M:%S")
            focus_task["bonus_added_mins"] = int(focus_task.get("bonus_added_mins", 0) or 0) + 15
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            save_admin_tasks_store(store)
            st.rerun()

        dl_c4.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        if dl_c4.button("➕ +30m", key=f"focus_bonus30_{focus_task['id']}", width="stretch", help="30 min bonus buffer add karo"):
            if focus_task.get("is_paused"):
                focus_task["paused_rem_secs"] = int(focus_task.get("paused_rem_secs", 0) or 0) + 1800
            else:
                _base_dl = now_ist
                try:
                    _p_dl = datetime.datetime.strptime(str(focus_task.get("focus_deadline_ist", "")), "%Y-%m-%d %H:%M:%S")
                    _base_dl = max(_p_dl, now_ist)
                except Exception:
                    pass
                focus_task["focus_deadline_ist"] = (_base_dl + datetime.timedelta(minutes=30)).strftime("%Y-%m-%d %H:%M:%S")
            focus_task["bonus_added_mins"] = int(focus_task.get("bonus_added_mins", 0) or 0) + 30
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            save_admin_tasks_store(store)
            st.rerun()

        _bonus_bank_today = int((store.get("bonus_bank") or {}).get(today_iso, 0) or 0)
        _added_b = int(focus_task.get("bonus_added_mins", 0) or 0)
        st.caption(
            f"🏆 **Today's Bonus Time Earned (Early Finish):** `{_fmt_bonus_secs(_bonus_bank_today)}`"
            + (f"  ·  ⏱️ Bonus Buffer Added on this task: `+{_added_b}m`" if _added_b > 0 else "  ·  Deadline se pehle `✅ Mark Done` karoge toh bacha hua time Bonus Bank mein jud jayega!")
        )

        fc1, fc2, fc3, fc4, fc5 = st.columns([1.0, 1.0, 1.1, 1.1, 1.6])
        if fc1.button("⚡ +25% Progress", key="focus_plus25_btn", width="stretch"):
            new_p = min(100, ft_prog + 25)
            focus_task["progress"] = new_p
            focus_task["status"] = "Completed" if new_p >= 100 else "In Progress"
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            if new_p >= 100:
                _award_early_finish_bonus(store, focus_task, now_ist, today_iso)
                focus_task["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                _spawn_recurring_task_if_needed(store, focus_task, today_d)
                store["active_focus_id"] = ""
            save_admin_tasks_store(store)
            st.rerun()
        if fc2.button("✅ Mark Done", key="focus_done_btn", type="primary", width="stretch"):
            _earned_b = _award_early_finish_bonus(store, focus_task, now_ist, today_iso)
            focus_task["progress"] = 100
            focus_task["status"] = "Completed"
            focus_task["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            _spawn_recurring_task_if_needed(store, focus_task, today_d)
            store["active_focus_id"] = ""
            save_admin_tasks_store(store)
            log_user_activity("admin", "Task Completed", f"{focus_task['id']} · {focus_task['title']}" + (f" (Bonus {_fmt_bonus_secs(_earned_b)})" if _earned_b > 0 else ""))
            st.rerun()
        if fc3.button("⏳ Waiting RO/Ven", key="focus_wait_btn", width="stretch"):
            focus_task["status"] = "Waiting on RO/Vendor"
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            store["active_focus_id"] = ""
            save_admin_tasks_store(store)
            st.rerun()
        if fc4.button("📅 Push Tomorrow", key="focus_tmrw_btn", width="stretch"):
            focus_task["due_date"] = (today_d + datetime.timedelta(days=1)).isoformat()
            focus_task["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
            store["active_focus_id"] = ""
            save_admin_tasks_store(store)
            st.rerun()
        switch_opts = [f"{t['id']} | {t['title'][:45]}" for t in open_sorted]
        cur_sw_idx = next((i for i, t in enumerate(open_sorted) if t["id"] == focus_task["id"]), 0)
        picked_sw = fc5.selectbox("Switch Focus:", switch_opts, index=cur_sw_idx, key="focus_switcher_sel", label_visibility="collapsed")
        picked_id = picked_sw.split(" | ")[0]
        if picked_id != store.get("active_focus_id", "") and picked_id != focus_task["id"]:
            _sw_obj = next((t for t in store["tasks"] if t["id"] == picked_id), None)
            if _sw_obj is not None:
                _start_task_countdown(store, _sw_obj, now_ist)
            else:
                store["active_focus_id"] = picked_id
            save_admin_tasks_store(store)
            st.rerun()

        top3 = open_sorted[:3]
        if top3:
            t3_cols = st.columns(len(top3))
            for idx_3, t_item in enumerate(top3):
                with t3_cols[idx_3]:
                    due_s = _task_due(t_item)
                    badge = "🔴 Overdue" if due_s < today_d else ("📅 Today" if due_s == today_d else t_item.get("due_date", ""))
                    st.info(f"**#{idx_3+1} · {t_item['title'][:55]}**\n\n{t_item['category']} · {badge} · **{int(t_item.get('progress',0))}%**")
    else:
        st.success("🎉 Zero pending tasks! Use **➕ Add Task** or **⚡ Load Routine Pack** below to plan your day.")

    # --- QUICK PARKING LOT (Beech mein call/kaam yaad aaye toh focus mat tod, 2 sec mein note kar de) ---
    park_list = store.setdefault("parking_lot", [])
    with st.expander(f"📝 Beech Mein Yaad Aaye Kaam / Call Notes ({len(park_list)} saved) — Focus mat tod, yahan likh de", expanded=bool(park_list) and not focus_shield):
        pk1, pk2 = st.columns([4.0, 1.0])
        pk_in = pk1.text_input("Quick Note:", placeholder="e.g., Indore RO ko call karna hai / Tejas bill check...", key="adm_park_inp", label_visibility="collapsed")
        if pk2.button("➕ Note Karo", key="adm_park_add_btn", width="stretch") and pk_in.strip():
            park_list.insert(0, {"txt": pk_in.strip(), "at": now_ist.strftime("%I:%M %p")})
            save_admin_tasks_store(store)
            st.rerun()
        for pi, p_item in enumerate(list(park_list)[:8]):
            pc1, pc2, pc3 = st.columns([3.5, 1.1, 0.6])
            pc1.markdown(f"• **{html_module.escape(str(p_item.get('txt','')))}** `{p_item.get('at','')}`")
            if pc2.button("➡️ Task Banao", key=f"adm_pk_to_t_{pi}", width="stretch"):
                seq = int(store.get("seq", len(store["tasks"]) + 1))
                store["tasks"].insert(0, {
                    "id": f"T-{seq:04d}",
                    "order_no": len(open_tasks) + 1,
                    "deadline_hrs": 0.5,
                    "title": str(p_item.get("txt", "")).strip(),
                    "category": ADMIN_TASK_CATEGORIES[0],
                    "priority": "🟠 P2 - High",
                    "status": "Not Started",
                    "progress": 0,
                    "due_date": today_iso,
                    "time_slot": ADMIN_TASK_SLOTS[0],
                    "entity": "",
                    "follow_up_with": "",
                    "recurrence": "One-Time",
                    "pinned": False,
                    "next_action": "",
                    "remarks": "From Quick Note",
                    "created_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                    "updated_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                    "completed_at": ""
                })
                store["seq"] = seq + 1
                park_list.pop(pi)
                save_admin_tasks_store(store)
                st.rerun()
            if pc3.button("🗑️", key=f"adm_pk_del_{pi}", width="stretch"):
                park_list.pop(pi)
                save_admin_tasks_store(store)
                st.rerun()

    # Optional Daily 10-15 Min L&D Micro-Coach (Auto-pulls from L&D Hub, in-place study + 1-click close)
    if not focus_shield:
        render_inline_ld_micro_coach(store, tasks, open_tasks, now_ist, today_d, today_iso, is_eod_time)

    # Quick Wins strip (chote 15-30 min wale tasks — momentum banane ke liye)
    quick_wins = [t for t in open_sorted if float(t.get("deadline_hrs", 1.0) or 1.0) <= 0.5]
    if quick_wins and not focus_shield:
        qw_names = " · ".join(f"#{int(t.get('order_no',1) or 1)} {t['title'][:32]}" for t in quick_wins[:3])
        st.caption(f"⚡ **Chote Quick Tasks (≤30 min — fatak se nipta ke momentum bana):** {qw_names}")

    if focus_shield:
        st.caption("🎯 **Sirf Focus Mode ON hai** — baaki saari tables chhupi hain taaki abhi sirf upar wale kaam par dhyan rahe. Toggle off karte hi sab wapas aa jayega.")
        return

    # =========================================================
    # 2. MAIN WORKSPACE TABS (Action Table | Quick Add & Routines | Dynamic Summary | EOD & Backup)
    # =========================================================
    _tsk_keys = ["t_act", "t_add", "t_sum", "t_exp"]
    _tsk_lbls = {
        "t_act": f"⚡ 1. Action & Inline Entry Table ({len(open_tasks)} Open)",
        "t_add": "➕ 2. Quick Add & Transport/GPS Routines",
        "t_sum": "📊 3. Dynamic Summary & Analytics",
        "t_exp": "📤 4. EOD Brief, Excel & Lifetime Backup"
    }
    if st.session_state.get("adm_task_active_tab") not in _tsk_keys:
        st.session_state["adm_task_active_tab"] = "t_act"
    active_tsk_tab = st.radio("Task Hub Section:", _tsk_keys, format_func=lambda k: _tsk_lbls[k], horizontal=True, key="adm_task_active_tab", label_visibility="collapsed")
    st.markdown("---")

    # --- TAB 1: MODERN VISUAL TASK CARDS, KANBAN BOARD & PRO INLINE TABLE ---
    if active_tsk_tab == "t_act":
        tf1, tf2, tf3, tf4, tf5 = st.columns([1.25, 1.15, 1.0, 1.0, 1.4])
        scope_view = tf1.selectbox(
            "View Scope:",
            ["🔥 Today & Overdue", "📌 All Open Tasks", "⏳ Waiting / Blocked", "✅ Completed Archive", "🌍 All Tasks"],
            index=1,
            key="adm_t_scope"
        )
        cat_f = tf2.selectbox("Category:", ["ALL"] + ADMIN_TASK_CATEGORIES, key="adm_t_cat_f")
        pri_f = tf3.selectbox("Priority:", ["ALL"] + ADMIN_TASK_PRIORITIES, key="adm_t_pri_f")
        st_f = tf4.selectbox("Status:", ["ALL"] + ADMIN_TASK_STATUSES, key="adm_t_st_f")
        q_f = tf5.text_input("🔍 Search Task / RO / Vendor / GPS:", placeholder="Type keyword...", key="adm_t_search").strip().lower()

        filtered = []
        for t in tasks:
            d_t = _task_due(t)
            is_done = t.get("status") == "Completed"
            if scope_view == "🔥 Today & Overdue" and (is_done or d_t > today_d):
                continue
            elif scope_view == "📌 All Open Tasks" and is_done:
                continue
            elif scope_view == "⏳ Waiting / Blocked" and t.get("status") not in ("Waiting on RO/Vendor", "Blocked"):
                continue
            elif scope_view == "✅ Completed Archive" and not is_done:
                continue
            if cat_f != "ALL" and t.get("category") != cat_f:
                continue
            if pri_f != "ALL" and t.get("priority") != pri_f:
                continue
            if st_f != "ALL" and t.get("status") != st_f:
                continue
            if q_f:
                blob = " ".join(str(t.get(k, "")) for k in ("id", "title", "category", "entity", "follow_up_with", "next_action", "remarks")).lower()
                if q_f not in blob:
                    continue
            filtered.append(t)

        filtered = sorted(
            filtered,
            key=lambda t: (
                1 if t.get("status") == "Completed" else 0,
                int(t.get("order_no", 9999) or 9999),
                0 if t.get("pinned") else 1,
                0 if _task_due(t) < today_d else (1 if _task_due(t) == today_d else 2),
                pri_rank.get(t.get("priority", ""), 9),
                _task_due(t)
            )
        )

        # Clean View Switcher + 1-Click Auto-Number Bar
        vw_c1, vw_c2 = st.columns([3.6, 1.1])
        task_view_mode = vw_c1.radio(
            "Task View Style:",
            ["🎨 Smart Action Cards", "📋 Kanban Board", "✏️ Bulk Edit Table"],
            horizontal=True,
            key="adm_task_view_mode",
            label_visibility="collapsed"
        )
        if vw_c2.button("🔢 1,2,3 Auto-Number", key="adm_renum_top_btn", width="stretch", help="Open tasks ko clean 1, 2, 3... order mein set karo"):
            _open_now = sorted(
                [t for t in store["tasks"] if t.get("status") != "Completed"],
                key=lambda x: (int(x.get("order_no", 9999) or 9999), _task_due(x))
            )
            for _ni, _nt in enumerate(_open_now, start=1):
                _nt["order_no"] = _ni
            save_admin_tasks_store(store)
            st.success("✅ Saare open tasks 1, 2, 3... order mein set ho gaye!")
            st.rerun()

        if not filtered:
            st.info("No tasks match the selected filters. Switch to Tab 2 to add a task or load your Morning Transport & GPS Routine!")
        elif task_view_mode == "🎨 Smart Action Cards":
            st.caption(f"Showing **{len(filtered)}** task(s) · Color-coded cards with 1-click **Focus, +25%, Done, Wait & Quick Edit** (zero horizontal scroll!).")

            _tmrw_d_c = today_d + datetime.timedelta(days=1)
            for idx_c, t in enumerate(filtered):
                tid = t["id"]
                t_ord = int(t.get("order_no", idx_c + 1) or (idx_c + 1))
                t_prog = max(0, min(100, int(t.get("progress", 0) or 0)))
                t_stat = str(t.get("status", "Not Started"))
                t_pri = str(t.get("priority", "🟡 P3 - Medium"))
                t_cat = str(t.get("category", ADMIN_TASK_CATEGORIES[0]))
                t_ent = str(t.get("entity", "") or "").strip()
                t_fw = str(t.get("follow_up_with", "") or "").strip()
                t_next = str(t.get("next_action", "") or "").strip()
                t_rem = str(t.get("remarks", "") or "").strip()
                t_hrs = float(t.get("deadline_hrs", t.get("focus_target_hrs", 1.0)) or 1.0)
                t_rec = str(t.get("recurrence", "One-Time"))
                d_val = _task_due(t)
                is_done_t = t_stat == "Completed"
                is_active_f = (tid == store.get("active_focus_id", ""))

                # Accent color by status / priority
                if is_done_t:
                    accent_col = "#16a34a"
                    st_bg, st_fg = "#dcfce7", "#166534"
                elif d_val < today_d:
                    accent_col = "#dc2626"
                    st_bg, st_fg = "#fee2e2", "#991b1b"
                elif t_stat == "In Progress":
                    accent_col = "#2563eb"
                    st_bg, st_fg = "#dbeafe", "#1e40af"
                elif t_stat in ("Waiting on RO/Vendor", "Blocked"):
                    accent_col = "#d97706"
                    st_bg, st_fg = "#fef3c7", "#92400e"
                elif "P1" in t_pri:
                    accent_col = "#ef4444"
                    st_bg, st_fg = "#fee2e2", "#991b1b"
                else:
                    accent_col = "#0f6cbd"
                    st_bg, st_fg = "#f1f5f9", "#334155"

                if is_done_t:
                    due_pill = f"<span style='background:#dcfce7;color:#166534;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;'>✅ Done {html_module.escape(str(t.get('completed_at',''))[:10])}</span>"
                elif d_val < today_d:
                    due_pill = f"<span style='background:#fee2e2;color:#991b1b;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:800;'>🔴 Overdue ({d_val:%d %b})</span>"
                elif d_val == today_d:
                    due_pill = "<span style='background:#fef3c7;color:#92400e;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:800;'>📅 Due Today</span>"
                elif d_val == _tmrw_d_c:
                    due_pill = "<span style='background:#e0f2fe;color:#0369a1;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;'>📆 Tomorrow</span>"
                else:
                    due_pill = f"<span style='background:#f1f5f9;color:#475569;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;'>📆 {d_val:%d %b}</span>"

                meta_pills = [
                    f"<span style='background:{st_bg};color:{st_fg};padding:2px 8px;border-radius:999px;font-size:11px;font-weight:750;'>{html_module.escape(t_stat)}</span>",
                    due_pill,
                    f"<span style='background:{selected_theme['card2']};color:{selected_theme['text']};border:1px solid {selected_theme['line']};padding:2px 8px;border-radius:999px;font-size:11px;font-weight:650;'>{html_module.escape(t_pri)}</span>",
                    f"<span style='background:{selected_theme['card2']};color:{selected_theme['muted']};border:1px solid {selected_theme['line']};padding:2px 8px;border-radius:999px;font-size:11px;font-weight:600;'>{html_module.escape(t_cat)}</span>",
                    f"<span style='background:{selected_theme['card2']};color:{selected_theme['muted']};padding:2px 7px;border-radius:999px;font-size:11px;font-weight:650;'>⏱️ {int(t_hrs*60)}m</span>" if t_hrs < 1 else f"<span style='background:{selected_theme['card2']};color:{selected_theme['muted']};padding:2px 7px;border-radius:999px;font-size:11px;font-weight:650;'>⏱️ {t_hrs:g}h</span>",
                ]
                if t_ent:
                    meta_pills.append(f"<span style='background:#ede9fe;color:#5b21b6;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:750;'>🏷️ {html_module.escape(t_ent)}</span>")
                if t_fw:
                    meta_pills.append(f"<span style='background:#ffedd5;color:#9a3412;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:750;'>👤 {html_module.escape(t_fw)}</span>")
                if t_rec and t_rec != "One-Time":
                    meta_pills.append(f"<span style='background:#e0e7ff;color:#3730a3;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;'>🔁 {html_module.escape(t_rec)}</span>")

                focus_glow = f"box-shadow:0 0 0 2px {selected_theme['blue']}55, 0 6px 16px rgba(15,23,42,.08);" if is_active_f else "box-shadow:0 3px 10px rgba(15,23,42,.045);"
                pin_tag = "📌 " if t.get("pinned") else ""
                live_tag = " <span style='background:#2563eb;color:#fff;padding:1px 7px;border-radius:999px;font-size:10px;font-weight:800;vertical-align:middle;'>LIVE FOCUS</span>" if is_active_f else ""
                next_line_html = (
                    f"<div style='margin-top:6px;font-size:12px;color:{selected_theme['text']};'>👉 <b>Next Step:</b> {html_module.escape(t_next)}</div>"
                    if t_next else ""
                )
                rem_line_html = (
                    f"<div style='margin-top:2px;font-size:11.5px;color:{selected_theme['muted']};'>📝 {html_module.escape(t_rem)}</div>"
                    if t_rem else ""
                )
                bar_col = "#16a34a" if t_prog >= 80 else ("#2563eb" if t_prog >= 40 else "#f59e0b")

                card_html = (
                    f"<div style='border:1px solid {selected_theme['line']};border-left:5px solid {accent_col};border-radius:12px;"
                    f"padding:11px 14px;margin:6px 0 4px;background:{selected_theme['card1']};{focus_glow}'>"
                    f"<div style='display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;'>"
                    f"<div style='font-size:15px;font-weight:800;color:{selected_theme['text']};'>"
                    f"<span style='color:{accent_col};margin-right:6px;'>#{t_ord}</span>{pin_tag}{html_module.escape(str(t.get('title','')))}{live_tag}</div>"
                    f"<div style='font-size:11.5px;font-weight:750;color:{selected_theme['muted']};'>{html_module.escape(tid)} · <b>{t_prog}%</b></div>"
                    f"</div>"
                    f"<div style='display:flex;flex-wrap:wrap;gap:6px;margin-top:7px;'>{''.join(meta_pills)}</div>"
                    f"<div style='margin-top:8px;height:6px;border-radius:999px;background:{selected_theme['card2']};overflow:hidden;'>"
                    f"<div style='width:{t_prog}%;height:100%;background:{bar_col};border-radius:999px;'></div></div>"
                    f"{next_line_html}{rem_line_html}"
                    f"</div>"
                )
                st.markdown(card_html, unsafe_allow_html=True)

                # Compact 1-click action strip directly under each card
                ab1, ab2, ab3, ab4, ab5, ab6 = st.columns([1.05, 0.9, 0.95, 1.05, 0.95, 0.55])
                if not is_done_t:
                    if ab1.button("🎯 Focus", key=f"card_foc_{tid}", width="stretch", help="Is task ko Top Focus mein set karke timer chalao"):
                        _start_task_countdown(store, t, now_ist)
                        save_admin_tasks_store(store)
                        st.rerun()
                    if ab2.button("⚡ +25%", key=f"card_p25_{tid}", width="stretch"):
                        np_v = min(100, t_prog + 25)
                        t["progress"] = np_v
                        t["status"] = "Completed" if np_v >= 100 else "In Progress"
                        t["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                        if np_v >= 100:
                            _award_early_finish_bonus(store, t, now_ist, today_iso)
                            t["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            _spawn_recurring_task_if_needed(store, t, today_d)
                            if store.get("active_focus_id") == tid:
                                store["active_focus_id"] = ""
                        save_admin_tasks_store(store)
                        st.rerun()
                    if ab3.button("✅ Done", key=f"card_done_{tid}", type="primary", width="stretch"):
                        _eb = _award_early_finish_bonus(store, t, now_ist, today_iso)
                        t["progress"] = 100
                        t["status"] = "Completed"
                        t["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                        t["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                        _spawn_recurring_task_if_needed(store, t, today_d)
                        if store.get("active_focus_id") == tid:
                            store["active_focus_id"] = ""
                        save_admin_tasks_store(store)
                        log_user_activity("admin", "Task Completed", f"{tid} · {t.get('title','')}" + (f" (Bonus {_fmt_bonus_secs(_eb)})" if _eb > 0 else ""))
                        st.rerun()
                    if ab4.button("⏳ Wait RO/Ven", key=f"card_wait_{tid}", width="stretch"):
                        t["status"] = "Waiting on RO/Vendor"
                        t["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                        save_admin_tasks_store(store)
                        st.rerun()
                else:
                    if ab1.button("↩️ Reopen", key=f"card_reopen_{tid}", width="stretch"):
                        t["status"] = "In Progress"
                        t["progress"] = 50
                        t["completed_at"] = ""
                        t["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                        save_admin_tasks_store(store)
                        st.rerun()

                edit_state_k = f"adm_card_edit_open_{tid}"
                if ab5.button("✏️ Edit", key=f"card_ed_btn_{tid}", width="stretch"):
                    st.session_state[edit_state_k] = not st.session_state.get(edit_state_k, False)
                    st.rerun()
                if ab6.button("🗑️", key=f"card_del_{tid}", width="stretch", help="Delete task"):
                    store["tasks"] = [x for x in store["tasks"] if x["id"] != tid]
                    if store.get("active_focus_id") == tid:
                        store["active_focus_id"] = ""
                    save_admin_tasks_store(store)
                    st.rerun()

                if st.session_state.get(edit_state_k, False):
                    with st.form(f"card_edit_form_{tid}"):
                        ec1, ec2, ec3, ec4 = st.columns([0.7, 2.1, 1.1, 1.1])
                        e_ord = ec1.number_input("Serial #", min_value=1, max_value=999, value=t_ord, step=1)
                        e_title = ec2.text_input("Task Title", value=str(t.get("title", "")))
                        e_pri = ec3.selectbox("Priority", ADMIN_TASK_PRIORITIES, index=ADMIN_TASK_PRIORITIES.index(t_pri) if t_pri in ADMIN_TASK_PRIORITIES else 1)
                        e_stat = ec4.selectbox("Status", ADMIN_TASK_STATUSES, index=ADMIN_TASK_STATUSES.index(t_stat) if t_stat in ADMIN_TASK_STATUSES else 0)

                        ec5, ec6, ec7, ec8 = st.columns([1.0, 1.0, 1.1, 1.1])
                        e_prog = ec5.slider("Progress %", 0, 100, t_prog, 5)
                        e_due = ec6.date_input("Due Date", value=d_val if d_val.year < 2099 else today_d)
                        e_ent = ec7.text_input("RO / Vendor / Veh", value=t_ent)
                        e_fw = ec8.text_input("Follow-Up With", value=t_fw)

                        ec9, ec10 = st.columns([2.2, 1.8])
                        e_next = ec9.text_input("Next Step (Anti-Distraction)", value=t_next, placeholder="e.g., Call Vivek at 5 PM for approval")
                        e_rem = ec10.text_input("Remarks", value=t_rem)

                        eb1, eb2 = st.columns([1.4, 1.0])
                        save_ed = eb1.form_submit_button("💾 Save Changes", type="primary", width="stretch")
                        cancel_ed = eb2.form_submit_button("❌ Close", width="stretch")
                        if save_ed:
                            was_d = t.get("status") == "Completed"
                            now_d = (e_stat == "Completed") or (int(e_prog) >= 100)
                            t["order_no"] = int(e_ord)
                            t["title"] = e_title.strip() or t["title"]
                            t["priority"] = e_pri
                            t["entity"] = e_ent.strip()
                            t["follow_up_with"] = e_fw.strip()
                            t["next_action"] = e_next.strip()
                            t["remarks"] = e_rem.strip()
                            t["due_date"] = e_due.isoformat()
                            if now_d:
                                t["status"] = "Completed"
                                t["progress"] = 100
                                if not was_d:
                                    t["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                                    _spawn_recurring_task_if_needed(store, t, today_d)
                            else:
                                t["status"] = e_stat
                                t["progress"] = int(e_prog)
                                t["completed_at"] = ""
                            t["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            save_admin_tasks_store(store)
                            st.session_state[edit_state_k] = False
                            st.rerun()
                        elif cancel_ed:
                            st.session_state[edit_state_k] = False
                            st.rerun()

        elif task_view_mode == "📋 Kanban Board":
            st.caption("📋 **Visual Kanban Board:** Teeno stages ek saath dekho — 1 click mein Focus ya Done kar do.")
            kb1, kb2, kb3 = st.columns(3)
            kb_buckets = [
                (kb1, "📋 Not Started", "#64748b", [t for t in filtered if t.get("status") == "Not Started"]),
                (kb2, "⚡ In Progress", "#2563eb", [t for t in filtered if t.get("status") == "In Progress"]),
                (kb3, "⏳ Waiting / Blocked", "#d97706", [t for t in filtered if t.get("status") in ("Waiting on RO/Vendor", "Blocked")]),
            ]
            for col_k, hdr_k, clr_k, items_k in kb_buckets:
                with col_k:
                    st.markdown(
                        f"<div style='padding:8px 12px;border-radius:10px;background:{clr_k}18;border-left:4px solid {clr_k};"
                        f"font-weight:800;font-size:13.5px;color:{selected_theme['text']};margin-bottom:8px;'>{hdr_k} ({len(items_k)})</div>",
                        unsafe_allow_html=True
                    )
                    if not items_k:
                        st.caption("— Clear ✓")
                    for tk in items_k:
                        tk_id = tk["id"]
                        tk_d = _task_due(tk)
                        tk_p = int(tk.get("progress", 0) or 0)
                        tk_ent = str(tk.get("entity", "") or "").strip()
                        tk_due_s = "🔴 Overdue" if tk_d < today_d else ("📅 Today" if tk_d == today_d else f"{tk_d:%d %b}")
                        st.markdown(
                            f"<div style='border:1px solid {selected_theme['line']};border-top:3px solid {clr_k};border-radius:10px;"
                            f"padding:9px 11px;margin-bottom:4px;background:{selected_theme['card1']};'>"
                            f"<div style='font-size:13px;font-weight:800;color:{selected_theme['text']};'>#{int(tk.get('order_no',1) or 1)} {html_module.escape(str(tk.get('title','')))}</div>"
                            f"<div style='font-size:11px;color:{selected_theme['muted']};margin-top:3px;'>{html_module.escape(str(tk.get('priority','')))} · {tk_due_s}"
                            f"{(' · 🏷️ ' + html_module.escape(tk_ent)) if tk_ent else ''} · <b>{tk_p}%</b></div>"
                            f"</div>",
                            unsafe_allow_html=True
                        )
                        kba, kbb = st.columns(2)
                        if kba.button("🎯 Focus", key=f"kb_foc_{tk_id}", width="stretch"):
                            _start_task_countdown(store, tk, now_ist)
                            save_admin_tasks_store(store)
                            st.rerun()
                        if kbb.button("✅ Done", key=f"kb_done_{tk_id}", width="stretch"):
                            _award_early_finish_bonus(store, tk, now_ist, today_iso)
                            tk["progress"] = 100
                            tk["status"] = "Completed"
                            tk["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            tk["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            _spawn_recurring_task_if_needed(store, tk, today_d)
                            if store.get("active_focus_id") == tk_id:
                                store["active_focus_id"] = ""
                            save_admin_tasks_store(store)
                            st.rerun()

        else:
            st.caption("✏️ **Pro Bulk Edit Table:** Visual progress bars + cleanest column order — ek saath multiple rows edit karke **💾 Save Table Changes** daba do.")
            edit_rows = []
            for t in filtered:
                d_val = _task_due(t)
                due_obj = d_val if d_val.year < 2099 else today_d
                edit_rows.append({
                    "Serial #": int(t.get("order_no", 99) or 99),
                    "Done ✅": t.get("status") == "Completed",
                    "Pin 🎯": bool(t.get("pinned", False)),
                    "Task Title": t.get("title", ""),
                    "Priority": t.get("priority", "🟡 P3 - Medium"),
                    "Status": t.get("status", "Not Started"),
                    "Progress %": int(t.get("progress", 0)),
                    "Due Date": due_obj,
                    "RO / Vendor / Veh": t.get("entity", ""),
                    "Follow-Up With": t.get("follow_up_with", ""),
                    "Next Action": t.get("next_action", ""),
                    "Deadline (Hrs)": float(t.get("deadline_hrs", t.get("focus_target_hrs", 1.0)) or 1.0),
                    "Category": t.get("category", ADMIN_TASK_CATEGORIES[0]),
                    "Recurrence": t.get("recurrence", "One-Time"),
                    "Remarks": t.get("remarks", ""),
                    "ID": t["id"],
                })
            df_edit_in = pd.DataFrame(edit_rows)

            edited_df = st.data_editor(
                df_edit_in,
                width="stretch",
                hide_index=True,
                num_rows="fixed",
                height=min(560, 95 + len(df_edit_in) * 38),
                disabled=["ID"],
                column_config={
                    "Serial #": st.column_config.NumberColumn("#", min_value=1, max_value=999, step=1, width="small"),
                    "Done ✅": st.column_config.CheckboxColumn("Done", width="small"),
                    "Pin 🎯": st.column_config.CheckboxColumn("Pin", width="small"),
                    "Task Title": st.column_config.TextColumn("Task Title", width="large", required=True),
                    "Priority": st.column_config.SelectboxColumn("Priority", options=ADMIN_TASK_PRIORITIES, required=True),
                    "Status": st.column_config.SelectboxColumn("Status", options=ADMIN_TASK_STATUSES, required=True),
                    "Progress %": st.column_config.NumberColumn("Progress %", min_value=0, max_value=100, step=5, format="%d%%"),
                    "Due Date": st.column_config.DateColumn("Due Date", format="DD-MM-YYYY"),
                    "RO / Vendor / Veh": st.column_config.TextColumn("RO / Vendor", width="small"),
                    "Follow-Up With": st.column_config.TextColumn("Follow-Up", width="small"),
                    "Next Action": st.column_config.TextColumn("Next Action", width="large"),
                    "Deadline (Hrs)": st.column_config.NumberColumn("Hrs", min_value=0.25, max_value=12.0, step=0.25, format="%.2fh"),
                    "Category": st.column_config.SelectboxColumn("Category", options=ADMIN_TASK_CATEGORIES, required=True),
                    "Recurrence": st.column_config.SelectboxColumn("Repeat", options=ADMIN_TASK_RECURRENCES, required=True),
                    "Remarks": st.column_config.TextColumn("Remarks", width="medium"),
                    "ID": st.column_config.TextColumn("ID", width="small"),
                },
                key=f"adm_task_editor_{scope_view}_{len(filtered)}"
            )

            sv_c1, sv_c2, sv_c3 = st.columns([1.6, 1.8, 1.8])
            if sv_c1.button("💾 Save Table Changes", key="adm_save_table_btn", type="primary", width="stretch"):
                task_by_id = {t["id"]: t for t in store["tasks"]}
                spawned_cnt = 0
                updated_cnt = 0
                for _, er in edited_df.iterrows():
                    tid = str(er["ID"])
                    t_obj = task_by_id.get(tid)
                    if not t_obj:
                        continue
                    was_done = t_obj.get("status") == "Completed"
                    now_done = bool(er["Done ✅"]) or str(er["Status"]) == "Completed" or int(er["Progress %"]) >= 100
                    t_obj["order_no"] = int(er["Serial #"] or 99)
                    t_obj["deadline_hrs"] = float(er.get("Deadline (Hrs)", 1.0) or 1.0)
                    t_obj["pinned"] = bool(er["Pin 🎯"])
                    t_obj["priority"] = str(er["Priority"])
                    t_obj["category"] = str(er["Category"])
                    t_obj["title"] = str(er["Task Title"]).strip() or t_obj["title"]
                    t_obj["entity"] = str(er["RO / Vendor / Veh"] or "").strip()
                    t_obj["follow_up_with"] = str(er["Follow-Up With"] or "").strip()
                    t_obj["next_action"] = str(er["Next Action"] or "").strip()
                    t_obj["recurrence"] = str(er["Recurrence"])
                    t_obj["remarks"] = str(er["Remarks"] or "").strip()
                    try:
                        dd_v = er["Due Date"]
                        t_obj["due_date"] = dd_v.isoformat() if hasattr(dd_v, "isoformat") else str(dd_v)[:10]
                    except Exception:
                        pass
                    if now_done:
                        t_obj["status"] = "Completed"
                        t_obj["progress"] = 100
                        if not was_done:
                            t_obj["completed_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                            if _spawn_recurring_task_if_needed(store, t_obj, today_d):
                                spawned_cnt += 1
                    else:
                        t_obj["status"] = "In Progress" if (was_done and str(er["Status"]) == "Completed") else str(er["Status"])
                        p_val = int(er["Progress %"])
                        t_obj["progress"] = min(95, p_val) if (was_done and p_val >= 100) else p_val
                        t_obj["completed_at"] = ""
                    t_obj["updated_at"] = now_ist.strftime("%Y-%m-%d %H:%M")
                    updated_cnt += 1
                save_admin_tasks_store(store)
                msg = f"✅ Saved {updated_cnt} task(s)!" + (f" Auto-scheduled {spawned_cnt} next recurring cycle(s)." if spawned_cnt else "")
                st.success(msg)
                st.rerun()

            sel_id_opts = [f"{t['id']} | {t['title'][:50]}" for t in filtered]
            picked_manage = sv_c2.selectbox("Quick Action on Task:", sel_id_opts, key="adm_quick_manage_sel", label_visibility="collapsed")
            m_tid = picked_manage.split(" | ")[0]
            qa1, qa2 = sv_c3.columns(2)
            if qa1.button("🎯 Start Focus", key="adm_lock_focus_btn", width="stretch"):
                _lk_obj = next((t for t in store["tasks"] if t["id"] == m_tid), None)
                if _lk_obj is not None:
                    _start_task_countdown(store, _lk_obj, now_ist)
                else:
                    store["active_focus_id"] = m_tid
                save_admin_tasks_store(store)
                st.rerun()
            if qa2.button("🗑️ Delete Task", key="adm_del_task_btn", width="stretch"):
                store["tasks"] = [t for t in store["tasks"] if t["id"] != m_tid]
                if store.get("active_focus_id") == m_tid:
                    store["active_focus_id"] = ""
                save_admin_tasks_store(store)
                st.warning(f"Deleted {m_tid}.")
                st.rerun()

    # --- TAB 2: QUICK ADD + 1-CLICK TRANSPORT / GPS ROUTINE PACKS ---
    elif active_tsk_tab == "t_add":
        st.markdown("### ⚡ 1-Click Load Transport & GPS Routine Packs")
        st.caption("Zero typing — load your daily/weekly routine checklist in 1 click (automatically skips duplicates for today).")
        rp_cols = st.columns(len(ADMIN_ROUTINE_PACKS))
        for idx_rp, (pack_name, pack_items) in enumerate(ADMIN_ROUTINE_PACKS.items()):
            if rp_cols[idx_rp].button(pack_name, key=f"adm_load_pack_{idx_rp}", width="stretch"):
                existing_today = {
                    str(t.get("title", "")).strip().lower()
                    for t in store["tasks"]
                    if t.get("status") != "Completed" and str(t.get("due_date", "")) == today_iso
                }
                added_n = 0
                for item in pack_items:
                    if item["title"].strip().lower() in existing_today:
                        continue
                    seq = int(store.get("seq", len(store["tasks"]) + 1))
                    store["tasks"].insert(0, {
                        "id": f"T-{seq:04d}",
                        "title": item["title"],
                        "category": item["category"],
                        "priority": item["priority"],
                        "status": "Not Started",
                        "progress": 0,
                        "due_date": today_iso,
                        "time_slot": item["slot"],
                        "entity": item["entity"],
                        "follow_up_with": "",
                        "recurrence": item["recurrence"],
                        "pinned": item["priority"].startswith("🔴"),
                        "next_action": item["next_action"],
                        "remarks": "",
                        "created_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                        "updated_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                        "completed_at": ""
                    })
                    store["seq"] = seq + 1
                    added_n += 1
                save_admin_tasks_store(store)
                if added_n:
                    st.success(f"✅ Added {added_n} routine task(s) for today!")
                    st.rerun()
                else:
                    st.info("All tasks from this routine pack are already active for today!")

        st.markdown("---")
        st.markdown("### ➕ Add New Task (5-Second Entry)")
        with st.form("adm_new_task_form", clear_on_submit=True):
            r1_1, r1_2, r1_3 = st.columns([2.2, 1.2, 1.0])
            nt_title = r1_1.text_input("Task Title*", placeholder="e.g., Fix FleetX GPS offline for DL01LAN1466 / Clear Tejas Cargo held bill")
            nt_cat = r1_2.selectbox("Category", ADMIN_TASK_CATEGORIES)
            nt_pri = r1_3.selectbox("Priority", ADMIN_TASK_PRIORITIES, index=1)

            r2_0, r2_dl, r2_1, r2_2, r2_3 = st.columns([0.85, 0.95, 1.0, 1.1, 1.0])
            nt_order = r2_0.number_input("Serial # (1,2,3)", min_value=1, max_value=999, value=len(open_tasks) + 1, step=1)
            nt_dl_hrs = r2_dl.selectbox("Deadline Hours", [0.25, 0.5, 1.0, 1.5, 2.0, 3.0, 4.0, 6.0], index=2, format_func=lambda x: f"{int(x*60)} mins" if x < 1 else f"{x:g} Hr(s)")
            nt_due = r2_1.date_input("Due Date", value=today_d)
            nt_slot = r2_2.selectbox("Time Slot", ADMIN_TASK_SLOTS)
            nt_rec = r2_3.selectbox("Recurrence", ADMIN_TASK_RECURRENCES)
            nt_prog = 0

            r3_1, r3_2, r3_3 = st.columns([1.3, 1.3, 1.6])
            nt_entity = r3_1.text_input("RO / Branch / Route / Vehicle / Vendor", placeholder="e.g., DELRO / BWNDLH-DELAP / E Wheels")
            nt_follow = r3_2.text_input("Follow-Up With (Person/Team)", placeholder="e.g., Shailendra / Finance / Indore Hub")
            nt_next = r3_3.text_input("Exact Next Step (Anti-Distraction)", placeholder="e.g., Call vendor at 11 AM & confirm GPS ping")

            r4_1, r4_2 = st.columns([2.6, 1.4])
            nt_rem = r4_1.text_input("Remarks / Bill No. / Reference", placeholder="Optional notes, bill ID, or vehicle number")
            nt_pin = r4_2.checkbox("🎯 Pin to Top Focus Immediately", value=False)

            sub_nt = st.form_submit_button("➕ Add Task to Hub", type="primary", width="stretch")
            if sub_nt:
                if not nt_title.strip():
                    st.error("Please enter a Task Title.")
                else:
                    seq = int(store.get("seq", len(store["tasks"]) + 1))
                    tid = f"T-{seq:04d}"
                    new_t_obj = {
                        "id": tid,
                        "order_no": int(nt_order),
                        "deadline_hrs": float(nt_dl_hrs),
                        "title": nt_title.strip(),
                        "category": nt_cat,
                        "priority": nt_pri,
                        "status": "In Progress" if nt_prog > 0 else "Not Started",
                        "progress": int(nt_prog),
                        "due_date": nt_due.isoformat(),
                        "time_slot": nt_slot,
                        "entity": nt_entity.strip(),
                        "follow_up_with": nt_follow.strip(),
                        "recurrence": nt_rec,
                        "pinned": bool(nt_pin),
                        "next_action": nt_next.strip(),
                        "remarks": nt_rem.strip(),
                        "created_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                        "updated_at": now_ist.strftime("%Y-%m-%d %H:%M"),
                        "completed_at": ""
                    }
                    store["tasks"].insert(0, new_t_obj)
                    store["seq"] = seq + 1
                    if nt_pin:
                        _start_task_countdown(store, new_t_obj, now_ist, hrs_override=float(nt_dl_hrs))
                    save_admin_tasks_store(store)
                    log_user_activity("admin", "Task Added", f"{tid} · {nt_title.strip()}")
                    st.success(f"✅ Task `{tid}` added!")
                    st.rerun()

    # --- TAB 3: DYNAMIC SUMMARY & ANALYTICS ---
    elif active_tsk_tab == "t_sum":
        sh1, sh2 = st.columns([2.2, 1.4])
        sum_grp = sh2.selectbox(
            "Group Summary By:",
            ["Category-wise", "Priority-wise", "Status-wise", "RO / Vendor / Entity-wise", "Month-wise"],
            key="adm_task_sum_grp"
        )
        sh1.markdown(f"### 📊 Dynamic Task Progress Summary ({sum_grp})")

        sum_df = build_admin_tasks_summary_df(tasks, sum_grp, today_d)
        render_centered_html_table(sum_df, height=400, csv_filename=f"Admin_Tasks_{sum_grp}.csv")

        if PLOTLY_AVAILABLE and tasks:
            ch1, ch2 = st.columns(2)
            df_ch = pd.DataFrame(tasks)
            with ch1:
                cat_open = df_ch[~df_ch['status'].eq('Completed')].groupby('category').size().reset_index(name='Open Tasks').sort_values('Open Tasks', ascending=True)
                if not cat_open.empty:
                    fig_c = px.bar(cat_open, x='Open Tasks', y='category', orientation='h', title='Open Workload by Category', text_auto=True, color_discrete_sequence=[selected_theme['blue']])
                    fig_c.update_layout(plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", font_color=selected_theme["text"], yaxis_title="", margin=dict(t=35, b=10, l=10, r=15))
                    st.plotly_chart(fig_c, width="stretch")
            with ch2:
                st_dist = df_ch.groupby('status').size().reset_index(name='Tasks')
                if not st_dist.empty:
                    fig_s = px.pie(st_dist, values='Tasks', names='status', title='Overall Task Status Split', hole=0.45)
                    fig_s.update_layout(plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", font_color=selected_theme["text"], margin=dict(t=35, b=10, l=10, r=10))
                    st.plotly_chart(fig_s, width="stretch")

    # --- TAB 4: EOD BRIEF, EXCEL REPORT & LIFETIME BACKUP ---
    elif active_tsk_tab == "t_exp":
        st.markdown("### 📝 1-Click EOD / Leadership Status Update (WhatsApp & Email)")
        eod_txt = build_admin_eod_brief_text(tasks, today_d)
        st.text_area("Copy & send directly:", value=eod_txt, height=240, key="adm_eod_brief_box")

        st.markdown("---")
        st.markdown("### 📥 Export Styled Excel & Lifetime Backup")
        ex1, ex2, ex3 = st.columns(3)
        _t_xl_sig = (len(tasks), len(done_tasks), len(open_tasks), today_iso)
        if ex1.button("⚙️ Prepare Task Progress Excel", key="adm_prep_task_xl", type="primary", width="stretch"):
            st.session_state["_adm_task_xl_bytes"] = (_t_xl_sig, build_admin_tasks_excel_bytes(tasks, today_d))
        if isinstance(st.session_state.get("_adm_task_xl_bytes"), tuple) and st.session_state["_adm_task_xl_bytes"][0] == _t_xl_sig:
            ex1.download_button(
                "⬇️ Download Task Progress (.xlsx)",
                data=st.session_state["_adm_task_xl_bytes"][1],
                file_name=f"Ajay_Ops_Task_Tracker_{now_ist:%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="adm_dl_task_xl"
            )

        json_backup_bytes = json.dumps(store, indent=2, ensure_ascii=False).encode("utf-8")
        ex2.download_button(
            "💾 Download Lifetime Backup (.json)",
            data=json_backup_bytes,
            file_name=f"admin_tasks_backup_{now_ist:%Y%m%d}.json",
            mime="application/json",
            width="stretch",
            key="adm_dl_task_json"
        )

        if ex3.button("☁️ Sync Tasks to GitHub Cloud Now", key="adm_sync_gh_tasks_btn", width="stretch"):
            with st.spinner("Syncing snapshot (including your tasks) to GitHub Cloud..."):
                ok_g, msg_g = push_snapshot_to_github_release()
            if ok_g:
                st.success(msg_g)
            else:
                st.warning(f"Cloud sync info: {msg_g}")

        up_json = st.file_uploader("♻️ Restore Tasks from Lifetime JSON Backup:", type=["json"], key="adm_restore_task_json")
        if up_json is not None:
            r_dig = hashlib.sha256(up_json.getbuffer()).hexdigest()
            if st.session_state.get("_adm_last_restored_json") != r_dig:
                try:
                    loaded_b = json.loads(bytes(up_json.getbuffer()).decode("utf-8"))
                    if isinstance(loaded_b, dict) and isinstance(loaded_b.get("tasks"), list):
                        save_admin_tasks_store(loaded_b)
                        st.session_state["_adm_last_restored_json"] = r_dig
                        st.success(f"✅ Restored {len(loaded_b['tasks'])} tasks!")
                        st.rerun()
                    else:
                        st.error("Invalid backup JSON format.")
                except Exception as exc:
                    st.error(f"Could not read JSON: {exc}")
# === [MODULE_END: Admin Task & Focus Hub] ===




# ==========================================
# 7D. NETWORK UTILIZATION v3 — DYNAMIC ENGINE, INSTANT CALL-ANSWER, FAILURES/ACHIEVEMENTS & EXCEL 2013 LIVE WORKBOOK
# ==========================================




# === [MODULE_START: AI Analyst & Learning Hub (Admin Only)] ===
DEFAULT_LD_TRACKS = {
    "🗣️ Spoken English (Leadership & CEO Calls)": [
        "Practice 5 concise status-update sentences (No filler words, direct numbers first)",
        "Rehearse 2-minute National Linehaul cost & utilization review pitch for CEO/AVP",
        "Learn 10 polite escalation phrases for RO & Vendor calls (e.g. 'Could you please expedite...')",
        "Record a 60-second voice summary of today's Fleet Exceptions & review clarity",
        "Master crisp email replies (Acknowledge -> Verify -> Action -> Timeline)"
    ],
    "📊 Excel 2013, Power Query & VBA": [
        "Build 1 in-memory Scripting.Dictionary VBA lookup macro (zero VLOOKUP lag)",
        "Use Power Query to clean & append 3 monthly CSV/Excel exports in 1 click",
        "Master SUMIFS / IFERROR / dynamic Named Ranges compatible with Excel 2013",
        "Practice Conditional Formatting rules (<60% Red, 60-80% Amber, >=80% Green)"
    ],
    "🐍 Python, Pandas & Streamlit Automation": [
        "Write a clean Pandas groupby + agg pipeline with weighted utilization & CPK",
        "Automate a repetitive Excel report using XlsxWriter with native formulas",
        "Understand GitHub Actions cron jobs & Streamlit Secrets management",
        "Practice Playwright / PDFPlumber scraping error handling & retries"
    ],
    "📈 Power BI & Fleet Cost Optimization": [
        "Design a 1-page executive scorecard (Trips, MT, Cost, Util %, CPK)",
        "Analyze Round-Trip vs One-Side underutilization & backhaul load clubbing",
        "Audit Fixed-Per-Month (/26 vs /30) vs Fixed-Per-Trip cost parity across branches"
    ]
}

def load_ld_progress():
    path = FILE_MAP.get("LD_PROGRESS", "")
    raw = _read_json_fast(path, None)
    if not isinstance(raw, dict) and path:
        raw = _read_json_fast(path + ".bak", None)
    if isinstance(raw, dict):
        raw.setdefault("completed", [])
        raw.setdefault("notes", "")
        raw.setdefault("custom_items", [])
        return raw
    return {"completed": [], "notes": "", "custom_items": []}

def save_ld_progress(obj):
    path = FILE_MAP.get("LD_PROGRESS", "")
    if path:
        _write_json_fast(path, obj)
        try:
            _write_json_fast(path + ".bak", obj)
        except Exception:
            pass

def _discover_latest_gemini_flash_models(api_key):
    """Query Gemini API for active generateContent models so deprecated model names never break the app."""
    import requests
    try:
        r = requests.get(f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}", timeout=15)
        if r.status_code != 200:
            return []
        models = r.json().get("models", [])
        usable = [
            str(m.get("name", "")).replace("models/", "")
            for m in models
            if "generateContent" in (m.get("supportedGenerationMethods") or [])
            and "gemini" in str(m.get("name", "")).lower()
            and "embedding" not in str(m.get("name", "")).lower()
            and "tts" not in str(m.get("name", "")).lower()
            and "image" not in str(m.get("name", "")).lower()
        ]
        # Prefer latest flash models first
        flash_m = sorted([x for x in usable if "flash" in x.lower()], reverse=True)
        other_m = sorted([x for x in usable if "flash" not in x.lower()], reverse=True)
        return (flash_m + other_m)[:6]
    except Exception:
        return []

def _call_gemini_rest_api(api_key, prompt_text, system_instruction="", use_google_search=True, model_name="gemini-3.0-flash"):
    """Zero-dependency direct REST call to Gemini API with automatic 404 model fallback & Live Google Search grounding."""
    import requests
    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt_text}]}],
        "generationConfig": {"temperature": 0.3, "maxOutputTokens": 4096}
    }
    if system_instruction:
        payload["systemInstruction"] = {"parts": [{"text": system_instruction}]}
    if use_google_search:
        payload["tools"] = [{"google_search": {}}]

    # Build ordered candidate list (user pick first, then latest fallbacks)
    base_candidates = ["gemini-3.0-flash", "gemini-2.5-flash", "gemini-2.5-pro", "gemini-2.5-flash-lite"]
    if model_name and not str(model_name).startswith("Auto"):
        candidates = [model_name] + [x for x in base_candidates if x != model_name]
    else:
        candidates = list(base_candidates)

    resp = None
    tried = set()
    for cand in candidates:
        tried.add(cand)
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{cand}:generateContent?key={api_key}"
        resp = requests.post(url, json=payload, timeout=60)
        if resp.status_code == 200:
            break
        if resp.status_code != 404:
            raise RuntimeError(f"Gemini API Error {resp.status_code}: {resp.text[:350]}")

    # If all static candidates returned 404, auto-discover active models from Google API
    if resp is None or resp.status_code == 404:
        for live_m in _discover_latest_gemini_flash_models(api_key):
            if live_m in tried:
                continue
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{live_m}:generateContent?key={api_key}"
            resp = requests.post(url, json=payload, timeout=60)
            if resp.status_code == 200:
                break

    if resp is None or resp.status_code != 200:
        err_txt = resp.text[:350] if resp is not None else "No response"
        code_txt = resp.status_code if resp is not None else "N/A"
        raise RuntimeError(f"Gemini API Error {code_txt}: {err_txt}")
    res_json = resp.json()
    cands = res_json.get("candidates", [])
    if not cands:
        raise RuntimeError("No response returned by Gemini API.")
    parts = cands[0].get("content", {}).get("parts", [])
    answer_text = "\n".join(str(p.get("text", "")) for p in parts if p.get("text")).strip()
    sources = []
    gm = cands[0].get("groundingMetadata", {})
    for ch in gm.get("groundingChunks", []):
        web = ch.get("web", {})
        if web.get("uri"):
            sources.append((web.get("title") or web.get("uri"), web.get("uri")))
    return answer_text, sources

def _build_db_context_snapshot(data):
    """Build a compact, accurate live schema + KPI summary of Trackon's loaded datasets for the AI."""
    lines = ["LIVE TRACKON DATABASE SNAPSHOT:"]
    ds_map = {
        "df_ops": ("Operations Scheduled Trips", data.get('Legwise_Processed_Data', pd.DataFrame())),
        "df_ven": ("Vendor Performance Scheduled Trips", data.get('Vendor_Perf_Raw', pd.DataFrame())),
        "df_pay": ("Payment Bills", prepare_payment_dashboard_frame(data.get('Payment_Raw', data.get('Master_Database', pd.DataFrame())))),
        "df_cpk": ("Network Utilization Trip-wise (CPK_Raw_Data)", data.get('CPK_Raw_Data', pd.DataFrame())),
        "df_daily": ("Network Utilization Day-wise (CPK_Daily_Data)", data.get('CPK_Daily_Data', pd.DataFrame())),
    }
    for var_n, (lbl, df_x) in ds_map.items():
        if isinstance(df_x, pd.DataFrame) and not df_x.empty:
            cols_preview = ", ".join(list(df_x.columns)[:24])
            lines.append(f"- `{var_n}` ({lbl}): {len(df_x):,} rows | Columns: {cols_preview}")
        else:
            lines.append(f"- `{var_n}` ({lbl}): EMPTY")
    return "\n".join(lines), {k: v[1] for k, v in ds_map.items()}

def render_ai_and_learning_hub(data):
    """Master Admin-only Super AI Analyst (Gemini + Google Search + 2-Min DB Report Builder) & Learning Hub."""
    if st.session_state.get('username') != 'admin':
        st.error("🚫 Access Denied. AI Analyst & Learning Hub is strictly restricted to Master Admin.")
        st.stop()

    st.markdown("## 🤖 AI Analyst & Learning Hub (Admin Private)")
    st.caption("🌐 Live Google Search + 📊 2-Min Trackon Database Report Builder (with Styled Excel Export) + 🎓 Personal Learning & Development Tracker")

    tab_ai, tab_ld = st.tabs([
        "🧠 1. Super AI Analyst & 2-Min Report Builder",
        "🎓 2. Learning & Development (L&D) Hub"
    ])

    # =========================================================
    # TAB 1: SUPER AI ANALYST + LIVE GOOGLE SEARCH + DB REPORT BUILDER
    # =========================================================
    with tab_ai:
        secret_key = ""
        try:
            secret_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
        except Exception:
            secret_key = ""

        if not secret_key:
            with st.expander("🔑 Connect Free Gemini API Key (1-Time Setup)", expanded=not bool(st.session_state.get("_admin_gemini_key"))):
                st.caption("Free key **aistudio.google.com/apikey** se 30 second mein milti hai. Permanent rakhne ke liye Streamlit **Manage app → Settings → Secrets** mein `GEMINI_API_KEY = \"AIza...\"` daal do.")
                k_in = st.text_input("Paste Gemini API Key (Session):", type="password", value=st.session_state.get("_admin_gemini_key", ""), key="adm_gem_key_inp")
                if k_in.strip():
                    st.session_state["_admin_gemini_key"] = k_in.strip()
        api_key = secret_key or st.session_state.get("_admin_gemini_key", "")

        db_ctx_text, db_frames = _build_db_context_snapshot(data)
        with st.expander("📦 Connected Live Trackon Database Tables", expanded=False):
            st.markdown(db_ctx_text)

        m_c1, m_c2, m_c3 = st.columns([1.6, 1.4, 1.2])
        ai_mode = m_c1.selectbox(
            "AI Mode:",
            [
                "📊 Trackon Database Report Builder (Auto Table + Excel)",
                "🌐 Smart Assistant + Live Google Search",
                "✍️ Corporate Email / English / VBA / Python Coach"
            ],
            key="adm_ai_mode_sel"
        )
        use_search = m_c2.toggle("🌐 Live Google Search", value=("Google Search" in ai_mode), key="adm_ai_google_toggle")
        model_pick = m_c3.selectbox("Model:", ["gemini-3.0-flash", "Auto (Latest Flash)", "gemini-2.5-flash", "gemini-2.5-pro"], key="adm_ai_model_sel")

        st.caption("⚡ **1-Click Quick Prompts:**")
        qp1, qp2, qp3, qp4 = st.columns(4)
        if qp1.button("🔴 DELRO Top Late Vendors", key="ai_qp1", width="stretch"):
            st.session_state["adm_ai_prompt_box"] = "DELRO ke sabse kharab vendors aur routes ki summary table banao (Total Trips, Late Arrival count & %, Avg Delay) — worst first sort karke."
        if qp2.button("🚛 National LH <60% Util", key="ai_qp2", width="stretch"):
            st.session_state["adm_ai_prompt_box"] = "National LH mein jin Route Pairs ka utilization 60% se kam hai unki Route Pair + Capacity wise summary table banao (Trips, Weight, Cap, Util %, Cost, CPK)."
        if qp3.button("💳 Pending Bills >10 Days", key="ai_qp3", width="stretch"):
            st.session_state["adm_ai_prompt_box"] = "Un sabhi stuck payment bills (Draft, Cost Control, Finance Pending/Hold) ki RO-wise summary banao jo 10 din se zyada pending hain (Bill Count & Total Amount)."
        if qp4.button("🌐 Latest Diesel/CNG Rate", key="ai_qp4", width="stretch"):
            st.session_state["adm_ai_prompt_box"] = "Delhi mein aaj CNG aur Diesel ka latest price kya hai? Short mein batao."

        user_prompt = st.text_area(
            "Ask Anything (Hindi / Hinglish / English):",
            key="adm_ai_prompt_box",
            height=95,
            placeholder="e.g., 'DELRO aur MUMRO ke sabse zyada late departure branches ki report banao' ya 'Excel 2013 VBA macro likho...'"
        )

        if st.button("🚀 Ask Super AI", key="adm_ai_run_btn", type="primary", width="stretch"):
            if not api_key:
                st.error("🔑 Pehle Gemini API Key daalo (upar expander mein ya Streamlit Secrets mein `GEMINI_API_KEY`).")
            elif not user_prompt.strip():
                st.warning("Kuch sawal ya report request likho!")
            else:
                with st.spinner("🤖 AI soch raha hai aur live data / Google check kar raha hai..."):
                    try:
                        if "Database Report Builder" in ai_mode:
                            sys_inst = (
                                "You are Ajay's expert Trackon Fleet Operations Data Analyst. "
                                "You have access to 5 pandas DataFrames already loaded in memory: "
                                "`df_ops`, `df_ven`, `df_pay`, `df_cpk`, `df_daily`.\n"
                                + db_ctx_text + "\n\n"
                                "When the user asks for a report or analysis from the database:\n"
                                "1. Provide a crisp 3-5 line explanation in the user's language (Hinglish/English).\n"
                                "2. Return a single ```python ... ``` code block that computes the exact answer into a pandas DataFrame variable named `result_df` (never modify original DataFrames, never import os/sys/subprocess, use only pd and np).\n"
                                "3. Sort `result_df` worst-first or most relevant first and keep columns clean and executive-ready."
                            )
                            ans_txt, srcs = _call_gemini_rest_api(api_key, user_prompt.strip(), sys_inst, use_google_search=False, model_name=model_pick)
                            st.session_state["_adm_ai_last_ans"] = ans_txt
                            st.session_state["_adm_ai_last_srcs"] = srcs
                            st.session_state["_adm_ai_last_df"] = None

                            # Safely execute generated Pandas report code to produce instant table + Excel!
                            code_m = re.search(r"```python\s*(.*?)```", ans_txt, re.DOTALL | re.IGNORECASE)
                            if code_m:
                                gen_code = code_m.group(1).strip()
                                banned = ("import os", "import sys", "subprocess", "open(", "__import__", "eval(", "exec(", "shutil", "rmdir", "remove(")
                                if not any(b in gen_code for b in banned):
                                    safe_ns = {
                                        "pd": pd, "np": np,
                                        "df_ops": db_frames["df_ops"].copy(),
                                        "df_ven": db_frames["df_ven"].copy(),
                                        "df_pay": db_frames["df_pay"].copy(),
                                        "df_cpk": db_frames["df_cpk"].copy(),
                                        "df_daily": db_frames["df_daily"].copy(),
                                    }
                                    exec(gen_code, {"__builtins__": {"len": len, "int": int, "float": float, "str": str, "round": round, "sum": sum, "min": min, "max": max, "sorted": sorted, "list": list, "dict": dict, "set": set, "tuple": tuple, "range": range, "zip": zip, "enumerate": enumerate, "abs": abs, "bool": bool}}, safe_ns)
                                    res_df = safe_ns.get("result_df")
                                    if isinstance(res_df, pd.DataFrame):
                                        st.session_state["_adm_ai_last_df"] = res_df.reset_index(drop=True)
                        else:
                            sys_inst = (
                                "You are Ajay's sharp, warm, practical AI peer & executive coach for Trackon Fleet Operations in India. "
                                "Answer directly in the user's language (Hinglish/English), zero fluff. "
                                "Use ₹/INR, Lakhs/Crores, metric units, and Excel 2013 compatibility when giving Excel/VBA help."
                            )
                            ans_txt, srcs = _call_gemini_rest_api(api_key, user_prompt.strip(), sys_inst, use_google_search=use_search, model_name=model_pick)
                            st.session_state["_adm_ai_last_ans"] = ans_txt
                            st.session_state["_adm_ai_last_srcs"] = srcs
                            st.session_state["_adm_ai_last_df"] = None
                    except Exception as exc:
                        st.error(f"AI Error: {exc}")

        if st.session_state.get("_adm_ai_last_ans"):
            st.markdown("---")
            st.markdown("### 💡 AI Response")
            st.markdown(st.session_state["_adm_ai_last_ans"])
            if st.session_state.get("_adm_ai_last_srcs"):
                st.caption("🌐 **Google Search Sources:** " + " · ".join(f"[{t}]({u})" for t, u in st.session_state["_adm_ai_last_srcs"][:5]))

        ai_df = st.session_state.get("_adm_ai_last_df")
        if isinstance(ai_df, pd.DataFrame) and not ai_df.empty:
            st.markdown(f"### 📊 Live AI-Generated Report ({len(ai_df):,} rows)")
            render_centered_html_table(ai_df, height=440, show_grand_total=True, csv_filename="AI_Generated_Report.csv")
            _ai_buf = io.BytesIO()
            with pd.ExcelWriter(_ai_buf, engine='xlsxwriter') as _aw:
                write_styled_sheet_to_excel(_aw, ai_df, "AI_Report", sheet_type="generic", preserve_order=True)
            st.download_button(
                "⬇️ Download AI Report (Styled Excel .xlsx)",
                data=_ai_buf.getvalue(),
                file_name=f"Trackon_AI_Report_{get_ist_now():%d_%b_%Y_%H%M}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="adm_ai_dl_excel_btn"
            )

    # =========================================================
    # TAB 2: LEARNING & DEVELOPMENT (L&D) HUB
    # =========================================================
    with tab_ld:
        ld_store = load_ld_progress()
        comp_set = set(ld_store.get("completed", []))

        all_items = []
        for trk, items in DEFAULT_LD_TRACKS.items():
            for it in items:
                all_items.append((trk, it))
        for ci in ld_store.get("custom_items", []):
            all_items.append((ci.get("track", "⭐ Custom Goal"), ci.get("title", "")))

        done_cnt = sum(1 for _, it in all_items if it in comp_set)
        tot_cnt = max(1, len(all_items))
        st.progress(done_cnt / tot_cnt, text=f"🎓 Overall L&D Progress: {done_cnt}/{len(all_items)} skills completed ({done_cnt/tot_cnt*100:.0f}%)")

        for trk_name, trk_items in DEFAULT_LD_TRACKS.items():
            t_done = sum(1 for x in trk_items if x in comp_set)
            with st.expander(f"{trk_name} — {t_done}/{len(trk_items)} Done", expanded=(t_done < len(trk_items))):
                for idx_i, item_txt in enumerate(trk_items):
                    ck_key = f"ld_ck_{hashlib.md5((trk_name + item_txt).encode()).hexdigest()[:10]}"
                    is_ck = st.checkbox(item_txt, value=(item_txt in comp_set), key=ck_key)
                    if is_ck and item_txt not in comp_set:
                        comp_set.add(item_txt)
                        ld_store["completed"] = sorted(comp_set)
                        save_ld_progress(ld_store)
                        st.rerun()
                    elif (not is_ck) and item_txt in comp_set:
                        comp_set.discard(item_txt)
                        ld_store["completed"] = sorted(comp_set)
                        save_ld_progress(ld_store)
                        st.rerun()

        st.markdown("#### ➕ Add Custom Learning Goal")
        lc1, lc2, lc3 = st.columns([1.4, 2.6, 0.9])
        new_ld_trk = lc1.selectbox("Track:", list(DEFAULT_LD_TRACKS.keys()) + ["⭐ Custom Goal"], key="ld_new_trk")
        new_ld_txt = lc2.text_input("Learning Topic:", placeholder="e.g., Practice 10 spoken English phrases for vendor negotiation", key="ld_new_txt")
        if lc3.button("➕ Add", key="ld_add_btn", width="stretch", type="primary") and new_ld_txt.strip():
            ld_store.setdefault("custom_items", []).append({"track": new_ld_trk, "title": new_ld_txt.strip()})
            save_ld_progress(ld_store)
            st.success("Added to your L&D tracker!")
            st.rerun()

        notes_val = st.text_area("📝 Daily Learning Notes / New English Phrases / Formulas:", value=ld_store.get("notes", ""), height=130, key="ld_notes_area")
        if st.button("💾 Save Learning Notes", key="ld_save_notes_btn"):
            ld_store["notes"] = notes_val
            save_ld_progress(ld_store)
            st.success("✅ Learning notes saved!")
# === [MODULE_END: AI Analyst & Learning Hub (Admin Only)] ===

# === [MODULE_START: Network Utilization] ===
_DAYWISE_CATS = ['Regional LH', 'Feeder', 'OFD', 'PickUp', 'Pickup', 'CO-LOADER', 'Co-Loader', 'Local']

def _recommend_smaller_truck(curr_cap, req_wt_kg):
    """Pick the smallest standard truck that safely carries req_wt_kg (~80-95% util) and is smaller than curr_cap."""
    c = float(curr_cap or 0)
    target_cap = max(700.0, float(req_wt_kg or 0) / 0.90)
    candidates = [item for item in TRACKON_FLEET_LADDER if item[0] < c - 300 and item[0] >= target_cap]
    if candidates:
        return candidates[0]
    smaller = [item for item in TRACKON_FLEET_LADDER if item[0] < c - 300]
    if smaller and float(req_wt_kg or 0) <= smaller[-1][0] * 1.05:
        return smaller[-1]
    return None




def _write_exact_logical_excel_sheet(writer, df_in, sheet_name, title_txt="", util_cutoff_pct=60.0, high_cpk_cutoff=5.0):
    """Write a DataFrame preserving 100% exact logical column order (no clean_dataframe_for_excel reordering) with real Excel 2013 numbers."""
    wb = writer.book
    safe_name = str(sheet_name)[:31]
    ws = wb.add_worksheet(safe_name)
    writer.sheets[safe_name] = ws

    f_title = wb.add_format({'bold': True, 'font_size': 14, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'valign': 'vcenter', 'indent': 1})
    f_hdr = wb.add_format({'bold': True, 'font_size': 10, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'border': 1, 'border_color': '#CBD5E1', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
    f_txt = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter'})
    f_txt_l = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'left', 'valign': 'vcenter'})
    f_int = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
    f_inr = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
    f_cpk = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00', 'bold': True})
    f_pct = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%', 'bold': True})
    f_sub_txt = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter'})
    f_sub_int = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
    f_sub_inr = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
    f_sub_cpk = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00'})
    f_sub_pct = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%'})
    f_gt_txt = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter'})
    f_gt_int = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
    f_gt_inr = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
    f_gt_cpk = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00'})
    f_gt_pct = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%'})
    cf_fail = wb.add_format({'bg_color': '#FDE8E8', 'font_color': '#9B1C1C', 'bold': True})
    cf_watch = wb.add_format({'bg_color': '#FEF3C7', 'font_color': '#92400E', 'bold': True})
    cf_star = wb.add_format({'bg_color': '#DEF7EC', 'font_color': '#03543F', 'bold': True})

    if df_in is None or df_in.empty:
        ws.write(0, 0, "No Data Available", f_hdr)
        return

    df = df_in.reset_index(drop=True).copy()
    hdr_r = 1 if title_txt else 0
    if title_txt:
        ws.merge_range(0, 0, 0, max(len(df.columns) - 1, 0), title_txt, f_title)
        ws.set_row(0, 26)
    ws.set_row(hdr_r, 26)
    for ci, col_name in enumerate(df.columns):
        ws.write(hdr_r, ci, str(col_name), f_hdr)

    start_r = hdr_r + 1
    u_dec = round(float(util_cutoff_pct) / 100.0, 4)
    c_lim = round(float(high_cpk_cutoff), 2)

    has_gt_last = False
    for ri, (_, row) in enumerate(df.iterrows(), start=start_r):
        first_u = str(row.iloc[0]).strip().upper() if len(row) > 0 else ''
        is_gt = first_u in ('GRAND TOTAL', 'TOTAL', 'NETWORK TOTAL', 'TOTAL SAVINGS')
        is_sub = (not is_gt) and (first_u.startswith('↳') or str(row.get('Side', '')).strip().upper() == 'UP+DOWN' or first_u.endswith(' TOTAL'))
        ws.set_row(ri, 24 if is_gt else 20)
        if is_gt and ri == start_r + len(df) - 1:
            has_gt_last = True
        _ft = f_gt_txt if is_gt else (f_sub_txt if is_sub else f_txt)
        _fi = f_gt_int if is_gt else (f_sub_int if is_sub else f_int)
        _fr = f_gt_inr if is_gt else (f_sub_inr if is_sub else f_inr)
        _fc = f_gt_cpk if is_gt else (f_sub_cpk if is_sub else f_cpk)
        _fp = f_gt_pct if is_gt else (f_sub_pct if is_sub else f_pct)
        for ci, col_name in enumerate(df.columns):
            val = row[col_name]
            c_low = str(col_name).lower()
            if pd.isna(val):
                ws.write(ri, ci, "", _ft)
                continue
            if isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
                num_v = float(val)
                if 'cpk' in c_low:
                    ws.write_number(ri, ci, num_v, _fc)
                elif 'cost' in c_low or 'rate' in c_low or 'saving' in c_low:
                    ws.write_number(ri, ci, num_v, _fr)
                elif 'util' in c_low:
                    ws.write_number(ri, ci, num_v, _fp)
                else:
                    ws.write_number(ri, ci, num_v, _fi)
                continue

            s_val = str(val).strip()
            s_clean = s_val.replace(',', '').strip()
            if s_clean.startswith('₹') and re.match(r'^₹-?\d+(?:\.\d+)?$', s_clean):
                num_v = float(s_clean[1:])
                fmt_use = _fc if ('cpk' in c_low or '.' in s_clean) else _fr
                ws.write_number(ri, ci, num_v, fmt_use)
            elif s_clean.endswith('%') and re.match(r'^-?\d+(?:\.\d+)?%$', s_clean):
                ws.write_number(ri, ci, float(s_clean[:-1]) / 100.0, _fp)
            else:
                left_col = any(k in c_low for k in ('route', 'vendor', 'branch', 'recommendation', 'metric', 'action'))
                ws.write(ri, ci, s_val, _ft if (is_gt or is_sub) else (f_txt_l if left_col else f_txt))

    last_r = start_r + len(df) - 1
    filter_last_r = max(start_r, last_r - 1) if has_gt_last else last_r
    for ci, col_name in enumerate(df.columns):
        c_low = str(col_name).lower()
        max_l = max(len(str(col_name)), int(df.iloc[:, ci].fillna('').astype(str).str.len().max() or 8)) + 3
        ws.set_column(ci, ci, min(max(max_l, 11), 38))
        if 'util' in c_low and 'status' not in c_low and 'class' not in c_low:
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'cell', 'criteria': '<', 'value': u_dec, 'format': cf_fail})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'cell', 'criteria': 'between', 'minimum': u_dec, 'maximum': 0.7999, 'format': cf_watch})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'cell', 'criteria': '>=', 'value': 0.8, 'format': cf_star})
        elif 'cpk' in c_low:
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'cell', 'criteria': '>', 'value': c_lim, 'format': cf_fail})
        elif 'underutil' in c_low or c_low in ('status', 'classification'):
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'FAIL', 'format': cf_fail})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'Round Trip', 'format': cf_fail})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'One Side', 'format': cf_watch})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'WATCH', 'format': cf_watch})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'STAR', 'format': cf_star})
            ws.conditional_format(start_r, ci, last_r, ci, {'type': 'text', 'criteria': 'containing', 'value': 'Balanced', 'format': cf_star})

    ws.autofilter(hdr_r, 0, filter_last_r, max(len(df.columns) - 1, 0))
    ws.freeze_panes(start_r, 0)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(hdr_r)
    ws.set_margins(0.25, 0.25, 0.4, 0.4)





def _format_raw_trips_for_excel(df_raw_in):
    """Return clean, logically ordered Raw Trip DataFrame (Route Pair 1st + Capacity -> Vehicle Type) for Excel."""
    if df_raw_in is None or df_raw_in.empty:
        return pd.DataFrame()
    rs = df_raw_in.copy()
    if 'Route_Pair' not in rs.columns:
        _od = rs.get('Final_Route', pd.Series('', index=rs.index)).apply(extract_orig_dest)
        rs['Route_Pair'] = [f"{min(o, d)}-{max(o, d)}" for o, d in _od]
    _wt = pd.to_numeric(rs.get('Wt', 0), errors='coerce').fillna(0.0)
    _cost = pd.to_numeric(rs.get('Cost', 0), errors='coerce').fillna(0.0)
    _cap = pd.to_numeric(rs.get('Cap', 0), errors='coerce').fillna(0.0)
    _trp = pd.to_numeric(rs.get('Trips', 1), errors='coerce').fillna(1.0).clip(lower=1.0)
    rs['_cpk_r'] = np.where(_wt > 0, _cost / _wt, 0.0).round(2)
    rs['_util_r'] = np.where((_cap * _trp) > 0, _wt / (_cap * _trp), 0.0)
    cols = [
        'Route_Pair', 'Final_Route', '_cpk_r', 'Cost', '_util_r', 'Cap', 'VehType', 'Wt', 'Trips',
        'Date', 'Vehicle No', 'Origin_RO', 'Dest_RO', 'Final_Type',
        'ContractType', 'VehicleUsageType', 'VendorName', 'RefNumber'
    ]
    return rs[[c for c in cols if c in rs.columns]].rename(columns={
        'Route_Pair': 'Route Pair', 'Final_Route': 'Route', '_cpk_r': 'CPK (₹/kg)', 'Cost': 'Trip Cost',
        '_util_r': 'Util %', 'Cap': 'Capacity (kg)', 'Wt': 'Weight (kg)', 'VehType': 'Vehicle Type',
        'Origin_RO': 'Origin RO', 'Dest_RO': 'Dest RO', 'Final_Type': 'Category'
    }).reset_index(drop=True)


def _format_raw_daily_for_excel(df_daily_in):
    """Return clean, logically ordered Daily All-Work Raw DataFrame (MCD+OFD+PickUp+Co-Loader) for Excel."""
    if df_daily_in is None or df_daily_in.empty:
        return pd.DataFrame()
    ds = df_daily_in.copy()
    _wt = pd.to_numeric(ds.get('TotalWt', 0), errors='coerce').fillna(0.0)
    _cost = pd.to_numeric(ds.get('TotalCost', 0), errors='coerce').fillna(0.0)
    _cap = pd.to_numeric(ds.get('Cap', 0), errors='coerce').fillna(0.0)
    ds['_cpk_d'] = np.where(_wt > 0, _cost / _wt, 0.0).round(2)
    ds['_util_d'] = np.where(_cap > 0, _wt / _cap, 0.0)
    cols = [
        'Vehicle No', 'Date', '_cpk_d', 'TotalCost', '_util_d', 'Cap', 'VehType',
        'TotalWt', 'MCDWt', 'OFDWt', 'PickupWt', 'ColoaderWt',
        'Primary_Type', 'ContractType', 'Divisor_Days', 'RO_Clean', 'VendorBranch', 'VendorName', 'Routes_Covered'
    ]
    return ds[[c for c in cols if c in ds.columns]].rename(columns={
        '_cpk_d': 'CPK (₹/kg)', 'TotalCost': 'Day Cost (₹)', '_util_d': 'Util %',
        'Cap': 'Capacity (kg)', 'VehType': 'Vehicle Type', 'TotalWt': 'Total Wt (kg)',
        'MCDWt': 'MCD Wt', 'OFDWt': 'OFD Wt', 'PickupWt': 'PickUp Wt', 'ColoaderWt': 'Co-Load Wt',
        'Primary_Type': 'Category', 'Divisor_Days': 'Divisor', 'RO_Clean': 'RO',
        'VendorBranch': 'Branch', 'VendorName': 'Vendor', 'Routes_Covered': 'Routes'
    }).reset_index(drop=True)


def build_ai_optimization_excel_bytes(df_ideas, scope_title, dur_label, high_cpk_cutoff=5.0):
    """Build a dedicated, executive-styled Excel 2013 workbook for Dynamic AI Fleet Optimization & Downsizing Advisor."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        wb = writer.book
        f_title = wb.add_format({'bold': True, 'font_size': 15, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'valign': 'vcenter', 'indent': 1})
        f_sub = wb.add_format({'italic': True, 'font_size': 10, 'font_color': '#334155', 'bg_color': '#E8EEF5', 'valign': 'vcenter', 'indent': 1})
        f_sec = wb.add_format({'bold': True, 'font_size': 11, 'font_color': '#1B365D', 'bg_color': '#DCE6F1', 'border': 1, 'valign': 'vcenter'})
        f_hdr = wb.add_format({'bold': True, 'font_size': 10, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'border': 1, 'border_color': '#CBD5E1', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        f_txt = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        f_txt_l = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'left', 'valign': 'vcenter', 'text_wrap': True})
        f_int = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
        f_inr = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0', 'bold': True})
        f_pct = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%', 'bold': True})
        f_gt_txt = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter'})
        f_gt_int = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
        f_gt_inr = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
        f_gt_pct = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%'})
        cf_p1 = wb.add_format({'bg_color': '#FDE8E8', 'font_color': '#9B1C1C', 'bold': True})
        cf_p2 = wb.add_format({'bg_color': '#FEF3C7', 'font_color': '#92400E', 'bold': True})
        cf_p3 = wb.add_format({'bg_color': '#E0F2FE', 'font_color': '#075985', 'bold': True})
        cf_hi_sav = wb.add_format({'bg_color': '#DEF7EC', 'font_color': '#03543F', 'bold': True})

        # Sheet 1: AI_Optimization_Ideas (Logical Executive Sequence)
        ws = wb.add_worksheet('1_AI_Optimization_Ideas')
        writer.sheets['1_AI_Optimization_Ideas'] = ws
        cols = [
            'Priority', 'Entity / Route', 'Est. Monthly Saving (₹)',
            'AI Recommendation', 'Current Metric', 'Category', 'RO', 'Branch'
        ]
        widths = [18, 26, 22, 54, 38, 25, 14, 24]
        ws.merge_range(0, 0, 0, len(cols) - 1, "DYNAMIC AI FLEET OPTIMIZATION & DOWNSIZING ADVISOR", f_title)
        ws.merge_range(1, 0, 1, len(cols) - 1, f"{scope_title}  |  Period: {dur_label}  |  Sorted by Priority & Highest Monthly ₹ Saving", f_sub)
        ws.set_row(0, 30); ws.set_row(1, 20); ws.set_row(2, 28)
        for ci, cn in enumerate(cols):
            ws.write(2, ci, cn, f_hdr)

        if not isinstance(df_ideas, pd.DataFrame) or df_ideas.empty:
            ws.write(3, 0, "Zero optimization alerts for active scope.", f_txt_l)
            for ci, w in enumerate(widths): ws.set_column(ci, ci, w)
            ws.freeze_panes(3, 0); ws.set_landscape(); ws.fit_to_pages(1, 0)
        else:
            for ri, (_, r) in enumerate(df_ideas.iterrows(), start=3):
                ws.set_row(ri, 26)
                ws.write(ri, 0, str(r.get('Priority', '')), f_txt)
                ws.write(ri, 1, str(r.get('Entity / Route', '')), f_txt_l)
                sv = r.get('Est. Monthly Saving', 0)
                sv_num = float(re.sub(r'[^0-9.]', '', str(sv)) or 0) if isinstance(sv, str) else float(sv or 0)
                ws.write_number(ri, 2, sv_num, f_inr)
                ws.write(ri, 3, str(r.get('AI Recommendation', '')), f_txt_l)
                ws.write(ri, 4, str(r.get('Current Metric', '')), f_txt_l)
                ws.write(ri, 5, str(r.get('Category', '')), f_txt)
                ws.write(ri, 6, str(r.get('RO', '')), f_txt)
                ws.write(ri, 7, str(r.get('Branch', '')), f_txt_l)

            gt_r = 3 + len(df_ideas)
            gt_er = gt_r + 1
            last_er = gt_r
            ws.set_row(gt_r, 25)
            ws.write(gt_r, 0, "TOTAL SAVINGS", f_gt_txt)
            ws.write(gt_r, 1, f"{len(df_ideas)} Actionable Ideas", f_gt_txt)
            ws.write_formula(gt_r, 2, f"=SUM(C4:C{last_er})", f_gt_inr)
            for ci in range(3, len(cols)):
                ws.write(gt_r, ci, "-", f_gt_txt)

            ws.conditional_format(3, 0, last_er - 1, 0, {'type': 'text', 'criteria': 'containing', 'value': 'P1', 'format': cf_p1})
            ws.conditional_format(3, 0, last_er - 1, 0, {'type': 'text', 'criteria': 'containing', 'value': 'P2', 'format': cf_p2})
            ws.conditional_format(3, 0, last_er - 1, 0, {'type': 'text', 'criteria': 'containing', 'value': 'P3', 'format': cf_p3})
            ws.conditional_format(3, 2, last_er - 1, 2, {'type': 'cell', 'criteria': '>=', 'value': 25000, 'format': cf_hi_sav})

            ws.autofilter(2, 0, last_er - 1, len(cols) - 1)
            ws.freeze_panes(3, 0)
            ws.set_landscape()
            ws.fit_to_pages(1, 0)
            ws.repeat_rows(2)
            ws.set_margins(0.25, 0.25, 0.4, 0.4)
            for ci, w in enumerate(widths):
                ws.set_column(ci, ci, w)

            # Sheet 2: Savings_Summary (Live Excel 2013 SUMIF/COUNTIF + Native Chart)
            ws_sum = wb.add_worksheet('2_Savings_Summary')
            writer.sheets['2_Savings_Summary'] = ws_sum
            ws_sum.merge_range(0, 0, 0, 3, "AI OPTIMIZATION — CATEGORY & PRIORITY SAVINGS SCORECARD", f_title)
            ws_sum.merge_range(1, 0, 1, 3, f"{scope_title}  |  {dur_label}  |  100% Live Excel 2013 Formulas", f_sub)
            ws_sum.set_row(0, 28); ws_sum.set_row(1, 20)

            ws_sum.merge_range(3, 0, 3, 3, "1. MONTHLY SAVING POTENTIAL BY CATEGORY (Live SUMIF)", f_sec)
            ws_sum.set_row(3, 22); ws_sum.set_row(4, 24)
            for ci, h in enumerate(['Category', 'Action Count', 'Est. Monthly Saving (₹)', '% Share']):
                ws_sum.write(4, ci, h, f_hdr)

            cats = sorted(df_ideas['Category'].dropna().astype(str).unique().tolist())
            cat_start = 5
            cat_gt_r = cat_start + len(cats)
            cat_gt_er = cat_gt_r + 1
            for idx_c, cat_lbl in enumerate(cats):
                rr = cat_start + idx_c
                er = rr + 1
                ws_sum.set_row(rr, 21)
                ws_sum.write(rr, 0, cat_lbl, f_txt_l)
                ws_sum.write_formula(rr, 1, f"=COUNTIF('1_AI_Optimization_Ideas'!$F$4:$F${last_er},A{er})", f_int)
                ws_sum.write_formula(rr, 2, f"=SUMIF('1_AI_Optimization_Ideas'!$F$4:$F${last_er},A{er},'1_AI_Optimization_Ideas'!$C$4:$C${last_er})", f_inr)
                ws_sum.write_formula(rr, 3, f"=IFERROR(C{er}/$C${cat_gt_er},0)", f_pct)

            ws_sum.set_row(cat_gt_r, 24)
            ws_sum.write(cat_gt_r, 0, "GRAND TOTAL", f_gt_txt)
            ws_sum.write_formula(cat_gt_r, 1, f"=SUM(B6:B{cat_gt_r})", f_gt_int)
            ws_sum.write_formula(cat_gt_r, 2, f"=SUM(C6:C{cat_gt_r})", f_gt_inr)
            ws_sum.write_formula(cat_gt_r, 3, f"=IFERROR(C{cat_gt_er}/C{cat_gt_er},0)", f_gt_pct)

            # Native Excel 2013 Bar Chart
            if cats:
                ch = wb.add_chart({'type': 'bar'})
                ch.add_series({
                    'name': 'Est. Monthly Saving (₹)',
                    'categories': ['2_Savings_Summary', cat_start, 0, cat_gt_r - 1, 0],
                    'values': ['2_Savings_Summary', cat_start, 2, cat_gt_r - 1, 2],
                    'fill': {'color': '#0F766E'},
                    'data_labels': {'value': True, 'num_format': '₹#,##0'}
                })
                ch.set_title({'name': 'Monthly Saving Potential by Optimization Category (₹)'})
                ch.set_legend({'none': True})
                ch.set_size({'width': 560, 'height': 290})
                ws_sum.insert_chart(f'A{cat_gt_er + 2}', ch)

            for ci, w in enumerate([32, 16, 24, 14]):
                ws_sum.set_column(ci, ci, w)
            ws_sum.freeze_panes(5, 0)
            ws_sum.set_landscape()
            ws_sum.fit_to_pages(1, 1)


    return buf.getvalue()


def apply_live_cpk_overrides(df_raw_in, df_daily_in=None, overrides=None, auto_backfill_blank_contracts=False):
    """Apply live 30-day divisor vehicles, live Cost/Capacity corrections, AND optional pre-processing backfill for blank ERP contracts."""
    ovr = overrides or load_cpk_overrides()
    d30_set = set(ovr.get("divisor_30_vehicles", DEFAULT_DIVISOR_30_VEHICLES))
    corrs = ovr.get("corrections", [])

    df_r = df_raw_in.copy() if isinstance(df_raw_in, pd.DataFrame) else pd.DataFrame()
    if not df_r.empty:
        df_r['Vehicle No'] = df_r.get('Vehicle No', pd.Series('', index=df_r.index)).fillna('').astype(str).str.strip().str.upper()
        df_r['Cap'] = pd.to_numeric(df_r.get('Cap', 0), errors='coerce').fillna(0.0)
        df_r['Wt'] = pd.to_numeric(df_r.get('Wt', 0), errors='coerce').fillna(0.0)
        df_r['Trips'] = pd.to_numeric(df_r.get('Trips', 1), errors='coerce').fillna(1.0)
        if 'ContractCost_Raw' not in df_r.columns:
            df_r['ContractCost_Raw'] = pd.to_numeric(df_r.get('Cost', 0), errors='coerce').fillna(0.0)
        else:
            df_r['ContractCost_Raw'] = pd.to_numeric(df_r['ContractCost_Raw'], errors='coerce').fillna(0.0)
        df_r['ContractType'] = df_r.get('ContractType', pd.Series('', index=df_r.index)).fillna('').astype(str).str.strip()
        if 'Final_Route' in df_r.columns:
            def _norm_rt_live(val):
                s_v = re.sub(r'\s+', ' ', str(val or '').strip().upper())
                if not s_v or '(LOCAL)' in s_v or s_v == 'LOCAL OPERATIONS':
                    return s_v
                pts = [p.strip() for p in re.split(r'\s*(?:-|→|->|\bTO\b)\s*', s_v) if p.strip()]
                return "-".join(pts) if len(pts) >= 2 else s_v
            _fr_u = df_r['Final_Route'].fillna('').astype(str)
            df_r['Final_Route'] = _fr_u.map({v: _norm_rt_live(v) for v in _fr_u.unique()})
            _od_map = {}
            for v in df_r['Final_Route'].unique():
                if not v or '(LOCAL)' in v or v == 'LOCAL OPERATIONS':
                    b_c = v.replace(' (LOCAL)', '').strip() if v else 'LOCAL'
                    _od_map[v] = (b_c or 'LOCAL', b_c or 'LOCAL', v or 'Local Operations', v or 'Local Operations')
                else:
                    o_v, d_v = extract_orig_dest(v)
                    _od_map[v] = (o_v, d_v, f"{min(o_v, d_v)}-{max(o_v, d_v)}", f"{o_v} → {d_v}")
            _mapped_od = df_r['Final_Route'].map(_od_map)
            df_r['Origin'] = [x[0] for x in _mapped_od]
            df_r['Dest'] = [x[1] for x in _mapped_od]
            df_r['Route_Pair'] = [x[2] for x in _mapped_od]
            df_r['Direction'] = [x[3] for x in _mapped_od]
        else:
            if 'Origin' not in df_r.columns or 'Dest' not in df_r.columns:
                df_r['Origin'] = 'LOCAL'
                df_r['Dest'] = 'LOCAL'
            if 'Route_Pair' not in df_r.columns:
                df_r['Route_Pair'] = [f"{min(o, d)}-{max(o, d)}" for o, d in zip(df_r['Origin'], df_r['Dest'])]
            if 'Direction' not in df_r.columns:
                df_r['Direction'] = df_r['Origin'].astype(str) + " → " + df_r['Dest'].astype(str)
        if 'Origin_RO' not in df_r.columns:
            df_r['Origin_RO'] = df_r.get('RO_Clean', pd.Series('UNKNOWN', index=df_r.index))
        if 'Dest_RO' not in df_r.columns:
            df_r['Dest_RO'] = df_r.get('RO_Clean', pd.Series('UNKNOWN', index=df_r.index))

        _r_dt = pd.to_datetime(df_r.get('Date', ''), dayfirst=True, errors='coerce')
        for c_item in corrs:
            scope = str(c_item.get('scope_type', 'Vehicle'))
            eff_d = pd.to_datetime(c_item.get('eff_date', '2000-01-01'), errors='coerce')
            m = _r_dt.ge(eff_d) if pd.notna(eff_d) else pd.Series(True, index=df_r.index)
            if scope == 'Vehicle':
                v_t = str(c_item.get('vehicle_no', '')).strip().upper()
                if not v_t: continue
                m = m & df_r['Vehicle No'].eq(v_t)
            else:
                rt_t = str(c_item.get('route', '')).strip().upper()
                oc_t = float(c_item.get('old_cap', 0) or 0)
                if not rt_t: continue
                m = m & (df_r['Final_Route'].astype(str).str.upper().eq(rt_t) | df_r['Route_Pair'].astype(str).str.upper().eq(rt_t))
                if oc_t > 0:
                    m = m & df_r['Cap'].eq(oc_t)
            if m.any():
                if c_item.get('new_cap') is not None and float(c_item.get('new_cap') or 0) > 0:
                    df_r.loc[m, 'Cap'] = float(c_item['new_cap'])
                if c_item.get('new_cost') is not None and float(c_item.get('new_cost') or 0) > 0:
                    df_r.loc[m, 'ContractCost_Raw'] = float(c_item['new_cost'])
                    if not df_r.loc[m, 'ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY']).any():
                        df_r.loc[m, 'ContractType'] = df_r.loc[m, 'ContractType'].replace({'': 'Fixed Per Trip'})

        _ct_up = df_r['ContractType'].str.upper()
        _div_r = np.where(df_r['Vehicle No'].isin(d30_set), 30.0, 26.0)
        _day_t = df_r.groupby(['Vehicle No', 'Date'])['Trips'].transform('sum').clip(lower=1)
        df_r['Divisor_Days'] = np.where(_ct_up.eq('FIXED PER MONTH'), _div_r.astype(int), np.where(_ct_up.eq('FIXED PER DAY'), 1, 0))
        df_r['Cost'] = np.where(
            _ct_up.eq('FIXED PER MONTH'),
            ((df_r['ContractCost_Raw'] / _div_r) * df_r['Trips']) / _day_t,
            np.where(
                _ct_up.eq('FIXED PER DAY'),
                (df_r['ContractCost_Raw'] * df_r['Trips']) / _day_t,
                df_r['ContractCost_Raw'] * df_r['Trips']
            )
        ).round(2)

    df_d = df_daily_in.copy() if isinstance(df_daily_in, pd.DataFrame) else pd.DataFrame()
    if not df_d.empty:
        df_d['Vehicle No'] = df_d.get('Vehicle No', pd.Series('', index=df_d.index)).fillna('').astype(str).str.strip().str.upper()
        for nc in ['Cap', 'ContractCost', 'MCDWt', 'OFDWt', 'PickupWt', 'ColoaderWt', 'TotalWt', 'TotalCost', 'NoOftrips']:
            if nc in df_d.columns:
                df_d[nc] = pd.to_numeric(df_d[nc], errors='coerce').fillna(0.0)
        _d_dt = pd.to_datetime(df_d.get('Date', ''), dayfirst=True, errors='coerce')
        for c_item in corrs:
            if str(c_item.get('scope_type', 'Vehicle')) != 'Vehicle':
                continue
            v_t = str(c_item.get('vehicle_no', '')).strip().upper()
            if not v_t: continue
            eff_d = pd.to_datetime(c_item.get('eff_date', '2000-01-01'), errors='coerce')
            m = df_d['Vehicle No'].eq(v_t) & (_d_dt.ge(eff_d) if pd.notna(eff_d) else True)
            if m.any():
                if c_item.get('new_cap') is not None and float(c_item.get('new_cap') or 0) > 0:
                    df_d.loc[m, 'Cap'] = float(c_item['new_cap'])
                if c_item.get('new_cost') is not None and float(c_item.get('new_cost') or 0) > 0:
                    df_d.loc[m, 'ContractCost'] = float(c_item['new_cost'])

        _dct_raw = df_d.get('ContractType', pd.Series('', index=df_d.index)).fillna('').astype(str).str.strip()
        _dct_up0 = _dct_raw.str.upper()
        _miss_ct = _dct_up0.isin(['', 'NAN', 'NONE', 'NULL'])
        _miss_cap = pd.to_numeric(df_d.get('Cap', 0), errors='coerce').fillna(0.0) <= 0
        _miss_cost = pd.to_numeric(df_d.get('ContractCost', 0), errors='coerce').fillna(0.0) <= 0
        df_d['_orig_missing_contract'] = _miss_ct | _miss_cap | _miss_cost
        df_d['_auto_backfilled'] = False

        if auto_backfill_blank_contracts and df_d['_orig_missing_contract'].any():
            _valid_d = df_d[~df_d['_orig_missing_contract']].copy()
            if not _valid_d.empty:
                _v_ref = _valid_d.groupby('Vehicle No').agg(
                    _ref_ct=('ContractType', 'last'),
                    _ref_cap=('Cap', 'median'),
                    _ref_cost=('ContractCost', 'median'),
                    _ref_vt=('VehType', 'last') if 'VehType' in _valid_d.columns else ('Vehicle No', lambda s: '-')
                )
                _bf_mask = df_d['_orig_missing_contract'] & df_d['Vehicle No'].isin(_v_ref.index)
                if _bf_mask.any():
                    _v_keys = df_d.loc[_bf_mask, 'Vehicle No']
                    _need_ct = _bf_mask & _miss_ct
                    if _need_ct.any():
                        df_d.loc[_need_ct, 'ContractType'] = df_d.loc[_need_ct, 'Vehicle No'].map(_v_ref['_ref_ct'])
                    _need_cap = _bf_mask & _miss_cap
                    if _need_cap.any():
                        df_d.loc[_need_cap, 'Cap'] = df_d.loc[_need_cap, 'Vehicle No'].map(_v_ref['_ref_cap'])
                    _need_cost = _bf_mask & _miss_cost
                    if _need_cost.any():
                        df_d.loc[_need_cost, 'ContractCost'] = df_d.loc[_need_cost, 'Vehicle No'].map(_v_ref['_ref_cost'])
                    if 'VehType' in df_d.columns:
                        _need_vt = _bf_mask & df_d['VehType'].fillna('').astype(str).str.strip().isin(['', '-', 'nan', 'None'])
                        if _need_vt.any():
                            df_d.loc[_need_vt, 'VehType'] = df_d.loc[_need_vt, 'Vehicle No'].map(_v_ref['_ref_vt'])
                    df_d.loc[_bf_mask, '_auto_backfilled'] = True

        _dct = df_d.get('ContractType', pd.Series('', index=df_d.index)).fillna('').astype(str).str.strip().str.upper()
        _d_div = np.where(df_d['Vehicle No'].isin(d30_set), 30.0, 26.0)
        df_d['Divisor_Days'] = np.where(_dct.eq('FIXED PER MONTH'), _d_div.astype(int), np.where(_dct.eq('FIXED PER DAY'), 1, 0))
        df_d['TotalCost'] = np.where(
            _dct.eq('FIXED PER MONTH'),
            (df_d['ContractCost'] / _d_div).round(2),
            np.where(_dct.eq('FIXED PER DAY'), df_d['ContractCost'].round(2), df_d['TotalCost'].round(2))
        )

    return df_r, df_d


def build_missing_contract_handoffs(df_daily_sub, df_daily_ref=None, d30_set=None, auto_backfilled=False):
    """Build dedicated Data Handoffs table for vehicles with blank/missing ERP ContractType, 0 Capacity, or 0 Rate."""
    if df_daily_sub is None or df_daily_sub.empty:
        return pd.DataFrame()

    d = df_daily_sub.copy()
    d['Vehicle No'] = d.get('Vehicle No', pd.Series('', index=d.index)).fillna('').astype(str).str.strip().str.upper()
    if '_orig_missing_contract' in d.columns:
        miss_m = d['_orig_missing_contract'].fillna(False).astype(bool)
    else:
        _ct = d.get('ContractType', pd.Series('', index=d.index)).fillna('').astype(str).str.strip().str.upper()
        _cp = pd.to_numeric(d.get('Cap', 0), errors='coerce').fillna(0.0)
        _cs = pd.to_numeric(d.get('ContractCost', 0), errors='coerce').fillna(0.0)
        miss_m = _ct.isin(['', 'NAN', 'NONE', 'NULL']) | (_cp <= 0) | (_cs <= 0)

    bad = d[miss_m].copy()
    if bad.empty:
        return pd.DataFrame()

    # Build reference of valid contracts from full daily table (so we can show known contract/rate on other days)
    ref_src = df_daily_ref if (isinstance(df_daily_ref, pd.DataFrame) and not df_daily_ref.empty) else d
    ref_src = ref_src.copy()
    ref_src['Vehicle No'] = ref_src.get('Vehicle No', pd.Series('', index=ref_src.index)).fillna('').astype(str).str.strip().str.upper()
    if '_orig_missing_contract' in ref_src.columns:
        v_ref_df = ref_src[~ref_src['_orig_missing_contract'].fillna(False).astype(bool)]
    else:
        _rct = ref_src.get('ContractType', pd.Series('', index=ref_src.index)).fillna('').astype(str).str.strip().str.upper()
        _rcp = pd.to_numeric(ref_src.get('Cap', 0), errors='coerce').fillna(0.0)
        _rcs = pd.to_numeric(ref_src.get('ContractCost', 0), errors='coerce').fillna(0.0)
        v_ref_df = ref_src[~(_rct.isin(['', 'NAN', 'NONE', 'NULL']) | (_rcp <= 0) | (_rcs <= 0))]

    ref_map = {}
    if not v_ref_df.empty:
        for vno, vg in v_ref_df.groupby('Vehicle No'):
            ref_map[vno] = (
                str(vg['ContractType'].dropna().iloc[-1]) if not vg['ContractType'].dropna().empty else 'None',
                float(pd.to_numeric(vg['Cap'], errors='coerce').median() or 0),
                float(pd.to_numeric(vg['ContractCost'], errors='coerce').median() or 0),
                int(vg['Date'].nunique())
            )

    d30 = set(d30_set or [])
    bad['_dt'] = pd.to_datetime(bad.get('Date', ''), dayfirst=True, errors='coerce')
    rows = []
    for (ro, brn, vno), grp in bad.groupby(['RO_Clean', 'VendorBranch', 'Vehicle No'], dropna=False):
        m_days = int(grp['Date'].nunique())
        dts = grp['_dt'].dropna()
        d_rng = f"{dts.min():%d-%b} to {dts.max():%d-%b}" if not dts.empty else "-"
        m_wt = float(pd.to_numeric(grp.get('TotalWt', 0), errors='coerce').fillna(0).sum())
        mcd_w = float(pd.to_numeric(grp.get('MCDWt', 0), errors='coerce').fillna(0).sum())
        ofd_w = float(pd.to_numeric(grp.get('OFDWt', 0), errors='coerce').fillna(0).sum())
        pu_w = float(pd.to_numeric(grp.get('PickupWt', 0), errors='coerce').fillna(0).sum())
        col_w = float(pd.to_numeric(grp.get('ColoaderWt', 0), errors='coerce').fillna(0).sum())
        ven = str(grp['VendorName'].dropna().iloc[0]) if ('VendorName' in grp.columns and not grp['VendorName'].dropna().empty) else '-'
        cat = str(grp['Primary_Type'].dropna().iloc[0]) if ('Primary_Type' in grp.columns and not grp['Primary_Type'].dropna().empty) else '-'
        was_bf = bool(auto_backfilled and grp.get('_auto_backfilled', pd.Series(False, index=grp.index)).any())

        if vno in ref_map:
            k_ct, k_cap, k_rate, k_vdays = ref_map[vno]
            div_d = 30.0 if vno in d30 else 26.0
            if k_ct.upper() == 'FIXED PER MONTH':
                est_cost = round((k_rate / div_d) * m_days, 0)
            elif k_ct.upper() == 'FIXED PER DAY':
                est_cost = round(k_rate * m_days, 0)
            else:
                trps = float(pd.to_numeric(grp.get('NoOftrips', m_days), errors='coerce').fillna(m_days).sum())
                est_cost = round(k_rate * max(1.0, trps), 0)
            if was_bf:
                h_stat = "✅ Auto-Backfilled (Verify ERP)"
                act = f"Auto-filled using {k_ct} (₹{k_rate:,.0f}, {int(k_cap)} kg from {k_vdays} valid days) — confirm ERP contract start date"
            else:
                h_stat = "🟡 Excluded — Partial Contract"
                act = f"Verify ERP master for {vno} ({m_days}d blank, {m_wt:,.0f} kg) — valid {k_ct} ₹{k_rate:,.0f} exists on {k_vdays} other days"
        else:
            k_ct, k_cap, k_rate, est_cost = "NOT MAPPED", 0.0, 0.0, 0.0
            h_stat = "🔴 Excluded — No Contract in ERP"
            act = f"Map ContractType, Capacity & Rate in ERP for {vno} ({m_days}d, {m_wt:,.0f} kg) or add Live Override in Tab 6"

        rows.append({
            "Handoff Status": h_stat,
            "RO": str(ro),
            "Branch": str(brn),
            "Vehicle No": vno,
            "Vendor": ven,
            "Category": cat,
            "Missing Days": m_days,
            "Missing Date Range": d_rng,
            "Missing Wt (kg)": int(round(m_wt)),
            "MCD Wt": int(round(mcd_w)),
            "OFD Wt": int(round(ofd_w)),
            "PickUp Wt": int(round(pu_w)),
            "Co-Load Wt": int(round(col_w)),
            "Known Contract": k_ct,
            "Known Cap (kg)": int(round(k_cap)),
            "Known Rate (₹)": f"₹{k_rate:,.0f}" if k_rate > 0 else "₹0",
            "Est. Cost Impact (₹)": f"₹{est_cost:,.0f}",
            "Action Required": act,
            "_sort_wt": m_wt,
            "_est_cost": est_cost
        })

    df_h = pd.DataFrame(rows).sort_values('_sort_wt', ascending=False).reset_index(drop=True)
    gt = {
        "Handoff Status": "GRAND TOTAL",
        "RO": f"{df_h['RO'].nunique()} RO(s)",
        "Branch": f"{df_h['Branch'].nunique()} Branch(es)",
        "Vehicle No": f"{df_h['Vehicle No'].nunique()} Veh(s)",
        "Vendor": "-",
        "Category": "ALL",
        "Missing Days": int(df_h['Missing Days'].sum()),
        "Missing Date Range": "-",
        "Missing Wt (kg)": int(df_h['Missing Wt (kg)'].sum()),
        "MCD Wt": int(df_h['MCD Wt'].sum()),
        "OFD Wt": int(df_h['OFD Wt'].sum()),
        "PickUp Wt": int(df_h['PickUp Wt'].sum()),
        "Co-Load Wt": int(df_h['Co-Load Wt'].sum()),
        "Known Contract": "-",
        "Known Cap (kg)": "-",
        "Known Rate (₹)": "-",
        "Est. Cost Impact (₹)": f"₹{df_h['_est_cost'].sum():,.0f}",
        "Action Required": "Verify ERP contract mapping or enable Auto-Backfill toggle"
    }
    df_h = df_h.drop(columns=['_sort_wt', '_est_cost'])
    df_h = pd.concat([df_h, pd.DataFrame([gt])], ignore_index=True)
    return df_h


def build_pair_updown_display_table(df_seg, util_cutoff_pct=60.0):
    """
    Build clean, strictly sorted Pair -> Capacity -> UP/DOWN Route table with Pair Subtotal rows.
    Highlights Failures (<60%) and Achievements (>=80%) clearly.
    """
    stats = {
        "total_pair_caps": 0, "both_under": 0, "one_side_util": 0,
        "both_healthy": 0, "star_achievements": 0,
        "single_dir_under": 0, "single_dir_ok": 0,
        "backhaul_alerts": [], "failure_cards": [], "achievement_cards": []
    }
    if df_seg is None or df_seg.empty:
        return pd.DataFrame(), pd.DataFrame(), stats

    d = df_seg.copy()
    d['_cap_int'] = pd.to_numeric(d['Cap'], errors='coerce').fillna(0).round(0).astype(int)
    pair_rows, updown_rows = [], []

    for (pair, cap_val), p_grp in d.groupby(['Route_Pair', '_cap_int'], sort=True):
        stats["total_pair_caps"] += 1
        if 'VehType' not in p_grp.columns:
            p_grp = p_grp.assign(VehType='')
        dir_agg = p_grp.groupby(['Direction', 'Final_Route', 'Origin', 'Dest', 'Origin_RO', 'Dest_RO'], dropna=False).agg(
            Trips=('Trips', 'sum'),
            Total_Wt=('Wt', 'sum'),
            Total_Cost=('Cost', 'sum'),
            VehType=('VehType', lambda s: ', '.join(sorted(set(x for x in s.dropna().astype(str).str.strip() if x and x != '-'))[:2]) or '-'),
            Vendors=('VendorName', lambda s: ', '.join(sorted(set(x for x in s.dropna().astype(str) if x))[:3]))
        ).reset_index()
        dir_agg['Total_Cap'] = dir_agg['Trips'] * cap_val
        dir_agg['Util_Pct'] = np.where(dir_agg['Total_Cap'] > 0, dir_agg['Total_Wt'] / dir_agg['Total_Cap'] * 100.0, 0.0)
        dir_agg['CPK'] = np.where(dir_agg['Total_Wt'] > 0, dir_agg['Total_Cost'] / dir_agg['Total_Wt'], 0.0)
        dir_agg['Avg_Wt'] = np.where(dir_agg['Trips'] > 0, dir_agg['Total_Wt'] / dir_agg['Trips'], 0.0)
        dir_agg['Per_Trip_Cost'] = np.where(dir_agg['Trips'] > 0, dir_agg['Total_Cost'] / dir_agg['Trips'], 0.0)

        side_agg = p_grp.groupby('Direction').agg(Trips=('Trips', 'sum'), Wt=('Wt', 'sum'), Cost=('Cost', 'sum')).reset_index()
        side_agg['Cap'] = side_agg['Trips'] * cap_val
        side_agg['Util'] = np.where(side_agg['Cap'] > 0, side_agg['Wt'] / side_agg['Cap'] * 100.0, 0.0)
        side_agg = side_agg.sort_values('Direction')

        p_trips = int(p_grp['Trips'].sum())
        p_wt = float(p_grp['Wt'].sum())
        p_cap = float(p_trips * cap_val)
        p_cost = float(p_grp['Cost'].sum())
        p_util = (p_wt / p_cap * 100.0) if p_cap > 0 else 0.0
        p_cpk = (p_cost / p_wt) if p_wt > 0 else 0.0
        p_ros = ", ".join(sorted(set(p_grp['Origin_RO'].dropna().astype(str))))
        p_vens = ", ".join(sorted(set(x for x in p_grp['VendorName'].dropna().astype(str) if x))[:3])
        p_vtypes = ", ".join(sorted(set(x for x in p_grp['VehType'].dropna().astype(str).str.strip() if x and x != '-'))[:2]) or '-' 

        if len(side_agg) >= 2:
            u1, u2 = float(side_agg['Util'].iloc[0]), float(side_agg['Util'].iloc[1])
            d1, d2 = str(side_agg['Direction'].iloc[0]), str(side_agg['Direction'].iloc[1])
            gap_pct = abs(u1 - u2)
            if u1 < util_cutoff_pct and u2 < util_cutoff_pct:
                stats["both_under"] += 1
                pair_class = "🔴 FAIL: Round-Trip <60%"
                underutil_flag = "🔴 Round Trip Underutilized"
                stats["failure_cards"].append({
                    "Route Pair": pair, "CPK": round(p_cpk, 2), "Total Cost": round(p_cost, 0),
                    "Util %": round(p_util, 1), "Cap": cap_val, "Vehicle Type": p_vtypes, "Trips": p_trips, "Origin RO": p_ros,
                    "Reason": f"Both legs <{int(util_cutoff_pct)}% ({d1} {u1:.1f}% · {d2} {u2:.1f}%)"
                })
            elif (u1 >= util_cutoff_pct and u2 < util_cutoff_pct) or (u2 >= util_cutoff_pct and u1 < util_cutoff_pct):
                stats["one_side_util"] += 1
                pair_class = "🟠 WATCH: One-Side Underutilized"
                underutil_flag = "🟠 One Side Underutilized"
                hi_d, hi_u = (d1, u1) if u1 >= u2 else (d2, u2)
                lo_d, lo_u = (d2, u2) if u1 >= u2 else (d1, u1)
                lo_grp = p_grp[p_grp['Direction'].eq(lo_d)]
                empty_tonnes = max(0.0, (float(lo_grp['Trips'].sum()) * cap_val - float(lo_grp['Wt'].sum())) / 1000.0)
                stats["backhaul_alerts"].append({
                    "Route Pair": pair, "Capacity (kg)": cap_val, "Vehicle Type": p_vtypes, "Origin RO": p_ros,
                    "Strong Leg": f"{hi_d} ({hi_u:.1f}%)", "Weak Backhaul": f"{lo_d} ({lo_u:.1f}%)",
                    "Util Gap %": f"{gap_pct:.1f}%", "Empty Capacity (MT)": round(empty_tonnes, 1),
                    "Action Idea": f"Club return/co-loader load on {lo_d} ({empty_tonnes:.1f} MT wasted)"
                })
                if p_util < util_cutoff_pct:
                    stats["failure_cards"].append({
                        "Route Pair": pair, "CPK": round(p_cpk, 2), "Total Cost": round(p_cost, 0),
                        "Util %": round(p_util, 1), "Cap": cap_val, "Vehicle Type": p_vtypes, "Trips": p_trips, "Origin RO": p_ros,
                        "Reason": f"Weak return {lo_d} ({lo_u:.1f}%) pulling overall below {int(util_cutoff_pct)}%"
                    })
            else:
                stats["both_healthy"] += 1
                underutil_flag = "🟢 Balanced (Both ≥60%)"
                if p_util >= 80.0:
                    stats["star_achievements"] += 1
                    pair_class = "🏆 STAR: Both ≥80%"
                    stats["achievement_cards"].append({
                        "Route Pair": pair, "CPK": round(p_cpk, 2), "Total Cost": round(p_cost, 0),
                        "Util %": round(p_util, 1), "Cap": cap_val, "Vehicle Type": p_vtypes, "Trips": p_trips, "Origin RO": p_ros,
                        "Highlight": f"Strong 2-way load ({d1} {u1:.1f}% · {d2} {u2:.1f}%)"
                    })
                else:
                    pair_class = "🟢 Healthy (Both ≥60%)"
        else:
            u1 = float(side_agg['Util'].iloc[0])
            if u1 < util_cutoff_pct:
                stats["single_dir_under"] += 1
                pair_class = "🔴 FAIL: Single-Side <60%"
                underutil_flag = "🔴 Single Side Underutilized"
            elif u1 >= 80.0:
                stats["single_dir_ok"] += 1
                stats["star_achievements"] += 1
                pair_class = "🏆 STAR: Single-Side ≥80%"
                underutil_flag = "🟢 Single Side Healthy"
            else:
                stats["single_dir_ok"] += 1
                pair_class = "🟢 Single-Side Healthy"
                underutil_flag = "🟢 Single Side Healthy"

        dir_agg = dir_agg.sort_values(by=['Direction', 'Final_Route'], ascending=[True, True])
        first_dir = dir_agg['Direction'].iloc[0]

        for _, r in dir_agg.iterrows():
            leg_tag = "UP" if r['Direction'] == first_dir else "DOWN"
            u_v = float(r['Util_Pct'])
            st_lbl = f"🔴 FAIL (<{int(util_cutoff_pct)}%)" if u_v < util_cutoff_pct else ("🏆 STAR (≥80%)" if u_v >= 80.0 else "🟡 WATCH (60-80%)")
            updown_rows.append({
                "Route Pair": pair, "Route": r['Final_Route'],
                "CPK": f"₹{r['CPK']:.2f}", "Per Trip Cost": f"₹{r['Per_Trip_Cost']:,.0f}",
                "Total Cost": f"₹{r['Total_Cost']:,.0f}",
                "Util %": f"{u_v:.1f}%", "Capacity": cap_val, "Vehicle Type": r['VehType'],
                "Carried Wt": int(round(r['Total_Wt'])), "Total Cap": int(round(r['Total_Cap'])),
                "Trips": int(r['Trips']), "Avg Wt/Trip": int(round(r['Avg_Wt'])),
                "Underutil Status": underutil_flag, "Status": st_lbl,
                "Side": leg_tag, "Origin RO": r['Origin_RO'], "Dest RO": r['Dest_RO'], "Vendor(s)": r['Vendors'],
                "_is_sub": False, "_num_util": u_v, "_num_cpk": float(r['CPK']), "_num_cost": float(r['Total_Cost']), "_num_wt": float(r['Total_Wt'])
            })

        p_avg_wt = (p_wt / p_trips) if p_trips > 0 else 0.0
        p_ptc = (p_cost / p_trips) if p_trips > 0 else 0.0
        updown_rows.append({
            "Route Pair": f"↳ {pair} TOTAL", "Route": f"{len(dir_agg)} Route(s) Combined",
            "CPK": f"₹{p_cpk:.2f}", "Per Trip Cost": f"₹{p_ptc:,.0f}",
            "Total Cost": f"₹{p_cost:,.0f}",
            "Util %": f"{p_util:.1f}%", "Capacity": cap_val, "Vehicle Type": p_vtypes,
            "Carried Wt": int(round(p_wt)), "Total Cap": int(round(p_cap)),
            "Trips": p_trips, "Avg Wt/Trip": int(round(p_avg_wt)),
            "Underutil Status": underutil_flag, "Status": pair_class,
            "Side": "UP+DOWN", "Origin RO": p_ros, "Dest RO": "-", "Vendor(s)": p_vens,
            "_is_sub": True, "_num_util": p_util, "_num_cpk": p_cpk, "_num_cost": p_cost, "_num_wt": p_wt
        })

        pair_rows.append({
            "Route Pair": pair,
            "Overall CPK": f"₹{p_cpk:.2f}", "Per Trip Cost": f"₹{p_ptc:,.0f}", "Total Cost": f"₹{p_cost:,.0f}",
            "Overall Util %": f"{p_util:.1f}%", "Capacity": cap_val, "Vehicle Type": p_vtypes,
            "Carried Wt": int(round(p_wt)), "Total Cap": int(round(p_cap)),
            "Trips": p_trips, "Underutil Status": underutil_flag, "Classification": pair_class,
            "Routes": len(dir_agg), "Origin RO(s)": p_ros, "Vendor(s)": p_vens,
            "_sort_u": p_util, "_num_cpk": p_cpk, "_num_cost": p_cost
        })

    df_pair_sum = pd.DataFrame(pair_rows).sort_values(by=['_sort_u', 'Route Pair', 'Capacity'], ascending=[True, True, True]).reset_index(drop=True) if pair_rows else pd.DataFrame()
    df_updown = pd.DataFrame(updown_rows)
    return df_pair_sum, df_updown, stats


def build_regional_feeder_daywise_table(df_daily_sub, df_raw_sub, util_cutoff_pct=60.0):
    """Build accurate Day-wise vehicle table for ALL Fixed Per Month & Fixed Per Day vehicles (Regional LH, Feeder, OFD, PickUp, Co-Loader)."""
    if df_daily_sub is None or df_daily_sub.empty:
        return pd.DataFrame()

    sub = df_daily_sub.copy()
    sub = sub[
        sub['Primary_Type'].isin(_DAYWISE_CATS) &
        sub['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
    ].copy()
    if sub.empty:
        return pd.DataFrame()

    # Sync only MCD-running vehicles with df_raw_sub; NEVER drop pure OFD/PickUp/Co-Loader vehicles (MCDWt == 0)
    if isinstance(df_raw_sub, pd.DataFrame):
        if not df_raw_sub.empty:
            rf_m = df_raw_sub['Final_Type'].isin(_DAYWISE_CATS) & df_raw_sub['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
            rf_vehs = set(df_raw_sub.loc[rf_m, 'Vehicle No'].dropna().astype(str).unique())
        else:
            rf_vehs = set()
        if 'MCDWt' in sub.columns:
            has_mcd = sub.groupby('Vehicle No')['MCDWt'].transform('sum') > 0
            sub = sub[(~has_mcd) | sub['Vehicle No'].isin(rf_vehs)].copy()
        elif rf_vehs:
            sub = sub[sub['Vehicle No'].isin(rf_vehs)].copy()
    if sub.empty:
        return pd.DataFrame()

    # Deduplicate to strict 1-row-per-(Vehicle No, Date) so Day_Cap = Active_Days * Cap is 100% exact
    if 'VehType' not in sub.columns:
        sub['VehType'] = '-'
    sub = sub.groupby(['Zone', 'RO_Clean', 'VendorBranch', 'Vehicle No', 'Primary_Type', 'ContractType', 'Date'], dropna=False).agg(
        VendorName=('VendorName', 'first'),
        Divisor_Days=('Divisor_Days', 'max'),
        Cap=('Cap', 'max'),
        VehType=('VehType', lambda s: next((str(x).strip() for x in s.dropna() if str(x).strip() and str(x).strip() != '-'), '-')),
        ContractCost=('ContractCost', 'max'),
        MCDWt=('MCDWt', 'sum'),
        OFDWt=('OFDWt', 'sum'),
        PickupWt=('PickupWt', 'sum'),
        ColoaderWt=('ColoaderWt', 'sum'),
        TotalWt=('TotalWt', 'sum'),
        TotalCost=('TotalCost', 'max'),
        Routes_Covered=('Routes_Covered', 'first')
    ).reset_index()

    if 'VehType' not in sub.columns:
        sub['VehType'] = '-'
    g = sub.groupby(['Zone', 'RO_Clean', 'VendorBranch', 'Vehicle No', 'Primary_Type', 'ContractType'], dropna=False).agg(
        Vendor=('VendorName', 'first'),
        Divisor=('Divisor_Days', 'max'),
        Cap=('Cap', 'median'),
        VehType=('VehType', lambda s: next((str(x).strip() for x in s.dropna() if str(x).strip() and str(x).strip() != '-'), '-')),
        Contract_Rate=('ContractCost', 'median'),
        Active_Days=('Date', 'nunique'),
        MCD_Wt=('MCDWt', 'sum'),
        OFD_Wt=('OFDWt', 'sum'),
        Pickup_Wt=('PickupWt', 'sum'),
        Coloader_Wt=('ColoaderWt', 'sum'),
        Total_Wt=('TotalWt', 'sum'),
        Total_Cost=('TotalCost', 'sum'),
        Routes=('Routes_Covered', 'first')
    ).reset_index()

    g['Day_Cap'] = g['Cap'] * g['Active_Days']
    g['MCD_Util_Num'] = np.where(g['Day_Cap'] > 0, g['MCD_Wt'] / g['Day_Cap'] * 100.0, 0.0)
    g['All_Util_Num'] = np.where(g['Day_Cap'] > 0, g['Total_Wt'] / g['Day_Cap'] * 100.0, 0.0)
    g['CPK_Num'] = np.where(g['Total_Wt'] > 0, g['Total_Cost'] / g['Total_Wt'], 0.0)
    g['Status'] = np.where(
        g['All_Util_Num'] < util_cutoff_pct, f'🔴 FAIL (<{int(util_cutoff_pct)}%)',
        np.where(g['All_Util_Num'] >= 80.0, '🏆 STAR (≥80%)', '🟡 WATCH (60-80%)')
    )
    g = g.sort_values(by=['All_Util_Num', 'RO_Clean', 'VendorBranch', 'Vehicle No'], ascending=[True, True, True, True]).reset_index(drop=True)

    return pd.DataFrame({
        'Vehicle No': g['Vehicle No'],
        'Routes': g['Routes'].fillna('').astype(str).str.slice(0, 55),
        'Overall CPK': g['CPK_Num'].apply(lambda x: f"₹{x:.2f}"),
        'Rate': g['Contract_Rate'].apply(lambda x: f"₹{x:,.0f}"),
        'Total Cost': g['Total_Cost'].apply(lambda x: f"₹{x:,.0f}"),
        'Overall Util %': g['All_Util_Num'].apply(lambda x: f"{x:.1f}%"),
        'Cap': g['Cap'].round(0).astype(int),
        'Vehicle Type': g['VehType'],
        'Total Wt': g['Total_Wt'].round(0).astype(int),
        'Day Cap': g['Day_Cap'].round(0).astype(int),
        'Days': g['Active_Days'].astype(int),
        'MCD Util %': g['MCD_Util_Num'].apply(lambda x: f"{x:.1f}%"),
        'Status': g['Status'],
        'Type': g['Primary_Type'],
        'Contract': g['ContractType'],
        'Divisor': np.where(g['Divisor'] > 1, g['Divisor'].astype(int).astype(str) + 'd', 'Per Day'),
        'MCD Wt': g['MCD_Wt'].round(0).astype(int),
        'OFD Wt': g['OFD_Wt'].round(0).astype(int),
        'PickUp Wt': g['Pickup_Wt'].round(0).astype(int),
        'Co-Load Wt': g['Coloader_Wt'].round(0).astype(int),
        'RO': g['RO_Clean'],
        'Branch': g['VendorBranch'],
        'Vendor': g['Vendor'],
        '_num_util': g['All_Util_Num'], '_num_mcd_util': g['MCD_Util_Num'],
        '_num_cost': g['Total_Cost'], '_num_rate': g['Contract_Rate'], '_num_wt': g['Total_Wt'], '_num_cpk': g['CPK_Num']
    })


def build_dynamic_ai_fleet_optimizer(df_raw_f, df_daily_f, util_cutoff_pct=60.0, high_cpk_cutoff=5.0):
    """Dynamic AI Fleet Optimization & Savings Advisor (Downsize, Remove, Backhaul, Rate Parity, Audit)."""
    ideas, rate_disp_branch, rate_disp_route, audit_flags = [], [], [], []
    if (df_raw_f is None or df_raw_f.empty) and (df_daily_f is None or df_daily_f.empty):
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    _d_src = df_raw_f['Date'] if (df_raw_f is not None and not df_raw_f.empty) else df_daily_f['Date']
    _dates = pd.to_datetime(_d_src, dayfirst=True, errors='coerce').dropna()
    obs_days = max(1, int((_dates.max() - _dates.min()).days + 1)) if not _dates.empty else 26
    month_scale = 26.0 / min(26.0, max(1.0, obs_days * 0.85)) if obs_days < 24 else 1.0

    nz = df_raw_f[df_raw_f['Final_Type'].isin(['National LH', 'Zonal LH'])].copy() if (df_raw_f is not None and not df_raw_f.empty) else pd.DataFrame()
    if not nz.empty:
        nz['_cap_int'] = nz['Cap'].round(0).astype(int)
        pair_cap_cost = nz[nz['Cost'] > 0].groupby(['Route_Pair', '_cap_int'])['Cost'].mean().to_dict()

        for (seg, pair, cap_v), grp in nz.groupby(['Final_Type', 'Route_Pair', '_cap_int']):
            if cap_v <= 0 or len(grp) < 4: continue
            sides = grp.groupby('Direction').agg(trips=('Trips', 'sum'), wt=('Wt', 'sum'), avg_wt=('Wt', 'mean'), cost=('Cost', 'sum')).reset_index()
            sides['util'] = sides['wt'] / (sides['trips'] * cap_v) * 100.0
            tot_trips, tot_wt, tot_cost = int(grp['Trips'].sum()), float(grp['Wt'].sum()), float(grp['Cost'].sum())
            comb_util = (tot_wt / (tot_trips * cap_v) * 100.0) if (tot_trips * cap_v) > 0 else 0.0
            comb_cpk = (tot_cost / tot_wt) if tot_wt > 0 else 0.0
            avg_trip_cost = (tot_cost / tot_trips) if tot_trips > 0 else 0.0
            max_side_avg_wt = float(sides['avg_wt'].max())
            ros_lbl = ", ".join(sorted(set(grp['Origin_RO'].dropna().astype(str))))

            both_under = (len(sides) >= 2) and bool((sides['util'] < util_cutoff_pct).all())
            near_under_oversized = (comb_util < (util_cutoff_pct + 5.0)) and (max_side_avg_wt <= cap_v * 0.68)

            if both_under or near_under_oversized:
                smaller = _recommend_smaller_truck(cap_v, max_side_avg_wt)
                if both_under and comb_util < 35.0:
                    est_sav = tot_cost * 0.45 * month_scale
                    _brns_lbl = ", ".join(sorted(set(grp['Origin'].dropna().astype(str))))
                    ideas.append({
                        "Priority": "🔴 P1 - Critical", "Category": f"{seg} · Remove / Merge",
                        "RO": ros_lbl, "Branch": _brns_lbl, "Entity / Route": f"{pair} ({cap_v:,} kg)",
                        "Current Metric": f"Util {comb_util:.1f}% (Both <{int(util_cutoff_pct)}%) · CPK ₹{comb_cpk:.2f}",
                        "AI Recommendation": f"Remove dedicated {_fleet_size_label(cap_v)} & shift {max_side_avg_wt:,.0f} kg/trip load to alternate day / co-loader",
                        "Est. Monthly Saving": round(est_sav, 0), "_sav": est_sav
                    })
                elif smaller is not None:
                    new_cap, new_lbl = smaller
                    bench_rate = pair_cap_cost.get((pair, new_cap))
                    if bench_rate and bench_rate < avg_trip_cost:
                        trip_sav = avg_trip_cost - bench_rate
                        rate_basis = f"same-pair rate ₹{bench_rate:,.0f} vs ₹{avg_trip_cost:,.0f}"
                    else:
                        cap_drop_frac = min(0.30, max(0.12, (cap_v - new_cap) / cap_v * 0.55))
                        trip_sav = avg_trip_cost * cap_drop_frac
                        rate_basis = f"est. {cap_drop_frac*100:.0f}% lower trip rate"
                    est_sav = max(0.0, trip_sav * tot_trips * month_scale)
                    new_util = (tot_wt / (tot_trips * new_cap) * 100.0) if new_cap > 0 else 0.0
                    tag_why = f"Both sides <{int(util_cutoff_pct)}%" if both_under else f"Combined {comb_util:.1f}% (Avg {max_side_avg_wt:,.0f} kg fits smaller truck)"
                    _brns_lbl = ", ".join(sorted(set(grp['Origin'].dropna().astype(str))))
                    ideas.append({
                        "Priority": "🔴 P1 - Downsize" if both_under else "🟠 P2 - Downsize",
                        "Category": f"{seg} · Downsize Truck", "RO": ros_lbl, "Branch": _brns_lbl,
                        "Entity / Route": f"{pair} ({cap_v:,} kg)",
                        "Current Metric": f"Util {comb_util:.1f}% · Avg {max_side_avg_wt:,.0f} kg/trip · CPK ₹{comb_cpk:.2f}",
                        "AI Recommendation": f"Replace {_fleet_size_label(cap_v)} with {new_lbl} → Util jumps to {new_util:.1f}% ({tag_why}; {rate_basis})",
                        "Est. Monthly Saving": round(est_sav, 0), "_sav": est_sav
                    })
            elif len(sides) >= 2:
                u_hi, u_lo = float(sides['util'].max()), float(sides['util'].min())
                if u_hi >= util_cutoff_pct and u_lo < util_cutoff_pct and (u_hi - u_lo) >= 25.0:
                    lo_row, hi_row = sides.loc[sides['util'].idxmin()], sides.loc[sides['util'].idxmax()]
                    empty_mt = max(0.0, (lo_row['trips'] * cap_v - lo_row['wt']) / 1000.0)
                    est_val = lo_row['cost'] * max(0.10, (util_cutoff_pct - u_lo) / 100.0) * 0.5 * month_scale
                    _brns_lbl = ", ".join(sorted(set(grp['Origin'].dropna().astype(str))))
                    ideas.append({
                        "Priority": "🟠 P2 - Backhaul", "Category": f"{seg} · One-Side Empty",
                        "RO": ros_lbl, "Branch": _brns_lbl, "Entity / Route": f"{pair} ({cap_v:,} kg)",
                        "Current Metric": f"{hi_row['Direction']} {u_hi:.1f}% vs {lo_row['Direction']} {u_lo:.1f}% (Gap {u_hi-u_lo:.1f}%)",
                        "AI Recommendation": f"Backhaul leakage of {empty_mt:.1f} MT on {lo_row['Direction']} — club regional/co-loader load or renegotiate 1-way rate",
                        "Est. Monthly Saving": round(est_val, 0), "_sav": est_val
                    })

        fpt = nz[(nz['ContractType'].str.upper().eq('FIXED PER TRIP')) & (nz['ContractCost_Raw'] > 0)]
        for (seg, rt, cap_v), grp in fpt.groupby(['Final_Type', 'Final_Route', '_cap_int']):
            mn, mx = float(grp['ContractCost_Raw'].min()), float(grp['ContractCost_Raw'].max())
            if (mx - mn) >= 400:
                above = grp[grp['ContractCost_Raw'] > mn]
                est_sav = float((above['ContractCost_Raw'] - mn).sum()) * month_scale
                v_list = ", ".join(sorted(set(grp['VendorName'].dropna().astype(str)))[:3])
                _rp_v = str(grp['Route_Pair'].iloc[0]) if 'Route_Pair' in grp.columns else rt
                _vt_r = ", ".join(sorted(set(x for x in grp.get('VehType', pd.Series(dtype=str)).dropna().astype(str).str.strip() if x and x != '-'))[:2]) or '-'
                rate_disp_route.append({
                    "Route Pair": _rp_v, "Segment": seg, "Origin RO": grp['Origin_RO'].iloc[0], "Route": rt,
                    "Capacity": cap_v, "Vehicle Type": _vt_r, "Trips": len(grp),
                    "Min Rate": round(mn, 0), "Max Rate": round(mx, 0), "Diff / Trip": round(mx - mn, 0),
                    "Est. Monthly Saving": round(est_sav, 0), "Vendor(s)": v_list, "_sav": est_sav
                })
                ideas.append({
                    "Priority": "🟠 P2 - Rate Parity", "Category": f"{seg} · Rate Variance",
                    "RO": str(grp['Origin_RO'].iloc[0]), "Branch": str(grp['Origin'].iloc[0]), "Entity / Route": f"{rt} ({cap_v:,} kg)",
                    "Current Metric": f"Min ₹{mn:,.0f} vs Max ₹{mx:,.0f} (₹{mx-mn:,.0f}/trip gap)",
                    "AI Recommendation": f"Align all {len(above)} higher-rate trips on {rt} to benchmark ₹{mn:,.0f}/trip",
                    "Est. Monthly Saving": round(est_sav, 0), "_sav": est_sav
                })

    rf_day = build_regional_feeder_daywise_table(df_daily_f, df_raw_f, util_cutoff_pct)
    if not rf_day.empty:
        for (ro, brn, seg, cap_v, ct), grp in rf_day.groupby(['RO', 'Branch', 'Type', 'Cap', 'Contract']):
            if len(grp) < 2: continue
            valid_g = grp[grp['_num_rate'] > 0]
            if len(valid_g) < 2: continue
            mn_r, mx_r = float(valid_g['_num_rate'].min()), float(valid_g['_num_rate'].max())
            if (mx_r - mn_r) >= (1000 if 'Month' in ct else 100):
                above = valid_g[valid_g['_num_rate'] > mn_r]
                mult = 1.0 if 'Month' in ct else 26.0
                est_sav = float((above['_num_rate'] - mn_r).sum()) * mult
                high_vehs = ", ".join(above.sort_values('_num_rate', ascending=False)['Vehicle No'].head(3).tolist())
                _vt_b = ", ".join(sorted(set(x for x in valid_g.get('Vehicle Type', pd.Series(dtype=str)).dropna().astype(str).str.strip() if x and x != '-'))[:2]) or '-'
                rate_disp_branch.append({
                    "RO": ro, "Origin Branch": brn, "Type": seg, "Capacity": int(cap_v), "Vehicle Type": _vt_b, "Contract": ct,
                    "Total Vehs": len(valid_g), "Min Rate": round(mn_r, 0), "Max Rate": round(mx_r, 0),
                    "Costly Vehs": f"{len(above)} ({high_vehs})", "Est. Monthly Saving": round(est_sav, 0),
                    "Action Idea": f"Renegotiate {len(above)} vehicle(s) to branch benchmark ₹{mn_r:,.0f}", "_sav": est_sav
                })
                if est_sav >= 10000:
                    ideas.append({
                        "Priority": "🔴 P1 - Rate Parity" if est_sav >= 50000 else "🟠 P2 - Rate Parity",
                        "Category": f"{seg} · Branch Rate Gap", "RO": ro, "Branch": brn,
                        "Entity / Route": f"{len(valid_g)} Vehs ({int(cap_v):,} kg · {ct})",
                        "Current Metric": f"Min ₹{mn_r:,.0f} vs Max ₹{mx_r:,.0f} ({len(above)} costly)",
                        "AI Recommendation": f"Shift/renegotiate {high_vehs} to ₹{mn_r:,.0f} (branch benchmark)",
                        "Est. Monthly Saving": round(est_sav, 0), "_sav": est_sav
                    })

        under_rf = rf_day[rf_day['_num_util'] < util_cutoff_pct].copy()
        for _, r in under_rf.head(25).iterrows():
            u_v, cap_v = float(r['_num_util']), int(r['Cap'])
            avg_day_wt = float(r['_num_wt']) / max(1, int(r['Days']))
            smaller = _recommend_smaller_truck(cap_v, avg_day_wt)
            m_rate = float(r['_num_rate']) * (1.0 if 'Month' in str(r['Contract']) else 26.0)
            if u_v < 35.0:
                est_sav, pri_lbl = m_rate * 0.70, "🔴 P1 - Remove"
                rec_txt = f"Remove/merge {r['Vehicle No']} ({u_v:.1f}% all-work util, avg {avg_day_wt:,.0f} kg/day) with co-branch fleet"
            elif smaller is not None:
                est_sav, pri_lbl = m_rate * 0.22, "🟠 P2 - Downsize"
                rec_txt = f"Downsize {r['Vehicle No']} from {_fleet_size_label(cap_v)} → {smaller[1]} (avg {avg_day_wt:,.0f} kg/day)"
            else:
                est_sav, pri_lbl = m_rate * 0.25, "🟡 P3 - Consolidate"
                rec_txt = f"Club additional OFD/PickUp/Feeder load onto {r['Vehicle No']} ({u_v:.1f}% util, ₹{m_rate:,.0f}/mo)"
            ideas.append({
                "Priority": pri_lbl, "Category": f"{r['Type']} · Underutilized",
                "RO": str(r['RO']), "Branch": str(r['Branch']),
                "Entity / Route": f"{r['Vehicle No']} ({cap_v:,} kg)",
                "Current Metric": f"Overall Util {u_v:.1f}% · MCD {r['MCD Util %']} · CPK {r['Overall CPK']}",
                "AI Recommendation": rec_txt, "Est. Monthly Saving": round(est_sav, 0), "_sav": est_sav
            })

    zc = df_raw_f[df_raw_f['ContractCost_Raw'] <= 0] if (df_raw_f is not None and not df_raw_f.empty) else pd.DataFrame()
    if not zc.empty:
        for (seg, vno), grp in zc.groupby(['Final_Type', 'Vehicle No']):
            audit_flags.append({
                "Issue Type": "🔴 ₹0 Contract Cost", "RO": grp['Origin_RO'].iloc[0], "Segment": seg,
                "Vehicle No": vno, "Route / Branch": grp['Final_Route'].iloc[0], "Rows Affected": len(grp),
                "Current Value": "₹0", "Fix Action": f"Add Cost Correction for {vno} in Tab 6 (Live Corrections)"
            })
    wc = df_raw_f[(df_raw_f['Cap'] > 0) & ((df_raw_f['Cap'].round(0) % 100) != 0)] if (df_raw_f is not None and not df_raw_f.empty) else pd.DataFrame()
    if not wc.empty:
        for (seg, vno, cap_v), grp in wc.groupby(['Final_Type', 'Vehicle No', 'Cap']):
            nearest = min(TRACKON_FLEET_LADDER, key=lambda x: abs(x[0] - cap_v))[0]
            audit_flags.append({
                "Issue Type": "🟡 Non-Standard Capacity", "RO": grp['Origin_RO'].iloc[0], "Segment": seg,
                "Vehicle No": vno, "Route / Branch": grp['Final_Route'].iloc[0], "Rows Affected": len(grp),
                "Current Value": f"{int(cap_v)} kg", "Fix Action": f"Override Capacity {int(cap_v)} → {nearest} kg in Tab 6"
            })
    ov = df_raw_f[(df_raw_f['Cap'] > 0) & ((df_raw_f['Wt'] / (df_raw_f['Cap'] * pd.to_numeric(df_raw_f.get('Trips', 1), errors='coerce').fillna(1.0).clip(lower=1.0))) > 1.50)] if (df_raw_f is not None and not df_raw_f.empty) else pd.DataFrame()
    if not ov.empty:
        for (seg, vno, cap_v), grp in ov.groupby(['Final_Type', 'Vehicle No', 'Cap']):
            if len(grp) >= 3:
                avg_u = (grp['Wt'].sum() / (len(grp) * cap_v) * 100.0)
                audit_flags.append({
                    "Issue Type": "🟠 Repeated >150% Overload", "RO": grp['Origin_RO'].iloc[0], "Segment": seg,
                    "Vehicle No": vno, "Route / Branch": grp['Final_Route'].iloc[0], "Rows Affected": len(grp),
                    "Current Value": f"{int(cap_v)} kg ({avg_u:.0f}% util)",
                    "Fix Action": "Verify actual truck capacity in ERP or apply Capacity Correction in Tab 6"
                })

    if ideas:
        df_ideas = pd.DataFrame(ideas)
        df_ideas['_pr'] = np.where(df_ideas['Priority'].str.contains('P1'), 1, np.where(df_ideas['Priority'].str.contains('P2'), 2, 3))
        df_ideas = df_ideas.sort_values(by=['_pr', '_sav'], ascending=[True, False]).drop(columns=['_pr', '_sav']).reset_index(drop=True)
        _id_order = ['Priority', 'Entity / Route', 'Est. Monthly Saving', 'AI Recommendation', 'Current Metric', 'Category', 'RO', 'Branch']
        df_ideas = df_ideas[[c for c in _id_order if c in df_ideas.columns]]
    else:
        df_ideas = pd.DataFrame()

    if rate_disp_branch:
        df_rdb = pd.DataFrame(rate_disp_branch).sort_values('_sav', ascending=False).drop(columns=['_sav']).reset_index(drop=True)
        _rdb_order = ['Origin Branch', 'RO', 'Est. Monthly Saving', 'Min Rate', 'Max Rate', 'Capacity', 'Vehicle Type', 'Type', 'Contract', 'Total Vehs', 'Costly Vehs', 'Action Idea']
        df_rdb = df_rdb[[c for c in _rdb_order if c in df_rdb.columns]]
    else:
        df_rdb = pd.DataFrame()

    if rate_disp_route:
        df_rdr = pd.DataFrame(rate_disp_route).sort_values('_sav', ascending=False).drop(columns=['_sav']).reset_index(drop=True)
        _rdr_order = ['Route Pair', 'Route', 'Est. Monthly Saving', 'Diff / Trip', 'Min Rate', 'Max Rate', 'Capacity', 'Vehicle Type', 'Trips', 'Segment', 'Origin RO', 'Vendor(s)']
        df_rdr = df_rdr[[c for c in _rdr_order if c in df_rdr.columns]]
    else:
        df_rdr = pd.DataFrame()
    df_aud = pd.DataFrame(audit_flags)
    return df_ideas, df_rdb, df_rdr, df_aud



def _filter_pair_updown_by_underutil(df_raw_seg, df_pair_sum, df_updown, sel_underutil, util_cut=60.0):
    """Filter a Trip-wise segment (Raw + Pair Summary + UP/DOWN + Stats) strictly by Underutil Status."""
    if not sel_underutil or sel_underutil == "ALL" or df_raw_seg is None or df_raw_seg.empty or df_pair_sum is None or df_pair_sum.empty:
        _, _, st_base = build_pair_updown_display_table(df_raw_seg, util_cut) if (df_raw_seg is not None and not df_raw_seg.empty) else (pd.DataFrame(), pd.DataFrame(), {"total_pair_caps": 0, "both_under": 0, "one_side_util": 0, "both_healthy": 0, "star_achievements": 0, "single_dir_under": 0, "single_dir_ok": 0, "backhaul_alerts": [], "failure_cards": [], "achievement_cards": []})
        return df_raw_seg, df_pair_sum, df_updown, st_base

    if sel_underutil == "🔴 Any Underutilized (<60%)":
        m_ps = df_pair_sum['Underutil Status'].astype(str).str.contains('Underutilized', case=False, na=False)
    elif sel_underutil == "🏆 STAR (≥80%)":
        m_ps = df_pair_sum['_sort_u'] >= 80.0
    elif sel_underutil == "🟢 Any Healthy (≥60%)":
        m_ps = df_pair_sum['Underutil Status'].astype(str).str.contains('Balanced|Healthy', case=False, regex=True, na=False)
    else:
        m_ps = df_pair_sum['Underutil Status'].astype(str).eq(sel_underutil)

    kept_ps = df_pair_sum[m_ps]
    if kept_ps.empty:
        empty_st = {"total_pair_caps": 0, "both_under": 0, "one_side_util": 0, "both_healthy": 0, "star_achievements": 0, "single_dir_under": 0, "single_dir_ok": 0, "backhaul_alerts": [], "failure_cards": [], "achievement_cards": []}
        return df_raw_seg.iloc[0:0].copy(), pd.DataFrame(), pd.DataFrame(), empty_st

    kept_keys = set(zip(kept_ps['Route Pair'].astype(str), pd.to_numeric(kept_ps['Capacity'], errors='coerce').fillna(0).round(0).astype(int)))
    _cap_i = pd.to_numeric(df_raw_seg['Cap'], errors='coerce').fillna(0).round(0).astype(int)
    m_raw = [k in kept_keys for k in zip(df_raw_seg['Route_Pair'].astype(str), _cap_i)]
    f_raw = df_raw_seg.loc[m_raw].copy()
    f_ps, f_ud, f_st = build_pair_updown_display_table(f_raw, util_cut)
    return f_raw, f_ps, f_ud, f_st


def _filter_rf_daywise_by_underutil(rf_daywise, df_daily_sub, sel_underutil, util_cut=60.0):
    """Filter Regional/Feeder Day-wise table + matching daily records by Underutil Status."""
    if not sel_underutil or sel_underutil == "ALL" or rf_daywise is None or rf_daywise.empty:
        return rf_daywise, df_daily_sub
    if sel_underutil == "🏆 STAR (≥80%)":
        m = rf_daywise['_num_util'] >= 80.0
    elif "Underutilized" in sel_underutil:
        m = rf_daywise['_num_util'] < util_cut
    elif "Balanced" in sel_underutil or "Healthy" in sel_underutil:
        m = rf_daywise['_num_util'] >= util_cut
    else:
        m = pd.Series(True, index=rf_daywise.index)
    f_rf = rf_daywise[m].reset_index(drop=True)
    if df_daily_sub is None or df_daily_sub.empty:
        return f_rf, df_daily_sub
    kept_v = set(f_rf['Vehicle No'].astype(str).unique().tolist())
    # Keep non-RF vehicles intact if any, filter RF day-wise vehicles to kept_v
    is_rf_day = df_daily_sub['Primary_Type'].isin(_DAYWISE_CATS) & df_daily_sub['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
    f_daily = df_daily_sub[~is_rf_day | df_daily_sub['Vehicle No'].isin(kept_v)].copy()
    return f_rf, f_daily


def build_dynamic_network_summary_table(df_raw_sub, df_daily_sub=None, group_mode="RO × Vehicle Category", segment_only=None, util_cutoff_pct=60.0):
    """
    Build 100% mathematically accurate Executive Summary (Hybrid: Trip-wise for Nat/Zon/FPT, Day-wise for Reg/Feeder Fixed Month/Day).
    Returns (df_summary_with_grand_total, kpi_dict).
    Columns: [Group Col(s)], Route Pairs, Unique Routes, Unique Vehicles, Unique Vendors, Trips / Days,
             Total Capacity (kg), Total Carried Wt (kg), Total Cost Spend (₹), Total Util %, CPK (₹/kg)
    """
    empty_kpi = {
        "route_pairs": 0, "unique_routes": 0, "unique_vehicles": 0, "unique_vendors": 0,
        "trips_days": 0, "total_cap": 0.0, "total_wt": 0.0, "total_cost": 0.0, "util_pct": 0.0, "cpk": 0.0
    }
    raw = df_raw_sub.copy() if isinstance(df_raw_sub, pd.DataFrame) else pd.DataFrame()
    dly = df_daily_sub.copy() if isinstance(df_daily_sub, pd.DataFrame) else pd.DataFrame()

    if segment_only:
        seg_list = [segment_only] if isinstance(segment_only, str) else list(segment_only)
        if not raw.empty:
            raw = raw[raw['Final_Type'].isin(seg_list)].copy()
        if not dly.empty:
            dly = dly[dly['Primary_Type'].isin(seg_list)].copy()

    if raw.empty and dly.empty:
        return pd.DataFrame(), empty_kpi

    # Build unified row-level frames (one trip-wise part + one day-wise part for Regional/Feeder Fixed Month/Day)
    parts = []

    # Identify Regional/Feeder Day-wise vehicles so we NEVER double-count them in Trip-wise!
    rf_day_vehs = set()
    if not raw.empty:
        _rf_m = raw['Final_Type'].isin(_DAYWISE_CATS) & raw['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
        rf_day_vehs = set(raw.loc[_rf_m, 'Vehicle No'].dropna().astype(str).unique())

    # Map vehicle -> routes/pairs from raw so Day-wise vehicles also count Route Pairs & Unique Routes accurately
    veh_pairs_map = {}
    veh_routes_map = {}
    if not raw.empty:
        for vno, vgrp in raw.groupby('Vehicle No'):
            veh_pairs_map[vno] = set(x for x in vgrp.get('Route_Pair', pd.Series(dtype=str)).dropna().astype(str) if x and '(LOCAL)' not in x.upper())
            veh_routes_map[vno] = set(x for x in vgrp.get('Final_Route', pd.Series(dtype=str)).dropna().astype(str) if x and '(LOCAL)' not in x.upper())

    # PART 1: Trip-wise records (National LH, Zonal LH, and Fixed Per Trip Regional/Feeder/etc.)
    if not raw.empty:
        is_rf_fixed_md = raw['Final_Type'].isin(_DAYWISE_CATS) & raw['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
        # If df_daily_sub is available, Regional/Feeder Fixed Month/Day are computed Day-wise in Part 2
        trip_part = raw[~is_rf_fixed_md].copy() if not dly.empty else raw.copy()
        if not trip_part.empty:
            tp = pd.DataFrame({
                '_zone': trip_part.get('Zone', pd.Series('UNKNOWN', index=trip_part.index)).fillna('UNKNOWN').astype(str).str.strip().str.upper(),
                '_ro': trip_part.get('Origin_RO', trip_part.get('RO_Clean', pd.Series('UNKNOWN', index=trip_part.index))).fillna('UNKNOWN').astype(str).str.strip().str.upper(),
                '_cat': trip_part.get('Final_Type', pd.Series('Other', index=trip_part.index)).fillna('Other').astype(str).str.strip(),
                '_ven': trip_part.get('VendorName', pd.Series('', index=trip_part.index)).fillna('').astype(str).str.strip(),
                '_vno': trip_part.get('Vehicle No', pd.Series('', index=trip_part.index)).fillna('').astype(str).str.strip().str.upper(),
                '_vtype': trip_part.get('VehType', pd.Series('-', index=trip_part.index)).fillna('-').astype(str).str.strip(),
                '_cap_lbl': pd.to_numeric(trip_part.get('Cap', 0), errors='coerce').fillna(0).round(0).astype(int).astype(str) + ' kg',
                '_pair': trip_part.get('Route_Pair', pd.Series('', index=trip_part.index)).fillna('').astype(str).str.strip(),
                '_route': trip_part.get('Final_Route', pd.Series('', index=trip_part.index)).fillna('').astype(str).str.strip(),
                '_units': pd.to_numeric(trip_part.get('Trips', 1), errors='coerce').fillna(1.0),
                '_tot_cap': pd.to_numeric(trip_part.get('Cap', 0), errors='coerce').fillna(0.0) * pd.to_numeric(trip_part.get('Trips', 1), errors='coerce').fillna(1.0),
                '_tot_wt': pd.to_numeric(trip_part.get('Wt', 0), errors='coerce').fillna(0.0),
                '_tot_cost': pd.to_numeric(trip_part.get('Cost', 0), errors='coerce').fillna(0.0),
            })
            parts.append(tp)

    # PART 2: Day-wise Regional, Feeder, OFD, PickUp & Co-Loader (Fixed Per Month / Fixed Per Day) — Accurate Cap = Active Days * Cap!
    if not dly.empty:
        d_rf = dly[dly['Primary_Type'].isin(_DAYWISE_CATS) & dly['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])].copy()
        if isinstance(df_raw_sub, pd.DataFrame) and not d_rf.empty:
            if 'MCDWt' in d_rf.columns:
                has_mcd_d = d_rf.groupby('Vehicle No')['MCDWt'].transform('sum') > 0
                d_rf = d_rf[(~has_mcd_d) | d_rf['Vehicle No'].isin(rf_day_vehs)].copy()
            elif rf_day_vehs:
                d_rf = d_rf[d_rf['Vehicle No'].isin(rf_day_vehs)].copy()
        if not d_rf.empty:
            # Strict 1-row-per-(Vehicle No, Date) deduplication so Cap & Cost match Tab 4 Day-wise 100%
            d_rf = d_rf.groupby(['Zone', 'RO_Clean', 'Vehicle No', 'Primary_Type', 'ContractType', 'Date'], dropna=False).agg(
                VendorName=('VendorName', 'first'),
                VehType=('VehType', 'first') if 'VehType' in d_rf.columns else ('Vehicle No', lambda s: '-'),
                Cap=('Cap', 'max'),
                TotalWt=('TotalWt', 'sum'),
                TotalCost=('TotalCost', 'max')
            ).reset_index()
            dp = pd.DataFrame({
                '_zone': d_rf.get('Zone', pd.Series('UNKNOWN', index=d_rf.index)).fillna('UNKNOWN').astype(str).str.strip().str.upper(),
                '_ro': d_rf.get('RO_Clean', pd.Series('UNKNOWN', index=d_rf.index)).fillna('UNKNOWN').astype(str).str.strip().str.upper(),
                '_cat': d_rf.get('Primary_Type', pd.Series('Regional LH', index=d_rf.index)).fillna('Regional LH').astype(str).str.strip(),
                '_ven': d_rf.get('VendorName', pd.Series('', index=d_rf.index)).fillna('').astype(str).str.strip(),
                '_vno': d_rf.get('Vehicle No', pd.Series('', index=d_rf.index)).fillna('').astype(str).str.strip().str.upper(),
                '_vtype': d_rf.get('VehType', pd.Series('-', index=d_rf.index)).fillna('-').astype(str).str.strip(),
                '_cap_lbl': pd.to_numeric(d_rf.get('Cap', 0), errors='coerce').fillna(0).round(0).astype(int).astype(str) + ' kg',
                '_pair': '',
                '_route': '',
                '_units': 1.0,
                '_tot_cap': pd.to_numeric(d_rf.get('Cap', 0), errors='coerce').fillna(0.0),
                '_tot_wt': pd.to_numeric(d_rf.get('TotalWt', 0), errors='coerce').fillna(0.0),
                '_tot_cost': pd.to_numeric(d_rf.get('TotalCost', 0), errors='coerce').fillna(0.0),
            })
            parts.append(dp)

    if not parts:
        return pd.DataFrame(), empty_kpi

    comb = pd.concat(parts, ignore_index=True)

    mode_map = {
        "Zone × Vehicle Category": (['_zone', '_cat'], ['Zone', 'Vehicle Category']),
        "RO × Vehicle Category": (['_ro', '_cat'], ['RO', 'Vehicle Category']),
        "Vehicle Category": (['_cat'], ['Vehicle Category']),
        "Zone": (['_zone'], ['Zone']),
        "RO": (['_ro'], ['RO']),
        "Vendor": (['_ven'], ['Vendor']),
        "Vehicle Type": (['_vtype'], ['Vehicle Type']),
        "Capacity": (['_cap_lbl'], ['Capacity']),
    }
    g_cols, out_cols = mode_map.get(group_mode, (['_ro', '_cat'], ['RO', 'Vehicle Category']))

    def _calc_metrics(sub_df):
        p_set = {x for x in sub_df['_pair'].unique() if x and '(LOCAL)' not in x.upper()}
        r_set = {x for x in sub_df['_route'].unique() if x and '(LOCAL)' not in x.upper()}
        v_set = {x for x in sub_df['_vno'].unique() if x and x not in ('UNLISTED', 'NAN', 'NONE')}
        ven_set = {x for x in sub_df['_ven'].unique() if x and x.upper() not in ('NAN', 'NONE')}
        # Supplement pairs/routes for day-wise vehicles
        if not p_set or sub_df['_pair'].eq('').any():
            for vn in v_set:
                if vn in veh_pairs_map: p_set.update(veh_pairs_map[vn])
                if vn in veh_routes_map: r_set.update(veh_routes_map[vn])
        tot_u = int(round(float(sub_df['_units'].sum())))
        tot_cap = float(sub_df['_tot_cap'].sum())
        tot_wt = float(sub_df['_tot_wt'].sum())
        tot_cost = float(sub_df['_tot_cost'].sum())
        util_p = (tot_wt / tot_cap * 100.0) if tot_cap > 0 else 0.0
        cpk_v = (tot_cost / tot_wt) if tot_wt > 0 else 0.0
        return {
            "route_pairs": len(p_set), "unique_routes": len(r_set),
            "unique_vehicles": len(v_set), "unique_vendors": len(ven_set),
            "trips_days": tot_u, "total_cap": tot_cap, "total_wt": tot_wt,
            "total_cost": tot_cost, "util_pct": util_p, "cpk": cpk_v
        }

    rows = []
    for keys, grp in comb.groupby(g_cols, dropna=False):
        if not isinstance(keys, tuple):
            keys = (keys,)
        m = _calc_metrics(grp)
        row_d = {oc: kv for oc, kv in zip(out_cols, keys)}
        row_d.update({
            'Route Pairs': m['route_pairs'],
            'Unique Routes': m['unique_routes'],
            'Unique Vehicles': m['unique_vehicles'],
            'Unique Vendors': m['unique_vendors'],
            'Trips / Days': m['trips_days'],
            'Total Capacity (kg)': int(round(m['total_cap'])),
            'Total Carried Wt (kg)': int(round(m['total_wt'])),
            'Total Cost Spend (₹)': f"₹{m['total_cost']:,.0f}",
            'Total Util %': f"{m['util_pct']:.1f}%",
            'CPK (₹/kg)': f"₹{m['cpk']:.2f}",
            '_sort_cost': m['total_cost']
        })
        rows.append(row_d)

    df_sum = pd.DataFrame(rows)
    if df_sum.empty:
        return pd.DataFrame(), empty_kpi

    if len(out_cols) == 2:
        df_sum = df_sum.sort_values(by=[out_cols[0], '_sort_cost'], ascending=[True, False]).drop(columns=['_sort_cost']).reset_index(drop=True)
    else:
        df_sum = df_sum.sort_values(by='_sort_cost', ascending=False).drop(columns=['_sort_cost']).reset_index(drop=True)

    gk = _calc_metrics(comb)
    gt_row = {oc: ("GRAND TOTAL" if idx == 0 else "ALL") for idx, oc in enumerate(out_cols)}
    gt_row.update({
        'Route Pairs': gk['route_pairs'],
        'Unique Routes': gk['unique_routes'],
        'Unique Vehicles': gk['unique_vehicles'],
        'Unique Vendors': gk['unique_vendors'],
        'Trips / Days': gk['trips_days'],
        'Total Capacity (kg)': int(round(gk['total_cap'])),
        'Total Carried Wt (kg)': int(round(gk['total_wt'])),
        'Total Cost Spend (₹)': f"₹{gk['total_cost']:,.0f}",
        'Total Util %': f"{gk['util_pct']:.1f}%",
        'CPK (₹/kg)': f"₹{gk['cpk']:.2f}",
    })
    df_sum = pd.concat([df_sum, pd.DataFrame([gt_row])], ignore_index=True)
    return df_sum, gk


def build_avp_utilization_excel_bytes(
    scope_title, dur_label, df_raw_scope, df_daily_scope,
    nat_updown, zon_updown, rf_daywise, rf_trip_updown,
    df_ideas, df_rdb, df_rdr, df_aud,
    nat_stats, zon_stats, util_cutoff_pct=60.0, high_cpk_cutoff=5.0,
    df_handoffs=None
):
    """
    100% EXCEL 2013 COMPATIBLE DYNAMIC LIVE-FORMULA WORKBOOK:
      - Zero text-formatted numbers! Every Cost, Weight, Capacity, Rate, Util %, CPK is a real number or live formula.
      - Only Excel 2013-safe formulas: SUM, SUMIF, COUNTIF, IFERROR, IF (NO XLOOKUP/LET/LAMBDA/dynamic arrays).
      - Live Pair Subtotals + Grand Totals + Executive Dashboard KPIs linked across sheets.
      - Native Excel 2013 Conditional Formatting (Red = Failures <60% / >₹5 CPK, Amber = Watch, Green = Achievements >=80%).
      - Embedded Native Excel 2013 Column Chart on 0_Executive_Dashboard.
    """
    buf = io.BytesIO()
    u_dec = round(float(util_cutoff_pct) / 100.0, 4)
    c_lim = round(float(high_cpk_cutoff), 2)

    with pd.ExcelWriter(buf, engine='xlsxwriter') as writer:
        wb = writer.book

        # Muted Executive Palette (Excel 2013 safe, <25 styles total)
        f_title = wb.add_format({'bold': True, 'font_size': 15, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'valign': 'vcenter', 'indent': 1})
        f_sub = wb.add_format({'italic': True, 'font_size': 10, 'font_color': '#334155', 'bg_color': '#E8EEF5', 'valign': 'vcenter', 'indent': 1})
        f_sec = wb.add_format({'bold': True, 'font_size': 11, 'font_color': '#1B365D', 'bg_color': '#DCE6F1', 'border': 1, 'valign': 'vcenter'})
        f_hdr = wb.add_format({'bold': True, 'font_size': 10, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'border': 1, 'border_color': '#CBD5E1', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})

        f_txt = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter'})
        f_txt_l = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'left', 'valign': 'vcenter', 'text_wrap': True})
        f_int = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
        f_inr = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
        f_cpk = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00', 'bold': True})
        f_pct = wb.add_format({'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%', 'bold': True})

        # Subtotal Row Formats
        f_st_txt = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter'})
        f_st_int = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
        f_st_inr = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
        f_st_cpk = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00'})
        f_st_pct = wb.add_format({'bold': True, 'bg_color': '#E2E8F0', 'font_color': '#0F172A', 'border': 1, 'border_color': '#94A3B8', 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%'})

        # Grand Total Formats
        f_gt_txt = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter'})
        f_gt_int = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})
        f_gt_inr = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0'})
        f_gt_cpk = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '₹#,##0.00'})
        f_gt_pct = wb.add_format({'bold': True, 'bg_color': '#1B365D', 'font_color': '#FFFFFF', 'border': 1, 'align': 'center', 'valign': 'vcenter', 'num_format': '0.0%'})

        # Conditional Formatting Highlight Formats (Failures vs Watch vs Achievements)
        cf_fail = wb.add_format({'bg_color': '#FDE8E8', 'font_color': '#9B1C1C', 'bold': True})
        cf_watch = wb.add_format({'bg_color': '#FEF3C7', 'font_color': '#92400E', 'bold': True})
        cf_star = wb.add_format({'bg_color': '#DEF7EC', 'font_color': '#03543F', 'bold': True})

        def _finish_ws(ws, last_row, last_col, freeze_r=3, widths=None):
            ws.autofilter(2, 0, max(2, last_row), last_col)
            ws.freeze_panes(freeze_r, 0)
            ws.set_landscape()
            ws.fit_to_pages(1, 0)
            ws.repeat_rows(2)
            ws.set_margins(0.25, 0.25, 0.4, 0.4)
            if widths:
                for ci, w in enumerate(widths):
                    ws.set_column(ci, ci, w)

        # Helper: Write Live-Formula Pair UP/DOWN Sheet (Excel 2013 100% Native Formulas, Capacity -> Vehicle Type)
        def _write_pair_updown_live_sheet(sh_name, title_txt, df_ud):
            ws = wb.add_worksheet(sh_name)
            writer.sheets[sh_name] = ws
            cols = [
                'Route Pair', 'Route',
                'CPK (₹/kg)', 'Per Trip Cost', 'Total Cost (₹)',
                'Util %', 'Capacity (kg)', 'Vehicle Type', 'Carried Wt (kg)', 'Total Cap (kg)',
                'Trips', 'Avg Wt/Trip', 'Underutil Status', 'Status',
                'Side', 'Origin RO', 'Dest RO', 'Vendor(s)'
            ]
            # Col letters: A=Pair(0), B=Route(1), C=CPK(2), D=PerTripCost(3), E=TotalCost(4),
            # F=Util%(5), G=Cap(6), H=VehType(7), I=CarriedWt(8), J=TotalCap(9), K=Trips(10), L=AvgWt(11),
            # M=Underutil(12), N=Status(13), O=Side(14), P=OriginRO(15), Q=DestRO(16), R=Vendors(17)
            col_widths = [20, 28, 11, 13, 15, 10, 12, 16, 14, 14, 9, 12, 24, 17, 10, 11, 11, 24]
            ws.merge_range(0, 0, 0, len(cols) - 1, title_txt, f_title)
            ws.merge_range(1, 0, 1, len(cols) - 1, f"{dur_label}  |  Sequence: Route Pair -> Route -> CPK/Cost -> Util -> Capacity -> Vehicle Type -> Wt/Trips (Live Excel 2013 Formulas)", f_sub)
            ws.set_row(0, 28); ws.set_row(1, 20); ws.set_row(2, 28)
            for ci, cname in enumerate(cols):
                ws.write(2, ci, cname, f_hdr)

            if df_ud is None or df_ud.empty:
                ws.write(3, 0, "No records in active filter scope.", f_txt_l)
                _finish_ws(ws, 3, len(cols) - 1, widths=col_widths)
                return None

            block_start_excel_row = 4
            r_idx = 3
            for _, row in df_ud.iterrows():
                er = r_idx + 1
                is_sub = bool(row.get('_is_sub', str(row.get('Side', '')) == 'UP+DOWN'))
                ws.set_row(r_idx, 21)
                if not is_sub:
                    cap_v = float(row.get('Capacity', 0) or 0)
                    trp_v = float(row.get('Trips', 0) or 0)
                    wt_v = float(row.get('_num_wt', row.get('Carried Wt', 0)) or 0)
                    cost_v = float(row.get('_num_cost', 0) or 0)
                    ws.write(r_idx, 0, str(row.get('Route Pair', '')), f_txt)
                    ws.write(r_idx, 1, str(row.get('Route', '')), f_txt_l)
                    ws.write_formula(r_idx, 2, f"=IFERROR(E{er}/I{er},0)", f_cpk)
                    ws.write_formula(r_idx, 3, f"=IFERROR(E{er}/K{er},0)", f_inr)
                    ws.write_number(r_idx, 4, cost_v, f_inr)
                    ws.write_formula(r_idx, 5, f"=IFERROR(I{er}/J{er},0)", f_pct)
                    ws.write_number(r_idx, 6, cap_v, f_int)
                    ws.write(r_idx, 7, str(row.get('Vehicle Type', '-')), f_txt)
                    ws.write_number(r_idx, 8, wt_v, f_int)
                    ws.write_formula(r_idx, 9, f"=G{er}*K{er}", f_int)
                    ws.write_number(r_idx, 10, trp_v, f_int)
                    ws.write_formula(r_idx, 11, f"=IFERROR(I{er}/K{er},0)", f_int)
                    ws.write(r_idx, 12, str(row.get('Underutil Status', '')), f_txt)
                    ws.write_formula(r_idx, 13, f'=IF(F{er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(F{er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_txt)
                    ws.write(r_idx, 14, str(row.get('Side', '')), f_txt)
                    ws.write(r_idx, 15, str(row.get('Origin RO', '')), f_txt)
                    ws.write(r_idx, 16, str(row.get('Dest RO', '')), f_txt)
                    ws.write(r_idx, 17, str(row.get('Vendor(s)', '')), f_txt_l)
                else:
                    bs, be = block_start_excel_row, er - 1
                    ws.write(r_idx, 0, str(row.get('Route Pair', '')), f_st_txt)
                    ws.write(r_idx, 1, str(row.get('Route', '')), f_st_txt)
                    ws.write_formula(r_idx, 2, f"=IFERROR(E{er}/I{er},0)", f_st_cpk)
                    ws.write_formula(r_idx, 3, f"=IFERROR(E{er}/K{er},0)", f_st_inr)
                    ws.write_formula(r_idx, 4, f"=SUM(E{bs}:E{be})", f_st_inr)
                    ws.write_formula(r_idx, 5, f"=IFERROR(I{er}/J{er},0)", f_st_pct)
                    ws.write_number(r_idx, 6, float(row.get('Capacity', 0) or 0), f_st_int)
                    ws.write(r_idx, 7, str(row.get('Vehicle Type', '-')), f_st_txt)
                    ws.write_formula(r_idx, 8, f"=SUM(I{bs}:I{be})", f_st_int)
                    ws.write_formula(r_idx, 9, f"=SUM(J{bs}:J{be})", f_st_int)
                    ws.write_formula(r_idx, 10, f"=SUM(K{bs}:K{be})", f_st_int)
                    ws.write_formula(r_idx, 11, f"=IFERROR(I{er}/K{er},0)", f_st_int)
                    ws.write(r_idx, 12, str(row.get('Underutil Status', '')), f_st_txt)
                    ws.write_formula(r_idx, 13, f'=IF(F{er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(F{er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_st_txt)
                    ws.write(r_idx, 14, "UP+DOWN", f_st_txt)
                    ws.write(r_idx, 15, str(row.get('Origin RO', '')), f_st_txt)
                    ws.write(r_idx, 16, "-", f_st_txt)
                    ws.write(r_idx, 17, str(row.get('Vendor(s)', '')), f_st_txt)
                    block_start_excel_row = er + 1
                r_idx += 1

            # Grand Total Row using SUMIF(Side Col O <> "UP+DOWN")
            gt_r = r_idx
            gt_er = gt_r + 1
            last_data_er = gt_r
            ws.set_row(gt_r, 24)
            ws.write(gt_r, 0, "GRAND TOTAL", f_gt_txt)
            ws.write(gt_r, 1, "All Active Routes", f_gt_txt)
            ws.write_formula(gt_r, 2, f"=IFERROR(E{gt_er}/I{gt_er},0)", f_gt_cpk)
            ws.write_formula(gt_r, 3, f"=IFERROR(E{gt_er}/K{gt_er},0)", f_gt_inr)
            ws.write_formula(gt_r, 4, f'=SUMIF(O4:O{last_data_er},"<>UP+DOWN",E4:E{last_data_er})', f_gt_inr)
            ws.write_formula(gt_r, 5, f"=IFERROR(I{gt_er}/J{gt_er},0)", f_gt_pct)
            ws.write(gt_r, 6, "-", f_gt_txt)
            ws.write(gt_r, 7, "-", f_gt_txt)
            ws.write_formula(gt_r, 8, f'=SUMIF(O4:O{last_data_er},"<>UP+DOWN",I4:I{last_data_er})', f_gt_int)
            ws.write_formula(gt_r, 9, f'=SUMIF(O4:O{last_data_er},"<>UP+DOWN",J4:J{last_data_er})', f_gt_int)
            ws.write_formula(gt_r, 10, f'=SUMIF(O4:O{last_data_er},"<>UP+DOWN",K4:K{last_data_er})', f_gt_int)
            ws.write_formula(gt_r, 11, f"=IFERROR(I{gt_er}/K{gt_er},0)", f_gt_int)
            ws.write(gt_r, 12, "-", f_gt_txt)
            ws.write_formula(gt_r, 13, f'=IF(F{gt_er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(F{gt_er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_gt_txt)
            ws.write(gt_r, 14, "ALL", f_gt_txt)
            for ci in (15, 16, 17):
                ws.write(gt_r, ci, "-", f_gt_txt)

            # Native Excel 2013 Conditional Formatting (CPK col 2, Util col 5, Underutil col 12, Status col 13)
            ws.conditional_format(3, 2, last_data_er - 1, 2, {'type': 'cell', 'criteria': '>', 'value': c_lim, 'format': cf_fail})
            ws.conditional_format(3, 5, last_data_er - 1, 5, {'type': 'cell', 'criteria': '<', 'value': u_dec, 'format': cf_fail})
            ws.conditional_format(3, 5, last_data_er - 1, 5, {'type': 'cell', 'criteria': 'between', 'minimum': u_dec, 'maximum': 0.7999, 'format': cf_watch})
            ws.conditional_format(3, 5, last_data_er - 1, 5, {'type': 'cell', 'criteria': '>=', 'value': 0.8, 'format': cf_star})
            ws.conditional_format(3, 12, last_data_er - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'Round Trip', 'format': cf_fail})
            ws.conditional_format(3, 12, last_data_er - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'Single Side Under', 'format': cf_fail})
            ws.conditional_format(3, 12, last_data_er - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'One Side', 'format': cf_watch})
            ws.conditional_format(3, 12, last_data_er - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'Balanced', 'format': cf_star})
            ws.conditional_format(3, 13, last_data_er - 1, 13, {'type': 'text', 'criteria': 'containing', 'value': 'FAIL', 'format': cf_fail})
            ws.conditional_format(3, 13, last_data_er - 1, 13, {'type': 'text', 'criteria': 'containing', 'value': 'WATCH', 'format': cf_watch})
            ws.conditional_format(3, 13, last_data_er - 1, 13, {'type': 'text', 'criteria': 'containing', 'value': 'STAR', 'format': cf_star})

            _finish_ws(ws, gt_r - 1, len(cols) - 1, widths=col_widths)
            return gt_er

        # Reserve 0_Executive_Dashboard as FIRST tab
        ws_dash = wb.add_worksheet('0_Executive_Dashboard')
        writer.sheets['0_Executive_Dashboard'] = ws_dash

        # Write Detail/Segment Sheets FIRST so we know exact Grand Total row numbers for live cross-sheet Dashboard formulas!
        # 1. AI Optimization Ideas (Exact Logical Sequence + live SUM of Est. Monthly Saving in Col C)
        ws_ai = wb.add_worksheet('1_AI_Optimization_Ideas')
        writer.sheets['1_AI_Optimization_Ideas'] = ws_ai
        ai_cols = ['Priority', 'Entity / Route', 'Est. Monthly Saving (₹)', 'AI Recommendation', 'Current Metric', 'Category', 'RO', 'Branch']
        ai_widths = [18, 26, 22, 54, 38, 25, 14, 24]
        ws_ai.merge_range(0, 0, 0, len(ai_cols) - 1, "AI Fleet Optimization, Downsizing & Savings Recommendations", f_title)
        ws_ai.merge_range(1, 0, 1, len(ai_cols) - 1, f"{scope_title}  |  {dur_label}  |  Sorted by Priority & Highest Monthly ₹ Saving", f_sub)
        ws_ai.set_row(0, 28); ws_ai.set_row(1, 20); ws_ai.set_row(2, 26)
        for ci, cn in enumerate(ai_cols): ws_ai.write(2, ci, cn, f_hdr)
        ai_gt_er = None
        if isinstance(df_ideas, pd.DataFrame) and not df_ideas.empty:
            for ri, (_, r) in enumerate(df_ideas.iterrows(), start=3):
                ws_ai.set_row(ri, 24)
                ws_ai.write(ri, 0, str(r.get('Priority', '')), f_txt)
                ws_ai.write(ri, 1, str(r.get('Entity / Route', '')), f_txt_l)
                sv = r.get('Est. Monthly Saving', 0)
                sv_num = float(re.sub(r'[^0-9.]', '', str(sv)) or 0) if isinstance(sv, str) else float(sv or 0)
                ws_ai.write_number(ri, 2, sv_num, f_inr)
                ws_ai.write(ri, 3, str(r.get('AI Recommendation', '')), f_txt_l)
                ws_ai.write(ri, 4, str(r.get('Current Metric', '')), f_txt_l)
                ws_ai.write(ri, 5, str(r.get('Category', '')), f_txt)
                ws_ai.write(ri, 6, str(r.get('RO', '')), f_txt)
                ws_ai.write(ri, 7, str(r.get('Branch', '')), f_txt_l)
            gt_i = 3 + len(df_ideas)
            ai_gt_er = gt_i + 1
            ws_ai.set_row(gt_i, 24)
            ws_ai.write(gt_i, 0, "TOTAL SAVINGS", f_gt_txt)
            ws_ai.write(gt_i, 1, f"{len(df_ideas)} Ideas", f_gt_txt)
            ws_ai.write_formula(gt_i, 2, f"=SUM(C4:C{gt_i})", f_gt_inr)
            for ci in range(3, 8): ws_ai.write(gt_i, ci, "-", f_gt_txt)
            ws_ai.conditional_format(3, 0, gt_i - 1, 0, {'type': 'text', 'criteria': 'containing', 'value': 'P1', 'format': cf_fail})
            ws_ai.conditional_format(3, 0, gt_i - 1, 0, {'type': 'text', 'criteria': 'containing', 'value': 'P2', 'format': cf_watch})
            ws_ai.conditional_format(3, 2, gt_i - 1, 2, {'type': 'cell', 'criteria': '>=', 'value': 25000, 'format': cf_star})
            _finish_ws(ws_ai, gt_i - 1, 7, widths=ai_widths)
        else:
            ws_ai.write(3, 0, "No optimization alerts for this scope.", f_txt_l)
            _finish_ws(ws_ai, 3, 7, widths=ai_widths)

        # 2 & 3. National & Zonal Live-Formula Pair UP/DOWN Sheets
        nat_gt_er = _write_pair_updown_live_sheet('2_National_UP_DOWN', 'National LH — Capacity-wise UP / DOWN Utilization & CPK (Live Formulas)', nat_updown)
        zon_gt_er = _write_pair_updown_live_sheet('3_Zonal_UP_DOWN', 'Zonal LH — Capacity-wise UP / DOWN Utilization & CPK (Live Formulas)', zon_updown)

        # 4. Regional & Feeder Day-wise Live-Formula Sheet (Cap -> Vehicle Type)
        ws_rf = wb.add_worksheet('4_Reg_Feeder_Daywise')
        writer.sheets['4_Reg_Feeder_Daywise'] = ws_rf
        rf_cols = [
            'Vehicle No', 'Routes',
            'CPK (₹/kg)', 'Rate (₹)', 'Total Cost (₹)',
            'Overall Util %', 'Cap (kg)', 'Vehicle Type', 'Total Wt (kg)', 'Day Cap (kg)',
            'Days', 'MCD Util %', 'Status', 'Type', 'Contract', 'Divisor',
            'MCD Wt', 'OFD Wt', 'PickUp Wt', 'Co-Load Wt',
            'RO', 'Branch', 'Vendor'
        ]
        # A=Veh(0), B=Routes(1), C=CPK(2), D=Rate(3), E=TotalCost(4),
        # F=OverallUtil(5), G=Cap(6), H=VehType(7), I=TotalWt(8), J=DayCap(9),
        # K=Days(10), L=MCDUtil(11), M=Status(12), N=Type(13), O=Contract(14), P=Divisor(15),
        # Q=MCDWt(16), R=OFDWt(17), S=PickUpWt(18), T=CoLoadWt(19), U=RO(20), V=Branch(21), W=Vendor(22)
        rf_widths = [15, 28, 11, 12, 14, 12, 10, 16, 12, 12, 8, 11, 16, 13, 16, 9, 11, 11, 11, 11, 10, 22, 22]
        ws_rf.merge_range(0, 0, 0, len(rf_cols) - 1, "Regional LH, Feeder & OFD/PickUp — Day-wise Vehicle Utilization & CPK (Live Excel 2013 Formulas)", f_title)
        ws_rf.merge_range(1, 0, 1, len(rf_cols) - 1, f"{dur_label}  |  Sequence: Vehicle/Routes -> CPK/Cost -> Util -> Cap -> Vehicle Type -> Wt/Days", f_sub)
        ws_rf.set_row(0, 28); ws_rf.set_row(1, 20); ws_rf.set_row(2, 28)
        for ci, cn in enumerate(rf_cols): ws_rf.write(2, ci, cn, f_hdr)
        rf_gt_er = None
        if isinstance(rf_daywise, pd.DataFrame) and not rf_daywise.empty:
            for ri, (_, r) in enumerate(rf_daywise.iterrows(), start=3):
                er = ri + 1
                ws_rf.set_row(ri, 20)
                ws_rf.write(ri, 0, str(r.get('Vehicle No', '')), f_txt)
                ws_rf.write(ri, 1, str(r.get('Routes', '')), f_txt_l)
                ws_rf.write_formula(ri, 2, f"=IFERROR(E{er}/I{er},0)", f_cpk)
                ws_rf.write_number(ri, 3, float(r.get('_num_rate', 0) or 0), f_inr)
                ws_rf.write_number(ri, 4, float(r.get('_num_cost', 0) or 0), f_inr)
                ws_rf.write_formula(ri, 5, f"=IFERROR(I{er}/J{er},0)", f_pct)
                ws_rf.write_number(ri, 6, float(r.get('Cap', 0) or 0), f_int)
                ws_rf.write(ri, 7, str(r.get('Vehicle Type', '-')), f_txt)
                ws_rf.write_formula(ri, 8, f"=SUM(Q{er}:T{er})", f_int)
                ws_rf.write_formula(ri, 9, f"=G{er}*K{er}", f_int)
                ws_rf.write_number(ri, 10, float(r.get('Days', 0) or 0), f_int)
                ws_rf.write_formula(ri, 11, f"=IFERROR(Q{er}/J{er},0)", f_pct)
                ws_rf.write_formula(ri, 12, f'=IF(F{er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(F{er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_txt)
                ws_rf.write(ri, 13, str(r.get('Type', '')), f_txt)
                ws_rf.write(ri, 14, str(r.get('Contract', '')), f_txt)
                ws_rf.write(ri, 15, str(r.get('Divisor', '')), f_txt)
                ws_rf.write_number(ri, 16, float(r.get('MCD Wt', 0) or 0), f_int)
                ws_rf.write_number(ri, 17, float(r.get('OFD Wt', 0) or 0), f_int)
                ws_rf.write_number(ri, 18, float(r.get('PickUp Wt', 0) or 0), f_int)
                ws_rf.write_number(ri, 19, float(r.get('Co-Load Wt', 0) or 0), f_int)
                ws_rf.write(ri, 20, str(r.get('RO', '')), f_txt)
                ws_rf.write(ri, 21, str(r.get('Branch', '')), f_txt_l)
                ws_rf.write(ri, 22, str(r.get('Vendor', '')), f_txt_l)
            gt_rf = 3 + len(rf_daywise)
            rf_gt_er = gt_rf + 1
            ws_rf.set_row(gt_rf, 24)
            ws_rf.write(gt_rf, 0, "GRAND TOTAL", f_gt_txt)
            ws_rf.write(gt_rf, 1, f"{len(rf_daywise)} Vehs", f_gt_txt)
            ws_rf.write_formula(gt_rf, 2, f"=IFERROR(E{rf_gt_er}/I{rf_gt_er},0)", f_gt_cpk)
            ws_rf.write(gt_rf, 3, "-", f_gt_txt)
            ws_rf.write_formula(gt_rf, 4, f"=SUM(E4:E{gt_rf})", f_gt_inr)
            ws_rf.write_formula(gt_rf, 5, f"=IFERROR(I{rf_gt_er}/J{rf_gt_er},0)", f_gt_pct)
            ws_rf.write(gt_rf, 6, "-", f_gt_txt)
            ws_rf.write(gt_rf, 7, "-", f_gt_txt)
            ws_rf.write_formula(gt_rf, 8, f"=SUM(I4:I{gt_rf})", f_gt_int)
            ws_rf.write_formula(gt_rf, 9, f"=SUM(J4:J{gt_rf})", f_gt_int)
            ws_rf.write_formula(gt_rf, 10, f"=SUM(K4:K{gt_rf})", f_gt_int)
            ws_rf.write_formula(gt_rf, 11, f"=IFERROR(Q{rf_gt_er}/J{rf_gt_er},0)", f_gt_pct)
            ws_rf.write_formula(gt_rf, 12, f'=IF(F{rf_gt_er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(F{rf_gt_er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_gt_txt)
            for ci in (13, 14, 15): ws_rf.write(gt_rf, ci, "-", f_gt_txt)
            for ci, col_l in [(16, 'Q'), (17, 'R'), (18, 'S'), (19, 'T')]:
                ws_rf.write_formula(gt_rf, ci, f"=SUM({col_l}4:{col_l}{gt_rf})", f_gt_int)
            for ci in (20, 21, 22): ws_rf.write(gt_rf, ci, "-", f_gt_txt)

            ws_rf.conditional_format(3, 2, gt_rf - 1, 2, {'type': 'cell', 'criteria': '>', 'value': c_lim, 'format': cf_fail})
            ws_rf.conditional_format(3, 5, gt_rf - 1, 5, {'type': 'cell', 'criteria': '<', 'value': u_dec, 'format': cf_fail})
            ws_rf.conditional_format(3, 5, gt_rf - 1, 5, {'type': 'cell', 'criteria': 'between', 'minimum': u_dec, 'maximum': 0.7999, 'format': cf_watch})
            ws_rf.conditional_format(3, 5, gt_rf - 1, 5, {'type': 'cell', 'criteria': '>=', 'value': 0.8, 'format': cf_star})
            ws_rf.conditional_format(3, 12, gt_rf - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'FAIL', 'format': cf_fail})
            ws_rf.conditional_format(3, 12, gt_rf - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'WATCH', 'format': cf_watch})
            ws_rf.conditional_format(3, 12, gt_rf - 1, 12, {'type': 'text', 'criteria': 'containing', 'value': 'STAR', 'format': cf_star})
            _finish_ws(ws_rf, gt_rf - 1, len(rf_cols) - 1, widths=rf_widths)
        else:
            ws_rf.write(3, 0, "No Day-wise Regional/Feeder records in scope.", f_txt_l)
            _finish_ws(ws_rf, 3, len(rf_cols) - 1, widths=rf_widths)

        # 4B. Regional & Feeder Fixed Per Trip (Live-Formula Pair UP/DOWN)
        rft_gt_er = _write_pair_updown_live_sheet('4B_RegFeed_Tripwise', 'Regional & Feeder (Fixed Per Trip) — Pair UP / DOWN (Live Formulas)', rf_trip_updown)

        # 5. Rate Disparity & Audit Sheets (Exact Logical Order)
        if isinstance(df_rdb, pd.DataFrame) and not df_rdb.empty:
            _write_exact_logical_excel_sheet(writer, df_rdb, '5_Branch_Rate_Disparity', 'Same-Branch Rate Disparity Flags', util_cutoff_pct, high_cpk_cutoff)
        if isinstance(df_rdr, pd.DataFrame) and not df_rdr.empty:
            _write_exact_logical_excel_sheet(writer, df_rdr, '5B_Route_Rate_Disparity', 'Same-Route Rate Disparity Flags', util_cutoff_pct, high_cpk_cutoff)
        if isinstance(df_aud, pd.DataFrame) and not df_aud.empty:
            _write_exact_logical_excel_sheet(writer, df_aud, '5C_Data_Quality_Audit', 'Data Quality Audit Flags', util_cutoff_pct, high_cpk_cutoff)
        if isinstance(df_handoffs, pd.DataFrame) and not df_handoffs.empty:
            _write_exact_logical_excel_sheet(writer, df_handoffs, '5D_Handoffs_Missing_Contract', f'Data Handoffs — Missing / Blank ERP Contracts ({dur_label})', util_cutoff_pct, high_cpk_cutoff)

        # 6. RO All-Vehicles Master (Exact Logical Order — Cost/CPK & Util upfront!)
        if isinstance(df_daily_scope, pd.DataFrame) and not df_daily_scope.empty:
            vm = df_daily_scope.groupby(['Zone', 'RO_Clean', 'VendorBranch', 'Vehicle No', 'Primary_Type', 'ContractType'], dropna=False).agg(
                Vendor=('VendorName', 'first'), Cap=('Cap', 'median'), VehType=('VehType', 'first'), Contract_Rate=('ContractCost', 'median'),
                Active_Days=('Date', 'nunique'), MCD_Wt=('MCDWt', 'sum'), OFD_Wt=('OFDWt', 'sum'),
                PickUp_Wt=('PickupWt', 'sum'), Coloader_Wt=('ColoaderWt', 'sum'),
                Total_Wt=('TotalWt', 'sum'), Total_Cost=('TotalCost', 'sum'),
                All_Types=('All_Types', 'first'), Routes=('Routes_Covered', 'first')
            ).reset_index()
            vm['Day_Cap'] = vm['Cap'] * vm['Active_Days']
            vm['Util_Num'] = np.where(vm['Day_Cap'] > 0, vm['Total_Wt'] / vm['Day_Cap'], 0.0)
            vm['CPK_Num'] = np.where(vm['Total_Wt'] > 0, vm['Total_Cost'] / vm['Total_Wt'], 0.0)
            vm = vm.sort_values(by=['RO_Clean', 'Primary_Type', 'Util_Num'], ascending=[True, True, True])
            veh_master = pd.DataFrame({
                'Vehicle No': vm['Vehicle No'],
                'Routes': vm['Routes'],
                'Overall CPK': vm['CPK_Num'].round(2),
                'Rate': vm['Contract_Rate'].round(0),
                'Total Cost': vm['Total_Cost'].round(0),
                'Overall Util %': vm['Util_Num'],
                'Cap (kg)': vm['Cap'].round(0).astype(int),
                'Vehicle Type': vm.get('VehType', '-'),
                'Total Wt (kg)': vm['Total_Wt'].round(0).astype(int),
                'Day Cap (kg)': vm['Day_Cap'].round(0).astype(int),
                'Active Days': vm['Active_Days'].astype(int),
                'Category': vm['Primary_Type'],
                'Contract': vm['ContractType'],
                'RO': vm['RO_Clean'],
                'Branch': vm['VendorBranch'],
                'Vendor': vm['Vendor'],
                'MCD Wt': vm['MCD_Wt'].round(0).astype(int),
                'OFD Wt': vm['OFD_Wt'].round(0).astype(int),
                'PickUp Wt': vm['PickUp_Wt'].round(0).astype(int),
                'Co-Load Wt': vm['Coloader_Wt'].round(0).astype(int),
                'All Duties': vm['All_Types']
            })
            _write_exact_logical_excel_sheet(writer, veh_master, '6_RO_All_Vehicles_Master', 'RO All-Vehicles Master (Logical Executive Sequence)', util_cutoff_pct, high_cpk_cutoff)

        # 6B & 6C. Vehicle Category-wise Zone & RO Executive Summaries (100% Filtered Scope!)
        _cat_z_df, _ = build_dynamic_network_summary_table(df_raw_scope, df_daily_scope, "Zone × Vehicle Category", None, util_cutoff_pct)
        if isinstance(_cat_z_df, pd.DataFrame) and not _cat_z_df.empty:
            _write_exact_logical_excel_sheet(writer, _cat_z_df, '6B_Category_Zone_Summary', f'Vehicle Category-wise Zone Summary ({dur_label})', util_cutoff_pct, high_cpk_cutoff)
        _cat_ro_df, _ = build_dynamic_network_summary_table(df_raw_scope, df_daily_scope, "RO × Vehicle Category", None, util_cutoff_pct)
        if isinstance(_cat_ro_df, pd.DataFrame) and not _cat_ro_df.empty:
            _write_exact_logical_excel_sheet(writer, _cat_ro_df, '6C_Category_RO_Summary', f'Vehicle Category-wise RO Summary ({dur_label})', util_cutoff_pct, high_cpk_cutoff)

        # 7. Matched Raw Trip Data + 7B. Matched Daily All-Work Raw Data (for 100% Audit & Cross-Check!)
        df_raw_clean = _format_raw_trips_for_excel(df_raw_scope)
        if not df_raw_clean.empty:
            _write_exact_logical_excel_sheet(writer, df_raw_clean, '7_Matched_Raw_Data', 'Matched Raw Trip Data (Route Pair First)', util_cutoff_pct, high_cpk_cutoff)
        df_daily_clean = _format_raw_daily_for_excel(df_daily_scope)
        if not df_daily_clean.empty:
            _write_exact_logical_excel_sheet(writer, df_daily_clean, '7B_Matched_Daily_Raw', 'Matched Daily All-Work Raw Data (Regional/Feeder/OFD)', util_cutoff_pct, high_cpk_cutoff)

        # ---------------------------------------------------------
        # POPULATE 0_Executive_Dashboard WITH LIVE CROSS-SHEET FORMULAS + NATIVE EXCEL 2013 CHART
        # ---------------------------------------------------------
        ws_dash.merge_range(0, 0, 0, 7, f"TRACKON NETWORK UTILIZATION & COST OPTIMIZATION — EXECUTIVE DASHBOARD", f_title)
        ws_dash.merge_range(1, 0, 1, 7, f"{scope_title}  |  Period: {dur_label}  |  Excel 2013 Live-Formula Workbook (Cutoff: {int(util_cutoff_pct)}%)", f_sub)
        ws_dash.set_row(0, 30); ws_dash.set_row(1, 20)

        # Section 1: Segment-wise LIVE Formula Rollup Table (Logical Order: Segment -> Trips -> CPK -> Cost -> Util -> Wt -> Cap -> Status)
        ws_dash.merge_range(3, 0, 3, 7, "1. LIVE SEGMENT-WISE PERFORMANCE SCORECARD (Auto-Linked to Detail Tabs)", f_sec)
        ws_dash.set_row(3, 22)
        d_hdrs = ['Segment', 'Trips / Days', 'Weighted CPK', 'Total Cost (₹)', 'Weighted Util %', 'Carried Wt (kg)', 'Total Cap (kg)', 'Status']
        ws_dash.set_row(4, 26)
        for ci, h in enumerate(d_hdrs): ws_dash.write(4, ci, h, f_hdr)

        seg_links = [
            ('National LH (Trip-wise)', '2_National_UP_DOWN', nat_gt_er, 'K', 'I', 'J', 'E'),
            ('Zonal LH (Trip-wise)', '3_Zonal_UP_DOWN', zon_gt_er, 'K', 'I', 'J', 'E'),
            ('Regional, Feeder & OFD (Day-wise)', '4_Reg_Feeder_Daywise', rf_gt_er, 'K', 'I', 'J', 'E'),
            ('Regional & Feeder (Trip-wise)', '4B_RegFeed_Tripwise', rft_gt_er, 'K', 'I', 'J', 'E'),
        ]
        r_d = 5
        for s_lbl, sh_n, gt_r_num, c_trp, c_wt, c_cap, c_cost in seg_links:
            er = r_d + 1
            ws_dash.set_row(r_d, 22)
            ws_dash.write(r_d, 0, s_lbl, f_txt_l)
            if gt_r_num:
                ws_dash.write_formula(r_d, 1, f"='{sh_n}'!{c_trp}{gt_r_num}", f_int)
                ws_dash.write_formula(r_d, 2, f"=IFERROR(D{er}/F{er},0)", f_cpk)
                ws_dash.write_formula(r_d, 3, f"='{sh_n}'!{c_cost}{gt_r_num}", f_inr)
                ws_dash.write_formula(r_d, 4, f"=IFERROR(F{er}/G{er},0)", f_pct)
                ws_dash.write_formula(r_d, 5, f"='{sh_n}'!{c_wt}{gt_r_num}", f_int)
                ws_dash.write_formula(r_d, 6, f"='{sh_n}'!{c_cap}{gt_r_num}", f_int)
                ws_dash.write_formula(r_d, 7, f'=IF(E{er}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(E{er}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_txt)
            else:
                for ci, fm in [(1, f_int), (2, f_cpk), (3, f_inr), (4, f_pct), (5, f_int), (6, f_int)]:
                    ws_dash.write_number(r_d, ci, 0, fm)
                ws_dash.write(r_d, 7, "-", f_txt)
            r_d += 1

        # Grand Total of all 4 segments
        ws_dash.set_row(r_d, 24)
        er_gt = r_d + 1
        ws_dash.write(r_d, 0, "NETWORK TOTAL (ALL SEGMENTS)", f_gt_txt)
        ws_dash.write_formula(r_d, 1, "=SUM(B6:B9)", f_gt_int)
        ws_dash.write_formula(r_d, 2, f"=IFERROR(D{er_gt}/F{er_gt},0)", f_gt_cpk)
        ws_dash.write_formula(r_d, 3, "=SUM(D6:D9)", f_gt_inr)
        ws_dash.write_formula(r_d, 4, f"=IFERROR(F{er_gt}/G{er_gt},0)", f_gt_pct)
        ws_dash.write_formula(r_d, 5, "=SUM(F6:F9)", f_gt_int)
        ws_dash.write_formula(r_d, 6, "=SUM(G6:G9)", f_gt_int)
        ws_dash.write_formula(r_d, 7, f'=IF(E{er_gt}<{u_dec},"FAIL (<{int(util_cutoff_pct)}%)",IF(E{er_gt}>=0.8,"STAR (>=80%)","WATCH (60-80%)"))', f_gt_txt)

        ws_dash.conditional_format(5, 2, 8, 2, {'type': 'cell', 'criteria': '>', 'value': c_lim, 'format': cf_fail})
        ws_dash.conditional_format(5, 4, 8, 4, {'type': 'cell', 'criteria': '<', 'value': u_dec, 'format': cf_fail})
        ws_dash.conditional_format(5, 4, 8, 4, {'type': 'cell', 'criteria': 'between', 'minimum': u_dec, 'maximum': 0.7999, 'format': cf_watch})
        ws_dash.conditional_format(5, 4, 8, 4, {'type': 'cell', 'criteria': '>=', 'value': 0.8, 'format': cf_star})
        ws_dash.conditional_format(5, 7, 8, 7, {'type': 'text', 'criteria': 'containing', 'value': 'FAIL', 'format': cf_fail})
        ws_dash.conditional_format(5, 7, 8, 7, {'type': 'text', 'criteria': 'containing', 'value': 'STAR', 'format': cf_star})

        # Section 2: Route Health Classification + AI Saving Potential (Rows 11-18)
        ws_dash.merge_range(11, 0, 11, 3, "2. ROUTE HEALTH SCORECARD (Standard Cutoff: 60%)", f_sec)
        ws_dash.merge_range(11, 4, 11, 7, "3. EXECUTIVE MANAGEMENT NOTES & METHODOLOGY", f_sec)
        ws_dash.set_row(11, 22)

        health_rows = [
            ("National LH — Round-Trip Underutilized (Both <60%)", nat_stats.get('both_under', 0), cf_fail),
            ("National LH — One-Side Utilized (Backhaul Gap)", nat_stats.get('one_side_util', 0), cf_watch),
            ("National LH — Star Achievements (≥80% Both Sides)", nat_stats.get('star_achievements', 0), cf_star),
            ("Zonal LH — Round-Trip Underutilized (Both <60%)", zon_stats.get('both_under', 0), cf_fail),
            ("Zonal LH — One-Side Utilized (Backhaul Gap)", zon_stats.get('one_side_util', 0), cf_watch),
            ("Zonal LH — Star Achievements (≥80% Both Sides)", zon_stats.get('star_achievements', 0), cf_star),
        ]
        for idx_h, (hlbl, hval, hfmt) in enumerate(health_rows, start=12):
            ws_dash.set_row(idx_h, 21)
            ws_dash.merge_range(idx_h, 0, idx_h, 2, hlbl, f_txt_l)
            ws_dash.write_number(idx_h, 3, int(hval), hfmt)

        # Live AI Savings Link on Row 18
        ws_dash.set_row(18, 24)
        ws_dash.merge_range(18, 0, 18, 2, "Total AI Identified Monthly Saving Potential (₹)", f_gt_txt)
        if ai_gt_er:
            ws_dash.write_formula(18, 3, f"='1_AI_Optimization_Ideas'!C{ai_gt_er}", f_gt_inr)
        else:
            ws_dash.write_number(18, 3, 0, f_gt_inr)

        notes_mgmt = [
            "1. National & Zonal LH: Trip-wise Util% grouped by Route Pair -> Capacity -> UP/DOWN -> Pair Total.",
            "2. Regional & Feeder: Hybrid — Fixed/Trip is trip-wise; Fixed/Month & Day is Day-wise (MCD+OFD+PickUp+Col).",
            f"3. Monthly Cost Proration: /26 working days default; /30 days for {', '.join(load_cpk_overrides().get('divisor_30_vehicles', [])) or 'None'}.",
            "4. Red Cells = Failures (<60% Util or >₹5 CPK); Amber = Watch (60-80%); Green = Star Achievements (>=80%).",
            "5. Fully Dynamic Excel 2013: Edit any Capacity/Trips/Cost cell on detail sheets — all KPIs recalculate live!",
            "6. See '1_AI_Optimization_Ideas' for truck downsizing (e.g. 22ft->17ft/19ft), removals & branch rate parity.",
            f"7. Generated IST: {get_ist_now():%d-%b-%Y %I:%M %p} · Trackon Command Center"
        ]
        for idx_n, ntxt in enumerate(notes_mgmt, start=12):
            ws_dash.merge_range(idx_n, 4, idx_n, 7, ntxt, f_txt_l)

        # Native Excel 2013 Column Chart (Segment Utilization %) placed cleanly at Row 20
        chart = wb.add_chart({'type': 'column'})
        chart.add_series({
            'name': 'Weighted Utilization %',
            'categories': ['0_Executive_Dashboard', 5, 0, 8, 0],
            'values': ['0_Executive_Dashboard', 5, 4, 8, 4],
            'fill': {'color': '#1B365D'},
            'data_labels': {'value': True, 'num_format': '0.0%'}
        })
        chart.set_title({'name': 'Segment-wise Weighted Utilization %'})
        chart.set_y_axis({'min': 0, 'num_format': '0%'})
        chart.set_legend({'none': True})
        chart.set_size({'width': 560, 'height': 270})
        ws_dash.insert_chart('A21', chart)

        # Second Native Excel 2013 Bar Chart (Segment Total Cost ₹) placed at E21
        chart2 = wb.add_chart({'type': 'bar'})
        chart2.add_series({
            'name': 'Total Cost (₹)',
            'categories': ['0_Executive_Dashboard', 5, 0, 8, 0],
            'values': ['0_Executive_Dashboard', 5, 3, 8, 3],
            'fill': {'color': '#0F766E'},
            'data_labels': {'value': True, 'num_format': '₹#,##0'}
        })
        chart2.set_title({'name': 'Segment-wise Total Cost (₹)'})
        chart2.set_legend({'none': True})
        chart2.set_size({'width': 560, 'height': 270})
        ws_dash.insert_chart('E21', chart2)

        ws_dash.freeze_panes(5, 0)
        ws_dash.set_landscape()
        ws_dash.fit_to_pages(1, 1)
        for ci, w in enumerate([30, 14, 16, 16, 15, 16, 14, 18]):
            ws_dash.set_column(ci, ci, w)

    return buf.getvalue()


def render_network_utilization_v2(data):
    """Dynamic 6-Tab Network Utilization, Instant Call-Answer Engine, Failures/Achievements Spotlight & Excel 2013 Hub."""
    st.markdown("## 💰 Network Utilization, CPK & AI Fleet Optimization Hub")
    st.caption("⚡ Instant Call-Answer Engine · 🔴 Failures vs 🏆 Achievements Spotlight · National & Zonal Pair→Cap→UP/DOWN · Regional/Feeder Day-wise Hybrid · Excel 2013 Live-Formula Export")

    df_raw_orig = data.get('CPK_Raw_Data', pd.DataFrame()).copy()
    df_daily_orig = data.get('CPK_Daily_Data', pd.DataFrame()).copy()

    if df_raw_orig.empty and df_daily_orig.empty:
        st.warning("No Network Utilization data loaded yet. Upload **6. CPK & Util Raw File** + **7. Route Lookup File** and press **🚀 PROCESS & REFRESH DATA**.")
        return

    if not st.session_state.get('all_vendors', True):
        if not df_raw_orig.empty:
            df_raw_orig = filter_df_by_user_vendors(df_raw_orig, 'VendorName')
        if not df_daily_orig.empty:
            df_daily_orig = filter_df_by_user_vendors(df_daily_orig, 'VendorName')

    cpk_ovr = load_cpk_overrides()
    _cpk_ovr_p = FILE_MAP.get("CPK_OVERRIDES", "")
    _cpk_ovr_mt = os.stat(_cpk_ovr_p).st_mtime_ns if _cpk_ovr_p and os.path.exists(_cpk_ovr_p) else 0
    _vm_nz_p, _vm_rf_p = FILE_MAP.get("VEHICLE_MASTER_NZ", ""), FILE_MAP.get("VEHICLE_MASTER_RF", "")
    _vm_sig = (
        os.stat(_vm_nz_p).st_mtime_ns if _vm_nz_p and os.path.exists(_vm_nz_p) else 0,
        os.stat(_vm_rf_p).st_mtime_ns if _vm_rf_p and os.path.exists(_vm_rf_p) else 0,
    )
    auto_bf_blank = st.checkbox(
        "🔧 Auto-Backfill Blank ERP Contract Days (fill blank ContractType/Cap/Rate from same vehicle's valid days before calculations; OFF = keep separate in Handoffs sheet)",
        value=False,
        key="nu2_auto_bf_blank"
    )
    _nu_base_sig = (len(df_raw_orig), len(df_daily_orig), _cpk_ovr_mt, _vm_sig, st.session_state.get('username', ''), st.session_state.get('all_vendors', True), auto_bf_blank)
    _nu_base_hit = st.session_state.get("_nu_enriched_base_cache_v2")
    if isinstance(_nu_base_hit, tuple) and _nu_base_hit[0] == _nu_base_sig:
        df_raw_all, df_daily_all = _nu_base_hit[1]
    else:
        df_raw_all, df_daily_all = apply_live_cpk_overrides(df_raw_orig, df_daily_orig, cpk_ovr, auto_backfill_blank_contracts=auto_bf_blank)
        df_raw_all = enrich_vehicle_type_column(df_raw_all, route_col='Final_Route', pair_col='Route_Pair', vno_col='Vehicle No', cap_col='Cap', type_col='Final_Type')
        if not df_daily_all.empty:
            df_daily_all = enrich_vehicle_type_column(df_daily_all, route_col='Routes_Covered', pair_col='Routes_Covered', vno_col='Vehicle No', cap_col='Cap', type_col='Primary_Type')
        st.session_state["_nu_enriched_base_cache_v2"] = (_nu_base_sig, (df_raw_all, df_daily_all))

    sla = get_sla_thresholds()
    util_cut = float(sla.get("util_red_pct", 60.0))
    cpk_cut = float(sla.get("high_cpk", 5.0))

    # --- GLOBAL STICKY CASCADING FILTER STRIP ---
    parsed_r_dates = pd.to_datetime(df_raw_all['Date'], dayfirst=True, errors='coerce')
    valid_r_dates = parsed_r_dates.dropna()
    min_d = valid_r_dates.min().date() if not valid_r_dates.empty else get_ist_now().date()
    max_d = valid_r_dates.max().date() if not valid_r_dates.empty else get_ist_now().date()

    sd_k, ed_k = "nu2_sd", "nu2_ed"
    st.session_state[sd_k] = _clamp_date(st.session_state.get(sd_k, min_d), min_d, max_d)
    st.session_state[ed_k] = _clamp_date(st.session_state.get(ed_k, max_d), min_d, max_d)

    def _set_nu2_dt(s_v, e_v):
        st.session_state[sd_k] = s_v; st.session_state[ed_k] = e_v

    def _reset_nu2():
        st.session_state[sd_k] = min_d; st.session_state[ed_k] = max_d
        for fk in ("nu2_zone", "nu2_oro", "nu2_dro", "nu2_orig", "nu2_dest", "nu2_pair", "nu2_route", "nu2_cap", "nu2_cat", "nu2_ven", "nu2_use", "nu2_underutil"):
            st.session_state[fk] = "ALL"
        st.session_state["nu2_search"] = ""

    with st.container():
        st.markdown('<div class="pbi-sticky-anchor"></div>', unsafe_allow_html=True)
        last_7 = max(min_d, max_d - datetime.timedelta(days=6))
        last_14 = max(min_d, max_d - datetime.timedelta(days=13))
        mtd_s = max(min_d, max_d.replace(day=1))

        d1, d2, d3, d4, d5, d6, d7 = st.columns([0.65, 0.7, 0.6, 0.55, 1.1, 1.1, 0.8])
        d1.button("Last 7D", key="nu2_b7", width="stretch", on_click=_set_nu2_dt, args=(last_7, max_d))
        d2.button("Last 14D", key="nu2_b14", width="stretch", on_click=_set_nu2_dt, args=(last_14, max_d))
        d3.button("MTD", key="nu2_bmtd", width="stretch", on_click=_set_nu2_dt, args=(mtd_s, max_d))
        d4.button("All", key="nu2_ball", width="stretch", on_click=_set_nu2_dt, args=(min_d, max_d))
        start_d = d5.date_input("Start", min_value=min_d, max_value=max_d, key=sd_k, label_visibility="collapsed")
        end_d = d6.date_input("End", min_value=min_d, max_value=max_d, key=ed_k, label_visibility="collapsed")
        d7.button("↺ Reset", key="nu2_brst", width="stretch", on_click=_reset_nu2)
        if start_d > end_d: start_d, end_d = end_d, start_d

        dur_lbl = f"{start_d:%d %b %Y} to {end_d:%d %b %Y} ({(end_d - start_d).days + 1}d)"
        df_rf = df_raw_all[parsed_r_dates.dt.date.between(start_d, end_d)].copy()
        df_df = df_daily_all.copy()
        if not df_df.empty:
            _pd_d = pd.to_datetime(df_df['Date'], dayfirst=True, errors='coerce')
            df_df = df_df[_pd_d.dt.date.between(start_d, end_d)].copy()

        r2_1, r2_2, r2_3, r2_4, r2_5 = st.columns(5)
        def _sel(col_w, label, series, skey):
            vals = sorted({str(x).strip() for x in series.dropna().tolist() if str(x).strip() and str(x).strip().upper() not in ('NAN', 'NONE')})
            opts = ["ALL"] + vals
            if st.session_state.get(skey) not in opts: st.session_state[skey] = "ALL"
            return col_w.selectbox(label, opts, key=skey)

        _z_opts_s = pd.concat([df_rf['Zone'], df_df['Zone']], ignore_index=True) if not df_df.empty else df_rf['Zone']
        sel_zone = _sel(r2_1, "Zone:", _z_opts_s, "nu2_zone")
        if sel_zone != "ALL":
            df_rf = df_rf[df_rf['Zone'].eq(sel_zone)]
            if not df_df.empty: df_df = df_df[df_df['Zone'].eq(sel_zone)]

        _oro_opts_s = pd.concat([df_rf['Origin_RO'], df_df['RO_Clean']], ignore_index=True) if not df_df.empty else df_rf['Origin_RO']
        sel_oro = _sel(r2_2, "Origin RO:", _oro_opts_s, "nu2_oro")
        if sel_oro != "ALL":
            df_rf = df_rf[df_rf['Origin_RO'].eq(sel_oro)]
            if not df_df.empty: df_df = df_df[df_df['RO_Clean'].eq(sel_oro)]

        sel_dro = _sel(r2_3, "Dest RO:", df_rf['Dest_RO'], "nu2_dro")
        if sel_dro != "ALL": df_rf = df_rf[df_rf['Dest_RO'].eq(sel_dro)]

        sel_orig = _sel(r2_4, "Origin Branch:", df_rf['Origin'], "nu2_orig")
        if sel_orig != "ALL": df_rf = df_rf[df_rf['Origin'].eq(sel_orig)]

        sel_dest = _sel(r2_5, "Dest Branch:", df_rf['Dest'], "nu2_dest")
        if sel_dest != "ALL": df_rf = df_rf[df_rf['Dest'].eq(sel_dest)]

        r3_1, r3_1b, r3_2, r3_3, r3_4, r3_5, r3_6, r3_7 = st.columns([1.0, 1.05, 0.85, 0.7, 1.05, 0.75, 1.15, 1.0])
        sel_pair = _sel(r3_1, "Route Pair:", df_rf['Route_Pair'], "nu2_pair")
        if sel_pair != "ALL": df_rf = df_rf[df_rf['Route_Pair'].eq(sel_pair)]

        sel_route = _sel(r3_1b, "Route (UP/DOWN):", df_rf['Final_Route'], "nu2_route")
        if sel_route != "ALL": df_rf = df_rf[df_rf['Final_Route'].eq(sel_route)]

        _cat_opts_s = pd.concat([df_rf['Final_Type'], df_df['Primary_Type']], ignore_index=True) if not df_df.empty else df_rf['Final_Type']
        sel_cat = _sel(r3_2, "Vehicle Category:", _cat_opts_s, "nu2_cat")
        if sel_cat != "ALL":
            df_rf = df_rf[df_rf['Final_Type'].eq(sel_cat)]
            if not df_df.empty: df_df = df_df[df_df['Primary_Type'].eq(sel_cat)]

        _cap_opts_s = pd.concat([df_rf['Cap'], df_df['Cap']], ignore_index=True) if not df_df.empty else df_rf['Cap']
        cap_opts = ["ALL"] + [str(int(c)) for c in sorted(_cap_opts_s.dropna().unique().tolist()) if c > 0]
        if st.session_state.get("nu2_cap") not in cap_opts: st.session_state["nu2_cap"] = "ALL"
        sel_cap = r3_3.selectbox("Capacity (kg):", cap_opts, key="nu2_cap")
        if sel_cap != "ALL":
            df_rf = df_rf[df_rf['Cap'].round(0).astype(int).eq(int(sel_cap))]
            if not df_df.empty: df_df = df_df[df_df['Cap'].round(0).astype(int).eq(int(sel_cap))]

        _ven_opts_s = pd.concat([df_rf['VendorName'], df_df['VendorName']], ignore_index=True) if not df_df.empty else df_rf['VendorName']
        sel_ven = _sel(r3_4, "Vendor:", _ven_opts_s, "nu2_ven")
        if sel_ven != "ALL":
            df_rf = df_rf[df_rf['VendorName'].eq(sel_ven)]
            if not df_df.empty: df_df = df_df[df_df['VendorName'].eq(sel_ven)]

        use_opts = ["ALL"] + sorted({str(x).strip() for x in df_rf.get('VehicleUsageType', pd.Series(dtype=str)).dropna().tolist() if str(x).strip()})
        if st.session_state.get("nu2_use") not in use_opts: st.session_state["nu2_use"] = "ALL"
        sel_use = r3_5.selectbox("Usage Type:", use_opts, key="nu2_use")
        if sel_use != "ALL": df_rf = df_rf[df_rf['VehicleUsageType'].eq(sel_use)]

        underutil_opts = [
            "ALL",
            "🔴 Any Underutilized (<60%)",
            "🔴 Round Trip Underutilized",
            "🟠 One Side Underutilized",
            "🔴 Single Side Underutilized",
            "🟢 Any Healthy (≥60%)",
            "🟢 Balanced (Both ≥60%)",
            "🟢 Single Side Healthy",
            "🏆 STAR (≥80%)"
        ]
        if st.session_state.get("nu2_underutil") not in underutil_opts: st.session_state["nu2_underutil"] = "ALL"
        sel_underutil = r3_6.selectbox("Underutil Status:", underutil_opts, key="nu2_underutil")

        q_txt = r3_7.text_input("🔍 Quick Search:", placeholder="Route, Vehicle, RefNo...", key="nu2_search").strip()
        if q_txt:
            m_q = df_rf.astype(str).apply(lambda c: c.str.contains(q_txt, case=False, regex=False, na=False)).any(axis=1)
            df_rf = df_rf[m_q]
            if not df_df.empty:
                m_qd = df_df.astype(str).apply(lambda c: c.str.contains(q_txt, case=False, regex=False, na=False)).any(axis=1)
                df_df = df_df[m_qd]

    # Sync df_df (Daily All-Work) with df_rf whenever any trip-level filter (Dest RO, Origin/Dest Branch, Route Pair, Route, Usage Type) is active
    if not df_df.empty and any(x != "ALL" for x in (sel_dro, sel_orig, sel_dest, sel_pair, sel_route, sel_use)):
        _kept_v_sync = set(df_rf['Vehicle No'].dropna().astype(str).unique())
        df_df = df_df[df_df['Vehicle No'].isin(_kept_v_sync)].copy()

    # Session-cached segment calculations keyed by active filter signature -> instant (<50ms) tab switching!
    _nu_flt_sig = (
        _nu_base_sig, str(start_d), str(end_d), sel_zone, sel_oro, sel_dro, sel_orig, sel_dest,
        sel_pair, sel_route, sel_cat, sel_cap, sel_ven, sel_use, sel_underutil, q_txt, util_cut, cpk_cut
    )
    _nu_seg_hit = st.session_state.get("_nu_segments_cache_v2")
    if isinstance(_nu_seg_hit, tuple) and _nu_seg_hit[0] == _nu_flt_sig:
        (df_rf, df_df, nat_raw, zon_raw, rf_trip_raw,
         nat_pair_sum, nat_updown, nat_stats,
         zon_pair_sum, zon_updown, zon_stats,
         rf_trip_sum, rf_trip_updown, rf_trip_stats,
         rf_daywise, df_ideas, df_rdb, df_rdr, df_aud, df_handoffs) = _nu_seg_hit[1]
    else:
        nat_raw = df_rf[df_rf['Final_Type'].eq('National LH')].copy()
        zon_raw = df_rf[df_rf['Final_Type'].eq('Zonal LH')].copy()
        rf_trip_raw = df_rf[df_rf['Final_Type'].isin(['Regional LH', 'Feeder']) & df_rf['ContractType'].str.upper().eq('FIXED PER TRIP')].copy()

        nat_pair_sum, nat_updown, nat_stats = build_pair_updown_display_table(nat_raw, util_cut)
        zon_pair_sum, zon_updown, zon_stats = build_pair_updown_display_table(zon_raw, util_cut)
        rf_trip_sum, rf_trip_updown, rf_trip_stats = build_pair_updown_display_table(rf_trip_raw, util_cut)
        rf_daywise = build_regional_feeder_daywise_table(df_df, df_rf, util_cut)

        # Apply Underutil Status filter globally so EVERY Table, Summary, KPI, Raw Drill-Down & Excel Export matches 100%!
        if sel_underutil != "ALL":
            nat_raw, nat_pair_sum, nat_updown, nat_stats = _filter_pair_updown_by_underutil(nat_raw, nat_pair_sum, nat_updown, sel_underutil, util_cut)
            zon_raw, zon_pair_sum, zon_updown, zon_stats = _filter_pair_updown_by_underutil(zon_raw, zon_pair_sum, zon_updown, sel_underutil, util_cut)
            rf_trip_raw, rf_trip_sum, rf_trip_updown, rf_trip_stats = _filter_pair_updown_by_underutil(rf_trip_raw, rf_trip_sum, rf_trip_updown, sel_underutil, util_cut)
            rf_daywise, df_df = _filter_rf_daywise_by_underutil(rf_daywise, df_df, sel_underutil, util_cut)
            _rf_day_vehs_kept = set(rf_daywise['Vehicle No'].astype(str).unique().tolist()) if not rf_daywise.empty else set()
            _rf_md_raw = df_rf[df_rf['Final_Type'].isin(_DAYWISE_CATS) & df_rf['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY']) & df_rf['Vehicle No'].isin(_rf_day_vehs_kept)]
            df_rf = pd.concat([nat_raw, zon_raw, rf_trip_raw, _rf_md_raw], ignore_index=True)

        df_ideas, df_rdb, df_rdr, df_aud = build_dynamic_ai_fleet_optimizer(df_rf, df_df, util_cut, cpk_cut)
        df_handoffs = build_missing_contract_handoffs(df_df, df_daily_all, cpk_ovr.get("divisor_30_vehicles", []), auto_backfilled=auto_bf_blank)
        st.session_state["_nu_segments_cache_v2"] = (
            _nu_flt_sig,
            (df_rf, df_df, nat_raw, zon_raw, rf_trip_raw,
             nat_pair_sum, nat_updown, nat_stats,
             zon_pair_sum, zon_updown, zon_stats,
             rf_trip_sum, rf_trip_updown, rf_trip_stats,
             rf_daywise, df_ideas, df_rdb, df_rdr, df_aud, df_handoffs)
        )
    filter_tag_str = f" · Underutil: {sel_underutil}" if sel_underutil != "ALL" else ""
    if sel_cat != "ALL":
        filter_tag_str += f" · Cat: {sel_cat}"

    def _clean_ui_ud(df_u):
        return df_u.drop(columns=['_is_sub', '_num_util', '_num_cpk', '_num_cost', '_num_wt'], errors='ignore') if not df_u.empty else df_u

    def _render_dynamic_summary_panel(sub_raw, sub_daily, seg_title, panel_key, default_group="RO", show_cat_modes=False):
        """Reusable Executive Summary Panel: 9 Key KPIs + Dynamic Group-By Table + 1-Click Excel Export."""
        st.markdown(f"### 📊 {seg_title} — Dynamic Executive Summary{filter_tag_str}")
        if show_cat_modes:
            grp_opts = ["RO × Vehicle Category", "Zone × Vehicle Category", "Vehicle Category", "RO", "Zone", "Vendor", "Vehicle Type", "Capacity"]
        else:
            grp_opts = ["RO", "Zone", "Vendor", "Vehicle Type", "Capacity"]
        if default_group not in grp_opts:
            default_group = grp_opts[0]

        g_c1, g_c2, g_c3 = st.columns([1.4, 1.6, 2.0])
        pick_grp = g_c1.selectbox("Group Summary By:", grp_opts, index=grp_opts.index(default_group), key=f"{panel_key}_grp_sel")
        df_sum_tbl, kpi = build_dynamic_network_summary_table(sub_raw, sub_daily, group_mode=pick_grp, util_cutoff_pct=util_cut)

        if kpi["trips_days"] == 0 and kpi["total_cost"] == 0:
            st.info("No records match the active filters for this summary.")
            return df_sum_tbl

        s1, s2, s3, s4, s5 = st.columns(5)
        s1.metric("Route Pairs", f"{kpi['route_pairs']:,}")
        s2.metric("Unique Routes", f"{kpi['unique_routes']:,}")
        s3.metric("Unique Vehicles", f"{kpi['unique_vehicles']:,}")
        s4.metric("Unique Vendors", f"{kpi['unique_vendors']:,}")
        s5.metric("Trips / Active Days", f"{kpi['trips_days']:,}")

        s6, s7, s8, s9 = st.columns(4)
        s6.metric("Total Capacity", f"{kpi['total_cap']:,.0f} kg", delta=f"{kpi['total_cap']/1000:,.1f} MT", delta_color="off")
        s7.metric("Total Carried Wt", f"{kpi['total_wt']:,.0f} kg", delta=f"{kpi['total_wt']/1000:,.1f} MT", delta_color="off")
        s8.metric("Total Cost Spend", f"₹{kpi['total_cost']:,.0f}", delta=f"₹{kpi['total_cost']/1e5:,.2f} L", delta_color="off")
        s9.metric("Total Util % · CPK", f"{kpi['util_pct']:.1f}%", delta=f"CPK ₹{kpi['cpk']:.2f}/kg", delta_color="off")

        if not df_sum_tbl.empty:
            render_centered_html_table(df_sum_tbl, height=min(380, 75 + 32 * len(df_sum_tbl)), show_grand_total=False, csv_filename=f"{panel_key}_Summary.csv")
            _sx_sig = (panel_key, pick_grp, dur_lbl, sel_underutil, sel_cat, len(df_sum_tbl), int(round(kpi['total_cost'])))
            if g_c2.button(f"📥 Prepare Summary + Raw Excel", key=f"{panel_key}_prep_sum_xl", width="stretch"):
                _sbuf = io.BytesIO()
                with pd.ExcelWriter(_sbuf, engine='xlsxwriter') as _sw:
                    _write_exact_logical_excel_sheet(_sw, df_sum_tbl, "1_Dynamic_Summary", f"{seg_title} — {pick_grp} Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    if show_cat_modes:
                        _cz, _ = build_dynamic_network_summary_table(sub_raw, sub_daily, "Zone × Vehicle Category", util_cutoff_pct=util_cut)
                        _cr, _ = build_dynamic_network_summary_table(sub_raw, sub_daily, "RO × Vehicle Category", util_cutoff_pct=util_cut)
                        if not _cz.empty:
                            _write_exact_logical_excel_sheet(_sw, _cz, "2_Zone_x_Category", f"Zone × Vehicle Category Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                        if not _cr.empty:
                            _write_exact_logical_excel_sheet(_sw, _cr, "3_RO_x_Category", f"RO × Vehicle Category Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    _raw_t_ex = _format_raw_trips_for_excel(sub_raw)
                    if not _raw_t_ex.empty:
                        _write_exact_logical_excel_sheet(_sw, _raw_t_ex, "Raw_Trip_Data", f"{seg_title} — Matched Raw Trip Data ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    _raw_d_ex = _format_raw_daily_for_excel(sub_daily)
                    if not _raw_d_ex.empty:
                        _write_exact_logical_excel_sheet(_sw, _raw_d_ex, "Raw_Daily_AllWork", f"{seg_title} — Matched Daily All-Work Raw Data ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                st.session_state[f"_{panel_key}_sum_xl"] = (_sx_sig, _sbuf.getvalue())
            if isinstance(st.session_state.get(f"_{panel_key}_sum_xl"), tuple) and st.session_state[f"_{panel_key}_sum_xl"][0] == _sx_sig:
                g_c3.download_button(
                    "⬇️ Download Summary Excel (.xlsx)",
                    data=st.session_state[f"_{panel_key}_sum_xl"][1],
                    file_name=f"Trackon_{panel_key}_{pick_grp.replace(' ', '_').replace('×', 'x')}_{get_ist_now():%d_%b_%Y}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key=f"{panel_key}_dl_sum_xl"
                )
        return df_sum_tbl

    if cpk_ovr.get("corrections") or cpk_ovr.get("divisor_30_vehicles") or sel_underutil != "ALL" or sel_cat != "ALL":
        st.caption(
            f"⚙️ Active Live Rules: **30-Day Vehicles:** `{', '.join(cpk_ovr.get('divisor_30_vehicles', [])) or 'None'}`  ·  "
            f"**Live Cost/Cap Overrides:** `{len(cpk_ovr.get('corrections', []))}`  ·  "
            f"**Util Cutoff:** `{int(util_cut)}%`  ·  **Period:** `{dur_lbl}`{filter_tag_str}"
        )

    # --- PERSISTENT 6-TAB BAR (Zero Tab-Reset on Filter Change!) ---
    _nu_tab_keys = ["tab_ov", "tab_nat", "tab_zon", "tab_rf", "tab_flg", "tab_avp"]
    _nu_tab_labels = {
        "tab_ov": "⚡ 1. Call-Answer & Category Summary",
        "tab_nat": f"🚛 2. National LH ({len(nat_raw):,})",
        "tab_zon": f"🛣️ 3. Zonal LH ({len(zon_raw):,})",
        "tab_rf": f"🔄 4. Regional, Feeder & OFD ({len(rf_daywise) + len(rf_trip_sum):,})",
        "tab_flg": f"🚩 5. Rate Disparity, Audit & Handoffs ({len(df_rdb) + len(df_rdr) + len(df_aud) + max(0, len(df_handoffs) - 1):,})",
        "tab_avp": "👔 6. AVP Excel 2013 Pack & Corrections"
    }
    if st.session_state.get("nu2_active_tab") not in _nu_tab_keys:
        st.session_state["nu2_active_tab"] = "tab_ov"
    active_nu_tab = st.radio(
        "Section:", _nu_tab_keys, format_func=lambda k: _nu_tab_labels[k],
        horizontal=True, key="nu2_active_tab", label_visibility="collapsed"
    )
    st.markdown("---")

    # =========================================================
    # TAB 1: INSTANT CALL-ANSWER ENGINE + FAILURES VS ACHIEVEMENTS + AI STRATEGY
    # =========================================================
    if active_nu_tab == 'tab_ov':
        nz_comb = df_rf[df_rf['Final_Type'].isin(['National LH', 'Zonal LH'])]
        _, _ov_kpi = build_dynamic_network_summary_table(df_rf, df_df, group_mode="Vehicle Category", util_cutoff_pct=util_cut)
        _ov_units = int(_ov_kpi['trips_days'])
        _ov_wt = float(_ov_kpi['total_wt'])
        _ov_cost = float(_ov_kpi['total_cost'])
        _ov_util = float(_ov_kpi['util_pct'])
        _ov_cpk = float(_ov_kpi['cpk'])

        tot_rt_under = nat_stats['both_under'] + zon_stats['both_under']
        tot_one_side = nat_stats['one_side_util'] + zon_stats['one_side_util']
        tot_stars = nat_stats['star_achievements'] + zon_stats['star_achievements']
        tot_ai_sav = float(pd.to_numeric(df_ideas['Est. Monthly Saving'], errors='coerce').fillna(0).sum()) if not df_ideas.empty else 0.0

        k1, k2, k3, k4, k5, k6 = st.columns(6)
        k1.metric("Trips / Active Days", f"{_ov_units:,}")
        k2.metric("Carried Weight", f"{_ov_wt/1000:,.1f} MT")
        k3.metric("Total Cost", f"₹{_ov_cost/1e7:.2f} Cr" if _ov_cost >= 1e7 else f"₹{_ov_cost/1e5:.2f} L")
        k4.metric("Weighted Util %", f"{_ov_util:.1f}%", delta="🏆 STAR" if _ov_util >= 80 else ("🔴 FAIL" if _ov_util < util_cut else "🟡 WATCH"), delta_color="off")
        k5.metric("Weighted CPK", f"₹{_ov_cpk:.2f}/kg")
        k6.metric("🤖 AI Saving Scope", f"₹{tot_ai_sav/1e5:.1f} L/mo", delta=f"{len(df_ideas)} ideas", delta_color="off")

        u1, u2, u3, u4 = st.columns(4)
        u1.metric("🔴 Round Trip Underutilized", f"{tot_rt_under:,}", delta=f"Nat: {nat_stats['both_under']} · Zon: {zon_stats['both_under']}", delta_color="off")
        u2.metric("🟠 One Side Underutilized", f"{tot_one_side:,}", delta=f"Nat: {nat_stats['one_side_util']} · Zon: {zon_stats['one_side_util']}", delta_color="off")
        u3.metric("🟢 Balanced (Both ≥60%)", f"{nat_stats['both_healthy'] + zon_stats['both_healthy']:,}", delta=f"Nat: {nat_stats['both_healthy']} · Zon: {zon_stats['both_healthy']}", delta_color="off")
        u4.metric("🏆 Star Routes (≥80%)", f"{tot_stars:,}", delta=f"Nat: {nat_stats['star_achievements']} · Zon: {zon_stats['star_achievements']}", delta_color="off")

        _ov_xl1, _ov_xl2 = st.columns([2.1, 2.9])
        _ov_sig = ("nu_ov_xl_v2", dur_lbl, sel_zone, sel_oro, sel_cat, sel_underutil, sel_ven, sel_cap, len(df_rf), len(df_df), len(df_ideas), util_cut)
        if _ov_xl1.button("📥 Prepare Full Network Utilization Excel (Live Formulas)", key="nu_ov_prep_xl_btn", type="primary", width="stretch"):
            with st.spinner("Building Styled Excel 2013 Workbook with Vehicle Type & Live Formulas..."):
                st.session_state["_nu_ov_xl_cache"] = (
                    _ov_sig,
                    build_avp_utilization_excel_bytes(
                        f"Network Utilization Report ({sel_oro if sel_oro != 'ALL' else 'Filtered Scope'}{filter_tag_str})",
                        dur_lbl, df_rf, df_df,
                        nat_updown, zon_updown, rf_daywise, rf_trip_updown,
                        df_ideas, df_rdb, df_rdr, df_aud,
                        nat_stats, zon_stats, util_cut, cpk_cut,
                        df_handoffs=df_handoffs
                    )
                )
        if isinstance(st.session_state.get("_nu_ov_xl_cache"), tuple) and st.session_state["_nu_ov_xl_cache"][0] == _ov_sig:
            _ov_xl2.download_button(
                "⬇️ Download Full Network Utilization Excel (.xlsx)",
                data=st.session_state["_nu_ov_xl_cache"][1],
                file_name=f"Trackon_Network_Utilization_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="nu_ov_dl_xl_btn"
            )

        # --- 📊 VEHICLE CATEGORY-WISE EXECUTIVE SUMMARY (Zone / RO / Vendor / Vehicle Type) ---
        _render_dynamic_summary_panel(df_rf, df_df, "Vehicle Category-wise Network Summary", "nu2_ov_cat", default_group="RO × Vehicle Category", show_cat_modes=True)
        st.markdown("---")

        # --- ⚡ INSTANT CALL-ANSWER BOX ("Koi Bhi Sawal — 2 Second Mein Jawab") ---
        with st.expander("⚡ Instant Call-Answer Engine (CEO / AVP / RO / Vendor Call par 2-Second Jawab)", expanded=True):
            qa1, qa2, qa3 = st.columns([1.0, 1.6, 1.4])
            qa_mode = qa1.selectbox("Lookup By:", ["Route Pair", "Origin RO", "Vendor", "Vehicle No"], key="nu3_qa_mode")
            if qa_mode == "Route Pair":
                qa_opts = ["-- Pick Route Pair --"] + sorted(df_rf['Route_Pair'].dropna().unique().tolist())
            elif qa_mode == "Origin RO":
                _qa_ros = pd.concat([df_rf['Origin_RO'], df_df['RO_Clean']], ignore_index=True) if not df_df.empty else df_rf['Origin_RO']
                qa_opts = ["-- Pick Origin RO --"] + sorted(_qa_ros.dropna().unique().tolist())
            elif qa_mode == "Vendor":
                _qa_vens = pd.concat([df_rf['VendorName'], df_df['VendorName']], ignore_index=True) if not df_df.empty else df_rf['VendorName']
                qa_opts = ["-- Pick Vendor --"] + sorted(_qa_vens.dropna().unique().tolist())
            else:
                qa_opts = ["-- Pick Vehicle No --"] + sorted(set(df_rf['Vehicle No'].dropna().tolist()) | (set(df_df['Vehicle No'].dropna().tolist()) if not df_df.empty else set()))

            qa_pick = qa2.selectbox(f"Select {qa_mode}:", qa_opts, key="nu3_qa_pick")
            qa_preset = qa3.selectbox(
                "Or Quick Executive Question:",
                [
                    "-- Select Quick Question --",
                    "🔴 Top 10 Failures (<60% Util)",
                    "🏆 Top 10 Star Achievements (≥80% Util)",
                    "⚖️ Worst Backhaul Imbalance Gaps",
                    "💸 Highest CPK Routes (>₹5/kg)",
                    "🏢 RO Ranking (Worst to Best)",
                    "🚚 Vendor Ranking (Worst to Best)"
                ],
                key="nu3_qa_preset"
            )

            if not qa_pick.startswith("--"):
                if qa_mode == "Route Pair":
                    q_sub = df_rf[df_rf['Route_Pair'].eq(qa_pick)]
                    q_sub_d = df_df[df_df['Vehicle No'].isin(set(q_sub['Vehicle No'].unique()))] if (not df_df.empty and not q_sub.empty) else pd.DataFrame()
                elif qa_mode == "Origin RO":
                    q_sub = df_rf[df_rf['Origin_RO'].eq(qa_pick)]
                    q_sub_d = df_df[df_df['RO_Clean'].eq(qa_pick)] if not df_df.empty else pd.DataFrame()
                elif qa_mode == "Vendor":
                    q_sub = df_rf[df_rf['VendorName'].eq(qa_pick)]
                    q_sub_d = df_df[df_df['VendorName'].eq(qa_pick)] if not df_df.empty else pd.DataFrame()
                else:
                    q_sub = df_rf[df_rf['Vehicle No'].eq(qa_pick)]
                    q_sub_d = df_df[df_df['Vehicle No'].eq(qa_pick)] if not df_df.empty else pd.DataFrame()

                _, _qk = build_dynamic_network_summary_table(q_sub, q_sub_d, group_mode="Vehicle Category", util_cutoff_pct=util_cut)
                q_trp = int(_qk['trips_days'])
                q_wt = float(_qk['total_wt'])
                q_cap = float(_qk['total_cap'])
                q_cost = float(_qk['total_cost'])
                q_u = float(_qk['util_pct'])
                q_cpk = float(_qk['cpk'])
                verdict = "🏆 STAR ACHIEVEMENT" if q_u >= 80 else ("🔴 FAILURE (<60%)" if q_u < util_cut else "🟡 WATCH (60-80%)")

                # Check matching AI idea for instant spoken action
                _ai_hit = df_ideas[df_ideas.astype(str).apply(lambda c: c.str.contains(qa_pick, case=False, regex=False, na=False)).any(axis=1)] if not df_ideas.empty else pd.DataFrame()
                _ai_line = f" | 💡 **Action:** {_ai_hit.iloc[0]['AI Recommendation']} (Saving: ₹{float(_ai_hit.iloc[0]['Est. Monthly Saving']):,.0f}/mo)" if not _ai_hit.empty else ""

                msg_txt = f"**{qa_mode}: `{qa_pick}`** → **{verdict}** · Trips: **{q_trp:,}** · Weight: **{q_wt/1000:,.1f} MT** · Util: **{q_u:.1f}%** · Cost: **₹{q_cost:,.0f}** · CPK: **₹{q_cpk:.2f}/kg**{_ai_line}"
                if q_u < util_cut: st.error(msg_txt)
                elif q_u >= 80: st.success(msg_txt)
                else: st.warning(msg_txt)

                if not q_sub.empty:
                    _, q_ud, _ = build_pair_updown_display_table(q_sub, util_cut)
                    if not q_ud.empty:
                        render_centered_html_table(_clean_ui_ud(q_ud), height=260, show_grand_total=False)

            elif not qa_preset.startswith("--"):
                comb_pairs = pd.concat([
                    nat_pair_sum.assign(Segment='National LH') if not nat_pair_sum.empty else pd.DataFrame(),
                    zon_pair_sum.assign(Segment='Zonal LH') if not zon_pair_sum.empty else pd.DataFrame()
                ], ignore_index=True)
                if qa_preset == "🔴 Top 10 Failures (<60% Util)" and not comb_pairs.empty:
                    show_q = comb_pairs[comb_pairs['_sort_u'] < util_cut].sort_values('_sort_u').head(10).drop(columns=['_sort_u', '_num_cpk', '_num_cost'], errors='ignore')
                    render_centered_html_table(show_q, height=300, show_grand_total=False)
                elif qa_preset == "🏆 Top 10 Star Achievements (≥80% Util)" and not comb_pairs.empty:
                    show_q = comb_pairs[comb_pairs['_sort_u'] >= 80.0].sort_values('_sort_u', ascending=False).head(10).drop(columns=['_sort_u', '_num_cpk', '_num_cost'], errors='ignore')
                    render_centered_html_table(show_q, height=300, show_grand_total=False)
                elif qa_preset == "⚖️ Worst Backhaul Imbalance Gaps":
                    bh_all = nat_stats.get('backhaul_alerts', []) + zon_stats.get('backhaul_alerts', [])
                    render_centered_html_table(pd.DataFrame(bh_all).sort_values('Empty Capacity (MT)', ascending=False).head(12) if bh_all else pd.DataFrame(), height=300, show_grand_total=False)
                elif qa_preset == "💸 Highest CPK Routes (>₹5/kg)" and not comb_pairs.empty:
                    show_q = comb_pairs[comb_pairs['_num_cpk'] > cpk_cut].sort_values('_num_cpk', ascending=False).head(12).drop(columns=['_sort_u', '_num_cpk', '_num_cost'], errors='ignore')
                    render_centered_html_table(show_q, height=300, show_grand_total=False)
                elif qa_preset == "🏢 RO Ranking (Worst to Best)" and not nz_comb.empty:
                    rg_q = nz_comb.groupby('Origin_RO').agg(Trips=('Trips','sum'), Wt=('Wt','sum'), Cap=('Cap', lambda s: float((s*nz_comb.loc[s.index,'Trips']).sum())), Cost=('Cost','sum')).reset_index()
                    rg_q['Util_N'] = np.where(rg_q['Cap']>0, rg_q['Wt']/rg_q['Cap']*100, 0)
                    rg_q['CPK_N'] = np.where(rg_q['Wt']>0, rg_q['Cost']/rg_q['Wt'], 0)
                    rg_q = rg_q.sort_values('Util_N')
                    render_centered_html_table(pd.DataFrame({
                        'Origin RO': rg_q['Origin_RO'], 'CPK': rg_q['CPK_N'].apply(lambda x: f"₹{x:.2f}"),
                        'Total Cost': rg_q['Cost'].apply(lambda x: f"₹{x:,.0f}"),
                        'Util %': rg_q['Util_N'].apply(lambda x: f"{x:.1f}%"),
                        'Wt (MT)': (rg_q['Wt']/1000).round(1), 'Trips': rg_q['Trips'].astype(int),
                        'Badge': np.where(rg_q['Util_N']<util_cut, '🔴 FAIL', np.where(rg_q['Util_N']>=80, '🏆 STAR', '🟡 WATCH'))
                    }), height=300, show_grand_total=False)
                elif qa_preset == "🚚 Vendor Ranking (Worst to Best)" and not nz_comb.empty:
                    vg_q = nz_comb.groupby('VendorName').agg(Trips=('Trips','sum'), Wt=('Wt','sum'), Cap=('Cap', lambda s: float((s*nz_comb.loc[s.index,'Trips']).sum())), Cost=('Cost','sum')).reset_index()
                    vg_q['Util_N'] = np.where(vg_q['Cap']>0, vg_q['Wt']/vg_q['Cap']*100, 0)
                    vg_q['CPK_N'] = np.where(vg_q['Wt']>0, vg_q['Cost']/vg_q['Wt'], 0)
                    vg_q = vg_q.sort_values('Util_N')
                    render_centered_html_table(pd.DataFrame({
                        'Vendor': vg_q['VendorName'], 'CPK': vg_q['CPK_N'].apply(lambda x: f"₹{x:.2f}"),
                        'Total Cost': vg_q['Cost'].apply(lambda x: f"₹{x:,.0f}"),
                        'Util %': vg_q['Util_N'].apply(lambda x: f"{x:.1f}%"),
                        'Wt (MT)': (vg_q['Wt']/1000).round(1), 'Trips': vg_q['Trips'].astype(int),
                        'Badge': np.where(vg_q['Util_N']<util_cut, '🔴 FAIL', np.where(vg_q['Util_N']>=80, '🏆 STAR', '🟡 WATCH'))
                    }), height=300, show_grand_total=False)

        # --- 🔴 FAILURES VS 🏆 ACHIEVEMENTS SPOTLIGHT ---
        st.markdown(f"### 🎯 Failures vs Achievements Spotlight (Cutoff: `<{int(util_cut)}%` Fail · `≥80%` Star Achievement)")
        hc1, hc2, hc3, hc4 = st.columns(4)
        hc1.error(f"**🔴 Round-Trip Failures (Both <{int(util_cut)}%)**\n\n# {tot_rt_under}\nNational: **{nat_stats['both_under']}** · Zonal: **{zon_stats['both_under']}**")
        hc2.warning(f"**🟠 One-Side Backhaul Gaps**\n\n# {tot_one_side}\nNational: **{nat_stats['one_side_util']}** · Zonal: **{zon_stats['one_side_util']}**")
        hc3.success(f"**🏆 Star Achievements (≥80% Util)**\n\n# {tot_stars}\nNational: **{nat_stats['star_achievements']}** · Zonal: **{zon_stats['star_achievements']}**")
        hc4.info(f"**🔄 Reg/Feeder Day-wise (<{int(util_cut)}% / ≥80%)**\n\n# {int((rf_daywise['_num_util'] < util_cut).sum()) if not rf_daywise.empty else 0} 🔴 / {int((rf_daywise['_num_util'] >= 80).sum()) if not rf_daywise.empty else 0} 🏆\nOut of **{len(rf_daywise)}** Vehicles")

        f_col, a_col = st.columns(2)
        all_fails = nat_stats.get('failure_cards', []) + zon_stats.get('failure_cards', [])
        all_stars = nat_stats.get('achievement_cards', []) + zon_stats.get('achievement_cards', [])
        with f_col:
            st.markdown("#### 🔴 Top Failures (Action Needed)")
            if all_fails:
                df_fc = pd.DataFrame(all_fails).sort_values('Util %').head(8).copy()
                df_fc['Util %'] = df_fc['Util %'].apply(lambda x: f"{x:.1f}%")
                df_fc['CPK'] = df_fc['CPK'].apply(lambda x: f"₹{x:.2f}")
                df_fc['Total Cost'] = df_fc['Total Cost'].apply(lambda x: f"₹{x:,.0f}")
                render_centered_html_table(df_fc, height=290, show_grand_total=False)
            else:
                st.success("Zero both-side underutilized routes!")
        with a_col:
            st.markdown("#### 🏆 Top Achievements (Star Performers ≥80%)")
            if all_stars:
                df_ac = pd.DataFrame(all_stars).sort_values('Util %', ascending=False).head(8).copy()
                df_ac['Util %'] = df_ac['Util %'].apply(lambda x: f"{x:.1f}%")
                df_ac['CPK'] = df_ac['CPK'].apply(lambda x: f"₹{x:.2f}")
                df_ac['Total Cost'] = df_ac['Total Cost'].apply(lambda x: f"₹{x:,.0f}")
                render_centered_html_table(df_ac, height=290, show_grand_total=False)
            else:
                st.info("No ≥80% star pairs in active filter.")

        # Interactive Quadrant Chart (Utilization vs CPK)
        if PLOTLY_AVAILABLE and (not nat_pair_sum.empty or not zon_pair_sum.empty):
            comb_p = pd.concat([
                nat_pair_sum.assign(Segment='National LH') if not nat_pair_sum.empty else pd.DataFrame(),
                zon_pair_sum.assign(Segment='Zonal LH') if not zon_pair_sum.empty else pd.DataFrame()
            ], ignore_index=True)
            if not comb_p.empty:
                comb_p['Health'] = np.where(comb_p['_sort_u'] < util_cut, '🔴 Failure (<60%)', np.where(comb_p['_sort_u'] >= 80, '🏆 Star (≥80%)', '🟡 Watch (60-80%)'))
                fig_q = px.scatter(
                    comb_p, x='_sort_u', y='_num_cpk', size='_num_cost', color='Health',
                    hover_name='Route Pair', hover_data=['Segment', 'Capacity', 'Trips', 'Origin RO(s)'],
                    color_discrete_map={'🔴 Failure (<60%)': '#DC2626', '🟡 Watch (60-80%)': '#D97706', '🏆 Star (≥80%)': '#059669'},
                    labels={'_sort_u': 'Utilization %', '_num_cpk': 'CPK (₹/kg)'},
                    title='Performance Quadrant: Utilization % vs CPK (Bubble Size = Total Cost)'
                )
                fig_q.add_vline(x=util_cut, line_dash="dash", line_color="#DC2626")
                fig_q.add_hline(y=cpk_cut, line_dash="dash", line_color="#D97706")
                fig_q.update_layout(plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", font_color=selected_theme["text"], height=350, margin=dict(t=40, b=20, l=20, r=20))
                st.plotly_chart(fig_q, width="stretch")

        # AI Fleet Optimization Advisor
        st.markdown("### 🤖 Dynamic AI Fleet Optimization & Downsizing Advisor")
        if df_ideas.empty:
            st.success("🎉 Zero optimization alerts for the active filter scope!")
        else:
            ai_f1, ai_f2 = st.columns([1.4, 2.6])
            idea_cats = ["ALL IDEAS"] + sorted(df_ideas['Category'].unique().tolist())
            pick_ic = ai_f1.selectbox("Filter AI Idea Type:", idea_cats, key="nu2_ai_cat_sel")
            show_ideas = (df_ideas if pick_ic == "ALL IDEAS" else df_ideas[df_ideas['Category'].eq(pick_ic)]).copy().reset_index(drop=True)
            show_ideas['Est. Monthly Saving'] = show_ideas['Est. Monthly Saving'].apply(lambda x: f"₹{float(x):,.0f}")
            ai_f2.caption(f"Showing **{len(show_ideas)}** actionable recommendations (sorted by Priority & highest monthly ₹ saving).")
            render_centered_html_table(show_ideas, height=380, show_grand_total=False, csv_filename="AI_Fleet_Optimization_Ideas.csv")

            _aix1, _aix2 = st.columns([2.1, 2.9])
            _ai_src_xl = df_ideas if pick_ic == "ALL IDEAS" else df_ideas[df_ideas['Category'].eq(pick_ic)].reset_index(drop=True)
            _aix_sig = ("ai_opt_xl_v1", dur_lbl, pick_ic, len(_ai_src_xl), sel_oro, util_cut)
            if _aix1.button("📥 Prepare Stylish AI Optimization Excel (.xlsx)", key="nu2_ai_prep_xl", type="primary", width="stretch"):
                with st.spinner("Building Stylish AI Fleet Optimization Excel (Ideas + Live Savings Summary)..."):
                    st.session_state["_nu2_ai_xl_cache"] = (
                        _aix_sig,
                        build_ai_optimization_excel_bytes(
                            _ai_src_xl,
                            f"AI Fleet Optimization Advisor ({sel_oro if sel_oro != 'ALL' else 'All ROs'} · {pick_ic})",
                            dur_lbl, cpk_cut
                        )
                    )
            if isinstance(st.session_state.get("_nu2_ai_xl_cache"), tuple) and st.session_state["_nu2_ai_xl_cache"][0] == _aix_sig:
                _aix2.download_button(
                    "⬇️ Download Stylish AI Optimization Excel (.xlsx)",
                    data=st.session_state["_nu2_ai_xl_cache"][1],
                    file_name=f"Trackon_AI_Fleet_Optimization_{get_ist_now():%d_%b_%Y}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key="nu2_ai_dl_xl"
                )

    # Helper for National & Zonal Tabs
    def _render_lh_pair_tab(seg_name, seg_raw, seg_pair_sum, seg_updown, seg_stats, t_key):
        if seg_raw.empty:
            st.info(f"No {seg_name} trips match the active filters.")
            return
        c1, c2, c3, c4, c5, c6 = st.columns(6)
        tw, tc, tcap = float(seg_raw['Wt'].sum()), float(seg_raw['Cost'].sum()), float((seg_raw['Cap'] * seg_raw['Trips']).sum())
        c1.metric("Trips", f"{int(seg_raw['Trips'].sum()):,}")
        c2.metric("Weighted Util %", f"{(tw/tcap*100 if tcap else 0):.1f}%")
        c3.metric("Weighted CPK", f"₹{(tc/tw if tw else 0):.2f}")
        c4.metric("🔴 Round Trip Underutil", f"{seg_stats['both_under']}")
        c5.metric("🟠 One Side Underutil", f"{seg_stats['one_side_util']}")
        c6.metric("🏆 Stars ≥80%", f"{seg_stats['star_achievements']}")

        _seg_sum_df = _render_dynamic_summary_panel(seg_raw, None, f"{seg_name}", f"{t_key}_sum", default_group="RO", show_cat_modes=False)
        st.markdown("---")
        st.markdown(f"### 🔄 {seg_name} — Capacity-wise UP / DOWN Breakdown (Sorted: Pair → Capacity → UP/DOWN)")
        render_centered_html_table(_clean_ui_ud(seg_updown), height=480, show_grand_total=False, csv_filename=f"{seg_name.replace(' ', '_')}_Pair_UP_DOWN.csv")

        _lx1, _lx2 = st.columns([1.9, 3.1])
        _lx_sig = (t_key, dur_lbl, sel_zone, sel_oro, sel_cat, sel_underutil, sel_ven, sel_cap, len(seg_updown), len(seg_raw), util_cut)
        if _lx1.button(f"📥 Prepare {seg_name} Styled Excel (Summary + Raw)", key=f"{t_key}_prep_xl", type="primary", width="stretch"):
            with st.spinner(f"Building {seg_name} Styled Excel..."):
                _lbuf = io.BytesIO()
                with pd.ExcelWriter(_lbuf, engine='xlsxwriter') as _lw:
                    if isinstance(_seg_sum_df, pd.DataFrame) and not _seg_sum_df.empty:
                        _write_exact_logical_excel_sheet(_lw, _seg_sum_df, "0_Segment_Summary", f"{seg_name} — Executive Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    _write_exact_logical_excel_sheet(_lw, _clean_ui_ud(seg_updown), f"{seg_name[:20]}_UP_DOWN", f"{seg_name} — Logical UP / DOWN Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    _write_exact_logical_excel_sheet(_lw, seg_pair_sum.drop(columns=['_sort_u', '_num_cpk', '_num_cost'], errors='ignore'), "Pair_Summary", f"{seg_name} — Pair Summary ({dur_lbl})", util_cut, cpk_cut)
                    _sr = seg_raw.copy()
                    if 'Route_Pair' not in _sr.columns:
                        _od_sr = _sr.get('Final_Route', pd.Series('', index=_sr.index)).apply(extract_orig_dest)
                        _sr['Route_Pair'] = [f"{min(o, d)}-{max(o, d)}" for o, d in _od_sr]
                    _sr['_cpk_r'] = np.where(pd.to_numeric(_sr.get('Wt', 0), errors='coerce').fillna(0) > 0, pd.to_numeric(_sr.get('Cost', 0), errors='coerce').fillna(0) / pd.to_numeric(_sr.get('Wt', 0), errors='coerce').fillna(0), 0.0).round(2)
                    _sr['_util_r'] = np.where(pd.to_numeric(_sr.get('Cap', 0), errors='coerce').fillna(0) > 0, pd.to_numeric(_sr.get('Wt', 0), errors='coerce').fillna(0) / pd.to_numeric(_sr.get('Cap', 0), errors='coerce').fillna(0), 0.0)
                    _r_c = ['Route_Pair', 'Final_Route', '_cpk_r', 'Cost', '_util_r', 'Cap', 'VehType', 'Wt', 'Date', 'Vehicle No', 'Origin_RO', 'Dest_RO', 'VendorName', 'ContractType', 'RefNumber']
                    _r_df = _sr[[c for c in _r_c if c in _sr.columns]].rename(columns={'Route_Pair': 'Route Pair', 'Final_Route': 'Route', '_cpk_r': 'CPK (₹/kg)', 'Cost': 'Trip Cost', '_util_r': 'Util %', 'Cap': 'Capacity (kg)', 'Wt': 'Weight (kg)', 'VehType': 'Vehicle Type', 'Origin_RO': 'Origin RO', 'Dest_RO': 'Dest RO'})
                    _write_exact_logical_excel_sheet(_lw, _r_df, "Raw_Trips", f"{seg_name} — Raw Trips ({dur_lbl})", util_cut, cpk_cut)
                st.session_state[f"_{t_key}_xl_cache"] = (_lx_sig, _lbuf.getvalue())
        if isinstance(st.session_state.get(f"_{t_key}_xl_cache"), tuple) and st.session_state[f"_{t_key}_xl_cache"][0] == _lx_sig:
            _lx2.download_button(
                f"⬇️ Download {seg_name} Excel (.xlsx)",
                data=st.session_state[f"_{t_key}_xl_cache"][1],
                file_name=f"Trackon_{seg_name.replace(' ', '_')}_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key=f"{t_key}_dl_xl"
            )

        with st.expander(f"📋 Compact Pair Summary ({len(seg_pair_sum)} Pair+Capacity Combos)", expanded=False):
            render_centered_html_table(seg_pair_sum.drop(columns=['_sort_u', '_num_cpk', '_num_cost'], errors='ignore'), height=340, show_grand_total=False)

        st.markdown(f"### 🔍 1-Click Raw Trip Drill-Down ({seg_name})")
        dr1, dr2 = st.columns([1.6, 1.4])
        pick_p = dr1.selectbox("Select Route Pair to Inspect Raw Trips:", ["-- Select Pair --"] + sorted(seg_raw['Route_Pair'].unique().tolist()), key=f"{t_key}_drill_pair")
        if pick_p != "-- Select Pair --":
            sub_p = seg_raw[seg_raw['Route_Pair'].eq(pick_p)].copy()
            pick_r = dr2.selectbox("Filter Specific UP/DOWN Route:", ["ALL ROUTES IN PAIR"] + sorted(sub_p['Final_Route'].unique().tolist()), key=f"{t_key}_drill_rt")
            if pick_r != "ALL ROUTES IN PAIR": sub_p = sub_p[sub_p['Final_Route'].eq(pick_r)]
            sub_p['Util %'] = np.where(sub_p['Cap'] > 0, (sub_p['Wt'] / sub_p['Cap'] * 100.0).round(1).astype(str) + '%', '0.0%')
            sub_p['CPK'] = np.where(sub_p['Wt'] > 0, (sub_p['Cost'] / sub_p['Wt']).apply(lambda x: f"₹{x:.2f}"), '₹0.00')
            clean_cols = ['Route_Pair', 'Final_Route', 'CPK', 'Cost', 'Util %', 'Cap', 'VehType', 'Wt', 'Date', 'Vehicle No', 'Origin_RO', 'Dest_RO', 'VendorName', 'ContractType', 'VehicleUsageType', 'RefNumber']
            raw_disp = sub_p[[c for c in clean_cols if c in sub_p.columns]].rename(columns={'Route_Pair': 'Route Pair', 'Origin_RO': 'Origin RO', 'Dest_RO': 'Dest RO', 'Final_Route': 'Route', 'Cap': 'Capacity', 'VehType': 'Vehicle Type', 'Wt': 'Weight', 'Cost': 'Trip Cost'})
            if 'Trip Cost' in raw_disp.columns: raw_disp['Trip Cost'] = raw_disp['Trip Cost'].apply(lambda x: f"₹{float(x):,.0f}")
            render_centered_html_table(raw_disp.reset_index(drop=True), height=380, show_grand_total=False, csv_filename=f"Raw_{pick_p}.csv")

    if active_nu_tab == 'tab_nat':
        _render_lh_pair_tab("National LH", nat_raw, nat_pair_sum, nat_updown, nat_stats, "nat2")

    if active_nu_tab == 'tab_zon':
        _render_lh_pair_tab("Zonal LH", zon_raw, zon_pair_sum, zon_updown, zon_stats, "zon2")

    # =========================================================
    # TAB 4: REGIONAL & FEEDER (DAY-WISE HYBRID + TRIP-WISE + 1-CLICK RAW)
    # =========================================================
    if active_nu_tab == 'tab_rf':
        _rf_all_raw = df_rf[df_rf['Final_Type'].isin(_DAYWISE_CATS)].copy()
        _rf_all_dly = df_df[
            df_df['Primary_Type'].isin(_DAYWISE_CATS) &
            df_df['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY'])
        ].copy() if not df_df.empty else pd.DataFrame()
        _rf_sum_df = _render_dynamic_summary_panel(_rf_all_raw, _rf_all_dly, "Regional, Feeder & OFD/PickUp (Hybrid Day-wise + Trip-wise)", "nu2_rf_sum", default_group="RO × Vehicle Category", show_cat_modes=True)
        if isinstance(df_handoffs, pd.DataFrame) and not df_handoffs.empty:
            _h_vehs = max(0, len(df_handoffs) - 1)
            _h_wt = int(df_handoffs.iloc[-1]['Missing Wt (kg)'])
            _h_cost = df_handoffs.iloc[-1]['Est. Cost Impact (₹)']
            _h_msg = (
                f"⚠️ **Data Handoff Alert:** **{_h_vehs} vehicle(s)** had blank/missing ERP ContractType, Capacity, or Rate "
                f"(**{_h_wt:,} kg** | Est. Cost Impact: **{_h_cost}**). "
                + ("Auto-Backfill is **ON** — these days are included above; verify ERP master." if auto_bf_blank else "Auto-Backfill is **OFF** — excluded from main KPIs and exported in separate `Handoffs_Missing_Contract` Excel sheet.")
            )
            st.warning(_h_msg)
            with st.expander(f"📋 View Missing / Blank ERP Contract Handoffs ({_h_vehs} Vehicles · {_h_wt:,} kg)", expanded=False):
                render_centered_html_table(df_handoffs, height=min(320, 75 + 32 * len(df_handoffs)), show_grand_total=False, csv_filename="Handoffs_Missing_Contract.csv")
        st.markdown("---")
        st.markdown("### 🔄 A. Fixed Per Month & Fixed Per Day Vehicles (Day-wise Calculation)")
        st.caption("All-Work Weight = `MCD + OFD + PickUp + Co-Loader` against `Active Days × Vehicle Capacity` · Monthly cost prorated `/26` days (or `/30` days for override vehicles).")
        if rf_daywise.empty:
            st.info("No Day-wise Regional/Feeder vehicles in active scope.")
        else:
            rf1, rf2, rf3, rf4, rf5, rf6 = st.columns(6)
            rf1.metric("Vehicles", f"{len(rf_daywise):,}")
            rf2.metric("🔴 Fails (<60%)", f"{int((rf_daywise['_num_util'] < util_cut).sum()):,}")
            rf3.metric("🏆 Stars (≥80%)", f"{int((rf_daywise['_num_util'] >= 80).sum()):,}")
            rf4.metric("All-Work Wt", f"{rf_daywise['_num_wt'].sum()/1000:,.1f} MT")
            rf5.metric("Total Cost", f"₹{rf_daywise['_num_cost'].sum()/1e5:,.1f} L")
            rf6.metric("Weighted CPK", f"₹{(rf_daywise['_num_cost'].sum()/rf_daywise['_num_wt'].sum() if rf_daywise['_num_wt'].sum()>0 else 0):.2f}/kg")

            rf_disp_clean = rf_daywise.drop(columns=['_num_util', '_num_mcd_util', '_num_cost', '_num_rate', '_num_wt', '_num_cpk'], errors='ignore')
            render_centered_html_table(rf_disp_clean, height=440, show_grand_total=False, csv_filename="Regional_Feeder_Daywise.csv")

            st.markdown("#### 🔍 1-Click Vehicle Raw Drill-Down (Daily All-Work + Individual MCD Trips)")
            pick_v = st.selectbox("Select Vehicle No:", ["-- Select Vehicle --"] + rf_daywise['Vehicle No'].tolist(), key="nu2_rf_drill_veh")
            if pick_v != "-- Select Vehicle --":
                vd1, vd2 = st.tabs([f"📅 Daily Breakdown ({pick_v})", f"🚚 Individual MCD Trips ({pick_v})"])
                with vd1:
                    sub_vd = df_df[df_df['Vehicle No'].eq(pick_v)].copy() if not df_df.empty else pd.DataFrame()
                    if not sub_vd.empty:
                        sub_vd['Util %'] = np.where(sub_vd['Cap'] > 0, (sub_vd['TotalWt'] / sub_vd['Cap'] * 100.0).round(1).astype(str) + '%', '0.0%')
                        dcols = ['Date', 'TotalCost', 'Util %', 'Cap', 'VehType', 'TotalWt', 'MCDWt', 'OFDWt', 'PickupWt', 'ColoaderWt', 'ContractType', 'Divisor_Days', 'RO_Clean', 'VendorBranch']
                        vd_disp = sub_vd[[c for c in dcols if c in sub_vd.columns]].rename(columns={'VehType': 'Vehicle Type', 'RO_Clean': 'RO', 'VendorBranch': 'Branch', 'Divisor_Days': 'Divisor', 'TotalCost': 'Day Cost'})
                        vd_disp['Day Cost'] = vd_disp['Day Cost'].apply(lambda x: f"₹{float(x):,.0f}")
                        render_centered_html_table(vd_disp.reset_index(drop=True), height=340, show_grand_total=False)
                with vd2:
                    sub_vt = df_rf[df_rf['Vehicle No'].eq(pick_v)].copy()
                    if not sub_vt.empty:
                        sub_vt['Util %'] = np.where(sub_vt['Cap'] > 0, (sub_vt['Wt'] / sub_vt['Cap'] * 100.0).round(1).astype(str) + '%', '0.0%')
                        sub_vt['CPK'] = np.where(sub_vt['Wt'] > 0, (sub_vt['Cost'] / sub_vt['Wt']).apply(lambda x: f"₹{x:.2f}"), '₹0.00')
                        tcols = ['Route_Pair', 'Final_Route', 'CPK', 'Cost', 'Util %', 'Cap', 'VehType', 'Wt', 'Date', 'Final_Type', 'Origin_RO', 'VehicleUsageType', 'RefNumber']
                        vt_disp = sub_vt[[c for c in tcols if c in sub_vt.columns]].rename(columns={'Route_Pair': 'Route Pair', 'VehType': 'Vehicle Type', 'Final_Type': 'Type', 'Origin_RO': 'Origin RO', 'Final_Route': 'Route', 'Cost': 'Alloc. Cost'})
                        vt_disp['Alloc. Cost'] = vt_disp['Alloc. Cost'].apply(lambda x: f"₹{float(x):,.0f}")
                        render_centered_html_table(vt_disp.reset_index(drop=True), height=340, show_grand_total=False)

        st.markdown("---")
        st.markdown("### 🛣️ B. Fixed Per Trip Regional & Feeder Vehicles (Trip-wise Route Pair UP / DOWN)")
        if rf_trip_updown.empty:
            st.info("No Fixed Per Trip Regional/Feeder records in active scope.")
        else:
            render_centered_html_table(_clean_ui_ud(rf_trip_updown), height=400, show_grand_total=False, csv_filename="Regional_Feeder_Tripwise.csv")

        _rfx1, _rfx2 = st.columns([2.0, 3.0])
        _rfx_sig = ("rf_xl_v3", dur_lbl, sel_zone, sel_oro, sel_cat, sel_underutil, sel_ven, sel_cap, len(rf_daywise), len(rf_trip_updown), len(df_handoffs), auto_bf_blank, util_cut)
        if _rfx1.button("📥 Prepare Regional & Feeder Styled Excel", key="nu_rf_prep_xl", type="primary", width="stretch"):
            with st.spinner("Building Regional & Feeder Styled Excel..."):
                _rfbuf = io.BytesIO()
                with pd.ExcelWriter(_rfbuf, engine='xlsxwriter') as _rfw:
                    if isinstance(_rf_sum_df, pd.DataFrame) and not _rf_sum_df.empty:
                        _write_exact_logical_excel_sheet(_rfw, _rf_sum_df, "0_RegFeed_Summary", f"Regional & Feeder Executive Summary ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    if not rf_daywise.empty:
                        _write_exact_logical_excel_sheet(_rfw, rf_daywise.drop(columns=['_num_util', '_num_mcd_util', '_num_cost', '_num_rate', '_num_wt', '_num_cpk'], errors='ignore'), "Daywise_Fixed_Month_Day", f"Regional & Feeder Day-wise ({dur_lbl})", util_cut, cpk_cut)
                    if not rf_trip_updown.empty:
                        _write_exact_logical_excel_sheet(_rfw, _clean_ui_ud(rf_trip_updown), "Tripwise_UP_DOWN", f"Regional & Feeder Trip-wise UP/DOWN ({dur_lbl})", util_cut, cpk_cut)
                    _rf_d_raw_ex = _format_raw_daily_for_excel(_rf_all_dly)
                    if not _rf_d_raw_ex.empty:
                        _write_exact_logical_excel_sheet(_rfw, _rf_d_raw_ex, "Raw_Daily_AllWork", f"Regional & Feeder — Daily All-Work Raw ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    if isinstance(df_handoffs, pd.DataFrame) and not df_handoffs.empty:
                        _write_exact_logical_excel_sheet(_rfw, df_handoffs, "Handoffs_Missing_Contract", f"Data Handoffs — Missing / Blank ERP Contracts ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    _rf_t_raw_ex = _format_raw_trips_for_excel(_rf_all_raw)
                    if not _rf_t_raw_ex.empty:
                        _write_exact_logical_excel_sheet(_rfw, _rf_t_raw_ex, "Raw_MCD_Trips", f"Regional & Feeder — MCD Trip Raw ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                st.session_state["_nu_rf_xl_cache"] = (_rfx_sig, _rfbuf.getvalue())
        if isinstance(st.session_state.get("_nu_rf_xl_cache"), tuple) and st.session_state["_nu_rf_xl_cache"][0] == _rfx_sig:
            _rfx2.download_button(
                "⬇️ Download Regional & Feeder Excel (.xlsx)",
                data=st.session_state["_nu_rf_xl_cache"][1],
                file_name=f"Trackon_Regional_Feeder_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="nu_rf_dl_xl"
            )

    # =========================================================
    # TAB 5: RATE DISPARITY & DATA QUALITY AUDIT FLAGS
    # =========================================================
    if active_nu_tab == 'tab_flg':
        st.markdown("### 💸 1. Same-Branch Rate Disparity (Feeder & Regional — e.g. ₹40k vs ₹45k Benchmark)")
        if df_rdb.empty:
            st.success("✅ No same-branch rate disparities detected for active scope.")
        else:
            rdb_u = df_rdb.copy()
            for c_m in ['Min Rate', 'Max Rate', 'Est. Monthly Saving']:
                if c_m in rdb_u.columns: rdb_u[c_m] = rdb_u[c_m].apply(lambda x: f"₹{float(x):,.0f}")
            render_centered_html_table(rdb_u, height=360, show_grand_total=False, csv_filename="Branch_Rate_Disparity_Flags.csv")

        st.markdown("### 💸 2. Same-Route + Capacity Trip Rate Disparity (National & Zonal)")
        if df_rdr.empty:
            st.success("✅ No same-route trip rate disparities detected.")
        else:
            rdr_u = df_rdr.copy()
            for c_m in ['Min Rate', 'Max Rate', 'Diff / Trip', 'Est. Monthly Saving']:
                if c_m in rdr_u.columns: rdr_u[c_m] = rdr_u[c_m].apply(lambda x: f"₹{float(x):,.0f}")
            render_centered_html_table(rdr_u, height=300, show_grand_total=False, csv_filename="Route_Rate_Disparity_Flags.csv")

        st.markdown("### ⚠️ 3. Data Quality Audit (₹0 Cost · Non-Standard Capacity · >150% Overload)")
        if df_aud.empty:
            st.success("✅ Clean dataset — zero ₹0 cost or weird capacity anomalies!")
        else:
            render_centered_html_table(df_aud, height=300, show_grand_total=False, csv_filename="Data_Quality_Audit.csv")

        st.markdown("### 📋 4. Data Handoffs — Missing / Blank ERP Contract Vehicles")
        if df_handoffs.empty:
            st.success("✅ Zero vehicles with blank/missing ERP ContractType, Capacity, or Rate!")
        else:
            render_centered_html_table(df_handoffs, height=min(340, 75 + 32 * len(df_handoffs)), show_grand_total=False, csv_filename="Handoffs_Missing_Contract.csv")

        if not (df_rdb.empty and df_rdr.empty and df_aud.empty and df_handoffs.empty):
            _flx1, _flx2 = st.columns([2.0, 3.0])
            _flx_sig = ("flg_xl_v2", dur_lbl, len(df_rdb), len(df_rdr), len(df_aud), len(df_handoffs), auto_bf_blank)
            if _flx1.button("📥 Prepare Rate Disparity, Audit & Handoffs Excel", key="nu_flg_prep_xl", type="primary", width="stretch"):
                with st.spinner("Building Rate Disparity, Audit & Handoffs Excel..."):
                    _fbuf = io.BytesIO()
                    with pd.ExcelWriter(_fbuf, engine='xlsxwriter') as _fw:
                        if not df_rdb.empty: _write_exact_logical_excel_sheet(_fw, df_rdb, "Branch_Rate_Disparity", f"Same-Branch Rate Disparity ({dur_lbl})", util_cut, cpk_cut)
                        if not df_rdr.empty: _write_exact_logical_excel_sheet(_fw, df_rdr, "Route_Rate_Disparity", f"Same-Route Rate Disparity ({dur_lbl})", util_cut, cpk_cut)
                        if not df_aud.empty: _write_exact_logical_excel_sheet(_fw, df_aud, "Data_Quality_Audit", f"Data Quality Audit ({dur_lbl})", util_cut, cpk_cut)
                        if not df_handoffs.empty: _write_exact_logical_excel_sheet(_fw, df_handoffs, "Handoffs_Missing_Contract", f"Data Handoffs — Missing / Blank ERP Contracts ({dur_lbl})", util_cut, cpk_cut)
                        _fl_t_ex = _format_raw_trips_for_excel(df_rf)
                        if not _fl_t_ex.empty: _write_exact_logical_excel_sheet(_fw, _fl_t_ex, "Raw_Trip_Data", f"Filtered Scope Raw Trip Data ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                        _fl_d_ex = _format_raw_daily_for_excel(df_df)
                        if not _fl_d_ex.empty: _write_exact_logical_excel_sheet(_fw, _fl_d_ex, "Raw_Daily_AllWork", f"Filtered Scope Daily Raw Data ({dur_lbl}{filter_tag_str})", util_cut, cpk_cut)
                    st.session_state["_nu_flg_xl_cache"] = (_flx_sig, _fbuf.getvalue())
            if isinstance(st.session_state.get("_nu_flg_xl_cache"), tuple) and st.session_state["_nu_flg_xl_cache"][0] == _flx_sig:
                _flx2.download_button(
                    "⬇️ Download Rate Disparity & Audit Excel (.xlsx)",
                    data=st.session_state["_nu_flg_xl_cache"][1],
                    file_name=f"Trackon_Rate_Audit_{get_ist_now():%d_%b_%Y}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                    key="nu_flg_dl_xl"
                )

    # =========================================================
    # TAB 6: AVP / RO EXCEL 2013 LIVE-FORMULA REPORT PACK + LIVE OVERRIDES
    # =========================================================
    if active_nu_tab == 'tab_avp':
        st.markdown("### 👔 1-Click AVP / RO Dynamic Excel 2013 Report Builder")
        st.caption("100% Excel 2013 friendly: Live `SUM / SUMIF / IFERROR` formulas + Native Charts + Red/Amber/Green Conditional Formatting. Edit any Cost/Capacity cell in Excel 2013 and every KPI updates live!")

        all_avp_ros = sorted({
            str(x).strip() for x in pd.concat([
                df_raw_all.get('Origin_RO', pd.Series(dtype=str)),
                df_raw_all.get('RO_Clean', pd.Series(dtype=str)),
                df_daily_all.get('RO_Clean', pd.Series(dtype=str)) if not df_daily_all.empty else pd.Series(dtype=str)
            ]).dropna().tolist()
            if str(x).strip() and str(x).strip().upper() not in ('NAN', 'NONE', 'UNKNOWN')
        })
        av1, av2, av3 = st.columns([1.05, 1.75, 1.2])
        avp_ro = av1.selectbox("Select RO for AVP Report:", ["ALL ROs (Pan-India)"] + all_avp_ros, key="nu2_avp_ro")
        avp_cats = av2.multiselect(
            "Select Vehicle Categories to Include:",
            ["National LH", "Zonal LH", "Regional LH", "Feeder", "CO-LOADER", "OFD", "PickUp"],
            default=["National LH", "Zonal LH", "Regional LH", "Feeder", "OFD", "PickUp"],
            key="nu2_avp_cats"
        )
        avp_underutil = av3.selectbox("Filter Underutil Status:", underutil_opts, index=underutil_opts.index(sel_underutil) if sel_underutil in underutil_opts else 0, key="nu2_avp_underutil")

        avp_raw = df_raw_all[parsed_r_dates.dt.date.between(start_d, end_d)].copy()
        avp_daily = df_daily_all.copy()
        if not avp_daily.empty:
            _ad = pd.to_datetime(avp_daily['Date'], dayfirst=True, errors='coerce')
            avp_daily = avp_daily[_ad.dt.date.between(start_d, end_d)].copy()

        if avp_ro != "ALL ROs (Pan-India)":
            avp_raw = avp_raw[avp_raw['Origin_RO'].eq(avp_ro) | avp_raw['Dest_RO'].eq(avp_ro) | avp_raw['RO_Clean'].eq(avp_ro)]
            if not avp_daily.empty: avp_daily = avp_daily[avp_daily['RO_Clean'].eq(avp_ro)]
        if avp_cats:
            avp_raw = avp_raw[avp_raw['Final_Type'].isin(avp_cats)]
            if not avp_daily.empty: avp_daily = avp_daily[avp_daily['Primary_Type'].isin(avp_cats)]

        avp_scope_title = f"AVP Fleet Utilization Report · {avp_ro} ({', '.join(avp_cats) if avp_cats else 'All'}{f' · {avp_underutil}' if avp_underutil != 'ALL' else ''})"
        _avp_nat_raw = avp_raw[avp_raw['Final_Type'].eq('National LH')].copy()
        _avp_zon_raw = avp_raw[avp_raw['Final_Type'].eq('Zonal LH')].copy()
        _avp_rft_raw = avp_raw[avp_raw['Final_Type'].isin(['Regional LH', 'Feeder']) & avp_raw['ContractType'].str.upper().eq('FIXED PER TRIP')].copy()
        avp_nat_s, avp_nat_u, avp_nat_st = build_pair_updown_display_table(_avp_nat_raw, util_cut)
        avp_zon_s, avp_zon_u, avp_zon_st = build_pair_updown_display_table(_avp_zon_raw, util_cut)
        avp_rft_s, avp_rft_u, _ = build_pair_updown_display_table(_avp_rft_raw, util_cut)
        avp_rfd = build_regional_feeder_daywise_table(avp_daily, avp_raw, util_cut)
        if avp_underutil != "ALL":
            _avp_nat_raw, avp_nat_s, avp_nat_u, avp_nat_st = _filter_pair_updown_by_underutil(_avp_nat_raw, avp_nat_s, avp_nat_u, avp_underutil, util_cut)
            _avp_zon_raw, avp_zon_s, avp_zon_u, avp_zon_st = _filter_pair_updown_by_underutil(_avp_zon_raw, avp_zon_s, avp_zon_u, avp_underutil, util_cut)
            _avp_rft_raw, avp_rft_s, avp_rft_u, _ = _filter_pair_updown_by_underutil(_avp_rft_raw, avp_rft_s, avp_rft_u, avp_underutil, util_cut)
            avp_rfd, avp_daily = _filter_rf_daywise_by_underutil(avp_rfd, avp_daily, avp_underutil, util_cut)
            _avp_md_v = set(avp_rfd['Vehicle No'].astype(str).unique().tolist()) if not avp_rfd.empty else set()
            _avp_md_r = avp_raw[avp_raw['Final_Type'].isin(_DAYWISE_CATS) & avp_raw['ContractType'].str.upper().isin(['FIXED PER MONTH', 'FIXED PER DAY']) & avp_raw['Vehicle No'].isin(_avp_md_v)]
            avp_raw = pd.concat([_avp_nat_raw, _avp_zon_raw, _avp_rft_raw, _avp_md_r], ignore_index=True)
        avp_ideas, avp_rdb, avp_rdr, avp_aud = build_dynamic_ai_fleet_optimizer(avp_raw, avp_daily, util_cut, cpk_cut)
        avp_handoffs = build_missing_contract_handoffs(avp_daily, df_daily_all, cpk_ovr.get("divisor_30_vehicles", []), auto_backfilled=auto_bf_blank)

        _avp_tot_c = float(avp_daily['TotalCost'].sum()) if not avp_daily.empty else float(avp_raw['Cost'].sum())
        _avp_tot_w = float(avp_daily['TotalWt'].sum()) if not avp_daily.empty else float(avp_raw['Wt'].sum())
        _avp_sav = float(pd.to_numeric(avp_ideas['Est. Monthly Saving'], errors='coerce').fillna(0).sum()) if not avp_ideas.empty else 0.0
        notes_lines = [
            f"AVP Fleet Utilization & Cost Optimization Note — {avp_ro} ({dur_lbl})",
            f"• Total Cost: ₹{_avp_tot_c/1e5:,.2f} L | Total Weight: {_avp_tot_w/1000:,.1f} MT | Overall CPK: ₹{(_avp_tot_c/_avp_tot_w if _avp_tot_w else 0):.2f}/kg",
            f"• National LH: {avp_nat_st['both_under']} Failures (<{int(util_cut)}%), {avp_nat_st['one_side_util']} Backhaul Gaps, {avp_nat_st['star_achievements']} Star Achievements (≥80%)",
            f"• Zonal LH: {avp_zon_st['both_under']} Failures (<{int(util_cut)}%), {avp_zon_st['one_side_util']} Backhaul Gaps, {avp_zon_st['star_achievements']} Star Achievements (≥80%)",
            f"• AI Optimization Potential: {len(avp_ideas)} actionable items (Est. Monthly Saving: ₹{_avp_sav:,.0f})",
            ""
        ]
        if not avp_ideas.empty:
            notes_lines.append("Top Priority Actions:")
            for _, ir in avp_ideas.head(6).iterrows():
                notes_lines.append(f"  • [{ir['Priority']}] {ir['Entity / Route']} (RO: {ir['RO']} | Branch: {ir['Branch']}): {ir['AI Recommendation']} [Saving: ₹{float(ir['Est. Monthly Saving']):,.0f}]")
        st.text_area("📝 Ready-to-Send AVP Summary Notes:", value="\n".join(notes_lines), height=200, key="nu2_avp_notes_box")

        b_av1, b_av2 = st.columns([2.0, 3.0])
        _avp_sig = ("v4_xl2013", avp_ro, tuple(sorted(avp_cats)), avp_underutil, dur_lbl, len(avp_raw), len(avp_daily), len(cpk_ovr.get("corrections", [])))
        if b_av1.button("⚙️ Prepare Dynamic Excel 2013 AVP Pack", key="nu2_prep_avp_xl", type="primary", width="stretch"):
            with st.spinner("Building Excel 2013 Live-Formula AVP Workbook..."):
                st.session_state["_nu2_avp_xl"] = (
                    _avp_sig,
                    build_avp_utilization_excel_bytes(
                        avp_scope_title, dur_lbl, avp_raw, avp_daily,
                        avp_nat_u, avp_zon_u, avp_rfd, avp_rft_u,
                        avp_ideas, avp_rdb, avp_rdr, avp_aud,
                        avp_nat_st, avp_zon_st, util_cut, cpk_cut,
                        df_handoffs=avp_handoffs
                    )
                )
        if isinstance(st.session_state.get("_nu2_avp_xl"), tuple) and st.session_state["_nu2_avp_xl"][0] == _avp_sig:
            safe_ro = re.sub(r'[^A-Za-z0-9]+', '_', avp_ro).strip('_')
            b_av2.download_button(
                f"⬇️ Download Excel 2013 AVP Report ({avp_ro}).xlsx",
                data=st.session_state["_nu2_avp_xl"][1],
                file_name=f"Trackon_AVP_Excel2013_{safe_ro}_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="nu2_dl_avp_xl"
            )

        st.markdown("---")
        st.markdown("### 🛠️ Live Overrides: 30-Day Divisor Vehicles + Cost / Capacity Corrections")
        ov_c1, ov_c2 = st.columns([1.15, 1.85])
        with ov_c1:
            st.markdown("#### 📅 30-Day Divisor Vehicles (Default = 26d)")
            cur_d30 = cpk_ovr.get("divisor_30_vehicles", list(DEFAULT_DIVISOR_30_VEHICLES))
            st.info(f"Currently on **30-Day** divisor ({len(cur_d30)}): `{', '.join(cur_d30) or 'None'}`")
            new_d30_v = st.text_input("Add Vehicle No for 30-Day Divisor:", placeholder="e.g. KL07CW8170", key="nu2_add_d30_in").strip().upper()
            d30_b1, d30_b2 = st.columns(2)
            if d30_b1.button("➕ Add 30-Day Vehicle", key="nu2_add_d30_btn", width="stretch"):
                if new_d30_v and new_d30_v not in cur_d30:
                    cur_d30.append(new_d30_v)
                    cpk_ovr["divisor_30_vehicles"] = cur_d30
                    save_cpk_overrides(cpk_ovr)
                    st.success(f"Added `{new_d30_v}` to 30-day calculation!")
                    st.rerun()
            rem_d30_v = d30_b2.selectbox("Remove:", ["-- Pick --"] + cur_d30, key="nu2_rem_d30_sel", label_visibility="collapsed")
            if rem_d30_v != "-- Pick --" and st.button("🗑️ Remove Selected from 30-Day", key="nu2_rem_d30_btn", width="stretch"):
                cpk_ovr["divisor_30_vehicles"] = [v for v in cur_d30 if v != rem_d30_v]
                save_cpk_overrides(cpk_ovr)
                st.warning(f"Removed `{rem_d30_v}` (back to 26-day).")
                st.rerun()

        with ov_c2:
            st.markdown("#### ✏️ Add Live Cost / Capacity Correction")
            with st.form("nu2_live_corr_form", clear_on_submit=True):
                fc1, fc2 = st.columns(2)
                c_scope = fc1.selectbox("Apply Correction By:", ["Vehicle", "Route + Cap"])
                c_eff = fc2.date_input("Effective From Date:", value=min_d)
                fc3, fc4 = st.columns(2)
                c_veh = fc3.text_input("Vehicle No (if By Vehicle):", placeholder="e.g. HR68C1561 or KA02AL1966").strip().upper()
                c_rt = fc4.text_input("Route or Route Pair (if By Route):", placeholder="e.g. DELAP-BHOH-INDH").strip().upper()
                fc5, fc6, fc7 = st.columns(3)
                c_old_cap = fc5.number_input("Existing Cap (optional, Route mode):", min_value=0, value=0, step=100)
                c_new_cap = fc6.number_input("Corrected Capacity (0 = keep same):", min_value=0, value=0, step=100)
                c_new_cost = fc7.number_input("Corrected Rate ₹ (0 = keep same):", min_value=0.0, value=0.0, step=500.0)
                c_reason = st.text_input("Reason / Note:", placeholder="e.g. Fix 5919kg ERP typo to 6000kg / Add missing trip rate").strip()

                if st.form_submit_button("💾 Save Live Correction", type="primary", width="stretch"):
                    if c_new_cap <= 0 and c_new_cost <= 0:
                        st.error("Enter Corrected Capacity or Corrected Rate (> 0).")
                    elif c_scope == "Vehicle" and not c_veh:
                        st.error("Enter Vehicle No.")
                    elif c_scope == "Route + Cap" and not c_rt:
                        st.error("Enter Route or Route Pair.")
                    else:
                        cpk_ovr["corrections"].append({
                            "scope_type": c_scope, "vehicle_no": c_veh, "route": c_rt,
                            "old_cap": int(c_old_cap),
                            "new_cap": int(c_new_cap) if c_new_cap > 0 else None,
                            "new_cost": float(c_new_cost) if c_new_cost > 0 else None,
                            "eff_date": c_eff.isoformat(), "reason": c_reason
                        })
                        save_cpk_overrides(cpk_ovr)
                        log_user_activity(st.session_state.get('username'), "Live CPK Override", f"{c_scope}: {c_veh or c_rt} | Cap={c_new_cap} Cost={c_new_cost}")
                        st.success("✅ Live correction saved & applied everywhere!")
                        st.rerun()

            if cpk_ovr.get("corrections"):
                st.caption(f"Active Live Corrections ({len(cpk_ovr['corrections'])}):")
                render_centered_html_table(pd.DataFrame(cpk_ovr["corrections"]), height=200, show_grand_total=False)
                del_idx = st.selectbox(
                    "Remove a Correction:",
                    ["-- Select --"] + [f"#{i+1} · {r.get('scope_type')} · {r.get('vehicle_no') or r.get('route')}" for i, r in enumerate(cpk_ovr["corrections"])],
                    key="nu2_del_corr_sel"
                )
                if del_idx != "-- Select --" and st.button("🗑️ Delete Selected Correction", key="nu2_del_corr_btn"):
                    idx_n = int(del_idx.split(" · ")[0].replace("#", "")) - 1
                    if 0 <= idx_n < len(cpk_ovr["corrections"]):
                        cpk_ovr["corrections"].pop(idx_n)
                        save_cpk_overrides(cpk_ovr)
                        st.warning("Correction removed.")
                        st.rerun()
# === [MODULE_END: Network Utilization] ===


# === [MODULE_START: All Trips Audit] ===
def render_all_trips_audit(data):
    """Standalone module for ALL 20,222 raw legwise trips + Additional (2nd+) + Non-Scheduled (Manual) audit."""
    st.markdown("<h2>🗂️ All Trips & Additional / Manual Audit</h2>", unsafe_allow_html=True)
    st.caption("Complete un-deduplicated audit of every row from Ondemand Legwise Report — Scheduled Primary, Scheduled Additional (2nd+ vehicles), and Non-Scheduled (Manual). Kept completely separate from Operations/Vendor SLA, Overall Issues & Communication Hub.")

    df_all = data.get('All_Trips_Audit', pd.DataFrame()).copy()
    if df_all.empty:
        st.warning("No All Trips Audit data yet. Press **🚀 PROCESS & REFRESH DATA** in the sidebar to populate this module.")
        return
    if not st.session_state.get('all_vendors', True):
        df_all = filter_df_by_user_vendors(df_all, 'VendorName')

    df_f, a_filters = render_unified_filter_bar(
        df_all,
        key_prefix="all_audit",
        date_col="Date" if "Date" in df_all.columns else None,
        zone_col="Zone" if "Zone" in df_all.columns else None,
        ro_col="Origin RO" if "Origin RO" in df_all.columns else None,
        vendor_col="VendorName" if "VendorName" in df_all.columns else None,
        route_col="Route Path" if "Route Path" in df_all.columns else None,
        leg_col="Legwise" if "Legwise" in df_all.columns else None,
        search_placeholder="Search Branch, Vehicle, MasterCDNo, RouteCode..."
    )

    af1, af2, af3 = st.columns([1.4, 1.2, 1.2])
    cls_opts = ["ALL TRIPS", "Removed Only (Additional + Manual)", "Scheduled - Additional (2nd+)", "Non-Scheduled (Manual)", "Scheduled - Primary"]
    sel_cls = af1.selectbox("Trip Class View:", cls_opts, key="all_audit_cls_sel")
    lh_opts = ["ALL"] + sorted(x for x in df_f.get('LH Type', pd.Series(dtype=str)).dropna().astype(str).unique().tolist() if x)
    sel_lh = af2.selectbox("LH Type:", lh_opts, key="all_audit_lh_sel")
    grp_a = af3.selectbox("Summary Group By:", ["RO-wise", "Origin Branch-wise", "LH Type-wise", "Vendor-wise"], key="all_audit_grp_sel")

    if sel_cls == "Removed Only (Additional + Manual)":
        df_f = df_f[df_f['Trip Class'].isin(["Scheduled - Additional (2nd+)", "Non-Scheduled (Manual)"])].copy()
    elif sel_cls != "ALL TRIPS":
        df_f = df_f[df_f['Trip Class'].astype(str).eq(sel_cls)].copy()
    if sel_lh != "ALL" and 'LH Type' in df_f.columns:
        df_f = df_f[df_f['LH Type'].astype(str).eq(sel_lh)].copy()

    if df_f.empty:
        st.info("No trips match the selected filters.")
        return

    tot_rows = len(df_f)
    prim_cnt = int(df_f['Trip Class'].eq('Scheduled - Primary').sum())
    add_cnt = int(df_f['Trip Class'].eq('Scheduled - Additional (2nd+)').sum())
    man_cnt = int(df_f['Trip Class'].eq('Non-Scheduled (Manual)').sum())
    tot_cost_a = float(pd.to_numeric(df_f.get('Trip Cost', 0), errors='coerce').fillna(0).sum())

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Total Leg Rows", f"{tot_rows:,}")
    m2.metric("Scheduled - Primary", f"{prim_cnt:,}")
    m3.metric("Additional (2nd+)", f"{add_cnt:,}")
    m4.metric("Non-Scheduled (Manual)", f"{man_cnt:,}")
    m5.metric("Total Trip Cost", f"₹{tot_cost_a/1e7:.2f} Cr")

    g_col_map = {
        "RO-wise": ['Zone', 'Origin RO'],
        "Origin Branch-wise": ['Zone', 'Origin RO', 'Origin Branch'],
        "LH Type-wise": ['LH Type'],
        "Vendor-wise": ['VendorName']
    }
    g_cols = [c for c in g_col_map[grp_a] if c in df_f.columns]
    s_rows = []
    for keys, grp in df_f.groupby(g_cols, dropna=False):
        if not isinstance(keys, tuple):
            keys = (keys,)
        tot = len(grp)
        p_c = int(grp['Trip Class'].eq('Scheduled - Primary').sum())
        a_c = int(grp['Trip Class'].eq('Scheduled - Additional (2nd+)').sum())
        m_c = int(grp['Trip Class'].eq('Non-Scheduled (Manual)').sum())
        c_sum = float(pd.to_numeric(grp.get('Trip Cost', 0), errors='coerce').fillna(0).sum())
        rd = dict(zip(g_cols, keys))
        rd.update({
            'Total Trips': tot,
            'Scheduled - Primary': format_pct_cnt(p_c, tot),
            'Additional (2nd+)': format_pct_cnt(a_c, tot),
            'Non-Scheduled (Manual)': format_pct_cnt(m_c, tot),
            'Trip Cost': c_sum
        })
        s_rows.append(rd)
    sum_df = pd.DataFrame(s_rows)
    if not sum_df.empty:
        def _aud_cnt(s):
            m = re.search(r'\((\d+)\)', str(s))
            return int(m.group(1)) if m else 0
        sum_df['_extra_cnt'] = sum_df['Additional (2nd+)'].map(_aud_cnt) + sum_df['Non-Scheduled (Manual)'].map(_aud_cnt)
        sum_df = sum_df.sort_values(by=['_extra_cnt', 'Total Trips'], ascending=[False, False], kind='mergesort').drop(columns=['_extra_cnt']).reset_index(drop=True)

    df_f = sort_by_route_and_leg(df_f)

    st.markdown(f"### 📊 {grp_a} Breakdown ({sel_cls})")
    render_centered_html_table(sum_df, height=450)

    st.markdown(f"### 📄 Detailed Trip Records ({len(df_f):,} rows)")
    render_centered_html_table(df_f.head(500), height=520, max_rows=500)

    ad1, ad2 = st.columns([1.6, 3.4])
    _aa_sig = (sel_cls, sel_lh, grp_a, len(df_f), str(a_filters))
    if ad1.button("📥 Prepare All Trips Audit Excel", key="all_audit_prep_btn", type="primary", width="stretch"):
        with st.spinner("Generating All Trips Audit Excel..."):
            abuf = io.BytesIO()
            with pd.ExcelWriter(abuf, engine='xlsxwriter') as writer:
                write_styled_sheet_to_excel(writer, sum_df, "Audit_Summary", sheet_type="generic", preserve_order=True)
                write_styled_sheet_to_excel(writer, df_f, "All_Trips_Raw", sheet_type="generic", preserve_order=True)
            st.session_state["_all_audit_excel_bytes"] = (_aa_sig, abuf.getvalue())
    if isinstance(st.session_state.get("_all_audit_excel_bytes"), tuple) and st.session_state["_all_audit_excel_bytes"][0] == _aa_sig:
        ad2.download_button(
            "⬇️ Download All Trips Audit (Excel)",
            data=st.session_state["_all_audit_excel_bytes"][1],
            file_name=f"All_Trips_Audit_{get_ist_now():%d_%b_%Y}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="all_audit_dl_btn"
        )
# === [MODULE_END: All Trips Audit] ===

# === [MODULE_START: Operations Summary (Gauges & Raw Window)] ===
def render_ops_remark_gauges(ops_outcome_counts, ops_total_trips, ops_outcome_labels, gauge_context):
    """Render interactive Remark-wise gauges; double-clicking any gauge opens its full raw data in a new window."""
    if THEME_IS_LIGHT:
        gauge_tones = {
            'green': ('#16a34a', '#f0fdf4', '#bbf7d0'),
            'soft_red': ('#f472b6', '#fff1f2', '#fecdd3'),
            'red': ('#dc2626', '#fef2f2', '#fecaca'),
            'yellow': ('#f59e0b', '#fffbeb', '#fde68a'),
            'purple': ('#8b5cf6', '#f5f3ff', '#ddd6fe'),
            'muted': (selected_theme['muted'], selected_theme['card2'], selected_theme['line'])
        }
    else:
        gauge_tones = {
            'green': ('#34d399', 'rgba(34,197,94,.16)', 'rgba(52,211,153,.34)'),
            'soft_red': ('#fb7185', 'rgba(244,63,94,.16)', 'rgba(251,113,133,.34)'),
            'red': ('#f87171', 'rgba(248,113,113,.20)', 'rgba(248,113,113,.36)'),
            'yellow': ('#facc15', 'rgba(234,179,8,.17)', 'rgba(250,204,21,.36)'),
            'purple': ('#c084fc', 'rgba(168,85,247,.18)', 'rgba(192,132,252,.36)'),
            'muted': (selected_theme['muted'], selected_theme['card2'], selected_theme['line'])
        }

    base_url_json = json.dumps(get_overall_issue_query_url(), ensure_ascii=True).replace('</', '<\\/')
    token = create_ops_remark_access_token(st.session_state.get('username', ''))
    cards = []

    for outcome_label, outcome_tone, outcome_icon in ops_outcome_labels:
        outcome_count = ops_outcome_counts[outcome_label]
        primary_outcome = outcome_label in {
            'Ontime Dep, Ontime Arr', 'Ontime Dep, Late Arr',
            'Late Dep, Late Arr', 'Late Dep, Ontime Arr'
        }
        if not (primary_outcome or outcome_count > 0):
            continue
        gauge_pct = min(100, max(0, outcome_count / ops_total_trips * 100)) if ops_total_trips else 0
        gauge_color, gauge_surface, gauge_border = gauge_tones.get(outcome_tone, gauge_tones['muted'])
        gauge_dash = 201.06 * gauge_pct / 100
        params = {
            'ops_raw': '1',
            'ops_auth': token,
            'ops_outcome': outcome_label,
            'ops_start': gauge_context.get('start', ''),
            'ops_end': gauge_context.get('end', ''),
            'ops_zone': gauge_context.get('zone', 'ALL'),
            'ops_ro': gauge_context.get('ro', 'ALL'),
            'ops_vendor': gauge_context.get('vendor', 'ALL'),
            'ops_route': gauge_context.get('route', 'ALL'),
            'ops_leg': gauge_context.get('leg', 'ALL'),
            'ops_search': gauge_context.get('search', '')
        }
        params_json = json.dumps(params, ensure_ascii=True).replace('</', '<\\/')
        cards.append(f'''<div class="ops-gauge-card" role="button" tabindex="0" title="Double-click to open raw trip data in a new window"
          data-params="{html_module.escape(params_json, quote=True)}" data-base="{html_module.escape(base_url_json, quote=True)}"
          style="background:{gauge_surface};border-color:{gauge_border}">
          <div class="gauge-label">{outcome_icon} {html_module.escape(outcome_label)}</div>
          <svg viewBox="0 0 180 108" role="img" aria-label="{gauge_pct:.1f} percent">
            <path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{html_module.escape(selected_theme['line'])}" stroke-width="13" stroke-linecap="round" pathLength="201.06"/>
            <path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{gauge_color}" stroke-width="13" stroke-linecap="round" stroke-dasharray="{gauge_dash:.2f} 201.06" pathLength="201.06"/>
            <text x="90" y="75" text-anchor="middle" font-size="27" font-weight="850" fill="{html_module.escape(selected_theme['text'])}">{gauge_pct:.1f}%</text>
            <text x="90" y="99" text-anchor="middle" font-size="14" font-weight="800" fill="{gauge_color}">{outcome_count:,} trips</text>
          </svg>
          <div class="gauge-caption">out of <strong>{ops_total_trips:,}</strong> trips</div>
          <div class="gauge-hint">Double-click for raw data ↗</div>
        </div>''')

    if not cards:
        return

    row_count = (len(cards) + 3) // 4
    frame_height = row_count * 176 + 18
    markup = f'''<!doctype html><html><head><meta charset="utf-8"><style>
    * {{ box-sizing:border-box; }}
    body {{ margin:0; padding:4px 2px; font:12px/1.35 Inter,Arial,sans-serif; background:transparent; color:{selected_theme['text']}; user-select:none; }}
    .grid {{ display:grid; grid-template-columns:repeat(4,minmax(160px,1fr)); gap:12px; }}
    .ops-gauge-card {{
        min-width:0; min-height:162px; text-align:center; border:1px solid {selected_theme['line']};
        border-radius:15px; padding:.72rem .55rem .6rem; cursor:pointer;
        box-shadow:0 6px 18px rgba(15,23,42,.06);
        transition:transform .15s ease, box-shadow .15s ease, border-color .15s ease;
    }}
    .ops-gauge-card:hover {{
        transform:translateY(-3px);
        box-shadow:0 12px 26px rgba(15,23,42,.14);
        border-color:{selected_theme['blue']} !important;
    }}
    .ops-gauge-card:active {{ transform:translateY(-1px) scale(.99); }}
    .gauge-label {{ min-height:2.25rem; color:{selected_theme['text']}; font-size:.82rem; font-weight:700; display:flex; justify-content:center; align-items:center; }}
    svg {{ display:block; width:min(100%,164px); height:auto; margin:.05rem auto -.12rem; overflow:visible; }}
    .gauge-caption {{ color:{selected_theme['muted']}; font-size:.73rem; font-weight:600; }}
    .gauge-hint {{ color:{selected_theme['blue']}; font-size:.66rem; font-weight:650; margin-top:.22rem; opacity:.82; }}
    .ops-gauge-card:hover .gauge-hint {{ opacity:1; text-decoration:underline; }}
    @media(max-width:960px) {{ .grid {{ grid-template-columns:repeat(2,minmax(150px,1fr)); }} }}
    @media(max-width:520px) {{ .grid {{ grid-template-columns:1fr; }} }}
    </style></head><body><div class="grid">{''.join(cards)}</div><script>
    let lastOpsOpenAt = 0;
    function openOpsRawWindow(card) {{
      const now = Date.now();
      if (now - lastOpsOpenAt < 500) return;
      lastOpsOpenAt = now;
      try {{
        const base = JSON.parse(card.dataset.base) || document.referrer || window.location.href;
        const target = new URL(base);
        ['issues_raw','issues_auth','issues_ro','issues_route','issues_zone','issues_type','issues_start','issues_end'].forEach((k) => target.searchParams.delete(k));
        Object.entries(JSON.parse(card.dataset.params)).forEach(([key, value]) => {{
          if (value !== '' && value !== null && value !== undefined) target.searchParams.set(key, value);
          else target.searchParams.delete(key);
        }});
        window.open(target.toString(), '_blank', 'noopener,noreferrer');
      }} catch (error) {{
        window.alert('Could not open raw data window. Please allow pop-ups for this dashboard and try again.');
      }}
    }}
    document.querySelectorAll('.ops-gauge-card').forEach((card) => {{
      card.addEventListener('dblclick', (event) => {{
        event.preventDefault();
        openOpsRawWindow(card);
      }});
      card.addEventListener('keydown', (event) => {{
        if (event.key === 'Enter') {{
          event.preventDefault();
          openOpsRawWindow(card);
        }}
      }});
    }});
    </script></body></html>'''
    st.components.v1.html(markup, height=frame_height, scrolling=False)

def _compute_grand_total_row(df_in):
    """Compute a smart GRAND TOTAL dict for any summary or detail DataFrame."""
    if df_in is None or df_in.empty or len(df_in) < 2:
        return None
    cols = list(df_in.columns)
    first_col = cols[0]
    # Skip if table already has a TOTAL / GRAND TOTAL row
    try:
        tail_vals = df_in.iloc[-1].astype(str).str.strip().str.upper().tolist()
        if any(v in ('TOTAL', 'GRAND TOTAL') for v in tail_vals):
            return None
    except Exception:
        pass
    # Skip non-summable config/reference tables
    non_summable_first = {'Route Code', 'User ID', 'Global Mapping', 'My Mapping', 'Tracker Name', 'S.No.'}
    if first_col in non_summable_first:
        return None

    # Identify denominator column for weighted % (count) columns
    denom_col = next((c for c in ['Total Trips', 'Total_Trips', 'Total Bills', 'Trips', 'Overall Trips'] if c in cols), None)
    denom_total = 0.0
    if denom_col:
        denom_total = float(pd.to_numeric(df_in[denom_col], errors='coerce').fillna(0).sum())

    total_row = {c: '' for c in cols}
    total_row[first_col] = f"GRAND TOTAL ({len(df_in):,})"
    has_any_metric = False

    skip_sum_cols = {
        'Invoice Id', 'Bill No.', 'MasterCDNo', 'RouteCode', 'VehicleNo', 'Vehicle No',
        'Days Pending', 'Hold Key', 'ROs', 'Routes', 'Vendors', 'Unique Vendors', 'VehCap (Base)'
    }

    for col in cols[1:]:
        if col in skip_sum_cols:
            total_row[col] = '—'
            continue
        ser = df_in[col]
        # 1. Pure numeric column
        if pd.api.types.is_numeric_dtype(ser):
            val_sum = float(pd.to_numeric(ser, errors='coerce').fillna(0).sum())
            if col in ('Amount', 'Base Amount', 'Total Trip Cost', 'Cost', 'Partial Payment', 'Balance Payable Amount'):
                total_row[col] = f"₹{val_sum:,.2f}"
            elif val_sum.is_integer():
                total_row[col] = f"{int(val_sum):,}"
            else:
                total_row[col] = f"{val_sum:,.2f}"
            has_any_metric = True
            continue

        # 2. String-formatted columns: check for 'pct% (count)' or '₹amount'
        sample_strs = ser.dropna().astype(str).str.strip()
        sample_nonempty = sample_strs[sample_strs.ne('') & ~sample_strs.isin(['-', '—', 'nan', 'None'])]
        if sample_nonempty.empty:
            continue

        # Pattern A: "82.5% (120)"
        pct_cnt_matches = sample_nonempty.str.extract(r'^\s*-?\d+(?:\.\d+)?%\s*\((\d[\d,]*)\)\s*$')[0]
        if pct_cnt_matches.notna().sum() >= max(1, int(len(sample_nonempty) * 0.6)):
            cnt_sum = int(pct_cnt_matches.dropna().str.replace(',', '', regex=False).astype(int).sum())
            # Use matching period denominator if column is Prev 7D / Curr 7D
            c_low = col.lower()
            use_denom = denom_total
            if 'prev 7d' in c_low and 'Prev 7D Trips' in cols:
                use_denom = float(pd.to_numeric(df_in['Prev 7D Trips'], errors='coerce').fillna(0).sum())
            elif 'curr 7d' in c_low and 'Curr 7D Trips' in cols:
                use_denom = float(pd.to_numeric(df_in['Curr 7D Trips'], errors='coerce').fillna(0).sum())
            if use_denom > 0:
                total_row[col] = f"{(cnt_sum / use_denom * 100.0):.1f}% ({cnt_sum:,})"
            else:
                total_row[col] = f"({cnt_sum:,})"
            has_any_metric = True
            continue

        # Pattern B: "₹1,234.50"
        if sample_nonempty.str.startswith('₹').mean() >= 0.7 and 'cpk' not in col.lower() and 'per trip' not in col.lower():
            nums = pd.to_numeric(sample_nonempty.str.replace('₹', '', regex=False).str.replace(',', '', regex=False), errors='coerce')
            if nums.notna().any():
                total_row[col] = f"₹{nums.sum():,.2f}"
                has_any_metric = True
                continue

    return total_row if has_any_metric else None


def render_centered_html_table(
    df_in,
    height=640,
    num_cols=None,
    bold_cols=None,
    pill_cols=None,
    max_rows=500,
    show_grand_total=True,
    csv_filename="trackon_filtered_table.csv",
    cell_link_fn=None
):
    """
    Dynamic Excel-style interactive table:
    - 100% Center+Middle alignment, Sticky 1st Column, Sticky Header & Sticky GRAND TOTAL
    - Multi-word Live Filter (updates visible count & FILTERED TOTAL in real time)
    - Click-to-Sort on every column (numbers, %, ₹, 24d streaks, HH:MM hours, text)
    - Working Compact/Normal toggle, Working Copy Table (for Excel), Instant CSV Download of visible rows
    - Optional cell_link_fn(row_dict, col_name) -> URL to open big-screen formatted Raw Data window on click
    """
    if df_in is None or df_in.empty:
        st.info("No records match the selected filters.")
        return

    grand_total_dict = _compute_grand_total_row(df_in) if show_grand_total else None
    df_view = df_in.head(max_rows).reset_index(drop=True)
    num_set = set(num_cols or []) | {
        'Total Trips', 'Total_Trips', 'Trips', 'Count', 'Total Bills', 'Days Pending',
        'Prev 7D Trips', 'Curr 7D Trips', 'Overall Trips', 'ROs', 'Routes', 'Vendors',
        'Total Capacity', 'Total Carried Wt', 'Total Trip Cost', 'Unique Vendors',
        'Amount', 'Base Amount', 'Cost', 'Repeat Days', 'Late Days', 'Avg Pending Days'
    }
    bold_set = set(bold_cols or []) | {
        'Origin RO', 'Dest RO', 'Origin Branch', 'Branch', 'RO', 'RO Name', 'VendorRO', 'RO_Clean', 'Legwise', 'Zone',
        'Vendor', 'VendorName', 'Vendor Name', 'Invoice Month', 'User ID', 'Route Code', 'Module Name', 'Route Pair', 'Vehicle No'
    }
    pill_set = set(pill_cols or []) | {
        'Remark', 'Remark % (Count)', 'Ontime Dep, Ontime Arr', 'Ontime Dep, Late Arr',
        'Late Dep, Late Arr', 'Late Dep, Ontime Arr', 'Late Dep, In-Transit',
        'Ontime Dep, In-Transit', 'Missing Schedule', 'No Departure',
        'Ontime Arrival', 'Late Arrival', 'In-Transit',
        'Remark with 15 min waiver', 'Status', 'Status % (Count)', 'Delay Hours',
        '7D Trend', 'Prev 7D On-Time', 'Curr 7D On-Time', 'Curr 7D Late',
        'Overall On-Time', 'Overall Late',
        'Util %', 'Overall Util %', 'MCD Util %', 'All-Work Util %', 'Route Utilization',
        'Utilization Class', 'Underutil Status', 'Classification',
        'CPK', 'Overall CPK', 'Priority', 'Severity', 'Issue Type', 'Trip Class',
        'Payment Group', 'Payment Pending / Paid', 'Finance Pending / Hold', 'Finance Pending',
        'Finance Hold', 'Draft', 'Draft Bills', 'Cost Control Pending', 'Other', 'Operations Outcome'
    }

    pal = _ops_window_semantic_palette()

    def _pill_tone(col_name, val_str, row_dict):
        c = str(col_name).lower()
        s = str(val_str).strip().lower()
        if not s or s in ('-', '—', 'nan', 'none'):
            return None
        if 'trend' in c:
            if '▲' in val_str or s.startswith('+'):
                return 'good'
            if '▼' in val_str or s.startswith('-'):
                return 'bad'
            return 'neutral'
        if col_name in ('Remark', 'Remark with 15 min waiver', 'Status'):
            if any(k in s for k in ('ontime dep, ontime arr', 'ontime arrival', 'strong', 'controlled', 'star', 'healthy', 'balanced')):
                return 'good'
            if any(k in s for k in ('late dep, late arr', 'late arrival', 'no dep', 'action needed', 'chronic', 'fail', 'round-trip', 'round trip')):
                return 'bad'
            if 'ontime dep, late arr' in s:
                return 'soft_bad'
            if 'late dep, ontime arr' in s:
                return 'recover'
            if any(k in s for k in ('in-transit', 'missing', 'watch', 'isolated', 'one-side', 'one side')):
                return 'warn'
            return 'neutral'
        if 'remark %' in c or 'status %' in c:
            ref_txt = str(row_dict.get('Remark', row_dict.get('Status', ''))).lower()
            if 'ontime dep, ontime arr' in ref_txt or 'ontime arrival' in ref_txt:
                return 'good'
            if 'late dep, late arr' in ref_txt or 'late arrival' in ref_txt or 'no dep' in ref_txt:
                return 'bad'
            if 'ontime dep, late arr' in ref_txt:
                return 'soft_bad'
            if 'late dep, ontime arr' in ref_txt:
                return 'recover'
            if 'in-transit' in ref_txt or 'missing' in ref_txt:
                return 'warn'
            return 'neutral'
        pct = parse_pct_from_str(val_str)
        if 'ontime' in c or 'on-time' in c:
            if pct is None:
                return 'neutral'
            if pct >= 80:
                return 'good'
            if pct >= 55:
                return 'warn'
            return 'bad'
        if 'late' in c:
            if pct is None or pct == 0:
                return 'neutral'
            return 'bad'
        if 'in-transit' in c or 'missing' in c:
            if pct is None or pct == 0:
                return 'neutral'
            return 'warn'
        _sla_ui = get_sla_thresholds()
        _ui_u_cut = _sla_ui["util_red_pct"]
        _ui_cpk_cut = _sla_ui["high_cpk"]
        if 'underutil' in c or c == 'classification':
            if any(k in s for k in ('round trip', 'round-trip', 'single side under', 'single-side <', 'fail')):
                return 'bad'
            if any(k in s for k in ('one side', 'one-side', 'watch')):
                return 'warn'
            if any(k in s for k in ('balanced', 'star', 'healthy', 'efficient')):
                return 'good'
            return 'neutral'
        if 'util' in c:
            if 'efficient' in s or 'balanced' in s or 'star' in s:
                return 'good'
            if 'one side' in s or 'one-side' in s:
                return 'warn'
            if 'underutilized' in s or 'fail' in s:
                return 'bad'
            if pct is not None:
                return 'bad' if pct < _ui_u_cut else ('warn' if pct < 80.0 else 'good')
        if 'cpk' in c:
            _cm = re.search(r'(\d+(?:\.\d+)?)', val_str.replace(',', ''))
            if _cm:
                return 'bad' if float(_cm.group(1)) > _ui_cpk_cut else 'neutral'
            return 'neutral'
        if c in ('priority', 'severity', 'issue type', 'trip class'):
            if any(k in s for k in ('p1', 'critical', 'chronic', '₹0', 'non-scheduled', 'manual', 'fail')):
                return 'bad'
            if any(k in s for k in ('p2', 'watch', 'additional', '2nd+', 'overload', 'non-standard')):
                return 'warn'
            if any(k in s for k in ('p3', 'primary', 'isolated', 'controlled', 'strong')):
                return 'good'
            return 'neutral' 
        if 'payment pending / paid' in c or 'payment pending / paid' in s or s == 'paid':
            return 'good'
        if 'finance hold' in c or 'finance hold' in s or 'draft' in c or s == 'draft' or 'disabled' in s:
            return 'bad'
        if 'finance pending' in c or 'finance pending' in s or 'cost control' in c or 'cost control' in s or c == 'other' or s == 'other':
            return 'warn'
        if 'active' in s:
            return 'good'
        if c == 'delay hours' and s not in ('', '-', '0:00'):
            if s.startswith('-'):
                return 'good'
            try:
                pts = s.split(':')
                if (int(pts[0]) + int(pts[1]) / 60.0) > 0.25:
                    return 'bad'
            except Exception:
                pass
            return 'good'
        if 'ontime dep, late arr' in c:
            return 'soft_bad' if (pct is not None and pct > 0) else 'neutral'
        if 'late dep, ontime arr' in c:
            return 'recover' if (pct is not None and pct > 0) else 'neutral'
        if 'late dep, late arr' in c or 'no departure' in c:
            return 'bad' if (pct is not None and pct > 0) else 'neutral'
        return None

    cols_list = list(df_view.columns)
    headers = ''.join(
        f'<th data-col="{i}" title="Click to sort">{html_module.escape(str(c))} <span class="sort-ico">⇅</span></th>'
        for i, c in enumerate(cols_list)
    )
    rows_html = []

    for row_dict in df_view.to_dict(orient='records'):
        _first_c_val = str(row_dict.get(cols_list[0], '') if cols_list else '').strip().upper()
        _side_c_val = str(row_dict.get('Side', '')).strip().upper()
        _is_gt_row = _first_c_val in ('TOTAL', 'GRAND TOTAL', 'TOTAL SAVINGS', 'NETWORK TOTAL')
        _is_sub_row = (not _is_gt_row) and (_first_c_val.startswith('↳') or _side_c_val == 'UP+DOWN' or _first_c_val.endswith(' TOTAL'))
        tr_cls = ' class="gt-inline-row"' if _is_gt_row else (' class="sub-row"' if _is_sub_row else '')
        tds = []
        for col in cols_list:
            raw_v = row_dict.get(col, '')
            if raw_v is None or (not isinstance(raw_v, (list, dict)) and pd.isna(raw_v)):
                txt = ''
            elif isinstance(raw_v, (int, np.integer)):
                txt = f"{int(raw_v):,}"
            elif isinstance(raw_v, (float, np.floating)):
                if col in ('Amount', 'Base Amount', 'Cost', 'Total Trip Cost'):
                    txt = f"₹{float(raw_v):,.2f}"
                elif float(raw_v).is_integer():
                    txt = f"{int(raw_v):,}"
                else:
                    txt = f"{float(raw_v):,.2f}"
            else:
                txt = str(raw_v).strip()

            safe_txt = html_module.escape(txt)
            cls = ''
            style = ''
            if col in num_set:
                style = f'background:{pal["num_bg"]};color:{pal["num_fg"]};font-weight:850;'
            elif col in pill_set:
                tone = _pill_tone(col, txt, row_dict)
                if tone and tone in pal:
                    bg, fg, acc = pal[tone]
                    style = f'background:{bg};color:{fg};font-weight:800;box-shadow:inset 3px 0 0 {acc};'
            elif col in ('Escalation Remark', 'Decision Remark', 'Action Plan Details'):
                cls = ' class="c-remark"'
            elif col in bold_set:
                cls = ' class="c-bold"'

            cell_content = safe_txt
            if cell_link_fn is not None:
                try:
                    href = cell_link_fn(row_dict, col)
                    if href:
                        cell_content = (
                            f'<a class="cell-drill" href="{html_module.escape(href, quote=True)}" '
                            f'target="_blank" rel="noopener noreferrer" title="Click to open raw data in full window">{safe_txt}</a>'
                        )
                except Exception:
                    pass
            tds.append(f'<td{cls} style="{style}">{cell_content}</td>' if style else f'<td{cls}>{cell_content}</td>')
        rows_html.append(f'<tr{tr_cls}>' + ''.join(tds) + '</tr>')

    tfoot_html = ''
    if grand_total_dict:
        ft_cells = ''.join(
            f'<td>{html_module.escape(str(grand_total_dict.get(col, "")))}</td>'
            for col in cols_list
        )
        tfoot_html = f'<tfoot><tr class="gt-row">{ft_cells}</tr></tfoot>'

    scroll_thumb = '#94a3b8' if THEME_IS_LIGHT else '#475569'
    scroll_track = '#f1f5f9' if THEME_IS_LIGHT else selected_theme['navy900']
    gt_bg = '#dbeafe' if THEME_IS_LIGHT else '#1e3a5f'
    gt_fg = '#0f172a' if THEME_IS_LIGHT else '#f8fafc'
    bar_bg = '#f8fafc' if THEME_IS_LIGHT else selected_theme['card2']
    inp_bg = '#ffffff' if THEME_IS_LIGHT else selected_theme['navy900']

    extra_rows_h = 44 if grand_total_dict else 0
    actual_h = min(int(height), max(165, len(df_view) * 38 + 60 + extra_rows_h))
    total_all_rows = len(df_in)
    shown_cnt = len(df_view)
    safe_csv_name = re.sub(r'[^A-Za-z0-9_.-]+', '_', str(csv_filename or 'trackon_table.csv'))

    js_script = r"""
(function(){
  const tbl = document.getElementById("dynTable");
  const tbody = tbl.querySelector("tbody");
  const searchInp = document.getElementById("tblSearch");
  const cntSpan = document.getElementById("tblCount");
  const compactBtn = document.getElementById("tblCompactBtn");
  const copyBtn = document.getElementById("tblCopyBtn");
  const csvBtn = document.getElementById("tblCsvBtn");
  const totalAll = __TOTAL_ALL__;
  const csvFileName = __CSV_NAME__;

  function parseVal(txt){
    const s = (txt || "").trim();
    const pctM = s.match(/^(-?\d+(?:\.\d+)?)%/);
    if(pctM) return parseFloat(pctM[1]);
    const dayM = s.match(/^(\d+)d$/i);
    if(dayM) return parseInt(dayM[1], 10);
    const hmM = s.match(/^(-?)(\d+):(\d{2})$/);
    if(hmM) return (hmM[1] === "-" ? -1 : 1) * (parseInt(hmM[2], 10) * 60 + parseInt(hmM[3], 10));
    const numS = s.replace(/[₹,]/g, "");
    if(numS !== "" && !isNaN(numS)) return parseFloat(numS);
    return s.toLowerCase();
  }

  let sortCol = -1, sortAsc = true;
  tbl.querySelectorAll("thead th").forEach((th, idx) => {
    th.addEventListener("click", () => {
      if(sortCol === idx) sortAsc = !sortAsc; else { sortCol = idx; sortAsc = true; }
      tbl.querySelectorAll("thead th").forEach(h => {
        h.classList.remove("sorted-asc","sorted-desc");
        const ico = h.querySelector(".sort-ico");
        if(ico) ico.textContent = "⇅";
      });
      th.classList.add(sortAsc ? "sorted-asc" : "sorted-desc");
      const ico = th.querySelector(".sort-ico");
      if(ico) ico.textContent = sortAsc ? "▲" : "▼";
      const rows = Array.from(tbody.querySelectorAll("tr"));
      rows.sort((a, b) => {
        const va = parseVal(a.children[idx].textContent);
        const vb = parseVal(b.children[idx].textContent);
        if(typeof va === "number" && typeof vb === "number") return sortAsc ? va - vb : vb - va;
        return sortAsc ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
      });
      rows.forEach(r => tbody.appendChild(r));
    });
  });

  if(compactBtn){
    compactBtn.addEventListener("click", () => {
      const isC = tbl.classList.toggle("tbl-compact");
      compactBtn.textContent = isC ? "⊞ Normal" : "⊟ Compact";
    });
  }

  const gtRow = tbl.querySelector("tfoot tr.gt-row");
  const origGt = gtRow ? Array.from(gtRow.children).map(td => td.textContent) : [];
  const headersTxt = Array.from(tbl.querySelectorAll("thead th")).map(h => h.textContent.replace(/[⇅▲▼]/g,"").trim());
  const denomIdx = headersTxt.findIndex(h => ["Total Trips","Total_Trips","Total Bills","Trips","Overall Trips"].includes(h));

  function recalcVisibleGrandTotal(q){
    if(!gtRow) return;
    if(!q){ origGt.forEach((t,i)=> { gtRow.children[i].textContent = t; }); return; }
    const visRows = Array.from(tbody.querySelectorAll("tr")).filter(tr => tr.style.display !== "none");
    let denomSum = 0;
    if(denomIdx >= 0){
      visRows.forEach(tr => {
        const v = parseFloat((tr.children[denomIdx].textContent||"").replace(/,/g,""));
        if(!isNaN(v)) denomSum += v;
      });
    }
    gtRow.children[0].textContent = "FILTERED TOTAL (" + visRows.length.toLocaleString() + ")";
    for(let ci=1; ci<gtRow.children.length; ci++){
      const ot = origGt[ci] || "";
      if(!ot || ot === "—" || ot === "-"){ gtRow.children[ci].textContent = ot; continue; }
      if(/%\s*\(/.test(ot)){
        let cSum = 0;
        visRows.forEach(tr => {
          const m = (tr.children[ci].textContent||"").match(/\((\d[\d,]*)\)/);
          if(m) cSum += parseInt(m[1].replace(/,/g,""),10);
        });
        gtRow.children[ci].textContent = denomSum > 0 ? ((cSum/denomSum*100).toFixed(1) + "% (" + cSum.toLocaleString() + ")") : ("(" + cSum.toLocaleString() + ")");
      } else if(ot.startsWith("₹")){
        let rSum = 0;
        visRows.forEach(tr => {
          const v = parseFloat((tr.children[ci].textContent||"").replace(/[₹,]/g,""));
          if(!isNaN(v)) rSum += v;
        });
        gtRow.children[ci].textContent = "₹" + rSum.toLocaleString(undefined, {minimumFractionDigits:2, maximumFractionDigits:2});
      } else {
        let nSum = 0, anyN = false;
        visRows.forEach(tr => {
          const v = parseFloat((tr.children[ci].textContent||"").replace(/,/g,""));
          if(!isNaN(v)){ nSum += v; anyN = true; }
        });
        gtRow.children[ci].textContent = anyN ? (Number.isInteger(nSum) ? nSum.toLocaleString() : nSum.toLocaleString(undefined, {maximumFractionDigits:2})) : ot;
      }
    }
  }

  if(searchInp){
    searchInp.addEventListener("input", () => {
      const q = searchInp.value.trim().toLowerCase();
      const tokens = q ? q.split(/\s+/).filter(Boolean) : [];
      let vis = 0;
      tbody.querySelectorAll("tr").forEach(tr => {
        const txt = tr.textContent.toLowerCase();
        const ok = tokens.length === 0 || tokens.every(tok => txt.includes(tok));
        tr.style.display = ok ? "" : "none";
        if(ok) vis++;
      });
      cntSpan.textContent = "Showing " + vis.toLocaleString() + " of " + totalAll.toLocaleString();
      recalcVisibleGrandTotal(q);
    });
  }

  function getVisibleMatrix(){
    const matrix = [];
    matrix.push(headersTxt);
    tbody.querySelectorAll("tr").forEach(tr => {
      if(tr.style.display === "none") return;
      matrix.push(Array.from(tr.children).map(td => td.textContent.replace(/\s+/g," ").trim()));
    });
    if(gtRow){
      matrix.push(Array.from(gtRow.children).map(td => td.textContent.replace(/\s+/g," ").trim()));
    }
    return matrix;
  }

  function fallbackCopyText(text){
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed"; ta.style.top = "-9999px"; ta.style.left = "-9999px";
    document.body.appendChild(ta);
    ta.focus(); ta.select();
    let ok = false;
    try { ok = document.execCommand("copy"); } catch(e) { ok = false; }
    document.body.removeChild(ta);
    return ok;
  }

  if(copyBtn){
    copyBtn.addEventListener("click", () => {
      const tsv = getVisibleMatrix().map(row => row.join("\t")).join("\n");
      const done = (ok) => {
        copyBtn.textContent = ok ? "✅ Copied!" : "⚠️ Copy blocked";
        setTimeout(() => { copyBtn.textContent = "📋 Copy"; }, 1800);
      };
      if(navigator.clipboard && window.isSecureContext){
        navigator.clipboard.writeText(tsv).then(() => done(true)).catch(() => done(fallbackCopyText(tsv)));
      } else {
        done(fallbackCopyText(tsv));
      }
    });
  }

  if(csvBtn){
    csvBtn.addEventListener("click", () => {
      const csv = getVisibleMatrix().map(row =>
        row.map(cell => '"' + String(cell).replace(/"/g, '""') + '"').join(",")
      ).join("\r\n");
      const blob = new Blob(["\uFEFF" + csv], {type: "text/csv;charset=utf-8;"});
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = csvFileName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    });
  }
})();
""".replace("__TOTAL_ALL__", str(total_all_rows)).replace("__CSV_NAME__", json.dumps(safe_csv_name))

    doc = (
        f'<!doctype html><html><head><meta charset="utf-8"><style>'
        f'* {{ box-sizing:border-box; }}'
        f'html, body {{ margin:0; padding:0; background:transparent; font-family:Inter,system-ui,-apple-system,Segoe UI,Arial,sans-serif; }}'
        f'.tbl-shell {{ border:1px solid {pal["border"]}; border-radius:12px; overflow:hidden; background:{pal["row_even"]}; }}'
        f'.tbl-bar {{ display:flex; align-items:center; justify-content:space-between; gap:8px; padding:6px 10px; background:{bar_bg}; border-bottom:1px solid {pal["border"]}; }}'
        f'.tbl-search {{ flex:1; max-width:340px; padding:5px 10px; border:1px solid {pal["border"]}; border-radius:8px; font-size:12px; background:{inp_bg}; color:{pal["text"]}; outline:none; }}'
        f'.tbl-search:focus {{ border-color:{selected_theme["blue"]}; }}'
        f'.tbl-meta {{ display:flex; align-items:center; gap:6px; font-size:11.5px; font-weight:650; color:{selected_theme["muted"]}; }}'
        f'.tbl-btn {{ padding:4px 9px; border:1px solid {pal["border"]}; border-radius:7px; background:{inp_bg}; color:{pal["text"]}; font-size:11.5px; font-weight:700; cursor:pointer; }}'
        f'.tbl-btn:hover {{ border-color:{selected_theme["blue"]}; color:{selected_theme["blue"]}; }}'
        f'.tbl-wrap {{ width:100%; height:{actual_h}px; overflow:auto; background:{pal["row_even"]}; scrollbar-color:{scroll_thumb} {scroll_track}; scrollbar-width:thin; }}'
        f'.tbl-wrap::-webkit-scrollbar {{ width:10px; height:10px; }}'
        f'.tbl-wrap::-webkit-scrollbar-track {{ background:{scroll_track}; border-radius:8px; }}'
        f'.tbl-wrap::-webkit-scrollbar-thumb {{ background:{scroll_thumb}; border-radius:8px; border:2px solid {scroll_track}; }}'
        f'table {{ width:100%; min-width:max-content; border-collapse:separate; border-spacing:0; font-size:12.8px; color:{pal["text"]}; }}'
        f'thead th {{ position:sticky; top:0; z-index:4; background:{pal["header_bg"]}; color:{pal["header_text"]}; font-weight:800; text-align:center !important; vertical-align:middle !important; padding:10px 12px; border-bottom:2px solid {pal["border"]}; border-right:1px solid {pal["border"]}; white-space:nowrap; cursor:pointer; user-select:none; }}'
        f'thead th:hover {{ filter:brightness(0.95); }}'
        f'.sort-ico {{ opacity:.45; font-size:10px; margin-left:3px; }}'
        f'thead th.sorted-asc .sort-ico, thead th.sorted-desc .sort-ico {{ opacity:1; color:{selected_theme["blue"]}; }}'
        f'tbody td {{ text-align:center !important; vertical-align:middle !important; padding:8px 12px; border-bottom:1px solid {pal["border"]}; border-right:1px solid {pal["border"]}; white-space:nowrap; }}'
        f'thead th:first-child, tbody td:first-child, tfoot tr.gt-row td:first-child {{ position:sticky; left:0; z-index:5; border-right:2px solid {pal["border"]}; }}'
        f'thead th:first-child {{ z-index:7; background:{pal["header_bg"]}; }}'
        f'tfoot tr.gt-row td:first-child {{ z-index:7; }}'
        f'tbody tr:nth-child(odd) td:first-child {{ background:{pal["row_even"]}; }}'
        f'tbody tr:nth-child(even) td:first-child {{ background:{pal["row_odd"]}; }}'
        f'table.tbl-compact thead th {{ padding:4px 8px !important; font-size:11.3px !important; }}'
        f'table.tbl-compact tbody td {{ padding:3px 8px !important; font-size:11.3px !important; line-height:1.2 !important; }}'
        f'table.tbl-compact tfoot tr.gt-row td {{ padding:5px 8px !important; font-size:11.3px !important; }}'
        f'td.c-remark {{ text-align:left !important; white-space:normal !important; min-width:240px; max-width:360px; line-height:1.3; font-size:12px; }}'
        f'a.cell-drill {{ display:block; color:inherit; text-decoration:underline dotted; text-underline-offset:2px; font-weight:800; cursor:pointer; }}'
        f'a.cell-drill:hover {{ text-decoration:underline solid; filter:brightness(0.85); }}'
        f'thead th:last-child, tbody td:last-child, tfoot td:last-child {{ border-right:none; }}'
        f'tbody tr:nth-child(odd) {{ background:{pal["row_even"]}; }}'
        f'tbody tr:nth-child(even) {{ background:{pal["row_odd"]}; }}'
        f'tbody tr:hover td {{ filter:brightness(0.96); }}'
        f'td.c-bold {{ font-weight:750; }}'
        f'tbody tr.sub-row td {{ background:{"#e2edff" if THEME_IS_LIGHT else "#162f4d"}; color:{gt_fg}; font-weight:850 !important; border-top:1.5px solid {"#93c5fd" if THEME_IS_LIGHT else "#3b82f6"}; border-bottom:2px solid {selected_theme["blue"]}; }}'
        f'tbody tr.sub-row td:first-child {{ background:{"#d6e6ff" if THEME_IS_LIGHT else "#1b3b61"} !important; color:{"#1e3a8a" if THEME_IS_LIGHT else "#93c5fd"} !important; font-weight:900 !important; }}'
        f'tbody tr.gt-inline-row td {{ background:{gt_bg}; color:{gt_fg}; font-weight:900 !important; border-top:2px solid {selected_theme["blue"]}; border-bottom:2px solid {selected_theme["blue"]}; }}'
        f'tbody tr.gt-inline-row td:first-child {{ background:{gt_bg} !important; }}'
        f'tfoot tr.gt-row td {{ position:sticky; bottom:0; z-index:4; background:{gt_bg} !important; color:{gt_fg} !important; font-weight:900 !important; text-align:center !important; vertical-align:middle !important; padding:10px 12px; border-top:2.5px solid {selected_theme["blue"]}; border-right:1px solid {pal["border"]}; white-space:nowrap; }}'
        f'</style></head><body>'
        f'<div class="tbl-shell">'
        f'<div class="tbl-bar">'
        f'<input type="text" class="tbl-search" id="tblSearch" placeholder="🔍 Live filter (Branch, RO, Route, Vendor)..." />'
        f'<div class="tbl-meta"><span id="tblCount">Showing {shown_cnt:,} of {total_all_rows:,}</span>'
        f'<button class="tbl-btn" id="tblCompactBtn" title="Toggle Compact / Normal row height">⊟ Compact</button>'
        f'<button class="tbl-btn" id="tblCopyBtn" title="Copy visible table for Excel">📋 Copy</button>'
        f'<button class="tbl-btn" id="tblCsvBtn" title="Download visible filtered rows">📥 CSV</button></div>'
        f'</div>'
        f'<div class="tbl-wrap"><table id="dynTable"><thead><tr>{headers}</tr></thead><tbody>{"".join(rows_html)}</tbody>{tfoot_html}</table></div>'
        f'</div>'
        f'<script>{js_script}</script>'
        f'</body></html>'
    )
    st.components.v1.html(doc, height=actual_h + 50, scrolling=False)
    if len(df_in) > max_rows:
        st.caption(f"Showing first {max_rows:,} of {len(df_in):,} rows for smooth performance. Download Excel for all rows.")

def _sort_ops_window_df(df):
    """Sort strictly by Origin RO (A->Z), Route Path (A->Z), Legwise (A->Z), and Remark (Z->A)."""
    if df is None or df.empty:
        return df
    out = df.copy()
    sort_cols = []
    ascending_flags = []

    if 'Route Path' in out.columns:
        out['_s_route'] = out['Route Path'].fillna('').astype(str).str.strip().str.upper()
        sort_cols.append('_s_route')
        ascending_flags.append(True)

    if 'Legwise' in out.columns:
        out['_s_leg_num'] = extract_leg_num_val(out['Legwise'])
        out['_s_leg_txt'] = out['Legwise'].fillna('').astype(str).str.strip().str.upper()
        sort_cols.extend(['_s_leg_num', '_s_leg_txt'])
        ascending_flags.extend([True, True])

    dt_col_w = 'MCD_StartDate' if 'MCD_StartDate' in out.columns else ('Date' if 'Date' in out.columns else None)
    if dt_col_w:
        out['_s_dt'] = pd.to_datetime(out[dt_col_w], dayfirst=True, errors='coerce')
        sort_cols.append('_s_dt')
        ascending_flags.append(False)

    remark_sort_col = 'Remark' if 'Remark' in out.columns else ('_OpsRemarkOutcome' if '_OpsRemarkOutcome' in out.columns else None)
    if remark_sort_col:
        out['_s_remark'] = out[remark_sort_col].fillna('').astype(str).str.strip().str.upper()
        sort_cols.append('_s_remark')
        ascending_flags.append(False)

    if sort_cols:
        out = out.sort_values(by=sort_cols, ascending=ascending_flags, kind='mergesort', na_position='last')

    drop_helpers = [c for c in ['_s_ro', '_s_route', '_s_leg_num', '_s_leg_txt', '_s_dt', '_s_remark'] if c in out.columns]
    if drop_helpers:
        out = out.drop(columns=drop_helpers)
    return out.reset_index(drop=True)

def _ops_window_semantic_palette():
    """Clean semantic palette: crisp accents on status & count cells, neutral data rows."""
    if THEME_IS_LIGHT:
        return {
            'row_even': '#ffffff', 'row_odd': '#f8fafc', 'text': '#1e293b', 'border': '#e2e8f0',
            'header_bg': '#eef2f7', 'header_text': '#0f172a',
            'num_bg': '#eff6ff', 'num_fg': '#1e3a8a',
            'good': ('#ecfdf5', '#065f46', '#10b981'),
            'soft_bad': ('#fff1f2', '#9f1239', '#fb7185'),
            'bad': ('#fef2f2', '#991b1b', '#ef4444'),
            'warn': ('#fffbeb', '#92400e', '#f59e0b'),
            'recover': ('#f5f3ff', '#5b21b6', '#8b5cf6'),
            'neutral': ('#f1f5f9', '#475569', '#94a3b8')
        }
    return {
        'row_even': selected_theme['card1'], 'row_odd': selected_theme['card2'],
        'text': selected_theme['text'], 'border': selected_theme['line'],
        'header_bg': selected_theme['navy800'], 'header_text': selected_theme['text'],
        'num_bg': 'rgba(59,130,246,.16)', 'num_fg': '#93c5fd',
        'good': ('rgba(16,185,129,.16)', '#6ee7b7', '#10b981'),
        'soft_bad': ('rgba(244,63,94,.16)', '#fda4af', '#f43f5e'),
        'bad': ('rgba(239,68,68,.18)', '#fca5a5', '#ef4444'),
        'warn': ('rgba(245,158,11,.16)', '#fde68a', '#f59e0b'),
        'recover': ('rgba(139,92,246,.18)', '#ddd6fe', '#8b5cf6'),
        'neutral': ('rgba(148,163,184,.12)', selected_theme['muted'], '#64748b')
    }


def build_ops_window_excel_bytes(breakdown_df, raw_df, report_title):
    """Build a clean 2-sheet Excel workbook (Route_Leg_Breakdown + Detailed_Raw_Trips)."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        wb = writer.book
        title_fmt = wb.add_format({'bold': True, 'font_size': 15, 'font_color': '#FFFFFF', 'bg_color': '#0F2942', 'valign': 'vcenter'})
        sub_fmt = wb.add_format({'font_color': '#475569', 'italic': True, 'bg_color': '#EDF2F7', 'valign': 'vcenter', 'font_size': 10})
        head_fmt = wb.add_format({'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#1B365D', 'border': 1, 'border_color': '#CBD5E1', 'align': 'center', 'valign': 'vcenter', 'text_wrap': True})
        even_fmt = wb.add_format({'bg_color': '#FFFFFF', 'font_color': '#1E293B', 'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter'})
        odd_fmt = wb.add_format({'bg_color': '#F8FAFC', 'font_color': '#1E293B', 'border': 1, 'border_color': '#E2E8F0', 'align': 'center', 'valign': 'vcenter'})
        num_fmt = wb.add_format({'bg_color': '#EFF6FF', 'font_color': '#1E3A8A', 'bold': True, 'border': 1, 'border_color': '#BFDBFE', 'align': 'center', 'valign': 'vcenter', 'num_format': '#,##0'})

        pill_fmts = {
            'good': wb.add_format({'bg_color': '#ECFDF5', 'font_color': '#065F46', 'bold': True, 'border': 1, 'border_color': '#A7F3D0', 'align': 'center', 'valign': 'vcenter'}),
            'bad': wb.add_format({'bg_color': '#FEF2F2', 'font_color': '#991B1B', 'bold': True, 'border': 1, 'border_color': '#FECACA', 'align': 'center', 'valign': 'vcenter'}),
            'soft_bad': wb.add_format({'bg_color': '#FFF1F2', 'font_color': '#9F1239', 'bold': True, 'border': 1, 'border_color': '#FECDD3', 'align': 'center', 'valign': 'vcenter'}),
            'warn': wb.add_format({'bg_color': '#FFFBEB', 'font_color': '#92400E', 'bold': True, 'border': 1, 'border_color': '#FDE68A', 'align': 'center', 'valign': 'vcenter'}),
            'recover': wb.add_format({'bg_color': '#F5F3FF', 'font_color': '#5B21B6', 'bold': True, 'border': 1, 'border_color': '#DDD6FE', 'align': 'center', 'valign': 'vcenter'}),
            'neutral': wb.add_format({'bg_color': '#F1F5F9', 'font_color': '#475569', 'bold': True, 'border': 1, 'border_color': '#CBD5E1', 'align': 'center', 'valign': 'vcenter'})
        }

        def tone_for(text):
            s = str(text).lower()
            if 'ontime dep, ontime arr' in s:
                return 'good'
            if 'late dep, late arr' in s or 'no dep' in s:
                return 'bad'
            if 'ontime dep, late arr' in s:
                return 'soft_bad'
            if 'late dep, ontime arr' in s:
                return 'recover'
            if 'in-transit' in s or 'missing' in s:
                return 'warn'
            return 'neutral'

        for s_name, df_src in [('Route_Leg_Breakdown', breakdown_df), ('Detailed_Raw_Trips', raw_df)]:
            frame = df_src.copy() if isinstance(df_src, pd.DataFrame) and not df_src.empty else pd.DataFrame({'Status': ['No matching records.']})
            frame = frame.reset_index(drop=True)
            ws = wb.add_worksheet(s_name)
            writer.sheets[s_name] = ws
            ncols = max(len(frame.columns), 1)
            ws.merge_range(0, 0, 0, ncols - 1, report_title, title_fmt)
            ws.merge_range(1, 0, 1, ncols - 1, f"{s_name.replace('_', ' ')} · Origin RO (A→Z), Route Path (A→Z), Legwise (A→Z), Remark (Z→A) · {get_ist_now():%d %b %Y, %I:%M %p} IST", sub_fmt)
            ws.set_row(0, 28)
            ws.set_row(1, 20)
            ws.set_row(2, 28)

            for ci, col in enumerate(frame.columns):
                ws.write(2, ci, str(col), head_fmt)

            for ri, (_, row) in enumerate(frame.iterrows(), start=3):
                is_even = (ri - 3) % 2 == 0
                base_fmt = even_fmt if is_even else odd_fmt
                row_remark = str(row.get('Remark', ''))
                for ci, col in enumerate(frame.columns):
                    val = row[col]
                    if isinstance(val, np.generic):
                        val = val.item()
                    if val is None or (not isinstance(val, (list, dict)) and pd.isna(val)):
                        val = ''
                    c_low = str(col).lower()
                    fmt = base_fmt
                    if col == 'Remark':
                        fmt = pill_fmts[tone_for(val)]
                    elif col == 'Ontime Dep, Ontime Arr':
                        pct = parse_pct_from_str(str(val))
                        fmt = pill_fmts['good'] if (pct is not None and pct >= 70) else (pill_fmts['warn'] if (pct is not None and pct >= 40) else pill_fmts['bad'])
                    elif 'remark %' in c_low:
                        fmt = pill_fmts[tone_for(row_remark)]
                    elif isinstance(val, (int, float)) and not isinstance(val, bool):
                        fmt = num_fmt

                    if isinstance(val, (int, float)) and not isinstance(val, bool):
                        ws.write_number(ri, ci, val, fmt)
                    else:
                        ws.write(ri, ci, str(val), fmt)
                ws.set_row(ri, 22)

            for ci, col in enumerate(frame.columns):
                vals = frame[col].fillna('').astype(str).tolist()
                max_len = max([len(str(col))] + [min(len(v), 52) for v in vals]) + 3
                ws.set_column(ci, ci, min(max(max_len, 12), 40))
            ws.autofilter(2, 0, len(frame) + 2, ncols - 1)
            ws.freeze_panes(3, 0)
            ws.set_landscape()
            ws.fit_to_pages(1, 0)
            ws.repeat_rows(2)
            ws.set_margins(0.25, 0.25, 0.35, 0.35)
    return buffer.getvalue()

def render_ops_window_remark_gauges(base_scope_df, active_remarks, gauge_context, remark_state_key, available_remarks):
    """Render Remark-wise gauges in exact sequence; double-clicking any gauge filters the tables below in-place."""
    scope_total = len(base_scope_df)
    counts = base_scope_df['_OpsRemarkOutcome'].value_counts().to_dict() if not base_scope_df.empty else {}

    primary_sequence = [
        ('Ontime Dep, Ontime Arr', '#16a34a', '#f0fdf4', '#bbf7d0', '🟢'),
        ('Ontime Dep, Late Arr', '#f43f5e', '#fff1f2', '#fecdd3', '🌸'),
        ('Late Dep, Late Arr', '#dc2626', '#fef2f2', '#fecaca', '🔴'),
        ('Late Dep, Ontime Arr', '#8b5cf6', '#f5f3ff', '#ddd6fe', '🟣'),
    ]
    extra_sequence = [
        ('Late Dep, In-Transit', '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
        ('Ontime Dep, In-Transit', '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
        ('Missing Schedule', '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
        ('No Departure', '#dc2626', '#fef2f2', '#fecaca', '🔴'),
        ('In-Transit', '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
        ('Other', '#64748b', '#f8fafc', '#e2e8f0', '⚪'),
    ]

    items = list(primary_sequence)
    for item in extra_sequence:
        if int(counts.get(item[0], 0)) > 0:
            items.append(item)

    if THEME_IS_LIGHT:
        track_c, text_c, muted_c = '#e2e8f0', '#0f172a', '#475569'
    else:
        track_c, text_c, muted_c = 'rgba(148,163,184,.22)', selected_theme['text'], selected_theme['muted']

    # Hidden Streamlit trigger buttons so double-clicking any gauge updates the tables below in-place
    def _pick_remark_from_gauge(chosen_label):
        if chosen_label in available_remarks:
            st.session_state[remark_state_key] = [chosen_label]

    st.markdown("""
    <style>
    .st-key-ops_gauge_triggers_box {
        position: fixed !important; left: -9999px !important; top: -9999px !important;
        width: 0px !important; height: 0px !important; max-height: 0px !important;
        overflow: hidden !important; opacity: 0 !important; margin: 0 !important; padding: 0 !important;
        pointer-events: none !important;
    }
    </style>
    """, unsafe_allow_html=True)
    try:
        _ops_t_box = st.container(key="ops_gauge_triggers_box")
    except TypeError:
        _ops_t_box = st.container()
    with _ops_t_box:
        for idx, (label, _, _, _, _) in enumerate(items):
            st.button(
                f"__OPS_GPICK__{label}",
                key=f"ops_win_gpick_{idx}_{re.sub(r'[^A-Za-z0-9]+', '_', label)}",
                on_click=_pick_remark_from_gauge,
                args=(label,)
            )

    base_url_json = json.dumps(get_overall_issue_query_url(), ensure_ascii=True).replace('</', '<\\/')
    token = create_ops_remark_access_token(st.session_state.get('username', ''))

    cards = []
    for label, color, light_bg, light_border, icon in items:
        cnt = int(counts.get(label, 0))
        pct = (cnt / scope_total * 100.0) if scope_total else 0.0
        dash = 201.06 * min(100.0, max(0.0, pct)) / 100.0
        bg = light_bg if THEME_IS_LIGHT else selected_theme['card1']
        border = light_border if THEME_IS_LIGHT else selected_theme['line']
        is_active = label in active_remarks
        ring_css = f'box-shadow: 0 0 0 2.5px {color}, 0 8px 20px rgba(15,23,42,.10);' if is_active else 'box-shadow: 0 4px 14px rgba(15,23,42,.05);'

        params = {
            'ops_raw': '1',
            'ops_auth': token,
            'ops_outcome': label,
            'ops_start': gauge_context.get('start', ''),
            'ops_end': gauge_context.get('end', ''),
            'ops_zone': gauge_context.get('zone', 'ALL'),
            'ops_ro': gauge_context.get('ro', 'ALL'),
            'ops_route': gauge_context.get('route', 'ALL'),
            'ops_vendor': gauge_context.get('vendor', 'ALL'),
            'ops_search': gauge_context.get('search', '')
        }
        params_json = json.dumps(params, ensure_ascii=True).replace('</', '<\\/')

        cards.append(
            f'<div class="rm-card" role="button" tabindex="0" title="Double-click to filter {html_module.escape(label)} below" '
            f'data-label="{html_module.escape(label, quote=True)}" '
            f'data-params="{html_module.escape(params_json, quote=True)}" data-base="{html_module.escape(base_url_json, quote=True)}" '
            f'style="background:{bg};border-color:{border};{ring_css}">'
            f'<div class="rm-label">{icon} {html_module.escape(label)}</div>'
            f'<svg viewBox="0 0 180 108" role="img" aria-label="{pct:.1f} percent">'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{track_c}" stroke-width="13" stroke-linecap="round" pathLength="201.06"/>'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{color}" stroke-width="13" stroke-linecap="round" stroke-dasharray="{dash:.2f} 201.06" pathLength="201.06"/>'
            f'<text x="90" y="75" text-anchor="middle" font-size="27" font-weight="850" fill="{text_c}">{pct:.1f}%</text>'
            f'<text x="90" y="99" text-anchor="middle" font-size="14" font-weight="800" fill="{color}">{cnt:,} trips</text>'
            f'</svg>'
            f'<div class="rm-sub">out of <strong>{scope_total:,}</strong> trips</div>'
            f'<div class="rm-hint">Double-click to filter below</div>'
            f'</div>'
        )

    rows = (len(cards) + 3) // 4
    height_px = rows * 198 + 16
    html_doc = (
        f'<!doctype html><html><head><meta charset="utf-8"><style>'
        f'* {{ box-sizing:border-box; }}'
        f'body {{ margin:0; padding:3px 2px; font-family:Inter,system-ui,-apple-system,Arial,sans-serif; background:transparent; color:{text_c}; user-select:none; }}'
        f'.grid {{ display:grid; grid-template-columns:repeat(4,minmax(170px,1fr)); gap:12px; }}'
        f'.rm-card {{ border:1px solid; border-radius:15px; padding:10px 10px 8px; text-align:center; cursor:pointer; transition:transform .14s ease, box-shadow .14s ease; }}'
        f'.rm-card:hover {{ transform:translateY(-2px); box-shadow:0 10px 22px rgba(15,23,42,.12) !important; }}'
        f'.rm-card:active {{ transform:translateY(0) scale(.99); }}'
        f'.rm-label {{ font-size:12.5px; font-weight:800; color:{text_c}; min-height:22px; display:flex; align-items:center; justify-content:center; }}'
        f'svg {{ display:block; width:min(100%,180px); height:auto; margin:0 auto; overflow:visible; }}'
        f'.rm-sub {{ font-size:11.5px; font-weight:600; color:{muted_c}; margin-top:2px; }}'
        f'.rm-sub strong {{ color:{text_c}; font-weight:800; }}'
        f'.rm-hint {{ font-size:10.5px; font-weight:650; color:{selected_theme["blue"]}; margin-top:3px; opacity:.82; }}'
        f'.rm-card:hover .rm-hint {{ opacity:1; text-decoration:underline; }}'
        f'@media(max-width:960px) {{ .grid {{ grid-template-columns:repeat(2,minmax(150px,1fr)); }} }}'
        f'@media(max-width:520px) {{ .grid {{ grid-template-columns:1fr; }} }}'
        f'</style></head><body><div class="grid">{"".join(cards)}</div><script>'
        f'function filterGaugeBelow(card) {{'
        f'  const targetLabel = "__OPS_GPICK__" + card.dataset.label;'
        f'  try {{'
        f'    const btns = window.parent.document.querySelectorAll("button");'
        f'    for (const b of btns) {{'
        f'      if ((b.innerText || b.textContent || "").trim() === targetLabel) {{'
        f'        b.click();'
        f'        return;'
        f'      }}'
        f'    }}'
        f'  }} catch (e) {{}}'
        f'  try {{'
        f'    const base = JSON.parse(card.dataset.base) || document.referrer || window.location.href;'
        f'    const target = new URL(base);'
        f'    Object.entries(JSON.parse(card.dataset.params)).forEach(([k, v]) => {{'
        f'      if (v !== "" && v !== null && v !== undefined) target.searchParams.set(k, v);'
        f'      else target.searchParams.delete(k);'
        f'    }});'
        f'    window.top.location.href = target.toString();'
        f'  }} catch (err) {{'
        f'    const base = JSON.parse(card.dataset.base) || document.referrer || window.location.href;'
        f'    const target = new URL(base);'
        f'    Object.entries(JSON.parse(card.dataset.params)).forEach(([k, v]) => {{'
        f'      if (v !== "" && v !== null && v !== undefined) target.searchParams.set(k, v);'
        f'      else target.searchParams.delete(k);'
        f'    }});'
        f'    window.open(target.toString(), "_blank", "noopener,noreferrer");'
        f'  }}'
        f'}}'
        f'document.querySelectorAll(".rm-card").forEach((card) => {{'
        f'  card.addEventListener("dblclick", (e) => {{ e.preventDefault(); filterGaugeBelow(card); }});'
        f'  card.addEventListener("keydown", (e) => {{ if (e.key === "Enter") {{ e.preventDefault(); filterGaugeBelow(card); }} }});'
        f'}});'
        f'</script></body></html>'
    )
    st.components.v1.html(html_doc, height=height_px, scrolling=False)

def render_ops_remark_raw_window(data, query):
    """Full-width new-window view for Operations Remark-wise raw trips."""
    outcome_label = query.get('ops_outcome', 'Ontime Dep, Ontime Arr') or 'Ontime Dep, Ontime Arr'
    icon_lookup = {label: icon for label, _, icon in OPS_REMARK_OUTCOME_LABELS}

    # Hide left sidebar by default for full-width tables, with 1-click button to show & switch modules
    if "ops_win_hide_sidebar" not in st.session_state:
        st.session_state["ops_win_hide_sidebar"] = True

    def _toggle_ops_win_sidebar():
        st.session_state["ops_win_hide_sidebar"] = not st.session_state.get("ops_win_hide_sidebar", True)

    if st.session_state.get("ops_win_hide_sidebar", True):
        st.markdown("""
        <style>
        [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] { display: none !important; }
        [data-testid="stMainBlockContainer"], .block-container {
            max-width: 99% !important;
            padding-left: 1.4rem !important;
            padding-right: 1.4rem !important;
            padding-top: 1.1rem !important;
        }
        </style>
        """, unsafe_allow_html=True)

    df_source = data.get('Legwise_Processed_Data', pd.DataFrame()).copy()
    if df_source.empty:
        st.warning("No processed Operations data available.")
        return

    if not st.session_state.get('all_vendors', True):
        df_source = filter_df_by_user_vendors(df_source, 'VendorName')

    if '_OpsRemarkOutcome' not in df_source.columns:
        df_source['_OpsRemarkOutcome'] = ops_remark_outcome_series(df_source)

    # Apply Date from parent window; Zone, RO, Route, Vendor, Search stay switchable below!
    scoped = df_source.copy()
    start_str = query.get('ops_start', '').strip()
    end_str = query.get('ops_end', '').strip()
    if start_str and end_str and 'MCD_StartDate' in scoped.columns:
        try:
            sd = datetime.date.fromisoformat(start_str)
            ed = datetime.date.fromisoformat(end_str)
            if sd > ed:
                sd, ed = ed, sd
            parsed_d = pd.to_datetime(scoped['MCD_StartDate'], dayfirst=True, errors='coerce')
            scoped = scoped[(parsed_d.dt.date >= sd) & (parsed_d.dt.date <= ed)].copy()
        except Exception:
            pass

    # Seed initial Zone / RO / Route / Vendor / Search from parent query params (user can freely change them!)
    init_sig = (
        outcome_label, start_str, end_str,
        query.get('ops_zone', 'ALL'), query.get('ops_ro', 'ALL'),
        query.get('ops_route', 'ALL'), query.get('ops_leg', 'ALL'), query.get('ops_vendor', 'ALL')
    )
    if st.session_state.get("_ops_win_seed_sig") != init_sig:
        st.session_state["_ops_win_seed_sig"] = init_sig
        st.session_state["ops_win_zone"] = query.get('ops_zone', 'ALL').strip() or "ALL"
        st.session_state["ops_win_ro"] = query.get('ops_ro', 'ALL').strip() or "ALL"
        st.session_state["ops_win_route"] = query.get('ops_route', 'ALL').strip() or "ALL"
        st.session_state["ops_win_leg"] = query.get('ops_leg', 'ALL').strip() or "ALL"
        st.session_state["ops_win_vendor"] = query.get('ops_vendor', 'ALL').strip() or "ALL"
        st.session_state["ops_win_search"] = query.get('ops_search', '').strip()

    available_remarks = sorted(
        set(scoped['_OpsRemarkOutcome'].dropna().astype(str).unique().tolist())
        | {'Ontime Dep, Ontime Arr', 'Ontime Dep, Late Arr', 'Late Dep, Late Arr', 'Late Dep, Ontime Arr'},
        reverse=True
    )
    default_remarks = [outcome_label] if outcome_label in available_remarks else available_remarks
    remark_state_key = f"ops_win_remark_{re.sub(r'[^A-Za-z0-9]+', '_', outcome_label)}"
    if remark_state_key not in st.session_state:
        st.session_state[remark_state_key] = default_remarks

    def _reset_ops_win_filters():
        st.session_state[remark_state_key] = default_remarks
        st.session_state["ops_win_zone"] = "ALL"
        st.session_state["ops_win_ro"] = "ALL"
        st.session_state["ops_win_route"] = "ALL"
        st.session_state["ops_win_leg"] = "ALL"
        st.session_state["ops_win_vendor"] = "ALL"
        st.session_state["ops_win_search"] = ""

    # Top Header Row with Sidebar Show/Hide Toggle Button
    hdr_l, hdr_r = st.columns([5.2, 1.1])
    with hdr_r:
        toggle_lbl = "☰ Show Left Panel" if st.session_state.get("ops_win_hide_sidebar", True) else "✕ Hide Left Panel"
        st.button(toggle_lbl, key="ops_win_sidebar_toggle", width="stretch", on_click=_toggle_ops_win_sidebar)

    # Sticky Dynamic Filter Strip (Remark + Switchable Zone + RO + Route + Vendor + Search)
    with st.container():
        st.markdown('<div class="pbi-sticky-anchor"></div>', unsafe_allow_html=True)
        r1_rem, r1_btn = st.columns([5.3, 0.7])
        selected_remarks = r1_rem.multiselect(
            "Filter Remark (Z → A):",
            options=available_remarks,
            key=remark_state_key,
            placeholder="All Remarks (select one or more)..."
        )
        r1_btn.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        r1_btn.button("↺ Reset", key="ops_win_reset_btn", width="stretch", on_click=_reset_ops_win_filters)

        # Base scope BEFORE Remark filter (Zone & RO are fully switchable across all records in date range)
        base_scope_df = scoped.copy()
        fc_z, fc1, fc2, fc_l, fc3, fc4 = st.columns([0.85, 0.9, 1.3, 0.85, 1.1, 1.3])

        zone_opts = ["ALL"] + sorted(
            z for z in base_scope_df['Zone'].dropna().astype(str).str.strip().unique().tolist()
            if z and z.upper() not in ("NAN", "NONE")
        ) if 'Zone' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ops_win_zone") not in zone_opts:
            st.session_state["ops_win_zone"] = "ALL"
        sel_zone_local = fc_z.selectbox("Zone:", zone_opts, key="ops_win_zone")
        if sel_zone_local != "ALL" and 'Zone' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Zone'].fillna('').astype(str).str.strip().eq(sel_zone_local)].copy()

        ro_opts = ["ALL"] + sorted(base_scope_df['Origin RO'].dropna().astype(str).unique().tolist()) if 'Origin RO' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ops_win_ro") not in ro_opts:
            st.session_state["ops_win_ro"] = "ALL"
        sel_ro_local = fc1.selectbox("RO:", ro_opts, key="ops_win_ro")
        if sel_ro_local != "ALL" and 'Origin RO' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Origin RO'].astype(str).eq(sel_ro_local)].copy()

        rt_opts = ["ALL"] + sorted(base_scope_df['Route Path'].dropna().astype(str).unique().tolist()) if 'Route Path' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ops_win_route") not in rt_opts:
            st.session_state["ops_win_route"] = "ALL"
        sel_rt_local = fc2.selectbox("Route:", rt_opts, key="ops_win_route")
        if sel_rt_local != "ALL" and 'Route Path' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Route Path'].astype(str).eq(sel_rt_local)].copy()

        leg_raw_vals = [v for v in base_scope_df['Legwise'].dropna().astype(str).str.strip().unique().tolist() if v] if 'Legwise' in base_scope_df.columns else []
        leg_opts = ["ALL"] + sorted(leg_raw_vals, key=lambda x: (int(re.search(r'(\d+)', x).group(1)) if re.search(r'(\d+)', x) else 999, x))
        if st.session_state.get("ops_win_leg") not in leg_opts:
            st.session_state["ops_win_leg"] = "ALL"
        sel_leg_local = fc_l.selectbox("Legwise:", leg_opts, key="ops_win_leg")
        if sel_leg_local != "ALL" and 'Legwise' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Legwise'].astype(str).str.strip().eq(sel_leg_local)].copy()

        ven_opts = ["ALL"] + sorted(base_scope_df['VendorName'].dropna().astype(str).unique().tolist()) if 'VendorName' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ops_win_vendor") not in ven_opts:
            st.session_state["ops_win_vendor"] = "ALL"
        sel_ven_local = fc3.selectbox("Vendor:", ven_opts, key="ops_win_vendor")
        if sel_ven_local != "ALL" and 'VendorName' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['VendorName'].astype(str).eq(sel_ven_local)].copy()

        local_search = fc4.text_input("Search Vehicle, CD No, Branch:", key="ops_win_search").strip()
        if local_search:
            l_mask = base_scope_df.astype(str).apply(lambda c: c.str.contains(local_search, case=False, regex=False, na=False)).any(axis=1)
            base_scope_df = base_scope_df[l_mask].copy()

        active_remarks = selected_remarks if selected_remarks else available_remarks
        view_df = base_scope_df[base_scope_df['_OpsRemarkOutcome'].isin(active_remarks)].copy()

        # Active Filter Chips
        chips = []
        if start_str and end_str:
            chips.append(f'<span class="pbi-chip">📅 {html_module.escape(start_str)} to {html_module.escape(end_str)}</span>')
        if selected_remarks:
            rem_chip = ', '.join(selected_remarks[:2]) + (f' +{len(selected_remarks) - 2} more' if len(selected_remarks) > 2 else '')
            chips.append(f'<span class="pbi-chip">Remark: {html_module.escape(rem_chip)}</span>')
        else:
            chips.append('<span class="pbi-chip">Remark: ALL</span>')
        for lbl, val in [('Zone', sel_zone_local), ('RO', sel_ro_local), ('Route', sel_rt_local), ('Legwise', sel_leg_local), ('Vendor', sel_ven_local)]:
            if val != 'ALL':
                chips.append(f'<span class="pbi-chip">{lbl}: {html_module.escape(val)}</span>')
        if local_search:
            chips.append(f'<span class="pbi-chip">🔍 “{html_module.escape(local_search)}”</span>')
        st.markdown(
            f'<div class="pbi-chip-bar"><span class="pbi-chip-title">Filters</span>{"".join(chips)}</div>',
            unsafe_allow_html=True
        )

    # Clean Direct Page Title (No fancy words)
    if len(active_remarks) == 1:
        title_label = active_remarks[0]
        title_icon = icon_lookup.get(title_label, '📄')
    elif len(active_remarks) == len(available_remarks):
        title_label = "All Remarks"
        title_icon = "📊"
    else:
        title_label = f"{len(active_remarks)} Remarks"
        title_icon = "🎯"
    with hdr_l:
        st.markdown(f"<h2 style='margin:0'>{title_icon} {html_module.escape(title_label)}</h2>", unsafe_allow_html=True)

    # Remark-wise Gauges in exact sequence; double-click any gauge to update tables below
    win_gauge_context = {
        'start': start_str,
        'end': end_str,
        'zone': sel_zone_local,
        'ro': sel_ro_local,
        'route': sel_rt_local,
        'vendor': sel_ven_local,
        'search': local_search
    }
    render_ops_window_remark_gauges(base_scope_df, active_remarks, win_gauge_context, remark_state_key, available_remarks)

    if view_df.empty:
        st.info("No raw trips match the selected filters.")
        return

    match_cnt = len(view_df)

    # =========================================================
    # 1. ROUTE & LEG BREAKDOWN (Total Trips + Ontime Dep, Ontime Arr + Remark + Remark % (Count))
    # Sorted: Origin RO (A->Z), Route Path (A->Z), Legwise (A->Z), Remark (Z->A)
    # =========================================================
    view_df = ensure_route_pair_col(view_df, 'Route Path')
    base_scope_df = ensure_route_pair_col(base_scope_df, 'Route Path')
    leg_keys = [c for c in ['Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs'] if c in view_df.columns]
    pivot_cols = leg_keys + (['Remark'] if 'Remark' in view_df.columns else [])
    narrowed_df = view_df.copy()

    if leg_keys and not view_df.empty:
        st.markdown("### 📊 Route & Leg Breakdown")

        leg_totals = base_scope_df.groupby(leg_keys, dropna=False).agg(
            Total_Trips=('_OpsRemarkOutcome', 'size'),
            OO_Trips=('_OpsRemarkOutcome', lambda s: int((s == 'Ontime Dep, Ontime Arr').sum()))
        ).reset_index()

        pivot_df = view_df.groupby(pivot_cols, dropna=False).size().reset_index(name='_Match_Cnt')
        pivot_df = pivot_df.merge(leg_totals, on=leg_keys, how='left')
        pivot_df['Total_Trips'] = pivot_df['Total_Trips'].fillna(pivot_df['_Match_Cnt']).astype(int)
        pivot_df['OO_Trips'] = pivot_df['OO_Trips'].fillna(0).astype(int)

        pivot_df['Ontime Dep, Ontime Arr'] = [
            format_pct_cnt(oo, tot) for oo, tot in zip(pivot_df['OO_Trips'], pivot_df['Total_Trips'])
        ]
        pivot_df['Remark % (Count)'] = [
            format_pct_cnt(mc, tot) for mc, tot in zip(pivot_df['_Match_Cnt'], pivot_df['Total_Trips'])
        ]
        pivot_df = pivot_df.rename(columns={'Total_Trips': 'Total Trips'})
        final_piv_cols = leg_keys + ['Total Trips', 'Ontime Dep, Ontime Arr'] + (['Remark'] if 'Remark' in pivot_df.columns else []) + ['Remark % (Count)']
        pivot_df = _sort_ops_window_df(pivot_df[final_piv_cols])

        render_centered_html_table(pivot_df, height=480)

        drill_labels = ["Show All Matching Trips"] + [
            f"{r.get('Origin RO', '')} | {r.get('Route Path', '')} | {r.get('Legwise', '')} | {r.get('Remark', '')} ({r.get('Remark % (Count)', '')})"
            for _, r in pivot_df.iterrows()
        ]
        chosen_drill = st.selectbox("🎯 Narrow Raw Trips by Route & Leg:", drill_labels, key="ops_win_drill_select")
        if chosen_drill != "Show All Matching Trips":
            p_idx = drill_labels.index(chosen_drill) - 1
            if 0 <= p_idx < len(pivot_df):
                chosen_p = pivot_df.iloc[p_idx]
                for pc in pivot_cols:
                    narrowed_df = narrowed_df[narrowed_df[pc].fillna('').astype(str).eq(str(chosen_p[pc]))].copy()
    else:
        pivot_df = pd.DataFrame()

    # =========================================================
    # 2. DETAILED RAW TRIP RECORDS
    # Sorted: Origin RO (A->Z), Route Path (A->Z), Legwise (A->Z), Remark (Z->A)
    # =========================================================
    raw_clean = clean_dataframe_for_excel(
        narrowed_df.drop(columns=['_OpsRemarkOutcome'], errors='ignore'),
        sheet_type="ops_raw",
        preserve_order=True
    )
    excel_lead_cols = [
        'Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'Remark',
        'MCD_StartDate', 'Scheduled Departure Time', 'Actual Departure Time',
        'Scheduled Arrival Time', 'Actual Arrival Time',
        'Scheduled Halting', 'Actual Halting',
        'VendorName', 'VehicleNo', 'MasterCDNo', 'RouteCode'
    ]
    ordered_raw_cols = [c for c in excel_lead_cols if c in raw_clean.columns] + [c for c in raw_clean.columns if c not in excel_lead_cols]
    raw_clean = raw_clean[ordered_raw_cols]
    raw_clean = _sort_ops_window_df(raw_clean)

    st.markdown(f"### 📄 Detailed Raw Trip Records ({len(raw_clean):,} rows)")
    if raw_clean.empty:
        st.info("No records match the selected filters.")
        return

    render_centered_html_table(raw_clean, height=580)

    # 2-Sheet Formatted Excel Export (Route_Leg_Breakdown + Detailed_Raw_Trips)
    excel_title = f"Operations Report · {title_label}"
    excel_bytes = build_ops_window_excel_bytes(pivot_df, raw_clean, excel_title)

    safe_name = re.sub(r'[^A-Za-z0-9_-]+', '_', title_label).strip('_') or 'Remark_Raw'
    st.download_button(
        f"📥 Download {title_label} Report (Excel)",
        data=excel_bytes,
        file_name=f"Ops_{safe_name}_Report_{get_ist_now():%d_%b_%Y}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
        key="ops_win_download_btn"
    )
# === [MODULE_END: Operations Summary (Gauges & Raw Window)] ===

# === [MODULE_START: Vendor Performance (Gauges & Raw Window)] ===
def render_vendor_perf_gauges_open_window(ven_counts, ven_total, gauge_context):
    """Render Vendor Arrival Performance gauges on main page; double-clicking opens full-width ven_raw=1 window."""
    items = [
        ('Ontime Arrival', int(ven_counts.get('Ontime Arrival', 0)), '#16a34a', '#f0fdf4', '#bbf7d0', '🟢'),
        ('Late Arrival', int(ven_counts.get('Late Arrival', 0)), '#dc2626', '#fef2f2', '#fecaca', '🔴'),
        ('In-Transit', int(ven_counts.get('In-Transit', 0)), '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
    ]
    if int(ven_counts.get('Missing Schedule', 0)) > 0:
        items.append(('Missing Schedule', int(ven_counts.get('Missing Schedule', 0)), '#8b5cf6', '#f5f3ff', '#ddd6fe', '🟣'))

    track_c = '#e2e8f0' if THEME_IS_LIGHT else 'rgba(148,163,184,.22)'
    text_c = '#0f172a' if THEME_IS_LIGHT else selected_theme['text']
    muted_c = '#475569' if THEME_IS_LIGHT else selected_theme['muted']

    base_url_json = json.dumps(get_overall_issue_query_url(), ensure_ascii=True).replace('</', '<\\/')
    token = create_vendor_perf_access_token(st.session_state.get('username', ''))

    cards = []
    for label, cnt, color, light_bg, light_border, icon in items:
        pct = (cnt / ven_total * 100.0) if ven_total else 0.0
        dash = 201.06 * min(100.0, max(0.0, pct)) / 100.0
        bg = light_bg if THEME_IS_LIGHT else selected_theme['card1']
        border = light_border if THEME_IS_LIGHT else selected_theme['line']
        params = {
            'ven_raw': '1',
            'ven_auth': token,
            'ven_status': label,
            'ven_start': gauge_context.get('start', ''),
            'ven_end': gauge_context.get('end', ''),
            'ven_zone': gauge_context.get('zone', 'ALL'),
            'ven_ro': gauge_context.get('ro', 'ALL'),
            'ven_vendor': gauge_context.get('vendor', 'ALL'),
            'ven_route': gauge_context.get('route', 'ALL'),
            'ven_leg': gauge_context.get('leg', 'ALL'),
            'ven_search': gauge_context.get('search', ''),
            'ven_lh': gauge_context.get('lh_type', '')
        }
        params_json = json.dumps(params, ensure_ascii=True).replace('</', '<\\/')
        cards.append(
            f'<div class="vg-card" role="button" tabindex="0" title="Double-click to open full Vendor Performance window" '
            f'data-params="{html_module.escape(params_json, quote=True)}" data-base="{html_module.escape(base_url_json, quote=True)}" '
            f'style="background:{bg};border-color:{border}">'
            f'<div class="vg-label">{icon} {html_module.escape(label)}</div>'
            f'<svg viewBox="0 0 180 108" role="img" aria-label="{pct:.1f} percent">'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{track_c}" stroke-width="13" stroke-linecap="round" pathLength="201.06"/>'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{color}" stroke-width="13" stroke-linecap="round" stroke-dasharray="{dash:.2f} 201.06" pathLength="201.06"/>'
            f'<text x="90" y="75" text-anchor="middle" font-size="27" font-weight="850" fill="{text_c}">{pct:.1f}%</text>'
            f'<text x="90" y="99" text-anchor="middle" font-size="14" font-weight="800" fill="{color}">{cnt:,} trips</text>'
            f'</svg>'
            f'<div class="vg-sub">out of <strong>{ven_total:,}</strong> trips</div>'
            f'<div class="vg-hint">Double-click for raw data ↗</div>'
            f'</div>'
        )

    cols_cnt = min(len(cards), 4)
    html_doc = (
        f'<!doctype html><html><head><meta charset="utf-8"><style>'
        f'* {{ box-sizing:border-box; }}'
        f'body {{ margin:0; padding:4px 2px; font-family:Inter,system-ui,-apple-system,Arial,sans-serif; background:transparent; color:{text_c}; user-select:none; }}'
        f'.grid {{ display:grid; grid-template-columns:repeat({cols_cnt},minmax(170px,1fr)); gap:12px; }}'
        f'.vg-card {{ border:1px solid; border-radius:15px; padding:11px 10px 9px; text-align:center; cursor:pointer; box-shadow:0 6px 18px rgba(15,23,42,.06); transition:transform .14s ease, box-shadow .14s ease, border-color .14s ease; }}'
        f'.vg-card:hover {{ transform:translateY(-3px); box-shadow:0 12px 26px rgba(15,23,42,.14); border-color:{selected_theme["blue"]} !important; }}'
        f'.vg-label {{ font-size:12.5px; font-weight:800; color:{text_c}; min-height:22px; display:flex; align-items:center; justify-content:center; }}'
        f'svg {{ display:block; width:min(100%,180px); height:auto; margin:0 auto; overflow:visible; }}'
        f'.vg-sub {{ font-size:11.5px; font-weight:600; color:{muted_c}; margin-top:2px; }}'
        f'.vg-sub strong {{ color:{text_c}; font-weight:800; }}'
        f'.vg-hint {{ font-size:10.5px; font-weight:650; color:{selected_theme["blue"]}; margin-top:3px; opacity:.82; }}'
        f'.vg-card:hover .vg-hint {{ opacity:1; text-decoration:underline; }}'
        f'@media(max-width:860px) {{ .grid {{ grid-template-columns:repeat(2,minmax(150px,1fr)); }} }}'
        f'@media(max-width:500px) {{ .grid {{ grid-template-columns:1fr; }} }}'
        f'</style></head><body><div class="grid">{"".join(cards)}</div><script>'
        f'let lastVenOpenAt = 0;'
        f'function openVenRawWindow(card) {{'
        f'  const now = Date.now();'
        f'  if (now - lastVenOpenAt < 500) return;'
        f'  lastVenOpenAt = now;'
        f'  try {{'
        f'    const base = JSON.parse(card.dataset.base) || document.referrer || window.location.href;'
        f'    const target = new URL(base);'
        f'    ["issues_raw","issues_auth","issues_ro","issues_route","issues_zone","issues_type","issues_start","issues_end","ops_raw","ops_auth","ops_outcome","ops_start","ops_end","ops_zone","ops_ro","ops_vendor","ops_route","ops_search"].forEach((k) => target.searchParams.delete(k));'
        f'    Object.entries(JSON.parse(card.dataset.params)).forEach(([key, value]) => {{'
        f'      if (value !== "" && value !== null && value !== undefined) target.searchParams.set(key, value);'
        f'      else target.searchParams.delete(key);'
        f'    }});'
        f'    window.open(target.toString(), "_blank", "noopener,noreferrer");'
        f'  }} catch (err) {{ window.alert("Could not open Vendor Performance window. Please allow pop-ups and try again."); }}'
        f'}}'
        f'document.querySelectorAll(".vg-card").forEach((card) => {{'
        f'  card.addEventListener("dblclick", (e) => {{ e.preventDefault(); openVenRawWindow(card); }});'
        f'  card.addEventListener("keydown", (e) => {{ if (e.key === "Enter") {{ e.preventDefault(); openVenRawWindow(card); }} }});'
        f'}});'
        f'</script></body></html>'
    )
    st.components.v1.html(html_doc, height=205, scrolling=False)


def render_vendor_window_gauges(base_scope_df, active_statuses, status_state_key, available_statuses):
    """Render interactive Vendor Arrival gauges inside ven_raw=1 window; double-click filters below in-place."""
    scope_total = len(base_scope_df)
    st_series = base_scope_df.get('Remark with 15 min waiver', pd.Series('', index=base_scope_df.index)).fillna('').astype(str).str.strip()
    counts = st_series.value_counts().to_dict() if not base_scope_df.empty else {}

    items = [
        ('Ontime Arrival', int(counts.get('Ontime Arrival', 0)), '#16a34a', '#f0fdf4', '#bbf7d0', '🟢'),
        ('Late Arrival', int(counts.get('Late Arrival', 0)), '#dc2626', '#fef2f2', '#fecaca', '🔴'),
        ('In-Transit', int(counts.get('In-Transit', 0)), '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
    ]
    if int(counts.get('Missing Schedule', 0)) > 0:
        items.append(('Missing Schedule', int(counts.get('Missing Schedule', 0)), '#8b5cf6', '#f5f3ff', '#ddd6fe', '🟣'))

    def _pick_ven_win_gauge(chosen_lbl):
        if chosen_lbl in available_statuses:
            st.session_state[status_state_key] = [chosen_lbl]

    st.markdown("""
    <style>
    .st-key-ven_win_triggers_box {
        position: fixed !important; left: -9999px !important; top: -9999px !important;
        width: 0px !important; height: 0px !important; max-height: 0px !important;
        overflow: hidden !important; opacity: 0 !important; margin: 0 !important; padding: 0 !important;
        pointer-events: none !important;
    }
    </style>
    """, unsafe_allow_html=True)
    try:
        _ven_t_box = st.container(key="ven_win_triggers_box")
    except TypeError:
        _ven_t_box = st.container()
    with _ven_t_box:
        for idx, (lbl, _, _, _, _, _) in enumerate(items):
            st.button(
                f"__VENWIN_GPICK__{lbl}",
                key=f"ven_win_gpick_{idx}_{re.sub(r'[^A-Za-z0-9]+', '_', lbl)}",
                on_click=_pick_ven_win_gauge,
                args=(lbl,)
            )

    track_c = '#e2e8f0' if THEME_IS_LIGHT else 'rgba(148,163,184,.22)'
    text_c = '#0f172a' if THEME_IS_LIGHT else selected_theme['text']
    muted_c = '#475569' if THEME_IS_LIGHT else selected_theme['muted']

    cards = []
    for label, cnt, color, light_bg, light_border, icon in items:
        pct = (cnt / scope_total * 100.0) if scope_total else 0.0
        dash = 201.06 * min(100.0, max(0.0, pct)) / 100.0
        bg = light_bg if THEME_IS_LIGHT else selected_theme['card1']
        border = light_border if THEME_IS_LIGHT else selected_theme['line']
        is_active = label in active_statuses
        ring_css = f'box-shadow: 0 0 0 2.5px {color}, 0 8px 20px rgba(15,23,42,.10);' if is_active else 'box-shadow: 0 4px 14px rgba(15,23,42,.05);'
        cards.append(
            f'<div class="vg-card" role="button" tabindex="0" data-label="{html_module.escape(label, quote=True)}" '
            f'title="Double-click to filter {html_module.escape(label)} below" '
            f'style="background:{bg};border-color:{border};{ring_css}">'
            f'<div class="vg-label">{icon} {html_module.escape(label)}</div>'
            f'<svg viewBox="0 0 180 108" role="img" aria-label="{pct:.1f} percent">'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{track_c}" stroke-width="13" stroke-linecap="round" pathLength="201.06"/>'
            f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{color}" stroke-width="13" stroke-linecap="round" stroke-dasharray="{dash:.2f} 201.06" pathLength="201.06"/>'
            f'<text x="90" y="75" text-anchor="middle" font-size="27" font-weight="850" fill="{text_c}">{pct:.1f}%</text>'
            f'<text x="90" y="99" text-anchor="middle" font-size="14" font-weight="800" fill="{color}">{cnt:,} trips</text>'
            f'</svg>'
            f'<div class="vg-sub">out of <strong>{scope_total:,}</strong> trips</div>'
            f'<div class="vg-hint">Double-click to filter below</div>'
            f'</div>'
        )

    cols_cnt = min(len(cards), 4)
    html_doc = (
        f'<!doctype html><html><head><meta charset="utf-8"><style>'
        f'* {{ box-sizing:border-box; }}'
        f'body {{ margin:0; padding:3px 2px; font-family:Inter,system-ui,-apple-system,Arial,sans-serif; background:transparent; color:{text_c}; user-select:none; }}'
        f'.grid {{ display:grid; grid-template-columns:repeat({cols_cnt},minmax(170px,1fr)); gap:12px; }}'
        f'.vg-card {{ border:1px solid; border-radius:15px; padding:10px 10px 8px; text-align:center; cursor:pointer; transition:transform .14s ease, box-shadow .14s ease; }}'
        f'.vg-card:hover {{ transform:translateY(-2px); box-shadow:0 10px 22px rgba(15,23,42,.12) !important; }}'
        f'.vg-label {{ font-size:12.5px; font-weight:800; color:{text_c}; min-height:22px; display:flex; align-items:center; justify-content:center; }}'
        f'svg {{ display:block; width:min(100%,180px); height:auto; margin:0 auto; overflow:visible; }}'
        f'.vg-sub {{ font-size:11.5px; font-weight:600; color:{muted_c}; margin-top:2px; }}'
        f'.vg-sub strong {{ color:{text_c}; font-weight:800; }}'
        f'.vg-hint {{ font-size:10.5px; font-weight:650; color:{selected_theme["blue"]}; margin-top:3px; opacity:.82; }}'
        f'.vg-card:hover .vg-hint {{ opacity:1; text-decoration:underline; }}'
        f'@media(max-width:860px) {{ .grid {{ grid-template-columns:repeat(2,minmax(150px,1fr)); }} }}'
        f'@media(max-width:500px) {{ .grid {{ grid-template-columns:1fr; }} }}'
        f'</style></head><body><div class="grid">{"".join(cards)}</div><script>'
        f'function filterVenBelow(card) {{'
        f'  const targetLabel = "__VENWIN_GPICK__" + card.dataset.label;'
        f'  try {{'
        f'    const btns = window.parent.document.querySelectorAll("button");'
        f'    for (const b of btns) {{'
        f'      if ((b.innerText || b.textContent || "").trim() === targetLabel) {{ b.click(); return; }}'
        f'    }}'
        f'  }} catch (e) {{}}'
        f'}}'
        f'document.querySelectorAll(".vg-card").forEach((card) => {{'
        f'  card.addEventListener("dblclick", (e) => {{ e.preventDefault(); filterVenBelow(card); }});'
        f'  card.addEventListener("keydown", (e) => {{ if (e.key === "Enter") {{ e.preventDefault(); filterVenBelow(card); }} }});'
        f'}});'
        f'</script></body></html>'
    )
    st.components.v1.html(html_doc, height=205, scrolling=False)


def render_vendor_perf_raw_window(data, query):
    """Full-width new-window view for Vendor Performance (RO-wise / Zone-wise / Vendor-wise / Route & Leg-wise)."""
    status_label = query.get('ven_status', 'Ontime Arrival') or 'Ontime Arrival'
    icon_map = {
        'Ontime Arrival': '🟢', 'Late Arrival': '🔴',
        'In-Transit': '🟡', 'Missing Schedule': '🟣'
    }

    if "ven_win_hide_sidebar" not in st.session_state:
        st.session_state["ven_win_hide_sidebar"] = True

    def _toggle_ven_win_sidebar():
        st.session_state["ven_win_hide_sidebar"] = not st.session_state.get("ven_win_hide_sidebar", True)

    if st.session_state.get("ven_win_hide_sidebar", True):
        st.markdown("""
        <style>
        [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] { display: none !important; }
        [data-testid="stMainBlockContainer"], .block-container {
            max-width: 99% !important;
            padding-left: 1.4rem !important;
            padding-right: 1.4rem !important;
            padding-top: 1.1rem !important;
        }
        </style>
        """, unsafe_allow_html=True)

    df_source = data.get('Vendor_Perf_Raw', pd.DataFrame()).copy()
    if df_source.empty:
        st.warning("No processed Vendor Performance data available.")
        return

    if not st.session_state.get('all_vendors', True):
        df_source = filter_df_by_user_vendors(df_source, 'VendorName')

    scoped = df_source.copy()
    ven_lh_q = query.get('ven_lh', '').strip()
    if ven_lh_q and 'LH Type' in scoped.columns:
        if ven_lh_q == "National LH + Zonal LH (Default SLA)":
            scoped = scoped[scoped['LH Type'].astype(str).isin(['National LH', 'Zonal LH'])].copy()
        elif ven_lh_q != "ALL SCHEDULED (All LH Types)":
            scoped = scoped[scoped['LH Type'].astype(str).eq(ven_lh_q)].copy()
    start_str = query.get('ven_start', '').strip()
    end_str = query.get('ven_end', '').strip()
    if start_str and end_str and 'Date' in scoped.columns:
        try:
            sd = datetime.date.fromisoformat(start_str)
            ed = datetime.date.fromisoformat(end_str)
            if sd > ed:
                sd, ed = ed, sd
            parsed_d = pd.to_datetime(scoped['Date'], dayfirst=True, errors='coerce')
            scoped = scoped[(parsed_d.dt.date >= sd) & (parsed_d.dt.date <= ed)].copy()
        except Exception:
            pass

    init_sig = (
        status_label, start_str, end_str,
        query.get('ven_zone', 'ALL'), query.get('ven_ro', 'ALL'),
        query.get('ven_vendor', 'ALL'), query.get('ven_route', 'ALL'), query.get('ven_leg', 'ALL')
    )
    if st.session_state.get("_ven_win_seed_sig") != init_sig:
        st.session_state["_ven_win_seed_sig"] = init_sig
        st.session_state["ven_win_zone"] = query.get('ven_zone', 'ALL').strip() or "ALL"
        st.session_state["ven_win_ro"] = query.get('ven_ro', 'ALL').strip() or "ALL"
        st.session_state["ven_win_vendor"] = query.get('ven_vendor', 'ALL').strip() or "ALL"
        st.session_state["ven_win_route"] = query.get('ven_route', 'ALL').strip() or "ALL"
        st.session_state["ven_win_leg"] = query.get('ven_leg', 'ALL').strip() or "ALL"
        st.session_state["ven_win_search"] = query.get('ven_search', '').strip()

    available_statuses = ['Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule']
    default_statuses = [status_label] if status_label in available_statuses else available_statuses
    status_state_key = f"ven_win_status_{re.sub(r'[^A-Za-z0-9]+', '_', status_label)}"
    if status_state_key not in st.session_state:
        st.session_state[status_state_key] = default_statuses

    def _reset_ven_win_filters():
        st.session_state[status_state_key] = default_statuses
        st.session_state["ven_win_zone"] = "ALL"
        st.session_state["ven_win_ro"] = "ALL"
        st.session_state["ven_win_vendor"] = "ALL"
        st.session_state["ven_win_route"] = "ALL"
        st.session_state["ven_win_leg"] = "ALL"
        st.session_state["ven_win_search"] = ""

    hdr_l, hdr_r = st.columns([5.2, 1.1])
    with hdr_r:
        toggle_lbl = "☰ Show Left Panel" if st.session_state.get("ven_win_hide_sidebar", True) else "✕ Hide Left Panel"
        st.button(toggle_lbl, key="ven_win_sidebar_toggle", width="stretch", on_click=_toggle_ven_win_sidebar)

    with st.container():
        st.markdown('<div class="pbi-sticky-anchor"></div>', unsafe_allow_html=True)
        r1_st, r1_btn = st.columns([5.3, 0.7])
        selected_statuses = r1_st.multiselect(
            "Filter Arrival Status:",
            options=available_statuses,
            key=status_state_key,
            placeholder="All Statuses (select one or more)..."
        )
        r1_btn.markdown("<div style='height:1.72rem'></div>", unsafe_allow_html=True)
        r1_btn.button("↺ Reset", key="ven_win_reset_btn", width="stretch", on_click=_reset_ven_win_filters)

        base_scope_df = scoped.copy()
        fc_z, fc1, fc2, fc3, fc_l, fc4 = st.columns([0.85, 0.9, 1.2, 1.25, 0.85, 1.25])

        zone_opts = ["ALL"] + sorted(
            z for z in base_scope_df['Zone'].dropna().astype(str).str.strip().unique().tolist()
            if z and z.upper() not in ("NAN", "NONE")
        ) if 'Zone' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ven_win_zone") not in zone_opts:
            st.session_state["ven_win_zone"] = "ALL"
        sel_zone_local = fc_z.selectbox("Zone:", zone_opts, key="ven_win_zone")
        if sel_zone_local != "ALL" and 'Zone' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Zone'].fillna('').astype(str).str.strip().eq(sel_zone_local)].copy()

        ro_opts = ["ALL"] + sorted(base_scope_df['Origin RO'].dropna().astype(str).unique().tolist()) if 'Origin RO' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ven_win_ro") not in ro_opts:
            st.session_state["ven_win_ro"] = "ALL"
        sel_ro_local = fc1.selectbox("RO:", ro_opts, key="ven_win_ro")
        if sel_ro_local != "ALL" and 'Origin RO' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Origin RO'].astype(str).eq(sel_ro_local)].copy()

        ven_opts = ["ALL"] + sorted(base_scope_df['VendorName'].dropna().astype(str).unique().tolist()) if 'VendorName' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ven_win_vendor") not in ven_opts:
            st.session_state["ven_win_vendor"] = "ALL"
        sel_ven_local = fc2.selectbox("Vendor:", ven_opts, key="ven_win_vendor")
        if sel_ven_local != "ALL" and 'VendorName' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['VendorName'].astype(str).eq(sel_ven_local)].copy()

        rt_opts = ["ALL"] + sorted(base_scope_df['Route Path'].dropna().astype(str).unique().tolist()) if 'Route Path' in base_scope_df.columns else ["ALL"]
        if st.session_state.get("ven_win_route") not in rt_opts:
            st.session_state["ven_win_route"] = "ALL"
        sel_rt_local = fc3.selectbox("Route:", rt_opts, key="ven_win_route")
        if sel_rt_local != "ALL" and 'Route Path' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Route Path'].astype(str).eq(sel_rt_local)].copy()

        v_leg_vals = [v for v in base_scope_df['Legwise'].dropna().astype(str).str.strip().unique().tolist() if v] if 'Legwise' in base_scope_df.columns else []
        v_leg_opts = ["ALL"] + sorted(v_leg_vals, key=lambda x: (int(re.search(r'(\d+)', x).group(1)) if re.search(r'(\d+)', x) else 999, x))
        if st.session_state.get("ven_win_leg") not in v_leg_opts:
            st.session_state["ven_win_leg"] = "ALL"
        sel_leg_local = fc_l.selectbox("Legwise:", v_leg_opts, key="ven_win_leg")
        if sel_leg_local != "ALL" and 'Legwise' in base_scope_df.columns:
            base_scope_df = base_scope_df[base_scope_df['Legwise'].astype(str).str.strip().eq(sel_leg_local)].copy()

        local_search = fc4.text_input("Search Vehicle, CD No, Branch:", key="ven_win_search").strip()
        if local_search:
            l_mask = base_scope_df.astype(str).apply(lambda c: c.str.contains(local_search, case=False, regex=False, na=False)).any(axis=1)
            base_scope_df = base_scope_df[l_mask].copy()

        active_statuses = selected_statuses if selected_statuses else available_statuses
        st_col = 'Remark with 15 min waiver'
        view_df = base_scope_df[base_scope_df[st_col].fillna('').astype(str).str.strip().isin(active_statuses)].copy() if st_col in base_scope_df.columns else base_scope_df.copy()

        chips = []
        if start_str and end_str:
            chips.append(f'<span class="pbi-chip">📅 {html_module.escape(start_str)} to {html_module.escape(end_str)}</span>')
        if selected_statuses:
            chips.append(f'<span class="pbi-chip">Status: {html_module.escape(", ".join(selected_statuses))}</span>')
        else:
            chips.append('<span class="pbi-chip">Status: ALL</span>')
        for lbl, val in [('Zone', sel_zone_local), ('RO', sel_ro_local), ('Vendor', sel_ven_local), ('Route', sel_rt_local), ('Legwise', sel_leg_local)]:
            if val != 'ALL':
                chips.append(f'<span class="pbi-chip">{lbl}: {html_module.escape(val)}</span>')
        if local_search:
            chips.append(f'<span class="pbi-chip">🔍 “{html_module.escape(local_search)}”</span>')
        st.markdown(
            f'<div class="pbi-chip-bar"><span class="pbi-chip-title">Filters</span>{"".join(chips)}</div>',
            unsafe_allow_html=True
        )

    if len(active_statuses) == 1:
        title_label = active_statuses[0]
        title_icon = icon_map.get(title_label, '🚚')
    else:
        title_label = "Vendor Performance Breakdown"
        title_icon = "🚚"
    with hdr_l:
        st.markdown(f"<h2 style='margin:0'>{title_icon} {html_module.escape(title_label)}</h2>", unsafe_allow_html=True)

    render_vendor_window_gauges(base_scope_df, active_statuses, status_state_key, available_statuses)

    if view_df.empty:
        st.info("No vendor trips match the selected filters.")
        return

    st.markdown("### 📊 Performance Breakdown")
    view_mode = st.radio(
        "Group By:",
        ["Vendor-wise", "RO-wise", "Zone-wise", "Route & Leg-wise"],
        horizontal=True,
        key="ven_win_group_mode"
    )

    def _agg_vendor_group(df_g, grp_cols, extra_aggs=None):
        g_cols = [c for c in grp_cols if c in df_g.columns]
        if not g_cols:
            return pd.DataFrame()
        tmp = df_g.copy()
        s_txt = tmp[st_col].fillna('').astype(str).str.strip()
        tmp['_ot'] = (s_txt == 'Ontime Arrival').astype(int)
        tmp['_lt'] = (s_txt == 'Late Arrival').astype(int)
        tmp['_it'] = (s_txt == 'In-Transit').astype(int)
        tmp['_ms'] = (s_txt == 'Missing Schedule').astype(int)
        agg_spec = {
            'Total Trips': (st_col, 'size'),
            '_ot': ('_ot', 'sum'),
            '_lt': ('_lt', 'sum'),
            '_it': ('_it', 'sum'),
            '_ms': ('_ms', 'sum'),
        }
        if extra_aggs:
            agg_spec.update(extra_aggs)
        res = tmp.groupby(g_cols, dropna=False).agg(**agg_spec).reset_index()
        res['Ontime Arrival'] = [format_pct_cnt(o, t) for o, t in zip(res['_ot'], res['Total Trips'])]
        res['Late Arrival'] = [format_pct_cnt(l, t) for l, t in zip(res['_lt'], res['Total Trips'])]
        res['In-Transit'] = [format_pct_cnt(i, t) for i, t in zip(res['_it'], res['Total Trips'])]
        if res['_ms'].sum() > 0:
            res['Missing Schedule'] = [format_pct_cnt(m, t) for m, t in zip(res['_ms'], res['Total Trips'])]
        res['_ot_pct'] = np.where(res['Total Trips'] > 0, res['_ot'] / res['Total Trips'] * 100.0, 0.0)
        res['Status'] = np.where(res['_ot_pct'] >= 85, '🟢 Strong', np.where(res['_ot_pct'] >= 70, '🟡 Watch', '🔴 Action Needed'))
        if 'Legwise' in res.columns and 'Route Path' in res.columns:
            res['_leg_n'] = extract_leg_num_val(res['Legwise'])
            _gk_w = [c for c in ['VendorName', 'Route Path'] if c in res.columns]
            res['_grp_lt'] = res.groupby(_gk_w)['_lt'].transform('sum')
            res = res.sort_values(by=['_grp_lt'] + _gk_w + ['_leg_n'], ascending=[False] + [True] * len(_gk_w) + [True], kind='mergesort')
        else:
            res = res.sort_values(by=['_lt', '_ot_pct', 'Total Trips'], ascending=[False, True, False], kind='mergesort')
        drop_c = ['_ot', '_lt', '_it', '_ms', '_ot_pct', '_leg_n', '_grp_lt']
        return res.drop(columns=drop_c, errors='ignore').reset_index(drop=True)

    if view_mode == "Vendor-wise":
        breakdown_df = _agg_vendor_group(
            base_scope_df, ['VendorName'],
            {'ROs': ('Origin RO', 'nunique'), 'Routes': ('Route Path', 'nunique')}
        ).rename(columns={'VendorName': 'Vendor'})
        lead = ['Vendor', 'ROs', 'Routes', 'Total Trips', 'Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule', 'Status']
        breakdown_df = breakdown_df[[c for c in lead if c in breakdown_df.columns]]
    elif view_mode == "RO-wise":
        breakdown_df = _agg_vendor_group(
            base_scope_df, ['Zone', 'Origin RO'],
            {'Vendors': ('VendorName', 'nunique'), 'Routes': ('Route Path', 'nunique')}
        )
        lead = ['Zone', 'Origin RO', 'Vendors', 'Routes', 'Total Trips', 'Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule', 'Status']
        breakdown_df = breakdown_df[[c for c in lead if c in breakdown_df.columns]]
    elif view_mode == "Zone-wise":
        breakdown_df = _agg_vendor_group(
            base_scope_df, ['Zone'],
            {'ROs': ('Origin RO', 'nunique'), 'Vendors': ('VendorName', 'nunique')}
        )
        lead = ['Zone', 'ROs', 'Vendors', 'Total Trips', 'Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule', 'Status']
        breakdown_df = breakdown_df[[c for c in lead if c in breakdown_df.columns]]
    else:
        base_scope_df = ensure_route_pair_col(base_scope_df, 'Route Path')
        breakdown_df = _agg_vendor_group(
            base_scope_df, ['Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'VendorName']
        ).rename(columns={'VendorName': 'Vendor'})
        lead = ['Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs', 'Vendor', 'Total Trips', 'Ontime Arrival', 'Late Arrival', 'In-Transit', 'Missing Schedule', 'Status']
        breakdown_df = breakdown_df[[c for c in lead if c in breakdown_df.columns]]

    render_centered_html_table(breakdown_df, height=500)

    # 7-Day & Overall Vendor Comparison (Inside Double-Click Window)
    st.markdown("---")
    st.markdown("### 📅 7-Day & Overall Vendor Comparison")
    comp_base_df = df_source.copy()
    if sel_zone_local != "ALL" and 'Zone' in comp_base_df.columns:
        comp_base_df = comp_base_df[comp_base_df['Zone'].fillna('').astype(str).str.strip().eq(sel_zone_local)]
    if sel_ro_local != "ALL" and 'Origin RO' in comp_base_df.columns:
        comp_base_df = comp_base_df[comp_base_df['Origin RO'].astype(str).eq(sel_ro_local)]
    if sel_ven_local != "ALL" and 'VendorName' in comp_base_df.columns:
        comp_base_df = comp_base_df[comp_base_df['VendorName'].astype(str).eq(sel_ven_local)]
    if sel_rt_local != "ALL" and 'Route Path' in comp_base_df.columns:
        comp_base_df = comp_base_df[comp_base_df['Route Path'].astype(str).eq(sel_rt_local)]
    if sel_leg_local != "ALL" and 'Legwise' in comp_base_df.columns:
        comp_base_df = comp_base_df[comp_base_df['Legwise'].astype(str).str.strip().eq(sel_leg_local)]

    c_date_col = get_col(comp_base_df, ['Date'])
    c_dates = pd.to_datetime(comp_base_df[c_date_col], dayfirst=True, errors='coerce').dt.date if c_date_col else pd.Series([None] * len(comp_base_df), index=comp_base_df.index)
    valid_c_dates = c_dates.dropna()
    today_c = valid_c_dates.max() if not valid_c_dates.empty else get_ist_now().date()
    curr_7_s = today_c - datetime.timedelta(days=6)
    prev_7_s = today_c - datetime.timedelta(days=13)
    prev_7_e = today_c - datetime.timedelta(days=7)

    st.caption(
        f"**Previous 7 Days:** {prev_7_s:%d %b %Y} – {prev_7_e:%d %b %Y}  ·  "
        f"**Current 7 Days:** {curr_7_s:%d %b %Y} – {today_c:%d %b %Y}  ·  "
        f"**Overall:** All available dates"
    )

    comp_vendors_w = sorted(comp_base_df.get('VendorName', pd.Series(dtype=str)).dropna().astype(str).unique().tolist())
    wc1, wc2 = st.columns([2.2, 1.4])
    comp_scope_w = wc1.selectbox(
        "Comparison Scope (All Vendors or Individual Vendor Route/Leg Breakdown):",
        ["ALL VENDORS (Summary)"] + comp_vendors_w,
        key="ven_win_comp_scope"
    )
    comp_sort_w = wc2.selectbox(
        "Sort By:",
        ["Worst Curr 7D On-Time First", "Highest Curr 7D Trips", "Biggest Drop First", "Best Improvement First"],
        key="ven_win_comp_sort"
    )

    if st_col in comp_base_df.columns and not comp_base_df.empty:
        cw = comp_base_df.copy()
        cw['_dt'] = c_dates
        cw['_is_prev'] = (cw['_dt'] >= prev_7_s) & (cw['_dt'] <= prev_7_e)
        cw['_is_curr'] = (cw['_dt'] >= curr_7_s) & (cw['_dt'] <= today_c)
        c_st = cw[st_col].fillna('').astype(str).str.strip()
        cw['_ot'] = (c_st == 'Ontime Arrival').astype(int)
        cw['_lt'] = (c_st == 'Late Arrival').astype(int)

        if comp_scope_w == "ALL VENDORS (Summary)":
            c_grp_cols = ['VendorName']
        else:
            cw = cw[cw['VendorName'].astype(str).eq(comp_scope_w)].copy()
            c_grp_cols = [c for c in ['Origin RO', 'Route Path', 'Legwise', 'Legs'] if c in cw.columns]

        c_rows = []
        for keys, grp in cw.groupby(c_grp_cols, dropna=False):
            if not isinstance(keys, tuple):
                keys = (keys,)
            rd = dict(zip(c_grp_cols, keys))
            if 'VendorName' in rd:
                rd['Vendor'] = rd.pop('VendorName')
            pg, cg = grp[grp['_is_prev']], grp[grp['_is_curr']]
            pt, po = len(pg), int(pg['_ot'].sum())
            ct, co, cl = len(cg), int(cg['_ot'].sum()), int(cg['_lt'].sum())
            at, ao, al = len(grp), int(grp['_ot'].sum()), int(grp['_lt'].sum())
            pp = (po / pt * 100.0) if pt else None
            cp = (co / ct * 100.0) if ct else None
            ap = (ao / at * 100.0) if at else 0.0
            if pp is not None and cp is not None:
                diff = cp - pp
                tr_s = f"▲ +{diff:.1f}%" if diff > 0.05 else (f"▼ {diff:.1f}%" if diff < -0.05 else "━ 0.0%")
            elif cp is not None and pp is None:
                diff, tr_s = 0.0, "New"
            else:
                diff, tr_s = 0.0, "—"
            ref_p = cp if cp is not None else ap
            st_tag = "🟢 Strong" if ref_p >= 85 else ("🟡 Watch" if ref_p >= 70 else "🔴 Action Needed")
            rd.update({
                'Prev 7D Trips': pt,
                'Prev 7D On-Time': format_pct_cnt(po, pt) if pt else "—",
                'Curr 7D Trips': ct,
                'Curr 7D On-Time': format_pct_cnt(co, ct) if ct else "—",
                'Curr 7D Late': format_pct_cnt(cl, ct) if ct else "—",
                '7D Trend': tr_s,
                'Overall Trips': at,
                'Overall On-Time': format_pct_cnt(ao, at),
                'Overall Late': format_pct_cnt(al, at),
                'Status': st_tag,
                '_sc': cp if cp is not None else 999.0,
                '_sd': diff
            })
            c_rows.append(rd)
        comp_df_w = pd.DataFrame(c_rows)
        if not comp_df_w.empty:
            if comp_sort_w == "Worst Curr 7D On-Time First":
                comp_df_w = comp_df_w.sort_values(by=['_sc', 'Curr 7D Trips'], ascending=[True, False])
            elif comp_sort_w == "Highest Curr 7D Trips":
                comp_df_w = comp_df_w.sort_values(by=['Curr 7D Trips', 'Overall Trips'], ascending=[False, False])
            elif comp_sort_w == "Biggest Drop First":
                comp_df_w = comp_df_w.sort_values(by=['_sd', 'Curr 7D Trips'], ascending=[True, False])
            else:
                comp_df_w = comp_df_w.sort_values(by=['_sd', 'Curr 7D Trips'], ascending=[False, False])
            comp_disp_w = comp_df_w.drop(columns=['_sc', '_sd'], errors='ignore').reset_index(drop=True)
            render_centered_html_table(comp_disp_w, height=480)

    raw_clean = clean_dataframe_for_excel(view_df, sheet_type="ven_raw", preserve_order=False)
    st.markdown(f"### 📄 Detailed Raw Trip Records ({len(raw_clean):,} rows)")
    render_centered_html_table(raw_clean, height=580)

    safe_v_title = re.sub(r'[^A-Za-z0-9_-]+', '_', title_label).strip('_') or 'Vendor_Perf'
    _vw_c1, _vw_c2 = st.columns([1.6, 3.4])
    if _vw_c1.button(f"📥 Prepare {title_label} Excel", key="ven_win_prep_btn", type="primary", width="stretch"):
        with st.spinner("Generating Excel..."):
            ven_win_buf = io.BytesIO()
            with pd.ExcelWriter(ven_win_buf, engine='xlsxwriter') as writer:
                write_styled_sheet_to_excel(writer, breakdown_df, f'{view_mode[:20]}_Summary', sheet_type='generic', preserve_order=True)
                write_styled_sheet_to_excel(writer, raw_clean, 'Detailed_Raw_Trips', sheet_type='ven_raw')
            st.session_state["_ven_win_xl_bytes"] = ven_win_buf.getvalue()
    if st.session_state.get("_ven_win_xl_bytes"):
        _vw_c2.download_button(
            f"⬇️ Download {title_label} ({view_mode}) Report (Excel)",
            data=st.session_state["_ven_win_xl_bytes"],
            file_name=f"Vendor_{safe_v_title}_{get_ist_now():%d_%b_%Y}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="ven_win_download_btn"
        )
# === [MODULE_END: Vendor Performance (Gauges & Raw Window)] ===

# -------------------------------------------------------------
# A. DAILY STANDUP (Operations Summary)
# -------------------------------------------------------------
if choice == "🏠 Executive Pulse":
    render_executive_pulse(data)
elif choice == "🎯 My Task & Focus Hub":
    render_admin_task_hub(data)
elif choice == "🤖 AI Analyst & Learning Hub":
    render_ai_and_learning_hub(data)
elif choice == "🧭 Scheduled Route Master":
    render_scheduled_route_master(data)
elif choice == "🗂️ All Trips & Additional/Manual Audit":
    render_all_trips_audit(data)
elif choice == "📊 Operations Summary":
    # === [MODULE_START: Operations Summary (Main Tab)] ===
    if ops_remark_raw_view:
        render_ops_remark_raw_window(data, ops_remark_query)
        st.stop()
    st.markdown("<h2>Operations Exception Summary</h2>", unsafe_allow_html=True)
    
    if 'Legwise_Route_Summary' in data and 'Legwise_Processed_Data' in data:
        df_raw_leg_source = data['Legwise_Processed_Data']
        if '_OpsRemarkOutcome' not in df_raw_leg_source.columns:
            # This frame is held in the page cache, so the buckets survive RO selector reruns.
            df_raw_leg_source['_OpsRemarkOutcome'] = ops_remark_outcome_series(df_raw_leg_source)
        df_raw_leg_full = ensure_route_pair_col(df_raw_leg_source.copy(), 'Route Path')
        if not st.session_state.get('all_vendors', True):
            df_raw_leg_full = filter_df_by_user_vendors(df_raw_leg_full, 'VendorName')
            
        df_raw_leg, ops_filters = render_unified_filter_bar(
            df_raw_leg_full,
            key_prefix="ops_main",
            date_col="MCD_StartDate",
            zone_col="Zone" if "Zone" in df_raw_leg_full.columns else None,
            ro_col="Origin RO" if "Origin RO" in df_raw_leg_full.columns else None,
            vendor_col="VendorName" if "VendorName" in df_raw_leg_full.columns else None,
            route_pair_col="Route Pair" if "Route Pair" in df_raw_leg_full.columns else None,
            route_col="Route Path" if "Route Path" in df_raw_leg_full.columns else None,
            leg_col="Legwise" if "Legwise" in df_raw_leg_full.columns else None,
            search_placeholder="Search Route Pair, Route, Leg, Vehicle..."
        )
        is_date_filtered = ops_filters["is_date_filtered"]
        dur_str_ops = ops_filters["dur_label"]
        selected_zone = ops_filters["zone"]
        selected_ro = ops_filters["ro"]
        search_q = ops_filters["search"]

        if df_raw_leg.empty:
            st.info("No operation trips match the selected filters.")
            st.stop()

        raw_status = df_raw_leg
        if '_OpsRemarkOutcome' not in raw_status.columns:
            raw_status = raw_status.copy()
            raw_status['_OpsRemarkOutcome'] = ops_remark_outcome_series(raw_status)

        # Remark-wise gauges and route rates follow the current filter scope (zero redundant heavy merges!)
        ops_outcome_counts, ops_total_trips, ops_outcome_labels = summarize_ops_remark_outcomes(raw_status)
        _uniq_ops_legs = int(raw_status.groupby(['Route Path', 'Legwise'], dropna=False).ngroups) if {'Route Path', 'Legwise'}.issubset(raw_status.columns) else 0

        st.markdown("### Remark-wise Trip Outcome")
        st.caption("🟢 Ontime Dep, Ontime Arr · 🌸 Ontime Dep, Late Arr · 🔴 Late Dep, Late Arr · 🟣 Late Dep, Ontime Arr · 🟡 Late Dep, In-Transit · 🟡 Ontime Dep, In-Transit · 🟡 Missing Schedule · 🔴 No Departure · 🟡 In-Transit · ⚪ Other. Each trip is counted once from its Remark; double-click any gauge to open its raw trip data in a new window.")
        st.caption(f"{ops_total_trips:,} trips · {_uniq_ops_legs:,} route legs")

        _ops_sd_val = st.session_state.get("ops_main_sd")
        _ops_ed_val = st.session_state.get("ops_main_ed")
        ops_gauge_context = {
            "start": _ops_sd_val.isoformat() if hasattr(_ops_sd_val, "isoformat") else "",
            "end": _ops_ed_val.isoformat() if hasattr(_ops_ed_val, "isoformat") else "",
            "zone": ops_filters.get("zone", "ALL"),
            "ro": ops_filters.get("ro", "ALL"),
            "vendor": ops_filters.get("vendor", "ALL"),
            "route": ops_filters.get("route", "ALL"),
            "leg": ops_filters.get("leg", "ALL"),
            "search": ops_filters.get("search", "")
        }
        render_ops_remark_gauges(ops_outcome_counts, ops_total_trips, ops_outcome_labels, ops_gauge_context)

        # Dynamic Operations Performance Views: Route & Leg-wise, RO-wise, Branch-wise, Zone-wise
        st.markdown("---")
        _ops_hdr_c1, _ops_hdr_c2 = st.columns([2.2, 1.4])
        ops_view_mode = _ops_hdr_c2.selectbox(
            "Group Performance By:",
            ["RO-wise", "Branch-wise", "Route Pair-wise", "Route & Leg-wise", "Zone-wise"],
            key="ops_main_group_mode"
        )
        _ops_hdr_c1.markdown(f"### 📋 Operations Performance ({ops_view_mode})")

        def _build_ops_grouped_view(src_df, mode):
            work = ensure_route_pair_col(src_df.copy(), 'Route Path')
            if 'Origin Branch' not in work.columns:
                work['Origin Branch'] = work.get('CD_FromBranch', work.get('Origin RO', '')).fillna('').astype(str).str.strip().str.upper()
            primary_outcomes = ['Ontime Dep, Ontime Arr', 'Ontime Dep, Late Arr', 'Late Dep, Late Arr', 'Late Dep, Ontime Arr']
            extra_outcomes = [lbl for lbl, _, _ in OPS_REMARK_OUTCOME_LABELS if lbl not in primary_outcomes and int(ops_outcome_counts.get(lbl, 0)) > 0]
            shown_outcomes = primary_outcomes + extra_outcomes
            key_map = {
                "Route Pair-wise": [c for c in ['Route Pair'] if c in work.columns],
                "Route & Leg-wise": [c for c in ['Origin RO', 'Route Pair', 'Route Path', 'Legwise', 'Legs'] if c in work.columns],
                "RO-wise": [c for c in ['Zone', 'Origin RO'] if c in work.columns],
                "Branch-wise": [c for c in ['Zone', 'Origin RO', 'Origin Branch'] if c in work.columns],
                "Zone-wise": [c for c in ['Zone'] if c in work.columns],
            }
            g_keys = key_map.get(mode, ['Origin RO'])
            piv = work.groupby(g_keys + ['_OpsRemarkOutcome'], dropna=False).size().unstack('_OpsRemarkOutcome', fill_value=0)
            piv = piv.reindex(columns=shown_outcomes, fill_value=0)
            tot_s = work.groupby(g_keys, dropna=False).size().rename('Total Trips')
            res = tot_s.to_frame().join(piv).reset_index()

            oo_c = res['Ontime Dep, Ontime Arr'].astype(int) if 'Ontime Dep, Ontime Arr' in res.columns else pd.Series(0, index=res.index)
            ld_cols = [c for c in shown_outcomes if 'Late Dep' in c or 'No Departure' in c]
            ld_c = res[ld_cols].sum(axis=1).astype(int) if ld_cols else pd.Series(0, index=res.index)
            tot_c = res['Total Trips'].astype(int)
            oo_pct = np.where(tot_c > 0, oo_c / tot_c * 100.0, 0.0)
            ld_pct = np.where(tot_c > 0, ld_c / tot_c * 100.0, 0.0)

            # Vectorized plain-English decision remarks (no iterrows!)
            _esc_cut = get_sla_thresholds()["late_dep_esc_pct"]
            if mode == "Branch-wise":
                _ents = [f"Branch {b} ({r})" for b, r in zip(res.get('Origin Branch', ''), res.get('Origin RO', ''))]
            elif mode == "RO-wise":
                _ents = [f"RO {r}" for r in res.get('Origin RO', '')]
            elif mode == "Zone-wise":
                _ents = [f"{z} Zone" for z in res.get('Zone', '')]
            elif mode == "Route Pair-wise":
                _ents = [f"Pair {p}" for p in res.get('Route Pair', '')]
            else:
                _ents = [f"{rp} {lg}" for rp, lg in zip(res.get('Route Path', ''), res.get('Legwise', ''))]
            remarks = [
                (f"{ent}: 0 late dep ({oo_v}/{t_v} on-time)" if ld_v == 0 else
                 (f"{ent}: {ld_v}/{t_v} late dep ({(ld_v/t_v*100.0 if t_v else 0.0):.1f}%) — escalate"
                  if ((ld_v / t_v * 100.0) if t_v else 0.0) >= _esc_cut or ld_v >= 5 else
                  f"{ent}: {ld_v}/{t_v} late dep ({(ld_v/t_v*100.0 if t_v else 0.0):.1f}%) — watch"))
                for ent, t_v, ld_v, oo_v in zip(_ents, tot_c.tolist(), ld_c.tolist(), oo_c.tolist())
            ]

            for lbl in shown_outcomes:
                res[lbl] = [format_pct_cnt(c, t) for c, t in zip(res[lbl], tot_c)]
            res['Status'] = np.where(oo_pct >= 85, '🟢 Strong', np.where(oo_pct >= 70, '🟡 Watch', '🔴 Action Needed'))
            res['Decision Remark'] = remarks
            res['_sort_ld'] = ld_c
            res['_sort_pct'] = ld_pct

            front_o = g_keys + ['Total Trips', 'Ontime Dep, Ontime Arr'] + [c for c in shown_outcomes if c != 'Ontime Dep, Ontime Arr'] + ['Status', 'Decision Remark']
            if mode == "Route & Leg-wise":
                res['_leg_n'] = extract_leg_num_val(res['Legwise']) if 'Legwise' in res.columns else 999
                if 'Route Pair' in res.columns and 'Route Path' in res.columns:
                    res['_grp_ld'] = res.groupby('Route Pair')['_sort_ld'].transform('sum')
                    res = res.sort_values(by=['_grp_ld', 'Route Pair', 'Route Path', '_leg_n'], ascending=[False, True, True, True], kind='mergesort')
                elif 'Route Path' in res.columns:
                    res['_grp_ld'] = res.groupby('Route Path')['_sort_ld'].transform('sum')
                    res = res.sort_values(by=['_grp_ld', 'Route Path', '_leg_n'], ascending=[False, True, True], kind='mergesort')
                else:
                    res = res.sort_values(by=['_leg_n'], ascending=[True], kind='mergesort')
            else:
                res = res.sort_values(by=['_sort_ld', '_sort_pct', 'Total Trips'], ascending=[False, False, False], kind='mergesort')
            return res[[c for c in front_o if c in res.columns]].reset_index(drop=True), g_keys

        ops_summary_df, active_ops_keys = _build_ops_grouped_view(raw_status, ops_view_mode)
        render_centered_html_table(ops_summary_df, height=520)

        # Dynamic Raw Trip Inspector matching the selected Group By mode
        ops_drill_opts = [f"Select a {ops_view_mode.replace('-wise', '')} row to inspect raw trips..."] + [
            " | ".join(str(r.get(k, '')) for k in active_ops_keys) + f" ({r.get('Total Trips', 0)} trips)"
            for _, r in ops_summary_df.iterrows()
        ]
        chosen_ops_drill = st.selectbox("🔎 Inspect Raw Trips:", ops_drill_opts, key="ops_main_raw_inspector")
        if chosen_ops_drill != ops_drill_opts[0]:
            o_idx = ops_drill_opts.index(chosen_ops_drill) - 1
            if 0 <= o_idx < len(ops_summary_df):
                sel_or = ops_summary_df.iloc[o_idx]
                work_insp = ensure_route_pair_col(raw_status.copy(), 'Route Path')
                if 'Origin Branch' not in work_insp.columns:
                    work_insp['Origin Branch'] = work_insp.get('CD_FromBranch', work_insp.get('Origin RO', '')).fillna('').astype(str).str.strip().str.upper()
                m_insp = pd.Series(True, index=work_insp.index)
                for k_col in active_ops_keys:
                    m_insp &= work_insp[k_col].fillna('').astype(str).str.strip().eq(str(sel_or[k_col]).strip())
                o_raw = work_insp[m_insp].drop(columns=['_OpsRemarkOutcome', '_RemarkOutcome'], errors='ignore').copy()
                o_raw_clean = clean_dataframe_for_excel(o_raw, sheet_type="ops_raw")
                lbl_sel = " · ".join(str(sel_or[k]) for k in active_ops_keys)
                st.markdown(f"#### 📄 `{lbl_sel}` (**{len(o_raw_clean):,} trips**)")
                render_centered_html_table(o_raw_clean, height=400)

        # On-demand Styled Excel Export (Includes Zone, RO, Branch, Route-Leg & Raw sheets!)
        ops_dl1, ops_dl2 = st.columns([1.8, 3.2])
        _ops_xl_sig = (str(ops_filters), ops_total_trips, ops_view_mode)
        if ops_dl1.button("📥 Prepare Multi-View Operations Excel", key="ops_prepare_excel_btn", type="primary", width="stretch"):
            with st.spinner("Generating styled Operations Excel (RO + Branch + Zone + Route-Leg + Raw)..."):
                _z_df, _ = _build_ops_grouped_view(raw_status, "Zone-wise")
                _ro_df, _ = _build_ops_grouped_view(raw_status, "RO-wise")
                _br_df, _ = _build_ops_grouped_view(raw_status, "Branch-wise")
                _rp_df, _ = _build_ops_grouped_view(raw_status, "Route Pair-wise")
                _rl_df, _ = _build_ops_grouped_view(raw_status, "Route & Leg-wise")
                dl_buf_o = io.BytesIO()
                with pd.ExcelWriter(dl_buf_o, engine='xlsxwriter') as writer:
                    write_styled_sheet_to_excel(writer, _ro_df, '1_RO_Performance', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _br_df, '2_Branch_Performance', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _z_df, '3_Zone_Performance', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _rp_df, '4_Route_Pair_Summary', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _rl_df, '5_Route_Leg_Summary', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, raw_status.drop(columns=['_OpsRemarkOutcome', '_RemarkOutcome'], errors='ignore'), '6_Operations_Raw', sheet_type="ops_raw")
                st.session_state["_ops_excel_ready_bytes"] = (_ops_xl_sig, dl_buf_o.getvalue())
        if isinstance(st.session_state.get("_ops_excel_ready_bytes"), tuple) and st.session_state["_ops_excel_ready_bytes"][0] == _ops_xl_sig:
            ops_dl2.download_button(
                "⬇️ Download Operations Multi-View Report (Excel)",
                data=st.session_state["_ops_excel_ready_bytes"][1],
                file_name=f"Operations_Performance_Report_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="ops_ready_download_btn"
            )
    # === [MODULE_END: Operations Summary (Main Tab)] ===


# -------------------------------------------------------------
# B. VENDOR PERFORMANCE (With Dynamic User/Vendor Restriction)
# -------------------------------------------------------------
elif choice == "🚚 Vendor Performance":
    # === [MODULE_START: Vendor Performance (Main Tab)] ===
    if ven_perf_raw_view:
        render_vendor_perf_raw_window(data, ven_perf_query)
        st.stop()

    st.markdown("<h2>Vendor Performance (Routewise/Legwise)</h2>", unsafe_allow_html=True)

    if 'Vendor_Perf_Summary' in data and 'Vendor_Perf_Raw' in data:
        df_vperf_raw_full = ensure_route_pair_col(data['Vendor_Perf_Raw'].copy(), 'Route Path')

        if not st.session_state.get('all_vendors', True):
            allowed_v = [normalize_vendor_name(v) for v in st.session_state.get('allowed_vendors', []) if v]
            allowed_v = list(dict.fromkeys([v for v in allowed_v if v]))
            st.info(f"🔒 **Restricted Vendor View:** Showing exclusive performance records for **{', '.join(allowed_v) if allowed_v else 'No Assigned Vendors'}**")
            df_vperf_raw_full = filter_df_by_user_vendors(df_vperf_raw_full, 'VendorName')

        df_vperf_raw, ven_filters = render_unified_filter_bar(
            df_vperf_raw_full,
            key_prefix="ven_main",
            date_col="Date",
            zone_col="Zone" if "Zone" in df_vperf_raw_full.columns else None,
            ro_col="Origin RO" if "Origin RO" in df_vperf_raw_full.columns else None,
            vendor_col="VendorName" if "VendorName" in df_vperf_raw_full.columns else None,
            route_pair_col="Route Pair" if "Route Pair" in df_vperf_raw_full.columns else None,
            route_col="Route Path" if "Route Path" in df_vperf_raw_full.columns else None,
            leg_col="Legwise" if "Legwise" in df_vperf_raw_full.columns else None,
            search_placeholder="Search Route Pair, Route, Leg, Vehicle..."
        )
        selected_zone = ven_filters["zone"]
        selected_ro = ven_filters["ro"]
        selected_vendor_b = ven_filters["vendor"]
        search_q = ven_filters["search"]

        if 'LH Type' in df_vperf_raw.columns:
            _avail_lh = sorted(x for x in df_vperf_raw['LH Type'].dropna().astype(str).unique().tolist() if x)
            _v_lh_opts = ["National LH + Zonal LH (Default SLA)", "ALL SCHEDULED (All LH Types)"] + _avail_lh
            if st.session_state.get("ven_main_lh_filter") not in _v_lh_opts:
                st.session_state["ven_main_lh_filter"] = "National LH + Zonal LH (Default SLA)"
            _sel_v_lh = st.selectbox("🛣️ LH Type Scope (Scheduled Only — Non-Scheduled Excluded):", _v_lh_opts, key="ven_main_lh_filter")
            if _sel_v_lh == "National LH + Zonal LH (Default SLA)":
                df_vperf_raw = df_vperf_raw[df_vperf_raw['LH Type'].astype(str).isin(['National LH', 'Zonal LH'])].copy()
            elif _sel_v_lh != "ALL SCHEDULED (All LH Types)":
                df_vperf_raw = df_vperf_raw[df_vperf_raw['LH Type'].astype(str).eq(_sel_v_lh)].copy()
        if df_vperf_raw.empty:
            st.warning("No Vendor trips found for the selected criteria/duration.")
            st.stop()

        # 1. VENDOR ARRIVAL PERFORMANCE GAUGES (Double-click opens ven_raw=1 full window)
        st.markdown("### Vendor Arrival Performance")
        st.caption("🟢 Ontime Arrival · 🔴 Late Arrival · 🟡 In-Transit · 🟣 Missing Schedule. Double-click any gauge to open full RO/Zone/Vendor breakdown in a new window.")

        st_col = 'Remark with 15 min waiver'
        ven_status_series = df_vperf_raw.get(st_col, pd.Series('', index=df_vperf_raw.index)).fillna('').astype(str).str.strip()
        ven_counts = ven_status_series.value_counts().to_dict()
        ven_total = len(df_vperf_raw)
        _uniq_ven_legs = int(df_vperf_raw.groupby(['VendorName', 'Route Path', 'Legwise'], dropna=False).ngroups) if {'VendorName', 'Route Path', 'Legwise'}.issubset(df_vperf_raw.columns) else 0
        st.caption(f"**{ven_total:,}** trips · **{_uniq_ven_legs:,}** vendor route legs")

        _ven_sd_val = st.session_state.get("ven_main_sd")
        _ven_ed_val = st.session_state.get("ven_main_ed")
        ven_gauge_context = {
            "start": _ven_sd_val.isoformat() if hasattr(_ven_sd_val, "isoformat") else "",
            "end": _ven_ed_val.isoformat() if hasattr(_ven_ed_val, "isoformat") else "",
            "zone": ven_filters.get("zone", "ALL"),
            "ro": ven_filters.get("ro", "ALL"),
            "vendor": ven_filters.get("vendor", "ALL"),
            "route": ven_filters.get("route", "ALL"),
            "leg": ven_filters.get("leg", "ALL"),
            "search": ven_filters.get("search", ""),
            "lh_type": st.session_state.get("ven_main_lh_filter", "National LH + Zonal LH (Default SLA)")
        }
        render_vendor_perf_gauges_open_window(ven_counts, ven_total, ven_gauge_context)

        # Direct Dynamic Vendor Summary Table + Inline Raw Trip Inspector
        st.markdown("---")
        _vh1, _vh2 = st.columns([2.2, 1.4])
        ven_view_mode = _vh2.selectbox(
            "Group Vendor Performance By:",
            ["Vendor + Route + Leg", "Vendor + Route Pair", "Vendor-wise", "RO-wise", "Zone-wise"],
            key="ven_main_group_mode"
        )
        _vh1.markdown(f"### 📋 Vendor Performance Breakdown ({ven_view_mode})")

        def _build_ven_grouped_view(src_v, mode):
            wv = ensure_route_pair_col(src_v.copy(), 'Route Path')
            s_v = wv.get('Remark with 15 min waiver', pd.Series('', index=wv.index)).fillna('').astype(str).str.strip()
            wv['_ot'] = s_v.eq('Ontime Arrival').astype('int32')
            wv['_lt'] = s_v.eq('Late Arrival').astype('int32')
            wv['_it'] = s_v.eq('In-Transit').astype('int32')
            wv['_ms'] = s_v.eq('Missing Schedule').astype('int32')
            # Fast unique-value mapped delay hours parser (10x faster than row-by-row apply)
            _d_raw = wv.get('Delay Hours', pd.Series('', index=wv.index)).fillna('').astype(str)
            _d_map = {v: _delay_str_to_hrs(v) for v in _d_raw.unique()}
            _d_num = pd.to_numeric(_d_raw.map(_d_map), errors='coerce')
            wv['_late_dhrs'] = np.where(wv['_lt'].eq(1) & _d_num.notna(), _d_num.clip(lower=0.0), np.nan)
            k_map = {
                "Vendor + Route + Leg": [c for c in ['Origin RO', 'VendorName', 'Route Pair', 'Route Path', 'Legwise', 'Legs'] if c in wv.columns],
                "Vendor + Route Pair": [c for c in ['VendorName', 'Route Pair'] if c in wv.columns],
                "Vendor-wise": [c for c in ['VendorName'] if c in wv.columns],
                "RO-wise": [c for c in ['Zone', 'Origin RO'] if c in wv.columns],
                "Zone-wise": [c for c in ['Zone'] if c in wv.columns],
            }
            gk = k_map.get(mode, ['VendorName'])
            if not gk:
                return pd.DataFrame(), gk
            agg_v = wv.groupby(gk, dropna=False).agg(
                Total_Trips=('_ot', 'size'),
                _ot_s=('_ot', 'sum'),
                _lt_s=('_lt', 'sum'),
                _it_s=('_it', 'sum'),
                _ms_s=('_ms', 'sum'),
                _avg_d=('_late_dhrs', 'mean')
            ).reset_index()
            if agg_v.empty:
                return pd.DataFrame(), gk
            tot_a = agg_v['Total_Trips'].astype(int)
            ot_a = agg_v['_ot_s'].astype(int)
            lt_a = agg_v['_lt_s'].astype(int)
            it_a = agg_v['_it_s'].astype(int)
            ms_a = agg_v['_ms_s'].astype(int)
            avg_d_a = agg_v['_avg_d'].fillna(0.0)
            ot_p_a = np.where(tot_a > 0, ot_a / tot_a * 100.0, 0.0)
            has_any_ms = bool(ms_a.sum() > 0)

            out_v = agg_v[gk].copy()
            out_v['Total Trips'] = tot_a
            out_v['Ontime Arrival'] = [format_pct_cnt(c, t) for c, t in zip(ot_a, tot_a)]
            out_v['Late Arrival'] = [format_pct_cnt(c, t) for c, t in zip(lt_a, tot_a)]
            out_v['In-Transit'] = [format_pct_cnt(c, t) for c, t in zip(it_a, tot_a)]
            if has_any_ms:
                out_v['Missing Schedule'] = [format_pct_cnt(c, t) for c, t in zip(ms_a, tot_a)]
            out_v['Avg Delay (Hrs)'] = [format_hrs_safe(d) if d > 0 else '0:00' for d in avg_d_a]
            out_v['Status'] = np.where(ot_p_a >= 85, '🟢 Strong', np.where(ot_p_a >= 70, '🟡 Watch', '🔴 Action Needed'))
            out_v['_sl'] = lt_a
            out_v['_sp'] = np.where(tot_a > 0, lt_a / tot_a * 100.0, 0.0)

            if 'Legwise' in out_v.columns and 'Route Path' in out_v.columns:
                out_v['_leg_n'] = extract_leg_num_val(out_v['Legwise'])
                _grp_k = [c for c in ['VendorName', 'Route Pair', 'Route Path'] if c in out_v.columns]
                out_v['_grp_sl'] = out_v.groupby(_grp_k)['_sl'].transform('sum')
                out_v['_grp_tr'] = out_v.groupby(_grp_k)['Total Trips'].transform('sum')
                out_v['_grp_sp'] = np.where(out_v['_grp_tr'] > 0, out_v['_grp_sl'] / out_v['_grp_tr'] * 100.0, 0.0)
                _s_cols = ['_grp_sl', '_grp_sp'] + _grp_k + ['_leg_n']
                _s_asc = [False, False] + [True] * len(_grp_k) + [True]
                out_v = out_v.sort_values(by=_s_cols, ascending=_s_asc, kind='mergesort').drop(
                    columns=['_sl', '_sp', '_leg_n', '_grp_sl', '_grp_tr', '_grp_sp'], errors='ignore'
                ).reset_index(drop=True)
            else:
                out_v = out_v.sort_values(by=['_sl', '_sp', 'Total Trips'], ascending=[False, False, False], kind='mergesort').drop(
                    columns=['_sl', '_sp'], errors='ignore'
                ).reset_index(drop=True)
            return out_v, gk

        ven_summary_tbl, active_ven_keys = _build_ven_grouped_view(df_vperf_raw, ven_view_mode)
        render_centered_html_table(ven_summary_tbl, height=480, csv_filename=f"Vendor_Perf_{ven_view_mode}.csv")

        ven_drill_opts = [f"Select a {ven_view_mode} row to inspect raw trips..."] + [
            " | ".join(str(r.get(k, '')) for k in active_ven_keys) + f" ({r.get('Total Trips', 0)} trips)"
            for _, r in ven_summary_tbl.iterrows()
        ]
        chosen_ven_drill = st.selectbox("🔎 Inspect Raw Vendor Trips:", ven_drill_opts, key="ven_main_raw_inspector")
        if chosen_ven_drill != ven_drill_opts[0]:
            v_idx = ven_drill_opts.index(chosen_ven_drill) - 1
            if 0 <= v_idx < len(ven_summary_tbl):
                sel_vr = ven_summary_tbl.iloc[v_idx]
                mv = pd.Series(True, index=df_vperf_raw.index)
                for kc in active_ven_keys:
                    mv &= df_vperf_raw[kc].fillna('').astype(str).str.strip().eq(str(sel_vr[kc]).strip())
                v_raw_clean = clean_dataframe_for_excel(df_vperf_raw[mv].copy(), sheet_type="ven_raw")
                lbl_v = " · ".join(str(sel_vr[k]) for k in active_ven_keys)
                st.markdown(f"#### 📄 `{lbl_v}` (**{len(v_raw_clean):,} trips**)")
                render_centered_html_table(v_raw_clean, height=380, csv_filename="Vendor_Selected_Raw.csv")

        # On-demand Filter-Signature-Locked Styled Excel Export
        ven_dl_col1, ven_dl_col2 = st.columns([1.8, 3.2])
        _ven_xl_sig = (str(ven_filters), ven_gauge_context["lh_type"], ven_total, ven_view_mode)
        if ven_dl_col1.button("📥 Prepare Styled Vendor Excel Report", key="ven_prepare_excel_btn", type="primary", width="stretch"):
            with st.spinner("Generating styled Vendor Performance Excel..."):
                _v_roll, _ = _build_ven_grouped_view(df_vperf_raw, "Vendor-wise")
                _v_rp, _ = _build_ven_grouped_view(df_vperf_raw, "Vendor + Route Pair")
                _v_rl, _ = _build_ven_grouped_view(df_vperf_raw, "Vendor + Route + Leg")
                dl_buf_v = io.BytesIO()
                with pd.ExcelWriter(dl_buf_v, engine='xlsxwriter') as writer:
                    write_styled_sheet_to_excel(writer, _v_roll, '1_Vendor_Rollup', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _v_rp, '2_Vendor_Route_Pair', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, _v_rl, '3_Vendor_Route_Leg', sheet_type="generic", preserve_order=True)
                    write_styled_sheet_to_excel(writer, df_vperf_raw, '4_Vendor_Raw_Data', sheet_type="ven_raw")
                st.session_state["_ven_excel_ready_bytes"] = (_ven_xl_sig, dl_buf_v.getvalue())
        if isinstance(st.session_state.get("_ven_excel_ready_bytes"), tuple) and st.session_state["_ven_excel_ready_bytes"][0] == _ven_xl_sig:
            ven_dl_col2.download_button(
                "⬇️ Download Vendor Performance Report (Excel)",
                data=st.session_state["_ven_excel_ready_bytes"][1],
                file_name=f"Vendor_Performance_Report_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="ven_ready_download_btn"
            )
    # === [MODULE_END: Vendor Performance (Main Tab)] ===


# -------------------------------------------------------------
# C. VENDOR PAYMENT DASHBOARD 
# -------------------------------------------------------------
elif choice == "💳 Payment Dashboard":
    # === [MODULE_START: Payment Dashboard] ===
    st.markdown("<h2>Pending Payments Tracker</h2>", unsafe_allow_html=True)

    if 'Master_Database' in data or 'Payment_Raw' in data:
        curr_u_id = st.session_state.get('username', 'user')
        _pay_p = FILE_MAP.get('PAYMENT', '')
        _vcm_p = FILE_MAP.get('VENDOR_CATEGORY_MAP', '')
        _uvcm_p = FILE_MAP.get('USER_VENDOR_CATEGORY_MAP', '')
        _pay_prep_sig = (
            file_version(_pay_p) if _pay_p and os.path.exists(_pay_p) else None,
            file_version(_vcm_p) if _vcm_p and os.path.exists(_vcm_p) else None,
            file_version(_uvcm_p) if _uvcm_p and os.path.exists(_uvcm_p) else None,
            curr_u_id,
            bool(st.session_state.get('all_vendors', True)),
            tuple(st.session_state.get('allowed_vendors', []))
        )
        _pay_prep_cache = st.session_state.get('_pay_prepared_frame_cache_v5')
        if _pay_prep_cache and _pay_prep_cache[0] == _pay_prep_sig:
            df_pay = _pay_prep_cache[1]
        else:
            payment_source = data.get('Payment_Raw', data.get('Master_Database', pd.DataFrame()))
            df_pay = prepare_payment_dashboard_frame(payment_source)
            if df_pay.empty and 'Master_Database' in data:
                df_pay = prepare_payment_dashboard_frame(data['Master_Database'])
            if not st.session_state.get('all_vendors', True):
                df_pay = filter_df_by_user_vendors(df_pay, 'Vendor Name')
            st.session_state['_pay_prepared_frame_cache_v5'] = (_pay_prep_sig, df_pay)

        if df_pay.empty:
            st.warning("No active payment records found for your assigned vendor access.")
            st.stop()
        _raw_pay_src = data.get('Payment_Raw', pd.DataFrame())
        if isinstance(_raw_pay_src, pd.DataFrame) and not _raw_pay_src.empty:
            _raw_tot_cnt = len(_raw_pay_src)
            _excl_cnt = max(0, _raw_tot_cnt - len(df_pay))
            st.caption(f"📊 **File Reconciliation:** Total Rows in File: **{_raw_tot_cnt:,}** · Excluded (Cancelled/Declined/Failed): **{_excl_cnt:,}** · Active Bills Loaded: **{len(df_pay):,}**")
        is_admin_user = st.session_state.get('role') == 'Admin'
        all_raw_cats = sorted(
            c for c in df_pay.get('Category', pd.Series(dtype=str)).dropna().astype(str).str.strip().unique().tolist()
            if c and c.upper() not in ('NAN', 'NONE')
        )
        all_pay_vendors = sorted(
            v for v in df_pay.get('Vendor Name', pd.Series(dtype=str)).dropna().astype(str).str.strip().unique().tolist()
            if v and v.upper() not in ('NAN', 'NONE')
        )
        all_pay_uploaders = sorted(
            u for u in df_pay.get('Bill Uploader', pd.Series(dtype=str)).dropna().astype(str).str.strip().unique().tolist()
            if u and u.upper() not in ('NAN', 'NONE')
        )

        # ---------------------------------------------------------
        # A. VENDOR MAPPING CATEGORY & UPLOADER/VENDOR TRACKER
        #    (Single clean expander with tabs — NO nested st.columns!)
        # ---------------------------------------------------------
        with st.expander("🗂️ Vendor Mapping Category & Uploader Tracker", expanded=False):
            admin_cat_map = load_vendor_category_mapping()
            user_cat_map = load_user_vendor_category_mapping(curr_u_id)

            if is_admin_user:
                tab_vcm_admin, tab_vcm_user, tab_utv = st.tabs([
                    "🔒 Vendor Mapping (Admin Global)",
                    "👤 My Personal Category Mapping",
                    "🎯 My Tracked Vendors / Uploader Tracker"
                ])
            else:
                tab_vcm_user, tab_utv, tab_vcm_admin = st.tabs([
                    "👤 My Personal Category Mapping",
                    "🎯 My Tracked Vendors / Uploader Tracker",
                    "🔒 Admin Global Mapping (View Only)"
                ])

            with tab_vcm_admin:
                if is_admin_user:
                    st.caption("Permanent mappings visible to all users. Only Admin can edit or delete these.")
                    ex_a_grps = list(admin_cat_map.keys())
                    sel_a_grp = st.selectbox("Select Global Group or Create New:", ["+ Create New Group"] + ex_a_grps, key="vcm_admin_sel_grp")
                    if sel_a_grp == "+ Create New Group":
                        a_grp_name = st.text_input("New Global Mapping Name:", placeholder="e.g. Vehicle Vendors bill", key="vcm_admin_new_name").strip()
                        a_def_cats = []
                    else:
                        a_grp_name = sel_a_grp
                        a_def_cats = [c for c in admin_cat_map.get(sel_a_grp, []) if c in all_raw_cats]
                    a_chosen = st.multiselect(
                        "Assign Raw Categories:",
                        options=sorted(set(all_raw_cats) | set(a_def_cats)),
                        default=a_def_cats,
                        key=f"vcm_admin_cats_{re.sub(r'[^A-Za-z0-9]+', '_', sel_a_grp)}"
                    )
                    ab1, ab2 = st.columns(2)
                    if ab1.button("💾 Save Global Mapping", key="vcm_admin_save", type="primary", width="stretch"):
                        if not a_grp_name:
                            st.error("Enter a group name.")
                        else:
                            admin_cat_map[a_grp_name] = a_chosen
                            save_vendor_category_mapping(admin_cat_map)
                            st.session_state.pop('_pay_prepared_frame_cache_v5', None)
                            st.success(f"Saved permanent mapping **{a_grp_name}**.")
                            st.rerun()
                    if sel_a_grp != "+ Create New Group":
                        if ab2.button("🗑️ Delete Global Mapping", key="vcm_admin_del", width="stretch"):
                            admin_cat_map.pop(sel_a_grp, None)
                            save_vendor_category_mapping(admin_cat_map)
                            st.session_state.pop('_pay_prepared_frame_cache_v5', None)
                            st.success(f"Deleted **{sel_a_grp}**.")
                            st.rerun()
                else:
                    st.caption("Permanent mappings set by Admin (read-only for users).")
                if admin_cat_map:
                    render_centered_html_table(pd.DataFrame([
                        {"Global Mapping": g, "Count": len(cs), "Categories": ", ".join(cs)}
                        for g, cs in admin_cat_map.items()
                    ]), height=200)

            with tab_vcm_user:
                st.caption(f"Personal category mappings for **`{curr_u_id}`** (only visible to your account; Admin permanent mappings stay intact).")
                ex_u_grps = list(user_cat_map.keys())
                sel_u_grp = st.selectbox("Select Personal Group or Create New:", ["+ Create New Group"] + ex_u_grps, key="vcm_user_sel_grp")
                if sel_u_grp == "+ Create New Group":
                    u_grp_name = st.text_input("New Personal Mapping Name:", placeholder="e.g. My Feeder Bills", key="vcm_user_new_name").strip()
                    u_def_cats = []
                else:
                    u_grp_name = sel_u_grp
                    u_def_cats = [c for c in user_cat_map.get(sel_u_grp, []) if c in all_raw_cats]
                u_chosen = st.multiselect(
                    "Assign Raw Categories:",
                    options=sorted(set(all_raw_cats) | set(u_def_cats)),
                    default=u_def_cats,
                    key=f"vcm_user_cats_{re.sub(r'[^A-Za-z0-9]+', '_', sel_u_grp)}"
                )
                ub1, ub2 = st.columns(2)
                if ub1.button("💾 Save Personal Mapping", key="vcm_user_save", type="primary", width="stretch"):
                    if not u_grp_name:
                        st.error("Enter a group name.")
                    else:
                        user_cat_map[u_grp_name] = u_chosen
                        save_user_vendor_category_mapping(curr_u_id, user_cat_map)
                        st.session_state.pop('_pay_prepared_frame_cache_v5', None)
                        st.success(f"Saved personal mapping **{u_grp_name}**.")
                        st.rerun()
                if sel_u_grp != "+ Create New Group":
                    if ub2.button("🗑️ Delete Personal Mapping", key="vcm_user_del", width="stretch"):
                        user_cat_map.pop(sel_u_grp, None)
                        save_user_vendor_category_mapping(curr_u_id, user_cat_map)
                        st.session_state.pop('_pay_prepared_frame_cache_v5', None)
                        st.success(f"Deleted **{sel_u_grp}**.")
                        st.rerun()
                if user_cat_map:
                    render_centered_html_table(pd.DataFrame([
                        {"My Mapping": g, "Count": len(cs), "Categories": ", ".join(cs)}
                        for g, cs in user_cat_map.items()
                    ]), height=200)

            with tab_utv:
                st.caption(f"Saved separately for **`{curr_u_id}`**. Pick the Vendors and/or Bill Uploader names you want to track payment performance for.")
                my_trackers = load_user_tracked_vendors(curr_u_id)
                ex_t_grps = list(my_trackers.keys())
                sel_t_grp = st.selectbox("Select Tracker Group or Create New:", ["+ Create New Tracker"] + ex_t_grps, key="utv_sel_grp")
                if sel_t_grp == "+ Create New Tracker":
                    t_name_in = st.text_input("Tracker Name:", placeholder="e.g. My Uploaded Vendors", key="utv_new_name").strip()
                    t_def_vends = []
                    t_def_upls = []
                else:
                    t_name_in = sel_t_grp
                    t_info = my_trackers.get(sel_t_grp, {})
                    t_def_vends = [v for v in t_info.get("vendors", []) if v in all_pay_vendors]
                    t_def_upls = [u for u in t_info.get("uploaders", []) if u in all_pay_uploaders]

                t_vends_in = st.multiselect(
                    "Select Vendors to Track:",
                    options=sorted(set(all_pay_vendors) | set(t_def_vends)),
                    default=t_def_vends,
                    key=f"utv_vends_{re.sub(r'[^A-Za-z0-9]+', '_', sel_t_grp)}"
                )
                t_upls_in = st.multiselect(
                    "Select Bill Uploader Name(s) (optional):",
                    options=sorted(set(all_pay_uploaders) | set(t_def_upls)),
                    default=t_def_upls,
                    key=f"utv_upls_{re.sub(r'[^A-Za-z0-9]+', '_', sel_t_grp)}"
                )
                tb1, tb2 = st.columns(2)
                if tb1.button("💾 Save Tracker", key="utv_save_btn", type="primary", width="stretch"):
                    if not t_name_in:
                        st.error("Please enter a tracker name.")
                    elif not t_vends_in and not t_upls_in:
                        st.error("Select at least one Vendor or Bill Uploader.")
                    else:
                        my_trackers[t_name_in] = {"vendors": t_vends_in, "uploaders": t_upls_in}
                        save_user_tracked_vendors(curr_u_id, my_trackers)
                        st.success(f"Saved tracker **{t_name_in}** ({len(t_vends_in)} vendors, {len(t_upls_in)} uploaders).")
                        st.rerun()
                if sel_t_grp != "+ Create New Tracker":
                    if tb2.button("🗑️ Delete Tracker", key="utv_del_btn", width="stretch"):
                        my_trackers.pop(sel_t_grp, None)
                        save_user_tracked_vendors(curr_u_id, my_trackers)
                        st.success(f"Deleted tracker **{sel_t_grp}**.")
                        st.rerun()

                if my_trackers:
                    render_centered_html_table(pd.DataFrame([
                        {
                            "Tracker Name": tn,
                            "Vendors": len(ti.get("vendors", [])),
                            "Uploaders": ", ".join(ti.get("uploaders", [])) or "—"
                        }
                        for tn, ti in my_trackers.items()
                    ]), height=200)

        # Top Unified Filter Bar
        pay_date_col = "Base Date" if "Base Date" in df_pay.columns else ("Invoice Date" if "Invoice Date" in df_pay.columns else None)
        df_pay, pay_filters = render_unified_filter_bar(
            df_pay,
            key_prefix="pay_main",
            date_col=pay_date_col,
            zone_col="Zone" if "Zone" in df_pay.columns else None,
            ro_col="RO Name" if "RO Name" in df_pay.columns else None,
            vendor_col="Vendor Name" if "Vendor Name" in df_pay.columns else None,
            route_col=None,
            search_placeholder="Search Invoice Id, Bill No., Month, Vendor, RO, Uploader..."
        )

        # Invoice Month + Vendor Mapping Category + Invoice Category + My Tracked Vendors/Uploaders Filter Row
        pf0, pf1, pf2, pf3 = st.columns([1.0, 1.15, 1.25, 1.25])

        month_vals = _sort_month_labels_desc([
            m for m in df_pay.get('Invoice Month', pd.Series(dtype=str)).dropna().astype(str).str.strip().unique().tolist()
            if m and m.upper() not in ('NAN', 'NONE', '')
        ])
        sel_inv_months = pf0.multiselect(
            "📅 Invoice Month:",
            options=month_vals,
            default=[],
            placeholder="All Months",
            key="pay_inv_month_filter"
        )
        if sel_inv_months and 'Invoice Month' in df_pay.columns:
            df_pay = df_pay[df_pay['Invoice Month'].astype(str).isin(sel_inv_months)].copy()

        # Build Vendor Mapping Category filter options (Admin Global + User Personal)
        admin_cat_map_f = load_vendor_category_mapping()
        user_cat_map_f = load_user_vendor_category_mapping(curr_u_id)
        vmc_filter_map = {}
        for g_n, c_l in admin_cat_map_f.items():
            vmc_filter_map[g_n] = {str(x).strip().lower() for x in (c_l or [])}
        for g_n, c_l in user_cat_map_f.items():
            vmc_filter_map[f"{g_n} (My Mapping)"] = {str(x).strip().lower() for x in (c_l or [])}
        vmc_opts = ["ALL"] + list(vmc_filter_map.keys()) + ["Unmapped"]
        sel_vmc = pf1.selectbox("Vendor Mapping Category:", vmc_opts, key="pay_vmc_filter")
        if sel_vmc != "ALL":
            if sel_vmc == "Unmapped":
                df_pay = df_pay[df_pay['Vendor Mapping Category'].astype(str).eq("Unmapped")].copy()
            else:
                target_cat_set = vmc_filter_map.get(sel_vmc, set())
                df_pay = df_pay[df_pay['Category'].fillna('').astype(str).str.strip().str.lower().isin(target_cat_set)].copy()

        cat_opts = ["ALL"] + sorted(
            v for v in df_pay['Category'].dropna().astype(str).unique().tolist() if v
        ) if 'Category' in df_pay.columns else ["ALL"]
        sel_cat = pf2.selectbox("Invoice Category:", cat_opts, key="pay_cat_filter")
        if sel_cat != "ALL":
            df_pay = df_pay[df_pay['Category'].astype(str).eq(sel_cat)].copy()

        # Build My Tracked Vendors / Uploader Tracker filter options
        tracker_choices = {}
        my_t_dict = load_user_tracked_vendors(curr_u_id)
        for t_n, t_info in my_t_dict.items():
            tracker_choices[f"⭐ {t_n}"] = t_info
        if is_admin_user:
            all_t_db = load_all_user_tracked_vendors()
            for u_other, u_t_dict in all_t_db.items():
                if u_other == curr_u_id:
                    continue
                for t_n, t_info in (u_t_dict or {}).items():
                    tracker_choices[f"👤 {u_other} · {t_n}"] = t_info

        tracker_opts = ["ALL"] + list(tracker_choices.keys())
        sel_tracker = pf3.selectbox("👤 Vendor / Uploader Tracker:", tracker_opts, key="pay_tracker_filter")
        if sel_tracker != "ALL" and sel_tracker in tracker_choices:
            t_sel_info = tracker_choices[sel_tracker]
            t_v_set = {str(x).strip().upper() for x in t_sel_info.get("vendors", [])}
            t_u_set = {str(x).strip().upper() for x in t_sel_info.get("uploaders", [])}
            t_mask = pd.Series(False, index=df_pay.index)
            if t_v_set and 'Vendor Name' in df_pay.columns:
                t_mask |= df_pay['Vendor Name'].fillna('').astype(str).str.strip().str.upper().isin(t_v_set)
            if t_u_set and 'Bill Uploader' in df_pay.columns:
                t_mask |= df_pay['Bill Uploader'].fillna('').astype(str).str.strip().str.upper().isin(t_u_set)
            df_pay = df_pay[t_mask].copy()

        if df_pay.empty:
            st.info("No payment records match the selected filters.")
            st.stop()

        # Exact 5-bucket sequence: Payment Pending / Paid -> Draft -> Cost Control Pending -> Finance Pending -> Finance Hold
        bucket_labels = [
            'Payment Pending / Paid',
            'Draft',
            'Cost Control Pending',
            'Finance Pending',
            'Finance Hold'
        ]
        pay_total_bills = len(df_pay)
        payment_counts = df_pay['Payment Group'].value_counts().to_dict()

        if "pay_gauge_bucket_filter" not in st.session_state:
            st.session_state["pay_gauge_bucket_filter"] = "ALL"

        def _pick_pay_gauge(chosen_b):
            if st.session_state.get("pay_gauge_bucket_filter") == chosen_b:
                st.session_state["pay_gauge_bucket_filter"] = "ALL"
            else:
                st.session_state["pay_gauge_bucket_filter"] = chosen_b

        st.markdown("### Payment Status Overview")
        st.caption(f"🟢 Payment Pending / Paid · 🔴 Draft · 🟡 Cost Control Pending · 🟡 Finance Pending · 🔴 Finance Hold · **{pay_total_bills:,}** active bills (double-click any gauge to filter below)")

        pay_gauge_specs = [
            ('Payment Pending / Paid', int(payment_counts.get('Payment Pending / Paid', 0)), '#16a34a', '#f0fdf4', '#bbf7d0', '🟢'),
            ('Draft', int(payment_counts.get('Draft', 0)), '#dc2626', '#fef2f2', '#fecaca', '🔴'),
            ('Cost Control Pending', int(payment_counts.get('Cost Control Pending', 0)), '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
            ('Finance Pending', int(payment_counts.get('Finance Pending', 0)), '#f59e0b', '#fffbeb', '#fde68a', '🟡'),
            ('Finance Hold', int(payment_counts.get('Finance Hold', 0)), '#dc2626', '#fef2f2', '#fecaca', '🔴'),
        ]

        p_track_c = '#e2e8f0' if THEME_IS_LIGHT else 'rgba(148,163,184,.22)'
        p_text_c = '#0f172a' if THEME_IS_LIGHT else selected_theme['text']
        p_muted_c = '#475569' if THEME_IS_LIGHT else selected_theme['muted']
        active_pay_bkt = st.session_state.get("pay_gauge_bucket_filter", "ALL")

        p_cards = []
        for p_lbl, p_cnt, p_col, p_lbg, p_lbd, p_ico in pay_gauge_specs:
            p_pct = (p_cnt / pay_total_bills * 100.0) if pay_total_bills else 0.0
            p_dash = 201.06 * min(100.0, max(0.0, p_pct)) / 100.0
            p_bg = p_lbg if THEME_IS_LIGHT else selected_theme['card1']
            p_bd = p_lbd if THEME_IS_LIGHT else selected_theme['line']
            p_ring = f'box-shadow: 0 0 0 2.5px {p_col}, 0 8px 20px rgba(15,23,42,.10);' if active_pay_bkt == p_lbl else 'box-shadow: 0 4px 14px rgba(15,23,42,.05);'
            p_cards.append(
                f'<div class="pg-card" role="button" tabindex="0" data-label="{html_module.escape(p_lbl, quote=True)}" '
                f'title="Double-click to filter {html_module.escape(p_lbl)} below" '
                f'style="background:{p_bg};border-color:{p_bd};{p_ring}">'
                f'<div class="pg-label">{p_ico} {html_module.escape(p_lbl)}</div>'
                f'<svg viewBox="0 0 180 108" role="img" aria-label="{p_pct:.1f} percent">'
                f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{p_track_c}" stroke-width="13" stroke-linecap="round" pathLength="201.06"/>'
                f'<path d="M 18 90 A 72 72 0 0 1 162 90" fill="none" stroke="{p_col}" stroke-width="13" stroke-linecap="round" stroke-dasharray="{p_dash:.2f} 201.06" pathLength="201.06"/>'
                f'<text x="90" y="75" text-anchor="middle" font-size="27" font-weight="850" fill="{p_text_c}">{p_pct:.1f}%</text>'
                f'<text x="90" y="99" text-anchor="middle" font-size="14" font-weight="800" fill="{p_col}">{p_cnt:,} bills</text>'
                f'</svg>'
                f'<div class="pg-sub">out of <strong>{pay_total_bills:,}</strong> bills</div>'
                f'<div class="pg-hint">Double-click to filter below</div>'
                f'</div>'
            )

        p_html = (
            f'<!doctype html><html><head><meta charset="utf-8"><style>'
            f'* {{ box-sizing:border-box; }}'
            f'body {{ margin:0; padding:2px; font-family:Inter,system-ui,-apple-system,Arial,sans-serif; background:transparent; color:{p_text_c}; user-select:none; }}'
            f'.grid {{ display:grid; grid-template-columns:repeat(5,minmax(145px,1fr)); gap:10px; }}'
            f'.pg-card {{ border:1px solid; border-radius:15px; padding:10px 8px 8px; text-align:center; cursor:pointer; transition:transform .14s ease, box-shadow .14s ease; }}'
            f'.pg-card:hover {{ transform:translateY(-2px); box-shadow:0 10px 22px rgba(15,23,42,.12) !important; }}'
            f'.pg-label {{ font-size:12px; font-weight:800; color:{p_text_c}; min-height:22px; display:flex; align-items:center; justify-content:center; }}'
            f'svg {{ display:block; width:min(100%,168px); height:auto; margin:0 auto; overflow:visible; }}'
            f'.pg-sub {{ font-size:11px; font-weight:600; color:{p_muted_c}; margin-top:2px; }}'
            f'.pg-sub strong {{ color:{p_text_c}; font-weight:800; }}'
            f'.pg-hint {{ font-size:10px; font-weight:650; color:{selected_theme["blue"]}; margin-top:3px; opacity:.82; }}'
            f'.pg-card:hover .pg-hint {{ opacity:1; text-decoration:underline; }}'
            f'@media(max-width:1050px) {{ .grid {{ grid-template-columns:repeat(3,minmax(145px,1fr)); }} }}'
            f'@media(max-width:650px) {{ .grid {{ grid-template-columns:repeat(2,minmax(140px,1fr)); }} }}'
            f'</style></head><body><div class="grid">{"".join(p_cards)}</div><script>'
            f'function pickPayGauge(card) {{'
            f'  const targetLabel = "__PAY_GPICK__" + card.dataset.label;'
            f'  try {{'
            f'    const btns = window.parent.document.querySelectorAll("button");'
            f'    for (const b of btns) {{'
            f'      if ((b.innerText || b.textContent || "").trim() === targetLabel) {{ b.click(); return; }}'
            f'    }}'
            f'  }} catch (e) {{}}'
            f'}}'
            f'document.querySelectorAll(".pg-card").forEach((card) => {{'
            f'  card.addEventListener("dblclick", (e) => {{ e.preventDefault(); pickPayGauge(card); }});'
            f'  card.addEventListener("keydown", (e) => {{ if (e.key === "Enter") {{ e.preventDefault(); pickPayGauge(card); }} }});'
            f'}});'
            f'</script></body></html>'
        )
        st.components.v1.html(p_html, height=202, scrolling=False)

        # Safe keyed offscreen trigger container (NEVER affects outer page block!)
        st.markdown("""
        <style>
        .st-key-pay_gauge_triggers_box {
            position: fixed !important; left: -9999px !important; top: -9999px !important;
            width: 0px !important; height: 0px !important; max-height: 0px !important;
            overflow: hidden !important; opacity: 0 !important; margin: 0 !important; padding: 0 !important;
            pointer-events: none !important;
        }
        </style>
        """, unsafe_allow_html=True)
        try:
            _pay_t_box = st.container(key="pay_gauge_triggers_box")
        except TypeError:
            _pay_t_box = st.container()
        with _pay_t_box:
            for p_idx, (p_lbl, _, _, _, _, _) in enumerate(pay_gauge_specs):
                st.button(
                    f"__PAY_GPICK__{p_lbl}",
                    key=f"pay_gpick_{p_idx}_{re.sub(r'[^A-Za-z0-9]+', '_', p_lbl)}",
                    on_click=_pick_pay_gauge,
                    args=(p_lbl,)
                )

        if active_pay_bkt != "ALL":
            pb1, pb2 = st.columns([4.5, 1.2])
            pb1.info(f"Gauge filter active: **{active_pay_bkt}** (double-click same gauge or click Show All)")
            if pb2.button("↺ Show All", key="pay_gauge_reset_btn", width="stretch"):
                st.session_state["pay_gauge_bucket_filter"] = "ALL"
                st.rerun()

        # Summary Table with Group-By Switcher: RO-wise / Vendor-wise / Uploader-wise / Month-wise
        st.markdown('### 📋 Payment Performance Summary')
        pay_grp_mode = st.radio(
            "Group Summary By:",
            ["RO-wise", "Vendor-wise", "Uploader-wise", "Month-wise"],
            horizontal=True,
            key="pay_summary_group_mode"
        )

        if pay_grp_mode == "RO-wise":
            grp_col_name, grp_disp_label = get_col(df_pay, ['RO Name']), 'RO'
        elif pay_grp_mode == "Vendor-wise":
            grp_col_name, grp_disp_label = get_col(df_pay, ['Vendor Name']), 'Vendor'
        elif pay_grp_mode == "Month-wise":
            grp_col_name, grp_disp_label = get_col(df_pay, ['Invoice Month']), 'Invoice Month'
        else:
            grp_col_name, grp_disp_label = get_col(df_pay, ['Bill Uploader']), 'Bill Uploader'

        bill_no_col_pay = get_col(df_pay, ['Bill No.', 'Bill No', 'BillNo'])
        summary_cols_out = [grp_disp_label, 'Total Bills'] + bucket_labels + (['Bill No.'] if (pay_grp_mode == "Uploader-wise" and bill_no_col_pay) else [])
        if grp_col_name and not df_pay.empty:
            _g_clean = df_pay[grp_col_name].fillna('').astype(str).str.strip().replace('', 'Unassigned')
            _piv_p = pd.crosstab(_g_clean, df_pay['Payment Group']).reindex(columns=bucket_labels, fill_value=0)
            _tot_p = _piv_p.sum(axis=1).astype(int)
            payment_summary = pd.DataFrame({grp_disp_label: _piv_p.index.astype(str), 'Total Bills': _tot_p.values})
            for bucket in bucket_labels:
                payment_summary[bucket] = [format_pct_cnt(c, t) for c, t in zip(_piv_p[bucket].values, _tot_p.values)]
            if pay_grp_mode == "Uploader-wise" and bill_no_col_pay:
                _b_src_all = df_pay[df_pay['Payment Group'].eq(active_pay_bkt)] if active_pay_bkt != "ALL" else df_pay
                _b_grp_s = _b_src_all[grp_col_name].fillna('').astype(str).str.strip().replace('', 'Unassigned')
                _b_vals = _b_src_all[bill_no_col_pay].fillna('').astype(str).str.strip()
                _b_map = {}
                for _gk_u, _bv_u in zip(_b_grp_s.tolist(), _b_vals.tolist()):
                    if _bv_u and _bv_u.upper() not in ('NAN', 'NONE'):
                        _lst = _b_map.setdefault(_gk_u, [])
                        if _bv_u not in _lst:
                            _lst.append(_bv_u)
                payment_summary['Bill No.'] = [
                    (', '.join(_b_map.get(k, [])) if len(_b_map.get(k, [])) <= 5 else ', '.join(_b_map.get(k, [])[:5]) + f" (+{len(_b_map.get(k, [])) - 5} more)") if _b_map.get(k) else '—'
                    for k in payment_summary[grp_disp_label].tolist()
                ]
        else:
            payment_summary = pd.DataFrame(columns=summary_cols_out)
        if not payment_summary.empty:
            if pay_grp_mode == "Month-wise":
                _m_order = {m: idx for idx, m in enumerate(_sort_month_labels_desc(payment_summary[grp_disp_label].astype(str).tolist()))}
                payment_summary['_m_ord'] = payment_summary[grp_disp_label].astype(str).map(_m_order).fillna(9999)
                payment_summary = payment_summary.sort_values(by='_m_ord', ascending=True).drop(columns=['_m_ord']).reset_index(drop=True)
            else:
                def _extract_cnt(s):
                    m = re.search(r'\((\d+)\)', str(s))
                    return int(m.group(1)) if m else 0
                _stuck_cols = [c for c in ['Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold'] if c in payment_summary.columns]
                if _stuck_cols:
                    payment_summary['_stuck_ord'] = sum(payment_summary[c].map(_extract_cnt) for c in _stuck_cols)
                    payment_summary = payment_summary.sort_values(by=['_stuck_ord', 'Total Bills'], ascending=[False, False], kind='mergesort').drop(columns=['_stuck_ord']).reset_index(drop=True)
                else:
                    payment_summary = payment_summary.sort_values(by='Total Bills', ascending=False, kind='mergesort').reset_index(drop=True)

        if payment_summary.empty:
            st.info('No payment rows match the selected filters.')
        else:
            render_centered_html_table(payment_summary, height=460)

            # Focused Invoice Drill-Down (auto-filters if a gauge is active!)
            st.markdown('### 📄 Detailed Invoice Records')
            pc1, pc2 = st.columns([1.4, 1.4])
            pay_ro_pick = pc1.selectbox(f'Filter Invoices by {grp_disp_label}:', [f'ALL {grp_disp_label.upper()}S'] + payment_summary[grp_disp_label].astype(str).tolist(), key='pay_ro_inspector')
            default_bkt_idx = (bucket_labels.index(active_pay_bkt) + 1) if active_pay_bkt in bucket_labels else 0
            pay_bkt_pick = pc2.selectbox('Filter by Payment Bucket:', ['ALL BUCKETS'] + bucket_labels, index=default_bkt_idx, key='pay_bkt_inspector')

            detail = df_pay.copy()
            if pay_ro_pick != f'ALL {grp_disp_label.upper()}S' and grp_col_name:
                detail = detail[detail[grp_col_name].fillna('').astype(str).str.strip().eq(pay_ro_pick)].copy()
            if pay_bkt_pick != 'ALL BUCKETS':
                detail = detail[detail['Payment Group'].eq(pay_bkt_pick)].copy()
            elif active_pay_bkt != 'ALL':
                detail = detail[detail['Payment Group'].eq(active_pay_bkt)].copy()

            if 'Amount' in detail.columns:
                detail['Amount'] = pd.to_numeric(detail['Amount'], errors='coerce').fillna(0.0)
            if 'Days Pending' in detail.columns and 'Amount' in detail.columns:
                detail = detail.sort_values(by=['Days Pending', 'Amount'], ascending=[False, False])
            total_detail_cnt = len(detail)
            compact_display = compact_detail_frame(detail.head(400), 'pay_raw')
            st.caption(f"Showing top **{len(compact_display):,}** of **{total_detail_cnt:,}** matching invoices (sorted by highest Days Pending). Download Excel for all {total_detail_cnt:,} rows.")
            render_centered_html_table(compact_display, height=520, max_rows=400)

            pay_dl1, pay_dl2 = st.columns([1.6, 3.4])
            _pay_xl_sig = (str(pay_filters), pay_grp_mode, pay_ro_pick, pay_bkt_pick, active_pay_bkt, total_detail_cnt, len(payment_summary))
            if pay_dl1.button('📥 Prepare Payment Report (Excel)', key='pay_prep_excel_btn', type='primary', width="stretch"):
                with st.spinner('Generating formatted Payment Excel...'):
                    compact_full = compact_detail_frame(detail, 'pay_raw')
                    pay_bytes = io.BytesIO()
                    with pd.ExcelWriter(pay_bytes, engine='xlsxwriter') as writer:
                        write_styled_sheet_to_excel(writer, payment_summary, f'{pay_grp_mode}_Summary', sheet_type='generic', preserve_order=True)
                        write_styled_sheet_to_excel(writer, compact_full, 'Detailed_Invoices', sheet_type='pay_raw', preserve_order=True)
                    st.session_state['_pay_excel_ready_bytes'] = (_pay_xl_sig, pay_bytes.getvalue())
            if isinstance(st.session_state.get('_pay_excel_ready_bytes'), tuple) and st.session_state['_pay_excel_ready_bytes'][0] == _pay_xl_sig:
                pay_dl2.download_button(
                    '⬇️ Download Payment Report (Excel)',
                    data=st.session_state['_pay_excel_ready_bytes'][1],
                    file_name=f"Payment_Dashboard_{get_ist_now():%d_%b_%Y}.xlsx",
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    key='payment_detail_download'
                )
    # === [MODULE_END: Payment Dashboard] ===

# -------------------------------------------------------------
# D. COMMUNICATION HUB (3 Full Sub-Modules: National, Vendor, RO)
# -------------------------------------------------------------
elif choice == "📱 Communication Hub":
    # === [MODULE_START: Communication Hub] ===
    st.markdown("<h2>📱 Communication Hub (National Routes, Vendors & Regional Offices)</h2>", unsafe_allow_html=True)
    
    df_ops_raw_base = ensure_route_pair_col(data.get('Legwise_Processed_Data', pd.DataFrame()).copy(), 'Route Path')
    df_ven_raw_base = ensure_route_pair_col(data.get('Vendor_Perf_Raw', pd.DataFrame()).copy(), 'Route Path')
    if not df_ven_raw_base.empty and 'VendorName' in df_ven_raw_base.columns:
        df_ven_raw_base['VendorName'] = df_ven_raw_base['VendorName'].apply(normalize_vendor_name)
    if not st.session_state.get('all_vendors', True):
        df_ven_raw_base = filter_df_by_user_vendors(df_ven_raw_base, 'VendorName')
        
    df_pay_base = prepare_payment_dashboard_frame(data.get('Payment_Raw', data.get('Master_Database', pd.DataFrame())))
    if not st.session_state.get('all_vendors', True):
        df_pay_base = filter_df_by_user_vendors(df_pay_base, 'Vendor Name')
    df_cpk_raw_base = data.get('CPK_Raw_Data', pd.DataFrame()).copy()
    
    df_ven_raw_hub, is_hub_filtered, hub_dur_str = render_duration_selector(df_ven_raw_base, 'Date', 'comm_hub')
    if is_hub_filtered and not df_ops_raw_base.empty:
        sd_hub = st.session_state.get('comm_hub_sd')
        ed_hub = st.session_state.get('comm_hub_ed')
        ops_dt = pd.to_datetime(df_ops_raw_base['MCD_StartDate'], dayfirst=True, errors='coerce')
        df_ops_raw_hub = df_ops_raw_base[(ops_dt.dt.date >= sd_hub) & (ops_dt.dt.date <= ed_hub)].copy()
        df_ops_sum_hub = build_ops_summary_from_raw(df_ops_raw_hub)
        df_ven_sum_hub = build_vendor_summary_from_raw(df_ven_raw_hub)
        if not df_cpk_raw_base.empty and 'Date' in df_cpk_raw_base.columns:
            cpk_dt = pd.to_datetime(df_cpk_raw_base['Date'], dayfirst=True, errors='coerce')
            df_cpk_raw_hub = df_cpk_raw_base[(cpk_dt.dt.date >= sd_hub) & (cpk_dt.dt.date <= ed_hub)].copy()
        else:
            df_cpk_raw_hub = df_cpk_raw_base
    else:
        df_ops_raw_hub = df_ops_raw_base
        df_ops_sum_hub = ensure_route_pair_col(data.get('Legwise_Route_Summary', pd.DataFrame()).copy(), 'Route Path')
        df_ven_sum_hub = build_vendor_summary_from_raw(df_ven_raw_hub)
        df_cpk_raw_hub = df_cpk_raw_base

    hub_ops_outcomes = ops_remark_outcome_series(df_ops_raw_hub)
    hub_ops_total = len(df_ops_raw_hub)
    hub_ops_ontime = int(hub_ops_outcomes.eq('Ontime Dep, Ontime Arr').sum()) if hub_ops_total else 0
    hub_ops_ontime_pct = hub_ops_ontime / hub_ops_total * 100 if hub_ops_total else 0
    hub_vendor_status_col = get_col(df_ven_raw_hub, ['Remark with 15 min waiver'])
    hub_vendor_status = (
        df_ven_raw_hub[hub_vendor_status_col].fillna('').astype(str)
        if hub_vendor_status_col else pd.Series('', index=df_ven_raw_hub.index)
    )
    hub_vendor_late = int(hub_vendor_status.str.contains('Late Arrival', case=False, na=False).sum())
    hub_vendor_total = len(df_ven_raw_hub)
    hub_vendor_late_pct = hub_vendor_late / hub_vendor_total * 100 if hub_vendor_total else 0
    hub_payment_counts = df_pay_base.get('Payment Group', pd.Series('', index=df_pay_base.index)).value_counts()
    hub_payment_followup = sum(
        int(hub_payment_counts.get(bucket, 0))
        for bucket in ['Finance Pending', 'Finance Hold', 'Draft', 'Cost Control Pending']
    )
    hub_util_trips = (
        int(pd.to_numeric(df_cpk_raw_hub['Trips'], errors='coerce').fillna(0).sum())
        if 'Trips' in df_cpk_raw_hub.columns else len(df_cpk_raw_hub)
    )
    hub_util_label = 'Utilization trips' if 'Trips' in df_cpk_raw_hub.columns else 'Utilization rows'
    hub_insights = []
    if hub_ops_total:
        hub_insights.append(f"Operations end-to-end on-time rate is {hub_ops_ontime_pct:.1f}% for the selected window.")
    if hub_vendor_total:
        hub_insights.append(f"Vendor late-arrival rate is {hub_vendor_late_pct:.1f}% for the selected window.")
    if hub_payment_followup:
        hub_insights.append(f"{hub_payment_followup:,} available payment records are in finance, draft, or cost-control follow-up buckets.")
    render_powerbi_insights(
        'Communication Hub Network Pulse',
        [('Operations trips', f'{hub_ops_total:,}'), ('Ops on-time end-to-end', f'{hub_ops_ontime_pct:.1f}%'),
         ('Vendor late arrivals', f'{hub_vendor_late:,}'), ('Payment follow-up records', f'{hub_payment_followup:,}'),
         (hub_util_label, f'{hub_util_trips:,}')],
        hub_insights,
        period_note=f"Operational, vendor, and utilization signals use {hub_dur_str}; payment records show the available invoice set."
    )

    _comm_tab_opts = [
        "🛣️ 1. National Route Ops & Vendor Summary",
        "🚚 2. Individual & Bulk Vendor Hub",
        "🏢 3. Regionwise (RO) All-Module Summary"
    ]
    if st.session_state.get("comm_hub_active_tab") not in _comm_tab_opts:
        st.session_state["comm_hub_active_tab"] = _comm_tab_opts[0]
    active_comm_tab = st.radio("Communication Hub View:", _comm_tab_opts, horizontal=True, key="comm_hub_active_tab", label_visibility="collapsed")
    st.markdown("---")

    # =========================================================
    # HUB TAB 1: NATIONAL ROUTE OPS & VENDOR PERFORMANCE (ROUND TRIP)
    # =========================================================
    if active_comm_tab == _comm_tab_opts[0]:
        st.markdown("### 🛣️ National Route Round-Trip Ops & Vendor Summary")
        st.caption("Select any National Round-Trip pair below. Duplicate PAN vendor names (like E WHEELS) are automatically combined into 1 row. If a route has 2 different vendors, you can either send combined or select an individual vendor!")
        
        col_nr1, col_nr2, col_nr3 = st.columns([1.2, 1.1, 1.3])
        dynamic_nat_pairs = {k: list(v) for k, v in NATIONAL_ROUTE_PAIRS.items()}
        _all_known_nat = {r.strip().upper() for rlist in dynamic_nat_pairs.values() for r in rlist}
        _nat_src_ops = data.get('Legwise_Processed_Data', pd.DataFrame())
        if not _nat_src_ops.empty and {'LH Type', 'Route Path'}.issubset(_nat_src_ops.columns):
            _nat_only = _nat_src_ops[_nat_src_ops['LH Type'].astype(str).eq('National LH')]['Route Path'].dropna().astype(str).str.strip().unique().tolist()
            _auto_groups = {}
            for _rt in _nat_only:
                if _rt.upper() not in _all_known_nat:
                    _pk = get_route_pair(_rt)
                    _auto_groups.setdefault(_pk, []).append(_rt)
            for _pk, _rlist in sorted(_auto_groups.items()):
                dynamic_nat_pairs[_rlist[0]] = sorted(set(_rlist))
        pair_keys = list(dynamic_nat_pairs.keys())
        selected_pair_key = col_nr1.selectbox(
            "1. Select National Round-Trip Route Pair (Auto-Updated):",
            pair_keys,
            format_func=lambda k: f"{k}  🔄  ({' / '.join(dynamic_nat_pairs[k])})"
        )
        
        active_routes = dynamic_nat_pairs[selected_pair_key]
        
        nat_ops_sum = sort_by_route_and_leg(df_ops_sum_hub[df_ops_sum_hub['Route Path'].isin(active_routes)].copy()) if not df_ops_sum_hub.empty else pd.DataFrame()
        nat_ops_raw = sort_by_route_and_leg(df_ops_raw_hub[df_ops_raw_hub['Route Path'].isin(active_routes)].copy()) if not df_ops_raw_hub.empty else pd.DataFrame()
        
        nat_ven_raw_all = sort_by_route_and_leg(df_ven_raw_hub[df_ven_raw_hub['Route Path'].isin(active_routes)].copy()) if not df_ven_raw_hub.empty else pd.DataFrame()
        
        route_vendors = sorted(nat_ven_raw_all['VendorName'].dropna().unique().tolist()) if not nat_ven_raw_all.empty else []
        
        selected_nat_vendor = col_nr2.selectbox(
            "2. Select Vendor (For Vendor Perf & Mail):",
            ["ALL VENDORS (Combined)"] + route_vendors,
            key="nat_ven_sel"
        )
        
        v_master_nat = {}
        if os.path.exists(FILE_MAP.get("VENDOR_MASTER")):
            try:
                with open(FILE_MAP.get("VENDOR_MASTER"), 'r') as f:
                    v_master_nat = json.load(f)
            except:
                pass
        default_nat_mail = v_master_nat.get(selected_nat_vendor, {}).get("email", "") if selected_nat_vendor != "ALL VENDORS (Combined)" else ""
        
        nat_emails = col_nr3.text_input(
            "3. Recipient Email IDs (comma separated):",
            value=default_nat_mail,
            placeholder="e.g. anurag@trackon.in, vendor@gmail.com",
            key="nat_mail_input"
        )
        
        st.markdown(f"**Included UP/DOWN Routes:** `{'` , `'.join(active_routes)}` | **Active Vendors on Route:** `{', '.join(route_vendors) if route_vendors else 'None'}`")
        
        if selected_nat_vendor != "ALL VENDORS (Combined)":
            nat_ven_raw = nat_ven_raw_all[nat_ven_raw_all['VendorName'] == selected_nat_vendor].copy()
            nat_ven_sum = build_vendor_summary_from_raw(nat_ven_raw)
            mail_recipient_title = selected_nat_vendor
            vendor_tag_file = f"_{selected_nat_vendor.replace(' ', '_')}"
        else:
            nat_ven_raw = nat_ven_raw_all
            nat_ven_sum = build_vendor_summary_from_raw(nat_ven_raw)
            mail_recipient_title = "Team / Vendor Partner" if len(route_vendors) != 1 else route_vendors[0]
            vendor_tag_file = ""

        v_subj_tag = f" [{selected_nat_vendor}]" if selected_nat_vendor != "ALL VENDORS (Combined)" else ""
        nat_subject = f"{selected_pair_key} round trip ops and Vendor performance{v_subj_tag} - {hub_dur_str}"
        nat_body = build_clean_email_message(
            recipient_title=mail_recipient_title,
            duration_label=f"{selected_pair_key} Round Trip ({hub_dur_str})",
            ops_sum_df=nat_ops_sum,
            ven_sum_df=nat_ven_sum
        )
        nat_gmail_url = f"https://mail.google.com/mail/?view=cm&fs=1&to={urllib.parse.quote(nat_emails.strip())}&su={urllib.parse.quote(nat_subject)}&body={urllib.parse.quote(nat_body)}&authuser=lh.fleetops@trackon.in"
        
        btn_c1, btn_c2 = st.columns(2)
        _nat_sig = (selected_pair_key, selected_nat_vendor, hub_dur_str)
        if btn_c1.button(f"1️⃣ Prepare {selected_pair_key} Excel (4 Sheets) 📊", key="comm_nat_prep_btn", width="stretch", type="primary"):
            with st.spinner("Generating Round-Trip Excel..."):
                nat_excel_buf = io.BytesIO()
                with pd.ExcelWriter(nat_excel_buf, engine='xlsxwriter') as writer:
                    write_styled_sheet_to_excel(writer, nat_ven_sum, 'Current_Vendor_Performance', sheet_type="ven_sum")
                    write_styled_sheet_to_excel(writer, nat_ven_raw, 'Vendor_Performance_Raw_Data', sheet_type="ven_raw")
                    write_styled_sheet_to_excel(writer, nat_ops_sum, 'Current_Ops_Performance', sheet_type="ops_sum")
                    write_styled_sheet_to_excel(writer, nat_ops_raw, 'Ops_Performance_Raw_Data', sheet_type="ops_raw")
                st.session_state["_comm_nat_xl"] = (_nat_sig, nat_excel_buf.getvalue())
        if st.session_state.get("_comm_nat_xl") and st.session_state["_comm_nat_xl"][0] == _nat_sig:
            btn_c1.download_button(
                f"⬇️ Download {selected_pair_key} Excel",
                data=st.session_state["_comm_nat_xl"][1],
                file_name=f"{selected_pair_key}{vendor_tag_file}_RoundTrip_Ops_Vendor_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="comm_nat_dl_btn"
            )
        btn_c2.markdown(
            f'<a href="{nat_gmail_url}" target="_blank"><button style="background-color: #EF4444; color: white; padding: 10px; border: none; border-radius: 8px; width: 100%; cursor: pointer; font-weight: 600;">2️⃣ Send Mail in 1-Click (Gmail) ✉️</button></a>',
            unsafe_allow_html=True
        )
        
        st.markdown("#### Preview: Current Vendor Performance")
        ven_prev_df = clean_dataframe_for_excel(nat_ven_sum, sheet_type="ven_sum")
        render_summary_with_raw_drilldown(
            ven_prev_df, nat_ven_raw, 'National route vendor performance', 'ven_raw', 'comm_national_vendor_drilldown'
        )
        
        st.markdown("#### Preview: Current Ops Performance (Full Route)")
        ops_prev_df = clean_dataframe_for_excel(nat_ops_sum, sheet_type="ops_sum")
        render_summary_with_raw_drilldown(
            ops_prev_df, nat_ops_raw, 'National route operations performance', 'ops_raw', 'comm_national_ops_drilldown'
        )

    # =========================================================
    # HUB TAB 2: INDIVIDUAL VENDOR & BULK MESSAGING HUB
    # =========================================================
    elif active_comm_tab == _comm_tab_opts[1]:
        if not df_ven_sum_hub.empty and not df_ven_raw_hub.empty:
            df_vperf_sum = df_ven_sum_hub.copy()
            df_vperf_raw = df_ven_raw_hub.copy()
            
            if st.session_state.get('role') == 'Admin':
                with st.expander("🛠 Manage Vendor Master Contacts", expanded=False):
                    st.caption("Save Vendor WhatsApp and Email IDs for quick communication.")
                    vendor_master_file = FILE_MAP.get("VENDOR_MASTER")
                    v_master_data = {}
                    if os.path.exists(vendor_master_file):
                        try:
                            with open(vendor_master_file, 'r') as f:
                                v_master_data = json.load(f)
                        except:
                            pass
                    
                    with st.form("vendor_master_form"):
                        col_m1, col_m2, col_m3 = st.columns(3)
                        all_vendors_list = sorted(df_vperf_sum['VendorName'].dropna().unique().tolist())
                        vm_name = col_m1.selectbox("Select Vendor Name", all_vendors_list)
                        pre_wp = v_master_data.get(vm_name, {}).get("whatsapp", "")
                        pre_em = v_master_data.get(vm_name, {}).get("email", "")
                        vm_wp = col_m2.text_input("WhatsApp No (with country code e.g. 9198...)", value=pre_wp)
                        vm_email = col_m3.text_input("Email ID (comma separated allowed)", value=pre_em)
                        
                        if st.form_submit_button("💾 Save to Master"):
                            v_master_data[vm_name] = {"whatsapp": vm_wp.strip(), "email": vm_email.strip()}
                            with open(vendor_master_file, 'w') as f:
                                json.dump(v_master_data, f)
                            st.success(f"Contact details for {vm_name} saved successfully!")
                st.markdown("---")
            
            df_vperf_sum = ensure_route_pair_col(df_vperf_sum, 'Route Path')
            df_vperf_raw = ensure_route_pair_col(df_vperf_raw, 'Route Path')
            st.markdown("### 🔍 Individual Vendor Messaging & Report")
            col1, col2, col_rp, col3, col4 = st.columns([0.9, 0.9, 1.1, 1.1, 1.6])
            
            all_zones = sorted(df_vperf_sum['Zone'].dropna().unique().tolist()) if 'Zone' in df_vperf_sum.columns else []
            selected_zone = col1.selectbox("Filter Zone:", ["ALL"] + all_zones, key="vh_z")
            if selected_zone != "ALL":
                df_vperf_sum = df_vperf_sum[df_vperf_sum['Zone'] == selected_zone]
                df_vperf_raw = df_vperf_raw[df_vperf_raw['Zone'] == selected_zone]
                
            all_ros = sorted(df_vperf_sum['Origin RO'].dropna().unique().tolist())
            selected_ro = col2.selectbox("Filter RO:", ["ALL"] + all_ros, key="vh_r")
            if selected_ro != "ALL":
                df_vperf_sum = df_vperf_sum[df_vperf_sum['Origin RO'] == selected_ro]
                df_vperf_raw = df_vperf_raw[df_vperf_raw['Origin RO'] == selected_ro]

            all_rpairs = sorted(df_vperf_sum['Route Pair'].dropna().unique().tolist()) if 'Route Pair' in df_vperf_sum.columns else []
            selected_rpair = col_rp.selectbox("Filter Route Pair:", ["ALL"] + all_rpairs, key="vh_rp")
            if selected_rpair != "ALL":
                df_vperf_sum = df_vperf_sum[df_vperf_sum['Route Pair'] == selected_rpair]
                df_vperf_raw = df_vperf_raw[df_vperf_raw['Route Pair'] == selected_rpair]

            all_routes = sorted(df_vperf_sum['Route Path'].dropna().unique().tolist())
            selected_route = col3.selectbox("Filter Route:", ["ALL"] + all_routes, key="vh_rt")
            if selected_route != "ALL":
                df_vperf_sum = df_vperf_sum[df_vperf_sum['Route Path'] == selected_route]
                df_vperf_raw = df_vperf_raw[df_vperf_raw['Route Path'] == selected_route]
                
            all_vendors_filtered = sorted(df_vperf_sum['VendorName'].dropna().unique().tolist())
            selected_vendor = col4.selectbox("Select Vendor for Detailed View:", ["ALL"] + all_vendors_filtered, key="vh_v")
            
            if selected_vendor != "ALL":
                target_vendor = selected_vendor
                ven_sum = sort_by_route_and_leg(df_vperf_sum[df_vperf_sum['VendorName'] == target_vendor].copy())
                ven_raw = sort_by_route_and_leg(df_vperf_raw[df_vperf_raw['VendorName'] == target_vendor].copy())
                
                st.markdown(f"#### Performance View: `{target_vendor}`")
                ind_ven_prev = clean_dataframe_for_excel(ven_sum, sheet_type="ven_sum")
                render_summary_with_raw_drilldown(
                    ind_ven_prev, ven_raw, f'{target_vendor} performance', 'ven_raw', 'comm_vendor_detail_drilldown'
                )

                v_master_data_live = {}
                if os.path.exists(FILE_MAP.get("VENDOR_MASTER")):
                    try:
                        with open(FILE_MAP.get("VENDOR_MASTER"), 'r') as f:
                            v_master_data_live = json.load(f)
                    except:
                        pass
                ven_contact = v_master_data_live.get(target_vendor, {})
                wp_num = ven_contact.get("whatsapp", "")
                saved_email = ven_contact.get("email", "")
                
                custom_ven_email = st.text_input("Recipient Email ID(s) (optional):", value=saved_email, placeholder="Enter email or leave blank to type in Gmail", key="ind_ven_email")
                
                msg = build_clean_email_message(
                    recipient_title=target_vendor,
                    duration_label=hub_dur_str,
                    ven_sum_df=ven_sum
                )
                
                ven_file_name = f"{target_vendor}_Performance_Report.xlsx"
                _ven_hub_sig = (target_vendor, hub_dur_str)
                c1, c2, c3 = st.columns(3)
                if c1.button("1️⃣ Prepare Styled Excel 📊", key="comm_ven_prep_btn", width="stretch", type="primary"):
                    with st.spinner("Generating Vendor Excel..."):
                        output_ven = io.BytesIO()
                        with pd.ExcelWriter(output_ven, engine='xlsxwriter') as writer:
                            write_styled_sheet_to_excel(writer, ven_sum, 'Performance_Summary', sheet_type="ven_sum")
                            write_styled_sheet_to_excel(writer, ven_raw, 'Raw_Trip_Details', sheet_type="ven_raw")
                        st.session_state["_comm_ven_xl"] = (_ven_hub_sig, output_ven.getvalue())
                if st.session_state.get("_comm_ven_xl") and st.session_state["_comm_ven_xl"][0] == _ven_hub_sig:
                    c1.download_button(
                        "⬇️ Download Vendor Excel",
                        data=st.session_state["_comm_ven_xl"][1],
                        file_name=ven_file_name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                        key="comm_ven_dl_btn"
                    )
                
                encoded_msg = urllib.parse.quote(msg)
                wp_url = f"https://api.whatsapp.com/send?phone={wp_num}&text={encoded_msg}"
                c2.markdown(f'<a href="{wp_url}" target="_blank"><button style="background-color: #25D366; color: white; padding: 10px; border: none; border-radius: 8px; width: 100%; cursor: pointer; font-weight: 600;">2️⃣ Open WhatsApp 💬</button></a>', unsafe_allow_html=True)
                
                subject = urllib.parse.quote(f"Trackon Performance Report: {target_vendor} - {hub_dur_str}")
                gmail_url = f"https://mail.google.com/mail/?view=cm&fs=1&to={urllib.parse.quote(custom_ven_email.strip())}&su={subject}&body={encoded_msg}&authuser=lh.fleetops@trackon.in"
                c3.markdown(f'<a href="{gmail_url}" target="_blank"><button style="background-color: #EF4444; color: white; padding: 10px; border: none; border-radius: 8px; width: 100%; cursor: pointer; font-weight: 600;">3️⃣ Open in Gmail 🌐</button></a>', unsafe_allow_html=True)

            st.markdown("---")
            if st.session_state.get('role') == 'Admin':
                st.markdown("### 🚀 Bulk Messaging Hub (All Saved Vendors)")
                v_master_data_live = {}
                if os.path.exists(FILE_MAP.get("VENDOR_MASTER")):
                    try:
                        with open(FILE_MAP.get("VENDOR_MASTER"), 'r') as f:
                            v_master_data_live = json.load(f)
                    except:
                        pass
                saved_vendors_in_data = [v for v in v_master_data_live.keys() if v in all_vendors_filtered]
                if not saved_vendors_in_data:
                    st.info("No saved vendors found in current filtered data. Save them in Vendor Master first.")
                else:
                    for v_name in saved_vendors_in_data:
                        v_email = v_master_data_live[v_name].get("email", "")
                        v_sum = sort_by_route_and_leg(df_vperf_sum[df_vperf_sum['VendorName'] == v_name].copy())
                        if v_sum.empty:
                            continue
                        v_total_trips = int(v_sum['Total_Trips'].sum())
                        v_msg = build_clean_email_message(recipient_title=v_name, duration_label=hub_dur_str, ven_sum_df=v_sum)
                        v_subject = urllib.parse.quote(f"Trackon Performance Report: {v_name} - {hub_dur_str}")
                        v_gmail_url = f"https://mail.google.com/mail/?view=cm&fs=1&to={urllib.parse.quote(v_email)}&su={v_subject}&body={urllib.parse.quote(v_msg)}&authuser=lh.fleetops@trackon.in"
                        
                        b1, b2 = st.columns([3, 1])
                        b1.markdown(f"**{v_name}** (Trips: {v_total_trips} | Email: `{v_email or 'Not Set'}`)")
                        b2.markdown(f'<a href="{v_gmail_url}" target="_blank"><button style="background-color: #EF4444; color: white; padding: 5px 15px; border: none; border-radius: 6px; width: 100%; cursor: pointer; font-size: 14px; font-weight: 600;">✉️ Compose</button></a>', unsafe_allow_html=True)
                        st.divider()

    # =========================================================
    # HUB TAB 3: REGIONWISE (RO) ALL-MODULE MASTER SUMMARY & FAILURES
    # =========================================================
    elif active_comm_tab == _comm_tab_opts[2]:
        st.markdown("### 🏢 Regionwise (RO) Complete Report & Failures Generator")
        st.caption("Select any RO (e.g. DELRO, AMDRO, HPJRO, MUMRO) to generate its complete multi-module Excel workbook (Ops, Vendor, CPK/Util, Payments) and send email in 1 click.")
        
        ro_set = {"DELRO", "AMDRO", "HPJRO", "MUMRO", "BLRRO", "HYDRO", "CCURO", "PATRO", "LKORO", "JPRRO", "INDRO", "MAHRO", "BBSRO", "GAURO", "CHIRO"}
        if not df_ops_sum_hub.empty and 'Origin RO' in df_ops_sum_hub.columns:
            ro_set.update(df_ops_sum_hub['Origin RO'].dropna().unique().tolist())
        if not df_ven_sum_hub.empty and 'Origin RO' in df_ven_sum_hub.columns:
            ro_set.update(df_ven_sum_hub['Origin RO'].dropna().unique().tolist())
        if not df_pay_base.empty and 'RO Name' in df_pay_base.columns:
            ro_set.update(df_pay_base['RO Name'].dropna().astype(str).str.upper().unique().tolist())
        if not df_cpk_raw_hub.empty and 'RO_Clean' in df_cpk_raw_hub.columns:
            ro_set.update(df_cpk_raw_hub['RO_Clean'].dropna().astype(str).str.upper().unique().tolist())
            
        ro_list_sorted = sorted([r for r in ro_set if r and r not in ['NAN', 'MISSING RO', 'UNKNOWN']])
        
        rc1, rc2, rc3 = st.columns([1, 1, 1.5])
        sel_ro_hub = rc1.selectbox("Select Regional Office (RO):", ro_list_sorted, index=ro_list_sorted.index("DELRO") if "DELRO" in ro_list_sorted else 0)
        ro_mode = rc2.selectbox("Report Mode:", ["All Modules (Full Master + Failures)", "Only Failures / Exceptions"])
        ro_emails_in = rc3.text_input("RO Recipient Email IDs (optional):", placeholder="e.g. rm.delro@trackon.in (or leave blank)", key="ro_mail_in")
        
        ro_ops_sum = sort_by_route_and_leg(df_ops_sum_hub[df_ops_sum_hub['Origin RO'].astype(str).str.upper() == sel_ro_hub].copy()) if not df_ops_sum_hub.empty else pd.DataFrame()
        ro_ops_raw = sort_by_route_and_leg(df_ops_raw_hub[df_ops_raw_hub['Origin RO'].astype(str).str.upper() == sel_ro_hub].copy()) if not df_ops_raw_hub.empty else pd.DataFrame()
        ro_ops_fail_raw = ro_ops_raw[ro_ops_raw['Remark'].astype(str).str.contains('Late|No Dep|Missing', case=False, na=False)].copy() if not ro_ops_raw.empty else pd.DataFrame()
        
        ro_ven_sum = sort_by_route_and_leg(df_ven_sum_hub[df_ven_sum_hub['Origin RO'].astype(str).str.upper() == sel_ro_hub].copy()) if not df_ven_sum_hub.empty else pd.DataFrame()
        ro_ven_raw = sort_by_route_and_leg(df_ven_raw_hub[df_ven_raw_hub['Origin RO'].astype(str).str.upper() == sel_ro_hub].copy()) if not df_ven_raw_hub.empty else pd.DataFrame()
        ro_ven_fail_raw = ro_ven_raw[ro_ven_raw['Remark with 15 min waiver'].astype(str).str.contains('Late|Missing', case=False, na=False)].copy() if not ro_ven_raw.empty else pd.DataFrame()
        
        ro_pay_raw = df_pay_base[df_pay_base['RO Name'].astype(str).str.strip().str.upper() == sel_ro_hub].copy() if not df_pay_base.empty else pd.DataFrame()
        ro_cpk_raw = df_cpk_raw_hub[df_cpk_raw_hub['RO_Clean'].astype(str).str.strip().str.upper() == sel_ro_hub].copy() if not df_cpk_raw_hub.empty else pd.DataFrame()
        ro_cpk_tables = build_cpk_tables_from_raw(ro_cpk_raw)
        
        k1, k2, k3, k4 = st.columns(4)
        k1.metric(f"{sel_ro_hub} Ops Trips", int(ro_ops_sum['Total_Trips'].sum()) if not ro_ops_sum.empty else 0)
        k2.metric(f"{sel_ro_hub} Ops Failures", len(ro_ops_fail_raw))
        k3.metric(f"{sel_ro_hub} Vendor Late Trips", len(ro_ven_fail_raw))
        k4.metric(f"{sel_ro_hub} Payment Records", len(ro_pay_raw))

        st.markdown(f'#### `{sel_ro_hub}` payment buckets · count and percentage')
        comm_payment_buckets = ['Payment Pending / Paid', 'Draft', 'Cost Control Pending', 'Finance Pending', 'Finance Hold']
        comm_payment_total = len(ro_pay_raw)
        comm_payment_row = {'RO': sel_ro_hub, 'Total Bills': comm_payment_total}
        for bucket in comm_payment_buckets:
            bucket_count = int(ro_pay_raw.get('Payment Group', pd.Series('', index=ro_pay_raw.index)).eq(bucket).sum())
            bucket_pct = bucket_count / comm_payment_total * 100 if comm_payment_total else 0
            comm_payment_row[bucket] = f'{bucket_count:,} · {bucket_pct:.1f}%'
        comm_payment_summary = pd.DataFrame([comm_payment_row])
        if not ro_pay_raw.empty:
            payment_event = st.dataframe(
                style_ui_dataframe(comm_payment_summary), width="stretch", hide_index=True,
                on_select='rerun', selection_mode='single-cell', key='comm_ro_payment_bucket_click'
            )
            payment_row_idx, payment_col = get_selected_cell_from_event(payment_event, comm_payment_summary)
            if payment_row_idx is not None:
                payment_detail = ro_pay_raw.copy()
                if payment_col in comm_payment_buckets:
                    payment_detail = payment_detail[payment_detail['Payment Group'].eq(payment_col)].copy()
                payment_compact = compact_detail_frame(payment_detail, 'pay_raw')
                st.markdown(f'Focused payment records · {payment_col if payment_col in comm_payment_buckets else "all buckets"} · {len(payment_compact):,}')
                render_centered_html_table(payment_compact, height=360)
                payment_excel = io.BytesIO()
                with pd.ExcelWriter(payment_excel, engine='xlsxwriter') as writer:
                    write_styled_sheet_to_excel(writer, comm_payment_summary, 'Payment_Summary', sheet_type='payment_summary')
                    write_styled_sheet_to_excel(writer, payment_compact, 'Focused_Payments', sheet_type='pay_raw')
                st.download_button(
                    '📥 Download focused payment records (formatted Excel)', data=payment_excel.getvalue(),
                    file_name=f'{sel_ro_hub}_Focused_Payment_Records.xlsx',
                    mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                    key='comm_ro_payment_download'
                )
            else:
                st.caption('Click a payment count or percentage to show matching invoices.')
        else:
            st.info(f'No payment records available for {sel_ro_hub}.')

        ro_subject = f"Trackon {sel_ro_hub} Regional Performance & Exception Report - {hub_dur_str}"
        ro_body = build_clean_email_message(
            recipient_title=f"{sel_ro_hub} Regional Team",
            duration_label=f"{sel_ro_hub} ({hub_dur_str})",
            ops_sum_df=ro_ops_sum,
            ven_sum_df=ro_ven_sum,
            pay_df=ro_pay_raw,
            cpk_df=ro_cpk_tables['CPK_National_Zonal_Master']
        )
        ro_gmail_url = f"https://mail.google.com/mail/?view=cm&fs=1&to={urllib.parse.quote(ro_emails_in.strip())}&su={urllib.parse.quote(ro_subject)}&body={urllib.parse.quote(ro_body)}&authuser=lh.fleetops@trackon.in"

        rb1, rb2 = st.columns(2)
        _ro_hub_sig = (sel_ro_hub, ro_mode, hub_dur_str)
        if rb1.button(f"1️⃣ Prepare {sel_ro_hub} Complete Excel Report 📊", key="comm_ro_prep_btn", width="stretch", type="primary"):
            with st.spinner(f"Generating {sel_ro_hub} Excel report..."):
                ro_excel_buf = io.BytesIO()
                with pd.ExcelWriter(ro_excel_buf, engine='xlsxwriter') as writer:
                    write_styled_sheet_to_excel(writer, ro_ops_sum, 'Ops_Summary', sheet_type="ops_sum")
                    write_styled_sheet_to_excel(writer, ro_ops_fail_raw, 'Ops_Failures_Raw', sheet_type="ops_raw")
                    if "All Modules" in ro_mode:
                        write_styled_sheet_to_excel(writer, ro_ops_raw, 'Ops_All_Raw', sheet_type="ops_raw")
                    write_styled_sheet_to_excel(writer, ro_ven_sum, 'Vendor_Summary', sheet_type="ven_sum")
                    write_styled_sheet_to_excel(writer, ro_ven_fail_raw, 'Vendor_Failures_Raw', sheet_type="ven_raw")
                    if "All Modules" in ro_mode:
                        write_styled_sheet_to_excel(writer, ro_ven_raw, 'Vendor_All_Raw', sheet_type="ven_raw")
                        if not ro_cpk_tables['CPK_National_Zonal_Master'].empty:
                            write_styled_sheet_to_excel(writer, add_total_row_cpk_df(ro_cpk_tables['CPK_National_Zonal_Master']), 'CPK_Nat_Zonal', sheet_type="cpk")
                        if not ro_cpk_tables['CPK_Feeder_Regional'].empty:
                            write_styled_sheet_to_excel(writer, add_total_row_cpk_df(ro_cpk_tables['CPK_Feeder_Regional']), 'CPK_Feeder_Reg', sheet_type="cpk")
                        if not ro_cpk_tables['CPK_Coloader'].empty:
                            write_styled_sheet_to_excel(writer, add_total_row_cpk_df(ro_cpk_tables['CPK_Coloader']), 'CPK_Coloader', sheet_type="cpk")
                        if not ro_cpk_raw.empty:
                            write_styled_sheet_to_excel(writer, ro_cpk_raw, 'CPK_Raw', sheet_type="cpk_raw")
                        if not ro_pay_raw.empty:
                            write_styled_sheet_to_excel(writer, ro_pay_raw, 'Payment_Records', sheet_type="pay_raw")
                st.session_state["_comm_ro_xl"] = (_ro_hub_sig, ro_excel_buf.getvalue())
        if st.session_state.get("_comm_ro_xl") and st.session_state["_comm_ro_xl"][0] == _ro_hub_sig:
            rb1.download_button(
                f"⬇️ Download {sel_ro_hub} Complete Excel",
                data=st.session_state["_comm_ro_xl"][1],
                file_name=f"{sel_ro_hub}_Master_Performance_Report_{get_ist_now():%d_%b_%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="comm_ro_dl_btn"
            )
        rb2.markdown(
            f'<a href="{ro_gmail_url}" target="_blank"><button style="background-color: #EF4444; color: white; padding: 10px; border: none; border-radius: 8px; width: 100%; cursor: pointer; font-weight: 600;">2️⃣ Send {sel_ro_hub} Mail in 1-Click (Gmail) ✉️</button></a>',
            unsafe_allow_html=True
        )

        st.markdown(f"#### Preview: `{sel_ro_hub}` Vendor Performance Summary")
        ro_ven_prev = clean_dataframe_for_excel(ro_ven_sum, sheet_type="ven_sum")
        render_summary_with_raw_drilldown(
            ro_ven_prev, ro_ven_raw, f'{sel_ro_hub} vendor performance', 'ven_raw', 'comm_ro_vendor_drilldown'
        )

        st.markdown(f"#### Preview: `{sel_ro_hub}` Operations Exception Summary")
        ro_ops_prev = clean_dataframe_for_excel(ro_ops_sum, sheet_type="ops_sum")
        render_summary_with_raw_drilldown(
            ro_ops_prev, ro_ops_raw, f'{sel_ro_hub} operations summary', 'ops_raw', 'comm_ro_ops_drilldown'
        )
        if not ro_cpk_tables.get('CPK_National_Zonal_UpDown', pd.DataFrame()).empty:
            st.markdown(f"#### Preview: `{sel_ro_hub}` National and Zonal Utilization")
            comm_util_summary = ro_cpk_tables['CPK_National_Zonal_UpDown'].copy()
            if 'Overall Util %' in comm_util_summary.columns:
                util_values = pd.to_numeric(comm_util_summary['Overall Util %'], errors='coerce')
                if util_values.dropna().le(1).all():
                    util_values = util_values * 100
                comm_util_summary['Overall Util %'] = util_values.map(lambda value: f'{value:.1f}%' if pd.notna(value) else '')
            render_summary_with_raw_drilldown(
                comm_util_summary, ro_cpk_raw,
                f'{sel_ro_hub} national-zonal utilization', 'cpk_raw', 'comm_ro_utilization_drilldown',
                match_columns=[('VendorRO', 'RO_Clean'), ('Route (UP/DOWN)', 'Final_Route'), ('Type', 'Final_Type')]
            )

    # === [MODULE_END: Communication Hub] ===

# -------------------------------------------------------------
# E. NETWORK UTILIZATION v2 (Dynamic Engine + AI Fleet Optimizer + AVP Excel)
# -------------------------------------------------------------
elif choice == "💰 Network Utilization":
    render_network_utilization_v2(data)

# -------------------------------------------------------------
# F. TODAY'S CALL ACTION PLAN (MOM) (100% Legacy Lookup Restored)
# -------------------------------------------------------------
elif choice == "📝 Today's Call Action Plan":
    # === [MODULE_START: Action Plan (MOM)] ===
    st.markdown("<h2>Today's Call Action Plan (MOM)</h2>", unsafe_allow_html=True)
    st.caption("Here you can view, export, and email all the action plans you saved across modules.")
    
    ap_data = load_action_plans()
    records = []
    
    sr_no = 1
    for mod, plans in ap_data.items():
        for ref, plan in plans.items():
            if " || " in ref:
                ro_part, ref_part = ref.split(" || ", 1)
            else:
                ro_part = "UNKNOWN"
                ref_part = ref
                
                try:
                    if mod == "Operations Summary" and 'Legwise_Route_Summary' in data:
                        pts = ref_part.split(" | ")
                        if len(pts) >= 2:
                            m = data['Legwise_Route_Summary'][(data['Legwise_Route_Summary']['Route Path'] == pts[0].strip()) & (data['Legwise_Route_Summary']['Legwise'] == pts[1].strip())]
                            if not m.empty: ro_part = str(m['Origin RO'].iloc[0])
                    elif mod == "Vendor Performance" and 'Vendor_Perf_Summary' in data:
                        pts = ref_part.split(" | ")
                        if len(pts) >= 3:
                            m = data['Vendor_Perf_Summary'][(data['Vendor_Perf_Summary']['VendorName'] == pts[0].strip()) & (data['Vendor_Perf_Summary']['Route Path'] == pts[1].strip()) & (data['Vendor_Perf_Summary']['Legwise'] == pts[2].strip())]
                            if not m.empty: ro_part = str(m['Origin RO'].iloc[0])
                    elif mod == "Payment Dashboard":
                        ro_part = ref_part.split(" | ")[0].strip()
                    elif mod == "Network Utilization - Route" and 'CPK_National_Zonal_Master' in data:
                        pts = ref_part.split(" | ")
                        if len(pts) >= 2:
                            m = data['CPK_National_Zonal_Master'][(data['CPK_National_Zonal_Master']['Route Pair'] == pts[0].strip()) & (data['CPK_National_Zonal_Master']['Type'] == pts[1].strip())]
                            if not m.empty: ro_part = str(m['VendorRO'].iloc[0])
                    elif mod == "Network Utilization - Vehicle" and 'CPK_Feeder_Regional' in data:
                        pts = ref_part.split(" | ")
                        if len(pts) >= 1:
                            m = data['CPK_Feeder_Regional'][data['CPK_Feeder_Regional']['Vehicle No'] == pts[0].strip()]
                            if not m.empty: ro_part = str(m['VendorRO'].iloc[0])
                    elif mod == "Network Utilization - Coloader" and 'CPK_Coloader' in data:
                        pts = ref_part.split(" | ")
                        if len(pts) >= 3:
                            m = data['CPK_Coloader'][(data['CPK_Coloader']['Vendor(s)'] == pts[0].strip()) & (data['CPK_Coloader']['Vehicle No'] == pts[1].strip()) & (data['CPK_Coloader']['Route'] == pts[2].strip())]
                            if not m.empty: ro_part = str(m['VendorRO'].iloc[0])
                except Exception:
                    pass
                
            records.append({
                "S.No.": sr_no,
                "Origin RO": ro_part,
                "Module Name": mod, 
                "Reference (Route/Vendor/Invoice)": ref_part, 
                "Action Plan Details": plan
            })
            sr_no += 1
            
    if not records:
        render_powerbi_insights(
            'Action Plan Coverage',
            [('Saved action plans', '0'), ('Regional offices', '0'), ('Modules represented', '0')],
            ['No saved plans are available yet; action plans entered in module tables will appear here.']
        )
        st.info("ℹ️ No action plans are saved yet. Add an Action Plan in another module to see it here.")
    else:
        df_ap = pd.DataFrame(records)
        
        all_ros_ap = sorted(df_ap['Origin RO'].unique().tolist())
        filter_ro_ap = st.selectbox("Filter Action Plans by Origin RO:", ["ALL"] + all_ros_ap)
        
        if filter_ro_ap != "ALL":
            df_ap = df_ap[df_ap['Origin RO'] == filter_ro_ap]
            df_ap['S.No.'] = range(1, len(df_ap) + 1)

        action_module_counts = df_ap['Module Name'].value_counts() if 'Module Name' in df_ap.columns else pd.Series(dtype=int)
        action_insights = []
        if not action_module_counts.empty:
            action_insights.append(
                f"Most represented module: `{str(action_module_counts.index[0]).replace('`', '')}` "
                f"with {int(action_module_counts.iloc[0]):,} action plans."
            )
        if filter_ro_ap != 'ALL':
            action_insights.append(f"The current view is scoped to `{filter_ro_ap}`.")
        render_powerbi_insights(
            'Action Plan Portfolio',
            [('Plans in view', f'{len(df_ap):,}'),
             ('Regional offices', f"{df_ap['Origin RO'].nunique():,}" if 'Origin RO' in df_ap.columns else '—'),
             ('Modules represented', f"{df_ap['Module Name'].nunique():,}" if 'Module Name' in df_ap.columns else '—')],
            action_insights,
            period_note='Counts reflect the selected RO filter and saved action plans.'
        )
        
        render_centered_html_table(df_ap, height=460)
        
        email_body = "Dear Team,\n\nPlease find the Action Plans discussed in today's call below:\n\n"
        current_mod = ""
        for _, r in df_ap.iterrows():
            if r['Module Name'] != current_mod:
                email_body += f"\n=== {r['Module Name'].upper()} ===\n"
                current_mod = r['Module Name']
            email_body += f"{r['S.No.']}. [{r['Origin RO']}] Ref: {r['Reference (Route/Vendor/Invoice)']}\n"
            email_body += f"   👉 Action: {r['Action Plan Details']}\n\n"
            
        email_body += "Thanks,\nAjay Singh Rawat\nFleet Operation Executive"
        
        st.markdown("---")
        st.markdown("### 📤 Export & Share")
        
        c1, c2 = st.columns(2)
        if c1.button("1️⃣ Prepare Action Plan (Excel) 📥", key="ap_prep_xl_btn", width="stretch", type="primary"):
            _ap_buf = io.BytesIO()
            with pd.ExcelWriter(_ap_buf, engine='xlsxwriter') as writer:
                write_styled_sheet_to_excel(writer, df_ap, 'Action_Plans', sheet_type="mom")
            st.session_state["_ap_xl_bytes"] = _ap_buf.getvalue()
        if st.session_state.get("_ap_xl_bytes"):
            c1.download_button(
                "⬇️ Download Action Plan (Excel)",
                data=st.session_state["_ap_xl_bytes"],
                file_name=f"Action_Plan_MOM_{get_ist_now():%d%b%Y}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                key="ap_dl_xl_btn"
            )
        
        encoded_msg = urllib.parse.quote(email_body)
        subject = urllib.parse.quote(f"Today's Call Action Plan (MOM) - {datetime.datetime.now().strftime('%d %b %Y')}")
        gmail_url = f"https://mail.google.com/mail/?view=cm&fs=1&su={subject}&body={encoded_msg}&authuser=lh.fleetops@trackon.in"
        
        c2.markdown(f'<a href="{gmail_url}" target="_blank"><button style="background-color: #EF4444; color: white; padding: 10px; border: none; border-radius: 8px; width: 100%; cursor: pointer; font-weight: 600;">2️⃣ Compose Email (Gmail) ✉️</button></a>', unsafe_allow_html=True)
        st.caption("Tip: Download ki hui Action Plan ki Excel sheet ko compose hote waqt attach kar dena.")
    # === [MODULE_END: Action Plan (MOM)] ===

# -------------------------------------------------------------
# G. USER & ACCESS CONTROL MODULE (Admin IAM Management)
# -------------------------------------------------------------
elif choice == "🔐 User & Access Control":
    # === [MODULE_START: User & Access Control] ===
    if st.session_state.get('username') != 'admin':
        st.error("🚫 Access Denied. Only Master Administrator can manage User IDs & Permissions.")
        st.stop()

    st.markdown("<h2>🔐 User ID & Access Control Center</h2>", unsafe_allow_html=True)
    st.caption("Create new User IDs, update passwords, assign specific modules, map selected vendors, or disable/remove access anytime.")

    users_db_live = load_users_db()

    # Gather all unique normalized vendor names from the dataset + existing user mappings
    known_vendors_set = set(data.get('Vendor_Options', []))
    for u_d in users_db_live.values():
        for v_item in u_d.get("vendors", []):
            known_vendors_set.add(normalize_vendor_name(v_item))
    known_vendors_list = sorted([v for v in known_vendors_set if v])
    active_user_count = sum(1 for info in users_db_live.values() if info.get('active', True))
    disabled_user_count = len(users_db_live) - active_user_count
    admin_user_count = sum(1 for info in users_db_live.values() if str(info.get('role', 'User')).casefold() == 'admin')
    restricted_user_count = sum(1 for info in users_db_live.values() if not info.get('all_vendors', True))
    user_insights = []
    if disabled_user_count:
        user_insights.append(f"{disabled_user_count:,} accounts are disabled and cannot sign in.")
    if restricted_user_count:
        user_insights.append(f"{restricted_user_count:,} accounts have vendor-restricted access.")
    active_non_admin = [
        info for info in users_db_live.values()
        if info.get('active', True) and str(info.get('role', 'User')).casefold() != 'admin'
    ]
    module_coverage = pd.Series(
        [module for info in active_non_admin for module in info.get('modules', []) if module in ALL_PORTAL_MODULES]
    ).value_counts()
    if not module_coverage.empty:
        user_insights.append(
            f"Most assigned module among active non-admin users: `{str(module_coverage.index[0]).replace('`', '')}` "
            f"({int(module_coverage.iloc[0]):,} assignments)."
        )
    render_powerbi_insights(
        'Access & Adoption Snapshot',
        [('Registered users', f'{len(users_db_live):,}'), ('Active users', f'{active_user_count:,}'),
         ('Disabled users', f'{disabled_user_count:,}'), ('Admin accounts', f'{admin_user_count:,}'),
         ('Vendor-restricted users', f'{restricted_user_count:,}'), ('Known vendors', f'{len(known_vendors_list):,}')],
        user_insights,
        period_note='Counts summarize account status, assigned modules, and vendor access settings.'
    )

    # --- 1. LIVE USERS OVERVIEW TABLE ---
    st.markdown("### 📋 Registered Users & Current Permissions")
    user_rows = []
    for u_id, u_info in users_db_live.items():
        v_disp = "🌍 ALL VENDORS" if u_info.get("all_vendors", True) else (", ".join(u_info.get("vendors", [])) or "None")
        m_disp = ", ".join(u_info.get("modules", []))
        user_rows.append({
            "User ID": u_id,
            "Display Name": u_info.get("label", u_id),
            "Password": "•••••• (Protected)" if u_id == "admin" and st.session_state.get("username") != "admin" else u_info.get("pass", ""),
            "Role": u_info.get("role", "User"),
            "Status": "🟢 Active" if u_info.get("active", True) else "🔴 Disabled",
            "Vendor Access": v_disp,
            "Allowed Modules": m_disp
        })
    df_users_overview = pd.DataFrame(user_rows)
    render_centered_html_table(df_users_overview, height=400)

    st.markdown("---")

    # --- 2. ADD NEW USER OR EDIT EXISTING USER ---
    col_u1, col_u2 = st.columns([1.4, 1])

    with col_u1:
        st.markdown("### ➕ Create New User / ✏️ Edit Existing User")
        existing_user_ids = [u for u in users_db_live.keys() if u != "admin"] if st.session_state.get("username") != "admin" else list(users_db_live.keys())
        mode_sel = st.selectbox(
            "Select Action / Target User:",
            ["➕ CREATE NEW USER"] + [f"✏️ Edit User: {uid} ({users_db_live[uid].get('label', uid)})" for uid in existing_user_ids],
            key="iam_mode_sel"
        )

        is_create_mode = mode_sel == "➕ CREATE NEW USER"
        if not is_create_mode:
            target_uid = mode_sel.split("✏️ Edit User: ")[1].split(" (")[0].strip()
            cur_u_obj = users_db_live.get(target_uid, {})
        else:
            target_uid = ""
            cur_u_obj = {
                "pass": "1234",
                "role": "Vendor",
                "label": "",
                "active": True,
                "all_vendors": False,
                "vendors": [],
                "modules": ["🚚 Vendor Performance"]
            }

        with st.form("user_iam_form"):
            fc1, fc2 = st.columns(2)
            if is_create_mode:
                form_uid = fc1.text_input("New User ID (Login Username)*", placeholder="e.g. FASTLANE or rahul_ops").strip()
            else:
                fc1.text_input("User ID (Login Username)", value=target_uid, disabled=True)
                form_uid = target_uid

            form_label = fc2.text_input("Display Name / Organization Label*", value=cur_u_obj.get("label", ""), placeholder="e.g. Fastlane Logistics / Rahul")

            fc3, fc4, fc5 = st.columns([1.2, 1, 0.8])
            form_pass = fc3.text_input("Login Password*", value=str(cur_u_obj.get("pass", "1234"))).strip()
            role_options = ["Vendor", "User", "Admin"]
            cur_role_idx = role_options.index(cur_u_obj.get("role", "Vendor")) if cur_u_obj.get("role", "Vendor") in role_options else 0
            form_role = fc4.selectbox("System Role*", role_options, index=cur_role_idx, disabled=(target_uid == "admin"))
            form_active = fc5.checkbox("Account Active 🟢", value=cur_u_obj.get("active", True), disabled=(target_uid == "admin"))

            st.markdown("#### 🧭 Module Access Permissions")
            default_mods = [m for m in cur_u_obj.get("modules", ["🚚 Vendor Performance"]) if m in ALL_PORTAL_MODULES]
            form_modules = st.multiselect(
                "Select Modules this User can see & open:",
                options=ALL_PORTAL_MODULES,
                default=ALL_PORTAL_MODULES if target_uid == "admin" else default_mods,
                disabled=(target_uid == "admin")
            )

            st.markdown("#### 🚚 Vendor Data Access Permissions")
            form_all_vendors = st.checkbox(
                "🌍 Grant ALL VENDORS Access (Uncheck to restrict user to selected vendors only)",
                value=cur_u_obj.get("all_vendors", False),
                disabled=(target_uid == "admin")
            )

            cur_mapped_vendors = [normalize_vendor_name(v) for v in cur_u_obj.get("vendors", []) if v]
            cur_mapped_vendors = list(dict.fromkeys([v for v in cur_mapped_vendors if v in known_vendors_list]))

            form_selected_vendors = st.multiselect(
                "Select Allowed Vendor(s) from Dataset:",
                options=known_vendors_list,
                default=cur_mapped_vendors
            )
            form_custom_vendors = st.text_input(
                "Or Add Custom Vendor Name(s) (comma separated, optional):",
                placeholder="e.g. FASTLANE LOGISTICS LLP, SHRI GANPATI"
            )

            save_iam_btn = st.form_submit_button("💾 Save / Update User Access", width="stretch", type="primary")

            if save_iam_btn:
                if not form_uid:
                    st.error("❌ Please enter a valid User ID.")
                elif not form_pass:
                    st.error("❌ Password cannot be empty.")
                elif not form_modules and target_uid != "admin":
                    st.error("❌ Please select at least one Module for this user.")
                else:
                    combined_vendors = list(form_selected_vendors)
                    if form_custom_vendors.strip():
                        for cv in form_custom_vendors.split(","):
                            norm_cv = normalize_vendor_name(cv)
                            if norm_cv and norm_cv not in combined_vendors:
                                combined_vendors.append(norm_cv)

                    if not form_all_vendors and not combined_vendors and target_uid != "admin":
                        st.warning("⚠️ You unchecked 'All Vendors Access' but did not select any vendor. Please select at least 1 vendor or enable All Vendors Access.")
                    else:
                        users_db_live[form_uid] = {
                            "pass": form_pass,
                            "role": "Admin" if form_uid == "admin" else form_role,
                            "label": form_label.strip() or form_uid,
                            "active": True if form_uid == "admin" else form_active,
                            "all_vendors": True if form_uid == "admin" else form_all_vendors,
                            "vendors": [] if (form_all_vendors or form_uid == "admin") else combined_vendors,
                            "modules": ALL_PORTAL_MODULES if form_uid == "admin" else form_modules
                        }
                        save_users_db(users_db_live)
                        log_user_activity(st.session_state.get('username'), "User Saved", f"ID: {form_uid} | Role: {form_role}")
                        st.success(f"✅ User `{form_uid}` permissions saved & activated immediately!")
                        st.rerun()

    with col_u2:
        st.markdown("### 🗑️ Quick Disable / Delete User")
        st.caption("Instantly block or permanently remove any user account (Master `admin` is protected).")
        removable_users = [u for u in users_db_live.keys() if u != "admin"]
        if not removable_users:
            st.info("No removable user accounts found.")
        else:
            del_uid = st.selectbox(
                "Select User ID to Manage:",
                removable_users,
                format_func=lambda u: f"{u} ({users_db_live[u].get('label', u)}) - {'Active 🟢' if users_db_live[u].get('active', True) else 'Disabled 🔴'}"
            )
            cur_status = users_db_live[del_uid].get("active", True)

            b_col1, b_col2 = st.columns(2)
            if cur_status:
                if b_col1.button(f"⏸️ Disable `{del_uid}`", width="stretch"):
                    users_db_live[del_uid]["active"] = False
                    save_users_db(users_db_live)
                    st.warning(f"User `{del_uid}` has been disabled.")
                    st.rerun()
            else:
                if b_col1.button(f"▶️ Activate `{del_uid}`", width="stretch"):
                    users_db_live[del_uid]["active"] = True
                    save_users_db(users_db_live)
                    st.success(f"User `{del_uid}` is now active!")
                    st.rerun()

            if b_col2.button(f"🗑️ Delete `{del_uid}`", width="stretch", type="secondary"):
                users_db_live.pop(del_uid, None)
                save_users_db(users_db_live)
                st.success(f"User `{del_uid}` deleted permanently.")
                st.rerun()

        st.markdown("---")
        st.markdown("#### 💡 Quick Guide:")
        st.markdown(
            "- **Vendor Access:** Jab tu kisi vendor ke liye ID banaye, toh `Grant ALL VENDORS Access` ko **Uncheck** rakhna aur niche dropdown se uska naam select kar lena.\n"
            "- **Team Member Access:** Agar kisi RO ya Ops executive ko 2-3 modules aur kuch specific vendors dene hain, toh `Select Modules` mein wo modules chunn le aur `Select Allowed Vendor(s)` mein unke vendors chunn le!"
        )

    st.markdown("---")
    st.markdown("### 🕵️ Portal Activity & Audit Trail (Latest 300 Events)")
    st.caption("Tracks logins, logouts, data refreshes, branch→RO mappings, rate corrections, and user permission edits.")
    audit_events = load_activity_log()
    if audit_events:
        render_centered_html_table(pd.DataFrame(audit_events), height=320, show_grand_total=False, csv_filename="Portal_Activity_Audit_Log.csv")
    else:
        st.info("No activity logged yet. Events will appear here automatically as users sign in or update settings.")
    # === [MODULE_END: User & Access Control] ===
elif choice == "🧩 Module Code Manager":
    if st.session_state.get('username') != 'admin':
        st.error("🚫 Master Admin access only.")
        st.stop()

    st.markdown("## 🧩 Single-File Module Code Manager (`app.py`)")
    st.caption("Koi `.zip` ya extra folder nahi — sirf **1 single `app.py`**! Neeche koi bhi module select kar, sirf uska chhota code Copy karke Gemini ko de, aur wapas milne par yahin paste karke **1-click GitHub Push** ya **Download `app.py`** kar le!")

    _app_path = os.path.abspath(__file__)
    with open(_app_path, "r", encoding="utf-8") as _af:
        _full_app_code = _af.read()

    # Parse all MODULE_START / MODULE_END blocks dynamically from app.py
    _mod_pattern = re.compile(
        r'^([ \t]*)# === \[MODULE_START: ([^\]]+)\] ===\r?\n(.*?)^[ \t]*# === \[MODULE_END: \2\] ===\r?\n?',
        re.MULTILINE | re.DOTALL
    )
    _found_mods = {}
    for _m in _mod_pattern.finditer(_full_app_code):
        _indent_str, _m_name, _m_body = _m.group(1), _m.group(2).strip(), _m.group(3)
        _start_line = _full_app_code[:_m.start()].count("\n") + 1
        _end_line = _full_app_code[:_m.end()].count("\n")
        _found_mods[_m_name] = {
            "indent": _indent_str,
            "body": _m_body,
            "span": (_m.start(3), _m.end(3)),
            "start_line": _start_line,
            "end_line": _end_line,
            "lines": len(_m_body.splitlines())
        }

    if not _found_mods:
        st.warning("No module markers found in app.py.")
        st.stop()

    _m_names = list(_found_mods.keys())
    mc1, mc2, mc3 = st.columns([2.2, 1.0, 1.0])
    _sel_mod = mc1.selectbox("Select Module from `app.py`:", _m_names, key="sf_mcm_pick")
    _minfo = _found_mods[_sel_mod]
    mc2.metric("Module Size", f"{_minfo['lines']:,} lines", delta=f"L{_minfo['start_line']}-L{_minfo['end_line']}", delta_color="off")
    mc3.metric("Full `app.py`", f"{len(_full_app_code.splitlines()):,} lines", delta=f"{len(_full_app_code)/1024:.0f} KB", delta_color="off")

    _t_copy, _t_patch = st.tabs(["📋 1. Copy / Download Module Code (Send to Gemini)", "🚀 2. Paste Updated Module → Auto-Merge & Push `app.py`"])

    with _t_copy:
        _safe_fn = re.sub(r'[^A-Za-z0-9]+', '_', _sel_mod).strip('_').lower() + ".py"
        _dl_c1, _dl_c2 = st.columns([1.6, 3.4])
        _dl_c1.download_button(
            f"⬇️ Download `{_safe_fn}`",
            data=_minfo["body"].encode("utf-8"),
            file_name=_safe_fn,
            mime="text/x-python",
            type="primary",
            width="stretch",
            key=f"sf_mcm_dl_{_safe_fn}"
        )
        _dl_c2.caption("💡 Code box ke top-right **Copy** icon par click kar aur seedha chat mein paste kar de — poora `app.py` bhejne ki zaroorat nahi!")
        st.code(_minfo["body"], language="python")

    with _t_patch:
        _gh_tok, _gh_rep = _get_github_sync_config()
        if _gh_tok:
            st.success(f"☁️ GitHub 1-Click Direct Push Ready → `{_gh_rep}/app.py`")
        else:
            st.info("💡 `GITHUB_TOKEN` Streamlit Secrets mein nahi hai — tu yahan se **Auto-Merged `app.py` Download** karke GitHub par upload kar sakta hai (ya Secrets mein `GITHUB_TOKEN` daal ke 1-click push chala sakta hai).")

        _pasted = st.text_area(
            f"Paste Updated Code ONLY for `{_sel_mod}`:",
            value="",
            height=360,
            placeholder=f"Gemini ne jo updated code diya hai `{_sel_mod}` ka, wo yahan paste kar...",
            key=f"sf_mcm_paste_{_sel_mod}"
        )
        _c_msg = st.text_input("Commit Message:", value=f"Update {_sel_mod} in app.py", key=f"sf_mcm_msg_{_sel_mod}")

        def _build_merged_app_code(raw_pasted):
            _clean = raw_pasted.replace("\r\n", "\n")
            _stripped_chk = _clean.strip()
            if _stripped_chk.startswith("{") and ("\"tasks\"" in _stripped_chk or "\"pinned\"" in _stripped_chk or ": true" in _stripped_chk or ": false" in _stripped_chk):
                raise ValueError("JSON_BACKUP_PASTED")
            # Strip accidental markdown code fences if user copied ```python ... ```
            _clean = re.sub(r'^\s*```(?:python)?\s*\n', '', _clean)
            _clean = re.sub(r'\n\s*```\s*$', '', _clean)
            # Strip accidental MODULE_START/END markers if pasted along with code
            _clean = re.sub(r'^[ \t]*# === \[MODULE_START: [^\]]+\] ===\n', '', _clean)
            _clean = re.sub(r'\n?[ \t]*# === \[MODULE_END: [^\]]+\] ===\s*$', '', _clean)
            if not _clean.endswith("\n"):
                _clean += "\n"
            # Auto-align indentation if module is inside an elif block (4 spaces) and user pasted 0-indented code
            _req_ind = _minfo["indent"]
            if _req_ind:
                _non_empty = [ln for ln in _clean.splitlines() if ln.strip()]
                if _non_empty and not _non_empty[0].startswith(_req_ind):
                    _clean = "\n".join((_req_ind + ln) if ln.strip() else "" for ln in _clean.splitlines()) + "\n"
            _s_pos, _e_pos = _minfo["span"]
            return _full_app_code[:_s_pos] + _clean + _full_app_code[_e_pos:]

        _pb1, _pb2, _pb3 = st.columns(3)
        if _pb1.button("✅ Validate Merged `app.py`", key="sf_mcm_val_btn", width="stretch"):
            if not _pasted.strip():
                st.error("Pehle updated module code paste kar.")
            else:
                try:
                    _merged = _build_merged_app_code(_pasted)
                    import ast as _ast_chk
                    _ast_chk.parse(_merged, filename="app.py")
                    st.session_state["_sf_mcm_ready_app"] = (_sel_mod, _merged)
                    st.success(f"✅ Full `app.py` ({len(_merged.splitlines()):,} lines) Syntax 100% Valid! Safe to Push or Download.")
                except ValueError as _ve:
                    if str(_ve) == "JSON_BACKUP_PASTED":
                        st.error("🚫 Ye Tasks JSON Backup file hai, Python module code nahi! Isko **🎯 My Task & Focus Hub → Tab 4 → ♻️ Restore Tasks from Lifetime JSON Backup** mein upload karo.")
                    else:
                        st.error(f"❌ Error: {_ve}")
                except SyntaxError as _se:
                    st.error(f"❌ SyntaxError on merged `app.py` line {_se.lineno}: {_se.msg}")

        if _pb2.button("🚀 Validate & Push `app.py` to GitHub", type="primary", key="sf_mcm_push_btn", width="stretch"):
            if not _pasted.strip():
                st.error("Pehle updated module code paste kar.")
            elif not _gh_tok:
                st.error("GITHUB_TOKEN Streamlit Secrets mein set nahi hai. Side wale button se merged `app.py` download kar le.")
            else:
                try:
                    _merged = _build_merged_app_code(_pasted)
                    import ast as _ast_chk
                    _ast_chk.parse(_merged, filename="app.py")
                except ValueError as _ve:
                    if str(_ve) == "JSON_BACKUP_PASTED":
                        st.error("🚫 Push Blocked — Ye Tasks JSON Backup file hai, Python module code nahi! Isko **🎯 My Task & Focus Hub → Tab 4 → ♻️ Restore Tasks from Lifetime JSON Backup** mein upload karo.")
                    else:
                        st.error(f"❌ Push Blocked: {_ve}")
                except SyntaxError as _se:
                    st.error(f"❌ Push Blocked — SyntaxError on line {_se.lineno}: {_se.msg}")
                else:
                    try:
                        import requests
                        _api = f"https://api.github.com/repos/{_gh_rep}/contents/app.py"
                        _hdrs = {
                            "Authorization": f"Bearer {_gh_tok}",
                            "Accept": "application/vnd.github+json",
                            "X-GitHub-Api-Version": "2022-11-28"
                        }
                        _rg = requests.get(_api, headers=_hdrs, timeout=20)
                        _sha = _rg.json().get("sha") if _rg.status_code == 200 else None
                        _pl = {
                            "message": _c_msg or f"Update {_sel_mod}",
                            "content": base64.b64encode(_merged.encode("utf-8")).decode("ascii")
                        }
                        if _sha:
                            _pl["sha"] = _sha
                        with st.spinner("Pushing merged `app.py` to GitHub..."):
                            _rp = requests.put(_api, headers=_hdrs, json=_pl, timeout=45)
                        if _rp.status_code in (200, 201):
                            log_user_activity("admin", "GitHub app.py Module Push", _sel_mod)
                            st.success(f"✅ `{_sel_mod}` merged & pushed to `{_gh_rep}/app.py`! Streamlit ~20 sec mein auto-reload ho jayega.")
                        else:
                            st.error(f"GitHub API Error {_rp.status_code}: {_rp.text[:220]}")
                    except Exception as _ex:
                        st.error(f"Push failed: {_ex}")

        _ready_pair = st.session_state.get("_sf_mcm_ready_app")
        if isinstance(_ready_pair, tuple) and _ready_pair[0] == _sel_mod:
            _pb3.download_button(
                "⬇️ Download Merged `app.py`",
                data=_ready_pair[1].encode("utf-8"),
                file_name="app.py",
                mime="text/x-python",
                width="stretch",
                key="sf_mcm_dl_merged_app"
            )
        else:
            _pb3.caption("Click **Validate** first to enable Download Merged `app.py`.")
