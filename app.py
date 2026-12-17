"""
z/OS Product Compatibility & Lifecycle Matrix (Streamlit)

Tab 1  Matrix Overview   : choose the z/OS version -> compatibility matrix & readiness summary
Tab 2  Check My Products : paste a product/vendor list (no Excel needed), pick from dropdowns, or upload inventory
Tab 3  Product Bot       : paste a product or vendor list -> bot lists all details + live PTF lookup without Excel
Tab 4  Official Sources  : official vendor links (all clickable)

Run locally:   pip install -r requirements.txt
               streamlit run app.py
Answer service (optional): local Ollama running Granite or Llama (no API key needed).
"""

import glob
import importlib
import os
from datetime import datetime

import pandas as pd
import streamlit as st

import rag_engine as _rag_engine_mod
if getattr(_rag_engine_mod, "_ENGINE_REV", "") != "2026-12-14-v4":
    importlib.reload(_rag_engine_mod)

from compatibility_db import (SOURCES, VENDORS, VER, ZOS_VERSIONS, CompatibilityDB, build_excel,
                            extract_ptf_ids, style_table, to_output, verdict)
from rag_engine import (answer_query, answer_query_structured,
                        clear_external_cache, fetch_live_vendor_ptfs,
                        has_concrete_ptf_number, llm_available)

st.set_page_config(
    page_title="z/OS Product Compatibility & Lifecycle Matrix",
    page_icon="🖥️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
LINK_COL = st.column_config.LinkColumn("Vendor Link", display_text="Open ↗")
ALL_STATUS = ["Yes", "No", "In Progress", "Unverified", "N/A", "Unknown"]


def inject_theme():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@500;600;700;800&display=swap');

        :root {
            --brand-coral: #FF462D;
            --brand-emerald: #4BE383;
            --brand-emerald-hover: #35D170;
            --brand-ink: #14181C;
            --brand-muted: #5A6570;
            --surface-page: #F7F8FA;
            --surface-card: #FFFFFF;
            --border-hairline: #E3E7EC;
            --hero-charcoal: #22272B;
        }

        /* Clean standalone layout: hide Streamlit chrome & unused sidebar */
        #MainMenu, footer, .stAppDeployButton, [data-testid="stToolbarActions"],
        [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {
            display: none !important;
        }
        header[data-testid="stHeader"] {
            background: transparent !important;
            height: 0 !important;
        }

        html, body, [class*="css"] {
            font-family: 'Plus Jakarta Sans', 'IBM Plex Sans', -apple-system, BlinkMacSystemFont, sans-serif;
            color: var(--brand-ink);
        }

        .stApp {
            background-color: var(--surface-page);
        }

        .block-container {
            padding-top: 0.65rem;
            padding-bottom: 2.5rem;
            padding-left: clamp(1rem, 2.8vw, 2.5rem);
            padding-right: clamp(1rem, 2.8vw, 2.5rem);
            max-width: 1420px;
        }

        /* ── Kyndryl-inspired dark architectural hero + floating frosted nav ── */
        .ky-hero-wrap {
            position: relative;
            border-radius: 16px;
            overflow: hidden;
            background:
                radial-gradient(circle at 82% 24%, rgba(75, 227, 131, 0.16) 0%, transparent 42%),
                radial-gradient(circle at 18% 82%, rgba(255, 70, 45, 0.18) 0%, transparent 46%),
                linear-gradient(125deg, #1A1F24 0%, #262E35 54%, #35414A 100%);
            padding: 1rem 1.35rem 1.35rem 1.35rem;
            margin-bottom: 0.85rem;
            box-shadow: 0 14px 36px rgba(18, 24, 31, 0.14);
        }

        /* Subtle enterprise architectural grid pattern inside hero */
        .ky-hero-wrap::before {
            content: "";
            position: absolute;
            inset: 0;
            background-image:
                linear-gradient(rgba(255, 255, 255, 0.035) 1px, transparent 1px),
                linear-gradient(90deg, rgba(255, 255, 255, 0.035) 1px, transparent 1px);
            background-size: 36px 36px;
            pointer-events: none;
        }

        /* Floating glassmorphic top nav strip */
        .ky-navbar {
            position: relative;
            z-index: 2;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 0.75rem;
            padding: 0.55rem 0.9rem;
            margin-bottom: 1.05rem;
            background: rgba(255, 255, 255, 0.09);
            backdrop-filter: blur(18px);
            -webkit-backdrop-filter: blur(18px);
            border: 1px solid rgba(255, 255, 255, 0.16);
            border-radius: 12px;
        }
        .ky-brand {
            display: flex;
            align-items: center;
            gap: 0.55rem;
            font-weight: 800;
            font-size: 1.05rem;
            letter-spacing: -0.02em;
            color: var(--brand-coral);
        }
        .ky-brand-sub {
            color: rgba(255, 255, 255, 0.88);
            font-weight: 500;
            font-size: 0.84rem;
            border-left: 1px solid rgba(255, 255, 255, 0.24);
            padding-left: 0.6rem;
        }
        .ky-nav-links {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 1.1rem;
            font-size: 0.82rem;
            font-weight: 500;
            color: rgba(255, 255, 255, 0.85);
        }
        .ky-nav-pill-group {
            display: flex;
            align-items: center;
            gap: 0.5rem;
        }
        .ky-region-pill {
            font-size: 0.75rem;
            font-weight: 600;
            color: rgba(255, 255, 255, 0.86);
            padding: 0.34rem 0.72rem;
            border-radius: 999px;
            border: 1px solid rgba(255, 255, 255, 0.22);
            background: rgba(255, 255, 255, 0.06);
        }
        .ky-cta-pill {
            font-size: 0.76rem;
            font-weight: 700;
            color: #0D2014;
            background: var(--brand-emerald);
            padding: 0.38rem 0.9rem;
            border-radius: 999px;
            letter-spacing: 0.01em;
            box-shadow: 0 2px 10px rgba(75, 227, 131, 0.28);
        }

        /* Dark translucent editorial panel inside hero (like "Putting AI to work") */
        .ky-hero-grid {
            position: relative;
            z-index: 2;
            display: grid;
            grid-template-columns: minmax(0, 1.65fr) minmax(240px, 0.95fr);
            gap: 1.1rem;
            align-items: end;
        }
        .ky-hero-glass-panel {
            background: rgba(22, 26, 30, 0.66);
            backdrop-filter: blur(12px);
            -webkit-backdrop-filter: blur(12px);
            border: 1px solid rgba(255, 255, 255, 0.14);
            border-radius: 12px;
            padding: 1.1rem 1.3rem;
        }
        .ky-accent-line {
            width: 30px;
            height: 2.5px;
            background: var(--brand-coral);
            margin-bottom: 0.55rem;
            border-radius: 2px;
        }
        .ky-hero-glass-panel h1.ky-hero-title,
        .stApp .ky-hero-title {
            color: #FFFFFF !important;
            font-size: clamp(1.38rem, 2.4vw, 1.92rem) !important;
            font-weight: 700 !important;
            letter-spacing: -0.025em !important;
            line-height: 1.18 !important;
            margin: 0 0 0.4rem 0 !important;
            padding: 0 !important;
        }
        .ky-hero-glass-panel p.ky-hero-sub,
        .stApp .ky-hero-sub {
            color: rgba(241, 245, 249, 0.9) !important;
            font-size: 0.9rem !important;
            line-height: 1.48 !important;
            margin: 0 !important;
            font-weight: 400 !important;
        }
        .ky-hero-right {
            display: flex;
            flex-direction: column;
            align-items: flex-end;
            justify-content: flex-end;
            gap: 0.5rem;
        }
        .ky-ghost-badge {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            color: #FFFFFF;
            font-size: 0.8rem;
            font-weight: 600;
            padding: 0.48rem 0.95rem;
            border-radius: 6px;
            border: 1px solid rgba(255, 255, 255, 0.42);
            background: rgba(17, 21, 25, 0.35);
        }
        .ky-dot {
            width: 7px;
            height: 7px;
            border-radius: 999px;
            background: var(--brand-emerald);
            display: inline-block;
        }

        /* 3-column architectural editorial strip below hero */
        .ky-editorial-strip {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 1rem;
            background: var(--surface-card);
            border: 1px solid var(--border-hairline);
            border-radius: 12px;
            padding: 0.85rem 1.2rem;
            margin-bottom: 0.95rem;
            box-shadow: 0 2px 10px rgba(16, 24, 40, 0.03);
        }
        .ky-ed-item {
            padding-right: 0.5rem;
        }
        .ky-ed-eyebrow {
            font-size: 0.68rem;
            font-weight: 700;
            letter-spacing: 0.09em;
            text-transform: uppercase;
            color: var(--brand-muted);
            margin-bottom: 0.28rem;
        }
        .ky-ed-bar {
            width: 24px;
            height: 2px;
            background: var(--brand-coral);
            margin-bottom: 0.4rem;
        }
        .ky-ed-title {
            font-size: 0.9rem;
            font-weight: 650;
            color: var(--brand-ink);
            line-height: 1.32;
            margin-bottom: 0.18rem;
        }
        .ky-ed-desc {
            font-size: 0.78rem;
            color: var(--brand-muted);
            line-height: 1.38;
        }

        /* ── Architectural Tabs ── */
        div[data-testid="stTabs"] [data-baseweb="tab-list"] {
            gap: 0.35rem;
            border-bottom: 1px solid var(--border-hairline);
            padding-bottom: 0;
            overflow-x: auto;
            scrollbar-width: none;
        }
        button[data-baseweb="tab"] {
            font-weight: 600 !important;
            font-size: 0.9rem !important;
            color: var(--brand-muted) !important;
            padding: 0.62rem 1.05rem !important;
            border-radius: 8px 8px 0 0 !important;
            white-space: nowrap !important;
            transition: color 0.15s ease, background 0.15s ease;
        }
        button[data-baseweb="tab"]:hover {
            color: var(--brand-ink) !important;
            background: rgba(20, 24, 28, 0.04) !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            color: var(--brand-ink) !important;
            font-weight: 700 !important;
        }
        div[data-baseweb="tab-highlight"] {
            background-color: var(--brand-coral) !important;
            height: 3px !important;
            border-radius: 3px 3px 0 0 !important;
        }

        /* ── Cards / Containers ── */
        div[data-testid="stVerticalBlockBorderWrapper"] {
            background: var(--surface-card) !important;
            border: 1px solid var(--border-hairline) !important;
            border-radius: 14px !important;
            box-shadow: 0 2px 12px rgba(15, 23, 42, 0.035) !important;
        }

        /* ── Primary & Secondary Buttons (Kyndryl Emerald CTA pill + Crisp Outline) ── */
        button[kind="primary"], button[data-testid="baseButton-primary"],
        div[data-testid="stDownloadButton"] button[kind="primary"],
        div[data-testid="stFormSubmitButton"] button[kind="primary"] {
            background: var(--brand-emerald) !important;
            border: 1px solid #35CF6F !important;
            color: #0D2014 !important;
            font-weight: 700 !important;
            border-radius: 999px !important;
            padding: 0.45rem 1.2rem !important;
            box-shadow: 0 2px 10px rgba(75, 227, 131, 0.25) !important;
            transition: all 0.16s ease !important;
        }
        button[kind="primary"]:hover, button[data-testid="baseButton-primary"]:hover,
        div[data-testid="stDownloadButton"] button[kind="primary"]:hover,
        div[data-testid="stFormSubmitButton"] button[kind="primary"]:hover {
            background: var(--brand-emerald-hover) !important;
            transform: translateY(-1px);
            box-shadow: 0 4px 14px rgba(53, 209, 112, 0.35) !important;
        }

        button[kind="secondary"], button[data-testid="baseButton-secondary"],
        a[data-testid="stLinkButton"] {
            background: #FFFFFF !important;
            border: 1px solid #CFD6DF !important;
            color: var(--brand-ink) !important;
            font-weight: 600 !important;
            border-radius: 999px !important;
            transition: all 0.15s ease !important;
        }
        button[kind="secondary"]:hover, button[data-testid="baseButton-secondary"]:hover,
        a[data-testid="stLinkButton"]:hover {
            border-color: var(--brand-ink) !important;
            background: #F1F4F8 !important;
        }

        /* Clean architectural multiselect tags (supports both Streamlit react-aria [data-tag] & legacy BaseWeb) */
        .stApp div[data-testid="stMultiSelect"] [data-testid="stMultiSelectTagsContainer"] [data-tag],
        .stApp div[data-testid="stMultiSelect"] span[data-baseweb="tag"],
        .stApp div[data-testid="stMultiSelect"] [data-baseweb="tag"] {
            background-color: #EEF2F6 !important;
            background: #EEF2F6 !important;
            border: 1px solid #CFD6DF !important;
            color: #14181C !important;
            border-radius: 6px !important;
            font-weight: 600 !important;
        }
        .stApp div[data-testid="stMultiSelect"] [data-testid="stMultiSelectTagsContainer"] [data-tag] span,
        .stApp div[data-testid="stMultiSelect"] [data-testid="stMultiSelectTagsContainer"] [data-tag] button,
        .stApp div[data-testid="stMultiSelect"] span[data-baseweb="tag"] span,
        .stApp div[data-testid="stMultiSelect"] [data-baseweb="tag"] span {
            color: #14181C !important;
        }
        .stApp div[data-testid="stMultiSelect"] [data-testid="stMultiSelectTagsContainer"] [data-tag] svg,
        .stApp div[data-testid="stMultiSelect"] span[data-baseweb="tag"] svg,
        .stApp div[data-testid="stMultiSelect"] [data-baseweb="tag"] svg {
            fill: #5A6570 !important;
            color: #5A6570 !important;
        }

        /* Inputs & Selects */
        div[data-baseweb="select"] > div,
        div[data-testid="stTextInput"] input,
        div[data-testid="stTextArea"] textarea {
            background-color: #FFFFFF !important;
            border-color: #D5DCE4 !important;
            border-radius: 9px !important;
            color: var(--brand-ink) !important;
        }
        div[data-baseweb="select"] > div:focus-within,
        div[data-testid="stTextInput"] input:focus,
        div[data-testid="stTextArea"] textarea:focus {
            border-color: #22272B !important;
            box-shadow: 0 0 0 1px #22272B !important;
        }

        /* File uploader clean dashed enterprise dropzone */
        section[data-testid="stFileUploaderDropzone"] {
            background: #FAFBFD !important;
            border: 1.5px dashed #C7D0DA !important;
            border-radius: 12px !important;
        }
        section[data-testid="stFileUploaderDropzone"]:hover {
            border-color: var(--brand-coral) !important;
            background: #FFF9F8 !important;
        }

        /* KPI metric cards */
        div[data-testid="stMetric"] {
            background: var(--surface-card);
            border: 1px solid var(--border-hairline);
            border-top: 3px solid var(--brand-coral);
            border-radius: 12px;
            padding: 0.72rem 0.95rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
        }
        div[data-testid="stMetricLabel"] {
            font-size: 0.74rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: var(--brand-muted);
        }
        div[data-testid="stMetricValue"] {
            font-size: 1.5rem;
            font-weight: 750;
            color: var(--brand-ink);
            font-variant-numeric: tabular-nums;
        }

        /* Vendor readiness progress strip */
        .vendor-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
            gap: 0.65rem;
            margin: 0.5rem 0 0.95rem 0;
        }
        .v-card {
            background: var(--surface-card);
            border: 1px solid var(--border-hairline);
            border-radius: 12px;
            padding: 0.65rem 0.85rem;
            box-shadow: 0 1px 6px rgba(15, 23, 42, 0.025);
        }
        .v-card-top {
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            margin-bottom: 0.36rem;
        }
        .v-name {
            font-weight: 700;
            font-size: 0.86rem;
            color: var(--brand-ink);
        }
        .v-stat {
            font-size: 0.76rem;
            color: var(--brand-muted);
            font-weight: 650;
            font-variant-numeric: tabular-nums;
        }
        .v-bar-bg {
            width: 100%;
            height: 6px;
            border-radius: 999px;
            background: #EBEEF2;
            overflow: hidden;
        }
        .v-bar-fill {
            height: 100%;
            border-radius: 999px;
        }

        .section-label {
            font-size: 0.7rem;
            font-weight: 700;
            letter-spacing: 0.09em;
            text-transform: uppercase;
            color: var(--brand-muted);
            margin-bottom: 0.45rem;
        }

        /* Dataframe clean border */
        div[data-testid="stDataFrame"] {
            border: 1px solid var(--border-hairline);
            border-radius: 12px;
            overflow: hidden;
            background: #FFFFFF;
        }

        /* Expanders */
        details[data-testid="stExpander"], div[data-testid="stExpander"] {
            background: var(--surface-card) !important;
            border: 1px solid var(--border-hairline) !important;
            border-radius: 12px !important;
        }

        /* ── Responsive Tablet & Mobile Breakpoints ── */
        @media (max-width: 960px) {
            .ky-hero-grid {
                grid-template-columns: 1fr;
            }
            .ky-hero-right {
                align-items: flex-start;
            }
            .ky-editorial-strip {
                grid-template-columns: 1fr;
                gap: 0.75rem;
            }
            .ky-nav-links {
                display: none;
            }
        }
        @media (max-width: 640px) {
            .ky-hero-wrap {
                padding: 0.75rem 0.85rem 0.95rem 0.85rem;
                border-radius: 12px;
            }
            .ky-navbar {
                padding: 0.45rem 0.65rem;
            }
            .ky-brand-sub {
                display: none;
            }
            .ky-hero-glass-panel {
                padding: 0.85rem 0.95rem;
            }
            div[data-testid="stHorizontalBlock"] {
                flex-wrap: wrap !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# ------------------------------------------------------------------ data
def _csv_signature() -> tuple[tuple[str, int, int], ...]:
    root = DATA_DIR if os.path.isdir(DATA_DIR) else os.path.dirname(os.path.abspath(__file__))
    files = sorted(glob.glob(os.path.join(root, "*_compat.csv"))) or sorted(
        glob.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "*_compat.csv"))
    )
    return tuple((os.path.basename(f), os.path.getsize(f), int(os.path.getmtime(f))) for f in files)


@st.cache_resource
def load_base(sig: tuple) -> CompatibilityDB:
    return CompatibilityDB.load(DATA_DIR)


def get_db() -> CompatibilityDB:
    return load_base(_csv_signature()).merged_with(st.session_state.get("extra"))


def show_table(d: pd.DataFrame, version: str, height: int = 440):
    out = to_output(d, with_link_column=True, version=version)
    if not out.empty:
        pcol = VER[version][1]
        out.insert(4, "Verdict", verdict(d, version).values)
        ptf_idx = list(out.columns).index("If Yes, PTF Required?") + 1
        out.insert(ptf_idx, "PTF Number(s) / Fix IDs", d[pcol].map(extract_ptf_ids).values)
    st.dataframe(
        style_table(out, version),
        use_container_width=True, hide_index=True, height=height,
        column_config={
            "Open link": LINK_COL,
            "If Yes, PTF Required?": st.column_config.TextColumn(width="large"),
            "PTF Number(s) / Fix IDs": st.column_config.TextColumn(width="large"),
            "Comments / Links": st.column_config.TextColumn(width="large"),
        },
    )


def metrics(d: pd.DataFrame, db: CompatibilityDB, version: str):
    s = db.summarize(d, version)
    c = st.columns(6)
    c[0].metric("Total Releases", s["total"])
    c[1].metric("✅ Compatible", s["yes"])
    c[2].metric("🔧 Need PTFs", s["ptf"])
    c[3].metric("⛔ Upgrade Req.", s["no"])
    c[4].metric("⏳ In Progress", s["in_progress"])
    c[5].metric("❔ Unverified", s["unverified"])


def vendor_cards(d: pd.DataFrame, version: str):
    if d.empty:
        return
    scol = VER[version][0]
    cards = []
    for v in VENDORS:
        sub = d[d["vendor"] == v]
        if sub.empty:
            continue
        ok = int((sub[scol] == "Yes").sum())
        tot = len(sub)
        pct = round(100 * ok / tot) if tot else 0
        bar_col = "#22c55e" if pct >= 85 else "#3b82f6" if pct >= 65 else "#f59e0b"
        cards.append(
            f'<div class="v-card">'
            f'  <div class="v-card-top"><span class="v-name">{v}</span><span class="v-stat">{ok}/{tot} ({pct}%)</span></div>'
            f'  <div class="v-bar-bg"><div class="v-bar-fill" style="width:{pct}%;background:{bar_col};"></div></div>'
            f'</div>'
        )
    if cards:
        st.markdown(f'<div class="vendor-grid">{"".join(cards)}</div>', unsafe_allow_html=True)


try:
    db = get_db()
except FileNotFoundError as e:
    st.error(f"Data files not found. {e}")
    st.stop()

use_llm = llm_available()   # local Ollama (Granite/Llama)
inject_theme()

# ------------------------------------------------------------------ Kyndryl-inspired modern header & editorial strip
st.markdown(
    """
    <div class="ky-hero-wrap">
        <div class="ky-navbar">
            <div class="ky-brand">
                <span>z/OS Matrix</span>
                <span class="ky-brand-sub">Mainframe Upgrade Readiness</span>
            </div>
            <div class="ky-nav-links">
                <span>Matrix Overview</span>
                <span>Check My Products</span>
                <span>Product Bot</span>
                <span>Official Sources</span>
            </div>
            <div class="ky-nav-pill-group">
                <span class="ky-region-pill">IBM · Broadcom · BMC · Rocket · Precisely · ASG</span>
                <span class="ky-cta-pill">z/OS 3.2 · 3.1 · 2.5</span>
            </div>
        </div>
        <div class="ky-hero-grid">
            <div class="ky-hero-glass-panel">
                <div class="ky-accent-line"></div>
                <h1 class="ky-hero-title" style="color:#FFFFFF !important;">z/OS Product Compatibility &amp; Lifecycle Matrix</h1>
                <p class="ky-hero-sub" style="color:rgba(241,245,249,0.9) !important;">
                    Enterprise readiness across vendor compatibility, APAR / PTF maintenance, FIXCAT categories, and End of Service dates.
                </p>
            </div>
            <div class="ky-hero-right">
                <span class="ky-ghost-badge"><span class="ky-dot"></span> Verified Catalog · Export Ready</span>
            </div>
        </div>
    </div>
    <div class="ky-editorial-strip">
        <div class="ky-ed-item">
            <div class="ky-ed-eyebrow">01 · MATRIX OVERVIEW</div>
            <div class="ky-ed-bar"></div>
            <div class="ky-ed-title">Filter Vendor Compatibility &amp; PTFs</div>
            <div class="ky-ed-desc">Compare z/OS 3.2, 3.1, and 2.5 status, breaking changes, and EOS dates.</div>
        </div>
        <div class="ky-ed-item">
            <div class="ky-ed-eyebrow">02 · STACK VALIDATION</div>
            <div class="ky-ed-bar"></div>
            <div class="ky-ed-title">Paste or Upload Software Inventories</div>
            <div class="ky-ed-desc">Validate full CSV / Excel exports or simple product lists with instant readiness reports.</div>
        </div>
        <div class="ky-ed-item">
            <div class="ky-ed-eyebrow">03 · PRODUCT BOT</div>
            <div class="ky-ed-bar"></div>
            <div class="ky-ed-title">Instant APAR, PTF &amp; EOS Intelligence</div>
            <div class="ky-ed-desc">Query products or vendors directly with live vendor-page PTF verification.</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

tab_ver, tab_check, tab_ask, tab_src = st.tabs(
    ["1 · Matrix Overview", "2 · Check My Products", "3 · Product Bot", "4 · Official Sources"]
)

# ================================================================== TAB 1 : z/OS version
with tab_ver:
    with st.container(border=True):
        v1, v2, f1, f2 = st.columns([1, 2.3, 2.1, 1.3])
        ver = v1.selectbox("Target z/OS", ZOS_VERSIONS, key="zos_ver",
                           help="Choose z/OS 3.2, 3.1 or 2.5.")
        vendors = v2.multiselect("Vendors", VENDORS, default=VENDORS, key="ver_vendors")
        status = f1.multiselect(f"R{ver} Status", ALL_STATUS, default=ALL_STATUS, key="ver_status")
        ptf = f2.selectbox("PTF Filter", ["Any", "PTF required", "No PTF needed"], key="ver_ptf")

        q_col, b_col = st.columns([3, 2])
        q = q_col.text_input("Keyword Search", key="ver_q", placeholder="Search product, VRM, PTF/APAR ID, EOS date…")
        breaking = False
        prev_ver = VER[ver][3]
        if prev_ver:
            with b_col:
                st.write("")
                breaking = st.checkbox(f"Only breaking upgrades (works on {prev_ver}, not on {ver})", key=f"ver_break_{ver}")

    view = db.filter(vendors, status, None if ptf == "Any" else ptf, breaking, q, version=ver)
    metrics(view, db, ver)
    vendor_cards(view, ver)
    show_table(view, ver, height=540)

    book = {f"zOS {ver} - All Vendors": db.df}
    for v in VENDORS:
        d = db.df[db.df["vendor"] == v]
        if not d.empty:
            book[v] = d
    with st.container(border=True):
        st.markdown('<div class="section-label">Optional Excel Overview Export</div>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        c1.download_button(f"⬇️ Download z/OS {ver} workbook (all vendors)", build_excel(book, version=ver),
                           file_name=f"zOS_{ver}_compatibility.xlsx", mime=XLSX, type="primary", key="ver_dl_all",
                           use_container_width=True)
        c2.download_button("⬇️ Download current filtered view", build_excel({"Filtered": view}, version=ver),
                           file_name=f"zOS_{ver}_filtered.xlsx", mime=XLSX, key="ver_dl_view",
                           use_container_width=True)

# ================================================================== TAB 2 : check my products
with tab_check:
    cver = st.session_state.get("zos_ver", ZOS_VERSIONS[0])
    st.markdown(f"#### Check Your Software Stack Against z/OS {cver}")
    st.caption("Paste a product/vendor list or upload an Excel/CSV containing only product names (Vendor and VRM are optional).")

    with st.container(border=True):
        col_paste, col_up = st.columns([1.45, 1.0])
        with col_paste:
            pasted_list = st.text_area(
                "Paste product list (one per line or comma-separated)",
                placeholder="Example:\nCICS Transaction Server 6.2\nDb2 for z/OS\nBMC\nACF2\nEndevor\nSYSVIEW\nSyncsort MFX",
                height=125,
                key="chk_pasted",
            )
            st.button("Check Products", type="primary", key="chk_run")
        with col_up:
            up = st.file_uploader(
                "Or upload Excel / CSV of products (only a Product column or 1-column list needed)",
                type=["csv", "xlsx"],
                key="chk_inv",
            )
            st.caption("Accepts `.xlsx` or `.csv` with just `Product` (or `Vendor, Product, VRM`, or even a plain 1-column list without headers).")

        with st.expander("Or pick from dropdown", expanded=False):
            vendors2 = st.multiselect("Filter picker by vendors", VENDORS, default=VENDORS, key="chk_vendors")
            pool = db.df[db.df["vendor"].isin(vendors2)]
            picked = st.multiselect(f"Select products and versions ({len(pool)} available)", pool["label"].tolist(),
                                    placeholder="Search e.g. 'Endevor', 'CICS', 'MFX' ...  (Vendor | Product | VRM)",
                                    key="chk_picked")

    chosen = db.df[db.df["label"].isin(picked)]
    misses = []
    if pasted_list.strip():
        p_matched, p_misses, _ = db.match_product_list(pasted_list)
        chosen = pd.concat([chosen, p_matched], ignore_index=True).drop_duplicates(subset=["vendor", "product", "vrm"])
        misses.extend(p_misses)

    if up is not None:
        try:
            inv = (pd.read_csv(up, dtype=str, keep_default_na=False) if up.name.lower().endswith(".csv")
                   else pd.read_excel(up, dtype=str, keep_default_na=False))
            u_matched, u_misses = db.match_inventory(inv)
            chosen = pd.concat([chosen, u_matched], ignore_index=True).drop_duplicates(subset=["vendor", "product", "vrm"])
            misses.extend(u_misses)
        except Exception as e:
            st.error(f"Could not read the inventory: {e}")

    if chosen.empty and not misses:
        st.info("Paste product or vendor names above and click **Check Products** to see compatibility, PTF numbers, and EOS dates.")
    else:
        st.markdown("#### Readiness Result")
        if not chosen.empty:
            metrics(chosen, db, cver)
            vendor_cards(chosen, cver)
            s = db.summarize(chosen, cver)
            scol = VER[cver][0]
            blockers = chosen[chosen[scol] == "No"]
            if not blockers.empty:
                st.error(f"{len(blockers)} product release(s) are NOT compatible with z/OS {cver} and need an upgrade first: "
                         + "; ".join(f"{r.product} {r.vrm}" for r in blockers.itertuples()))
            if s["ptf"]:
                pcol = VER[cver][1]
                ptf_rows = chosen[(chosen[scol] == "Yes") & chosen[pcol].str.startswith("Yes")]
                lines = []
                for _, r in ptf_rows.iterrows():
                    ids_str = extract_ptf_ids(r[pcol])
                    extra_live = ""
                    if not has_concrete_ptf_number(r[pcol]):
                        live_ids, live_note = fetch_live_vendor_ptfs(r["vendor"], r["product"], r["vrm"], r["link"], cver)
                        if live_ids:
                            extra_live = f" · Live web PTFs: `{', '.join(live_ids)}`"
                        else:
                            extra_live = f" · _{live_note}_"
                    lines.append(f"- **{r['product']} `{r['vrm']}`** → `{ids_str}`{extra_live}")
                st.warning(f"{s['ptf']} compatible product release(s) need PTFs applied:\n\n" + "\n".join(lines))
            if s["unverified"]:
                st.info(f"{s['unverified']} product(s) have no vendor statement in the data yet.")
            if s["no"] == 0 and s["unverified"] == 0 and s["in_progress"] == 0:
                st.success(f"All matched products are compatible with z/OS {cver}." +
                           (" Apply the listed PTFs first." if s["ptf"] else " No PTFs required."))
            show_table(chosen, cver)
            xl = build_excel(
                {f"My Products z{cver}": chosen, "Full Matrix": db.df},
                notes=[f"Generated {datetime.now():%Y-%m-%d %H:%M}. First sheet = your selection; 'Full Matrix' = everything."],
                version=cver,
            )
            st.download_button("⬇️ Download Excel overview (my products + full matrix)", xl,
                               file_name=f"zOS_{cver}_my_products.xlsx", mime=XLSX, type="primary", key="chk_dl")
        if misses:
            miss_rows = []
            for m in misses:
                item_part, _, reason = m.partition(": ")
                if "VRM not in the database" in reason:
                    cat = "Version not in catalog (product found)"
                elif "vendor not in tracked" in reason:
                    cat = "Other vendor (outside 6 tracked vendors)"
                else:
                    cat = "Product not in 250-release catalog"
                miss_rows.append({"Uploaded Item": item_part, "Category": cat, "Details": reason})
            mdf = pd.DataFrame(miss_rows)
            vrm_cnt = int((mdf["Category"] == "Version not in catalog (product found)").sum())
            prod_cnt = int((mdf["Category"] == "Product not in 250-release catalog").sum())
            ext_cnt = int((mdf["Category"] == "Other vendor (outside 6 tracked vendors)").sum())
            st.info(
                f"**{len(misses)} item(s) could not be matched directly** — "
                f"{vrm_cnt} with older/other VRM · {prod_cnt} product(s) outside the 250-release catalog · "
                f"{ext_cnt} from vendors outside IBM / Broadcom / BMC / Rocket / Precisely / ASG."
            )
            with st.expander(f"View unmatched items ({len(misses)})", expanded=len(misses) <= 8):
                st.dataframe(mdf, use_container_width=True, hide_index=True)

# ================================================================== TAB 3 : Product Bot
with tab_ask:
    ask_ver = st.session_state.get("zos_ver", ZOS_VERSIONS[0])
    st.markdown(f"#### 🤖 z/OS {ask_ver} Product Compatibility Bot")
    st.caption(
        "Enter one or multiple products (with or without vendor or z/OS version, e.g. `CA7`, `Broadcom CA7 z/OS 3.2`, `OMEGAMON`) "
        "or ask a vendor compatibility question (e.g. `Which Broadcom products support z/OS 3.2?`)."
    )

    if "bot_messages" not in st.session_state:
        st.session_state["bot_messages"] = []

    b1, b2, b3, b4 = st.columns([1.1, 1.1, 1.1, 1.0])
    if b1.button("Sample stack", key="bot_sample", use_container_width=True):
        st.session_state["bot_input"] = (
            "Db2 13.1\nCICS Transaction Server\nACF2\nEndevor\nSYSVIEW\nControl-M\nSyncsort MFX\nRocket Zeke"
        )
    if b2.button("All BMC products", key="bot_bmc", use_container_width=True):
        st.session_state["bot_input"] = "BMC"
    if b3.button("Core IBM stack", key="bot_ibm", use_container_width=True):
        st.session_state["bot_input"] = "Db2\nCICS\nIMS\nMQ\nCOBOL"
    if b4.button("Clear chat", key="bot_clear", use_container_width=True):
        st.session_state["bot_messages"] = []
        st.session_state["bot_input"] = ""
        clear_external_cache()
        st.rerun()

    with st.container(border=True):
        with st.form("bot_form", clear_on_submit=False, border=False):
            bot_query = st.text_area(
                "Product list, vendor name, or question",
                key="bot_input",
                height=115,
                placeholder="Examples:\nBroadcom CA7 ZOS3.2\nOMEGAMON\nIBM Db2, BMC Control-M\nWhich Broadcom products are not compatible with z/OS 3.2?",
            )
            live_ptf = st.checkbox(
                "🔎 Enable live official vendor search for missing products and PTF/APAR information.",
                value=True,
                key="bot_live_ptf",
            )
            submitted = st.form_submit_button("Get All Details", type="primary")

    if submitted and bot_query.strip():
        try:
            with st.spinner("Searching local compatibility matrix and official vendor sources…"):
                result = answer_query_structured(
                    bot_query.strip(), db, version=ask_ver, top_k=25, use_llm=use_llm, live_lookup=live_ptf
                )
            st.session_state["bot_messages"].append({
                "query": bot_query.strip(),
                "reply": result["reply"],
                "rows": result["rows"],
                "external": result.get("external_discoveries", []),
                "version": result.get("effective_version", ask_ver),
            })
        except Exception:
            st.error("Unable to complete this lookup right now. Please check your input or retry shortly.")

    for idx, msg in enumerate(reversed(st.session_state["bot_messages"])):
        with st.chat_message("user"):
            st.markdown(msg["query"].replace("\n", "  \n"))
        with st.chat_message("assistant"):
            st.markdown(msg["reply"])
            exts = msg.get("external", [])
            if exts:
                with st.expander(f"External official vendor discovery ({len(exts)} item(s))", expanded=(idx == 0)):
                    ext_table = pd.DataFrame([
                        {
                            "Query": e.query,
                            "Product": e.product_name,
                            "Vendor": e.vendor or "Unknown",
                            "Category": e.category,
                            "z/OS Support": (
                                "⛔ Incompatible (Official Source)"
                                if e.category == "Result B" and any(t in (e.zos_evidence or "").lower() for t in ("not compatible", "unsupported", "not supported"))
                                else (f"✅ Compatible w/ z/OS {e.target_zos} (External Official Docs)" if e.category == "Result B" else ("⚠️ Unverified" if e.category == "Result C" else "❌ Not Found"))
                            ),
                            "Matrix Notice": e.status_message,
                            "PTF / APAR": ", ".join(e.ptf_apar_ids) if e.ptf_apar_ids else "—",
                            "Official Source": e.official_urls[0] if e.official_urls else "",
                        }
                        for e in exts
                    ])
                    st.dataframe(
                        ext_table,
                        use_container_width=True,
                        hide_index=True,
                        column_config={"Official Source": st.column_config.LinkColumn("Official Source", display_text="Open ↗")},
                    )
            if not msg["rows"].empty:
                with st.expander(f"Tabular view ({len(msg['rows'])} rows)", expanded=(idx == 0)):
                    show_table(msg["rows"], msg["version"], height=320)

# ================================================================== TAB 4 : sources
with tab_src:
    st.markdown("#### Official Vendor Compatibility & Lifecycle Portals")
    st.caption("Always confirm against the live vendor page before production cutover.")
    cols = st.columns(2)
    for idx, v in enumerate(VENDORS):
        items = [s for s in SOURCES if s[0] == v]
        if not items:
            continue
        with cols[idx % 2]:
            with st.container(border=True):
                st.markdown(f"##### {v}")
                for _, name, url, what in items:
                    a, b = st.columns([5, 1.3])
                    a.markdown(f"**{name}**  \n<small>{what}</small>", unsafe_allow_html=True)
                    b.link_button("Open ↗", url, use_container_width=True)

st.caption("Always confirm on the live vendor page before production changes.")
