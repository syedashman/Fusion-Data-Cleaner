import re
import time
import html
import textwrap
import json
import streamlit as st
from pathlib import Path
from datetime import datetime
from backend.engine.processor import process_file, export_dataframe, apply_custom_rules

# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="Fusion Data Cleaner",
    page_icon="✦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# PATHS
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
HISTORY_DIR = BASE_DIR / "history"
CONFIG_DIR = BASE_DIR / "config"
CUSTOM_RULES_FILE = CONFIG_DIR / "custom_rules.json"

DATA_DIR.mkdir(exist_ok=True)
HISTORY_DIR.mkdir(exist_ok=True)
CONFIG_DIR.mkdir(exist_ok=True)

# ============================================================
# CUSTOM RULE STORAGE
# ============================================================

def load_custom_rules():
    if not CUSTOM_RULES_FILE.exists():
        return []
    try:
        data = json.loads(CUSTOM_RULES_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def save_custom_rules(rules):
    CUSTOM_RULES_FILE.write_text(
        json.dumps(rules, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def add_custom_rule(rule):
    rules = load_custom_rules()
    rule["id"] = datetime.now().strftime("%Y%m%d%H%M%S%f")
    rules.append(rule)
    save_custom_rules(rules)


def delete_custom_rule(rule_id):
    rules = [r for r in load_custom_rules() if r.get("id") != rule_id]
    save_custom_rules(rules)


def toggle_custom_rule(rule_id, enabled):
    rules = load_custom_rules()
    for rule in rules:
        if rule.get("id") == rule_id:
            rule["enabled"] = bool(enabled)
    save_custom_rules(rules)


# ============================================================
# CUSTOM CSS
# ============================================================

st.markdown(
    """
    <style>

    /* ---------- GLOBAL ---------- */

    .stApp {
        background:
            radial-gradient(circle at 85% 5%, rgba(34,211,238,0.15), transparent 28%),
            radial-gradient(circle at 10% 90%, rgba(168,85,247,0.11), transparent 25%),
            #070b14;
        color: #f4f7fb;
    }

    [data-testid="stHeader"] {
        background: rgba(10,13,18,0.85);
    }

    [data-testid="stSidebar"] {
        background: #0d1117;
        border-right: 1px solid rgba(255,255,255,0.07);
    }

    [data-testid="stSidebar"] > div:first-child {
        padding-top: 1.5rem;
    }

    /* ---------- SIDEBAR ---------- */

    .brand {
        padding: 4px 8px 24px 8px;
    }

    .brand-title {
        font-size: 21px;
        font-weight: 750;
        letter-spacing: -0.5px;
        color: #ffffff;
    }

    .brand-subtitle {
        font-size: 12px;
        color: #7f8a9a;
        margin-top: 3px;
    }

    .sidebar-section {
        color: #687384;
        font-size: 10px;
        font-weight: 700;
        letter-spacing: 1.4px;
        margin: 22px 8px 8px;
        text-transform: uppercase;
    }

    /* ---------- MAIN HEADER ---------- */

    .page-kicker {
        color: #22d3ee;
        font-size: 11px;
        font-weight: 750;
        letter-spacing: 2px;
        text-transform: uppercase;
        margin-bottom: 8px;
    }

    .page-title {
        font-size: 38px;
        line-height: 1.1;
        font-weight: 800;
        letter-spacing: -1.5px;
        color: #ffffff;
        margin: 0;
    }

    .page-description {
        color: #8d98a8;
        font-size: 14px;
        margin-top: 10px;
        margin-bottom: 30px;
        max-width: 760px;
    }

    /* ---------- CARDS ---------- */

    .metric-card {
        background: linear-gradient(
            145deg,
            rgba(255,255,255,0.045),
            rgba(255,255,255,0.018)
        );
        border: 1px solid rgba(255,255,255,0.075);
        border-radius: 14px;
        padding: 18px 20px;
        min-height: 105px;
        box-shadow: 0 10px 30px rgba(0,0,0,0.14);
    }

    .metric-label {
        color: #7f8a9a;
        font-size: 11px;
        font-weight: 650;
        text-transform: uppercase;
        letter-spacing: 0.8px;
    }

    .metric-value {
        color: #ffffff;
        font-size: 26px;
        font-weight: 750;
        margin-top: 8px;
    }

    .metric-note {
        color: #657181;
        font-size: 11px;
        margin-top: 3px;
    }

    /* ---------- UPLOAD ---------- */

    .upload-container {
        margin-top: 28px;
        margin-bottom: 25px;
    }

    .section-title {
        font-size: 17px;
        font-weight: 720;
        color: #ffffff;
        margin-bottom: 5px;
    }

    .section-description {
        color: #778292;
        font-size: 12px;
        margin-bottom: 14px;
    }

    [data-testid="stFileUploader"] {
        background: rgba(255,255,255,0.025);
        border: 1px dashed rgba(34,211,238,0.42);
        border-radius: 16px;
        padding: 10px;
    }

    [data-testid="stFileUploader"] section {
        background: transparent;
        border: none;
    }

    /* ---------- BUTTONS ---------- */

    .stButton > button {
        border-radius: 9px;
        min-height: 42px;
        font-weight: 650;
        border: 1px solid rgba(255,255,255,0.09);
        transition: all 0.18s ease;
    }

    .stButton > button:hover {
        border-color: rgba(34,211,238,0.65);
        transform: translateY(-1px);
    }

    /* ---------- RULES ---------- */

    .rule-card {
        background: rgba(255,255,255,0.025);
        border: 1px solid rgba(255,255,255,0.065);
        border-radius: 12px;
        padding: 14px 16px;
        margin-bottom: 9px;
    }

    .rule-name {
        color: #e9edf4;
        font-size: 13px;
        font-weight: 650;
    }

    .rule-arrow {
        color: #22d3ee;
        padding: 0 8px;
    }

    .rule-source {
        color: #8a95a5;
        font-size: 12px;
    }

    .status-active {
        float: right;
        color: #34d399;
        font-size: 10px;
        font-weight: 700;
        letter-spacing: 0.7px;
        text-transform: uppercase;
    }

    /* ---------- HISTORY ---------- */

    .history-card {
        background: rgba(255,255,255,0.025);
        border: 1px solid rgba(255,255,255,0.065);
        border-radius: 13px;
        padding: 16px 18px;
        margin-bottom: 10px;
    }

    .history-file {
        color: #eef2f7;
        font-weight: 650;
        font-size: 13px;
    }

    .history-meta {
        color: #717d8d;
        font-size: 11px;
        margin-top: 5px;
    }

    .empty-state {
        text-align: center;
        padding: 55px 20px;
        color: #657181;
    }

    .empty-icon {
        font-size: 35px;
        margin-bottom: 12px;
    }

    .empty-title {
        color: #b7c0cc;
        font-size: 15px;
        font-weight: 650;
    }

    .empty-description {
        font-size: 12px;
        margin-top: 5px;
    }

    /* ---------- FOOTER ---------- */

    .footer {
        text-align: center;
        color: #4f5967;
        font-size: 10px;
        padding: 35px 0 15px;
    }
    /* ---------- HISTORY ACTIONS ---------- */

.history-card {
    margin-bottom: 0;
    min-height: 72px;
    display: flex;
    flex-direction: column;
    justify-content: center;
}

.history-action-marker {
    display: none;
}

[data-testid="stDownloadButton"] > button,
.history-action-button {
    min-height: 42px;
    height: 42px;
    padding: 0 !important;
    border-radius: 9px;
}


    /* ---------- SaaS Rule Builder ---------- */
    [data-testid="stExpander"] {
        background: linear-gradient(145deg, rgba(12,20,34,.92), rgba(10,15,26,.88));
        border: 1px solid rgba(34,211,238,.14);
        border-radius: 16px;
        overflow: hidden;
        margin-bottom: 12px;
        box-shadow: 0 14px 34px rgba(0,0,0,.20);
    }

    [data-testid="stExpander"] summary:hover {
        background: rgba(34,211,238,.045);
    }

    .saas-hero {
        padding: 22px 24px;
        border-radius: 18px;
        background:
            linear-gradient(135deg, rgba(34,211,238,.12), rgba(168,85,247,.10)),
            rgba(255,255,255,.025);
        border: 1px solid rgba(34,211,238,.18);
        margin: 18px 0 24px;
    }

    .saas-hero-title {
        color: #f8fbff;
        font-size: 18px;
        font-weight: 750;
    }

    .saas-hero-copy {
        color: #8fa1b6;
        font-size: 12px;
        margin-top: 6px;
        max-width: 760px;
    }

    .rule-chip {
        display:inline-block;
        padding:4px 9px;
        margin-right:6px;
        border-radius:999px;
        background:rgba(34,211,238,.08);
        border:1px solid rgba(34,211,238,.16);
        color:#8be9f7;
        font-size:10px;
        font-weight:700;
        letter-spacing:.4px;
    }

    [data-testid="stDownloadButton"] > button {
        background: linear-gradient(90deg, #06b6d4, #8b5cf6) !important;
        color: white !important;
        border: none !important;
        min-height: 52px !important;
        font-size: 15px !important;
        box-shadow: 0 12px 30px rgba(34,211,238,.16);
    }

    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# ARTISTIC MILLINERS — PREMIUM PURPLE GLASS THEME
# ============================================================

st.markdown(
    """
    <style>
    :root {
        --am-bg: #050610;
        --am-bg-2: #080a16;
        --am-panel: rgba(12, 14, 28, 0.82);
        --am-panel-2: rgba(17, 19, 36, 0.88);
        --am-border: rgba(178, 167, 255, 0.14);
        --am-border-soft: rgba(255,255,255,0.065);
        --am-text: #f7f6ff;
        --am-muted: #8e93a8;
        --am-purple: #7c3aed;
        --am-purple-2: #9b5cff;
        --am-lavender: #c7b6ff;
        --am-blue: #2d7dff;
        --am-green: #30d98b;
        --am-red: #ff5964;
    }

    html, body, [data-testid="stAppViewContainer"], .stApp {
        background:
            radial-gradient(circle at 82% 0%, rgba(87, 52, 214, .16), transparent 24%),
            radial-gradient(circle at 60% 100%, rgba(67, 40, 168, .10), transparent 31%),
            linear-gradient(145deg, #050610 0%, #060812 45%, #090b17 100%) !important;
        color: var(--am-text) !important;
    }

    [data-testid="stHeader"] {
        background: rgba(5, 6, 16, .72) !important;
        backdrop-filter: blur(20px) saturate(135%);
        border-bottom: 1px solid rgba(255,255,255,.025);
    }

    [data-testid="stMainBlockContainer"] {
        max-width: 1500px;
        padding-top: 2.1rem;
        padding-bottom: 3rem;
    }

    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, rgba(5,6,15,.99), rgba(7,8,17,.99)) !important;
        border-right: 1px solid rgba(255,255,255,.06) !important;
        box-shadow: 20px 0 60px rgba(0,0,0,.17);
    }

    [data-testid="stSidebar"] > div:first-child { padding-top: 1.05rem; }

    .brand {
        padding: 8px 7px 20px 7px !important;
    }

    .am-logo-wrap {
        padding: 12px 8px 15px;
        border-bottom: 1px solid rgba(255,255,255,.055);
        margin-bottom: 12px;
    }

    .am-logo-wrap img {
        width: 190px;
        max-width: 100%;
        height: auto;
        display: block;
        filter: drop-shadow(0 8px 22px rgba(42,91,230,.10));
    }

    .brand-subtitle {
        color: #6f748a !important;
        margin-top: 8px !important;
        font-size: 10px !important;
        letter-spacing: .65px;
        text-transform: uppercase;
    }

    .sidebar-section {
        color: #646a82 !important;
        font-size: 9px !important;
        letter-spacing: 1.7px !important;
        font-weight: 800 !important;
    }

    [data-testid="stSidebar"] .stButton > button {
        justify-content: flex-start !important;
        background: transparent !important;
        color: #adb1c2 !important;
        border: 1px solid transparent !important;
        box-shadow: none !important;
        border-radius: 10px !important;
        min-height: 44px !important;
        transition: .18s ease !important;
    }

    [data-testid="stSidebar"] .stButton > button:hover {
        color: white !important;
        background: linear-gradient(90deg, rgba(124,58,237,.22), rgba(124,58,237,.06)) !important;
        border-color: rgba(155,92,255,.23) !important;
        transform: translateX(2px) !important;
    }

    .page-kicker {
        color: #9b7bff !important;
        letter-spacing: 2.2px !important;
        font-size: 10px !important;
    }

    .page-title {
        color: #fff !important;
        letter-spacing: -1.5px !important;
        font-weight: 800 !important;
    }

    .page-description, .section-description { color: #888ea4 !important; }
    .section-title { color: #f7f6ff !important; }

    /* shared premium glass */
    .metric-card, .rule-card, .history-card, .dashboard-panel, .date-card, .upload-cta, .stat-glass {
        background:
            linear-gradient(145deg, rgba(255,255,255,.035), rgba(255,255,255,.012)),
            rgba(8,10,21,.70) !important;
        border: 1px solid rgba(172,161,255,.13) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,.02),
            0 18px 48px rgba(0,0,0,.20) !important;
        backdrop-filter: blur(18px) saturate(130%) !important;
        -webkit-backdrop-filter: blur(18px) saturate(130%) !important;
    }

    .metric-card {
        border-radius: 15px !important;
        min-height: 142px !important;
        padding: 20px 20px !important;
        position: relative;
        overflow: hidden;
        transition: .18s ease;
    }

    .metric-card::after {
        content: "";
        position: absolute;
        width: 115px;
        height: 115px;
        right: -45px;
        top: -55px;
        background: radial-gradient(circle, rgba(124,58,237,.12), transparent 68%);
        pointer-events: none;
    }

    .metric-card:hover {
        transform: translateY(-2px);
        border-color: rgba(164,137,255,.27) !important;
        box-shadow: 0 20px 50px rgba(0,0,0,.27), 0 0 28px rgba(124,58,237,.055) !important;
    }

    .metric-icon {
        width: 42px;
        height: 42px;
        display: grid;
        place-items: center;
        border-radius: 11px;
        background: linear-gradient(145deg, rgba(124,58,237,.26), rgba(77,42,173,.13));
        border: 1px solid rgba(162,129,255,.18);
        color: #b99bff;
        font-size: 20px;
        margin-bottom: 14px;
    }

    .metric-label { color: #a5a9bb !important; font-size: 12px !important; text-transform: none !important; letter-spacing: 0 !important; }
    .metric-value { color: #fff !important; font-size: 30px !important; letter-spacing: -1px; }
    .metric-note { color: #73798d !important; margin-top: 5px !important; }

    .dashboard-welcome {
        font-size: 18px;
        color: #cbd0de;
        margin-bottom: 4px;
    }

    .dashboard-title {
        font-size: 42px;
        line-height: 1.05;
        font-weight: 820;
        color: #fff;
        letter-spacing: -1.6px;
        margin: 0;
    }

    .dashboard-subtitle {
        color: #8a90a5;
        font-size: 14px;
        margin-top: 10px;
    }

    .date-card {
        border-radius: 15px;
        padding: 17px 18px;
        min-height: 96px;
    }

    .date-label { color:#8b90a4; font-size:11px; }
    .date-main { color:#fff; font-size:17px; font-weight:750; margin-top:5px; }
    .date-sub { color:#73788d; font-size:11px; margin-top:3px; }

    .dashboard-panel {
        border-radius: 16px;
        padding: 18px 20px;
        min-height: 345px;
    }

    .panel-title {
        font-size: 17px;
        color: #f7f6ff;
        font-weight: 760;
        margin-bottom: 12px;
    }

    .recent-row {
        display:grid;
        grid-template-columns: 1fr auto auto;
        gap: 14px;
        align-items:center;
        padding: 12px 2px;
        border-top: 1px solid rgba(255,255,255,.055);
    }

    .recent-name { color:#eef0f8; font-size:12px; font-weight:650; }
    .recent-meta { color:#777d92; font-size:10px; margin-top:3px; }
    .recent-rows { color:#d3d6e1; font-size:11px; white-space:nowrap; }

    .status-pill {
        padding: 5px 9px;
        border-radius: 999px;
        font-size: 9px;
        font-weight: 780;
        color: #61e6a8;
        background: rgba(48,217,139,.08);
        border: 1px solid rgba(48,217,139,.15);
    }

    .success-ring {
        width: 190px;
        height: 190px;
        border-radius: 50%;
        margin: 35px auto 18px;
        background: conic-gradient(#7c3aed 0deg, #9b5cff 360deg);
        display:grid;
        place-items:center;
        box-shadow: 0 0 40px rgba(124,58,237,.13);
    }

    .success-ring-inner {
        width: 142px;
        height: 142px;
        border-radius:50%;
        background:#090b17;
        display:grid;
        place-items:center;
        border:1px solid rgba(255,255,255,.05);
        text-align:center;
    }

    .ring-value { color:#fff; font-size:25px; font-weight:800; }
    .ring-label { color:#888ea1; font-size:10px; margin-top:2px; }

    .stats-legend {
        display:flex;
        justify-content:center;
        gap:26px;
        color:#a7abbb;
        font-size:11px;
    }

    .legend-dot {
        width:8px; height:8px; border-radius:50%; display:inline-block; margin-right:6px;
        background:#8b5cf6;
    }

    .upload-cta {
        border-radius: 16px;
        padding: 22px 24px;
        margin-top: 18px;
        background:
            radial-gradient(circle at 13% 50%, rgba(124,58,237,.22), transparent 23%),
            linear-gradient(90deg, rgba(68,35,155,.27), rgba(16,18,36,.75)) !important;
    }

    .cta-title { color:#fff; font-size:18px; font-weight:780; }
    .cta-copy { color:#8d92a6; font-size:12px; margin-top:5px; max-width:620px; }

    [data-testid="stFileUploader"] {
        background: linear-gradient(145deg, rgba(255,255,255,.028), rgba(255,255,255,.01)) !important;
        border: 1px dashed rgba(154,119,255,.32) !important;
        border-radius: 16px !important;
        padding: 10px !important;
    }
    [data-testid="stFileUploader"] section { background: transparent !important; border:none !important; }

    .stButton > button,
    [data-testid="stDownloadButton"] > button {
        min-height: 43px !important;
        border-radius: 10px !important;
        font-weight: 700 !important;
        color: #f6f3ff !important;
        background: linear-gradient(180deg, rgba(32,34,50,.95), rgba(18,20,32,.96)) !important;
        border: 1px solid rgba(255,255,255,.085) !important;
        box-shadow: inset 0 1px 0 rgba(255,255,255,.035), 0 9px 24px rgba(0,0,0,.17) !important;
    }

    .stButton > button:hover,
    [data-testid="stDownloadButton"] > button:hover {
        transform: translateY(-1px) !important;
        border-color: rgba(162,133,255,.30) !important;
    }

    .stButton > button[kind="primary"],
    [data-testid="stDownloadButton"] > button[kind="primary"] {
        color: #100b1f !important;
        background: linear-gradient(100deg, #d6c9ff 0%, #b995ff 48%, #8f5cff 100%) !important;
        border: 1px solid rgba(255,255,255,.22) !important;
        box-shadow: 0 12px 30px rgba(124,58,237,.24), inset 0 1px 0 rgba(255,255,255,.52) !important;
    }

    [data-testid="stExpander"] {
        background: linear-gradient(145deg, rgba(16,18,32,.88), rgba(9,11,22,.90)) !important;
        border:1px solid rgba(161,143,238,.11) !important;
        border-radius: 14px !important;
        overflow:hidden !important;
        margin-bottom: 10px;
        backdrop-filter: blur(16px);
    }

    [data-testid="stExpander"]:hover { border-color: rgba(164,137,255,.22) !important; }
    [data-testid="stExpander"] summary { color:#f3f1fb !important; font-weight:700 !important; min-height:52px !important; }

    [data-testid="stTextInput"] input,
    [data-testid="stNumberInput"] input,
    [data-testid="stTextArea"] textarea,
    [data-baseweb="select"] > div {
        background: rgba(7,9,18,.88) !important;
        color:#f6f4ff !important;
        border-color:rgba(255,255,255,.08) !important;
        border-radius:9px !important;
    }

    [data-testid="stAlert"] {
        background: rgba(13,15,28,.82) !important;
        border:1px solid rgba(154,123,245,.13) !important;
        border-radius:11px !important;
        color:#d8d5e4 !important;
    }

    [data-testid="stMetric"] {
        background: rgba(255,255,255,.018);
        border:1px solid rgba(255,255,255,.055);
        border-radius:11px;
        padding:11px 13px;
    }

    [data-testid="stProgress"] > div > div {
        background: linear-gradient(90deg,#7542ef,#ae83ff) !important;
        box-shadow:0 0 16px rgba(124,58,237,.28);
    }

    .saas-hero {
        background:
            radial-gradient(circle at 10% 50%, rgba(124,58,237,.16), transparent 30%),
            rgba(255,255,255,.018) !important;
        border-color:rgba(156,126,250,.15) !important;
    }

    .rule-chip {
        background:rgba(124,58,237,.11) !important;
        border-color:rgba(154,123,245,.17) !important;
        color:#c1aaff !important;
    }

    ::-webkit-scrollbar { width:9px; height:9px; }
    ::-webkit-scrollbar-track { background:#070813; }
    ::-webkit-scrollbar-thumb { background:#282b3e; border-radius:10px; border:2px solid #070813; }
    ::-webkit-scrollbar-thumb:hover { background:#383c54; }
    
    /* ============================================================
       DEEP GLASSMORPHISM PASS
       ============================================================ */

    .dashboard-panel,
    .metric-card,
    .date-card,
    .upload-cta,
    .history-card,
    .rule-card,
    [data-testid="stExpander"] {
        position: relative;
        overflow: hidden;
        background:
            linear-gradient(
                145deg,
                rgba(22, 23, 43, 0.62) 0%,
                rgba(11, 13, 27, 0.74) 52%,
                rgba(8, 10, 22, 0.68) 100%
            ) !important;
        border: 1px solid rgba(196, 181, 253, 0.14) !important;
        backdrop-filter: blur(24px) saturate(145%) !important;
        -webkit-backdrop-filter: blur(24px) saturate(145%) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,0.045),
            inset 0 -1px 0 rgba(255,255,255,0.012),
            0 24px 65px rgba(0,0,0,0.28),
            0 0 0 1px rgba(255,255,255,0.012) !important;
    }

    .dashboard-panel::before,
    .metric-card::before,
    .date-card::before,
    .upload-cta::before,
    .history-card::before,
    .rule-card::before {
        content: "";
        position: absolute;
        inset: 0;
        pointer-events: none;
        background:
            linear-gradient(
                120deg,
                rgba(255,255,255,0.045) 0%,
                rgba(255,255,255,0.010) 30%,
                transparent 52%
            );
        opacity: .9;
    }

    .dashboard-panel::after,
    .date-card::after,
    .upload-cta::after {
        content: "";
        position: absolute;
        width: 220px;
        height: 220px;
        border-radius: 50%;
        right: -95px;
        top: -125px;
        pointer-events: none;
        background: radial-gradient(
            circle,
            rgba(139,92,246,.15) 0%,
            rgba(99,102,241,.06) 42%,
            transparent 72%
        );
        filter: blur(3px);
    }

    .dashboard-panel > *,
    .metric-card > *,
    .date-card > *,
    .upload-cta > *,
    .history-card > *,
    .rule-card > * {
        position: relative;
        z-index: 1;
    }

    .dashboard-panel {
        border-radius: 18px !important;
    }

    .metric-card {
        border-radius: 18px !important;
    }

    .metric-card:hover,
    .dashboard-panel:hover,
    .date-card:hover {
        border-color: rgba(196,181,253,.26) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,.055),
            0 26px 72px rgba(0,0,0,.31),
            0 0 34px rgba(124,58,237,.07) !important;
    }

    .panel-title {
        letter-spacing: -0.25px;
        margin-bottom: 14px !important;
    }

    .recent-row {
        grid-template-columns: minmax(0, 1fr) auto auto !important;
        padding: 14px 2px !important;
        border-top: 1px solid rgba(255,255,255,.055) !important;
        transition: background .18s ease, transform .18s ease;
    }

    .recent-row:hover {
        background: linear-gradient(
            90deg,
            rgba(124,58,237,.08),
            rgba(124,58,237,.018)
        );
        transform: translateX(2px);
    }

    .recent-file-wrap {
        display: flex;
        gap: 11px;
        align-items: center;
        min-width: 0;
    }

    .recent-file-icon {
        width: 34px;
        height: 34px;
        flex: 0 0 34px;
        display: grid;
        place-items: center;
        border-radius: 9px;
        color: #b9a5ff;
        background:
            linear-gradient(145deg, rgba(124,58,237,.20), rgba(79,70,229,.08));
        border: 1px solid rgba(167,139,250,.16);
        box-shadow: inset 0 1px 0 rgba(255,255,255,.035);
    }

    .recent-name {
        overflow: hidden;
        text-overflow: ellipsis;
        white-space: nowrap;
        max-width: 440px;
    }

    .recent-meta {
        margin-top: 4px !important;
    }

    .recent-empty {
        color: #747a8f;
        font-size: 12px;
        padding: 42px 2px;
    }

    .status-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        white-space: nowrap;
    }

    .status-dot {
        width: 6px;
        height: 6px;
        border-radius: 999px;
        background: #45e6a3;
        box-shadow: 0 0 10px rgba(69,230,163,.48);
    }

    [data-testid="stSidebar"] {
        backdrop-filter: blur(24px) saturate(145%) !important;
        -webkit-backdrop-filter: blur(24px) saturate(145%) !important;
    }

    [data-testid="stFileUploader"] {
        backdrop-filter: blur(24px) saturate(145%) !important;
        -webkit-backdrop-filter: blur(24px) saturate(145%) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,.035),
            0 18px 45px rgba(0,0,0,.18) !important;
    }

    .stButton > button[kind="primary"],
    [data-testid="stDownloadButton"] > button[kind="primary"] {
        background:
            linear-gradient(
                100deg,
                rgba(221,211,255,1) 0%,
                rgba(190,165,255,1) 42%,
                rgba(142,92,246,1) 100%
            ) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,.62),
            0 12px 34px rgba(124,58,237,.30),
            0 0 28px rgba(167,139,250,.10) !important;
    }


    /* ============================================================
       SIDEBAR BUTTON OUTLINES + FOOTERS
       ============================================================ */

    [data-testid="stSidebar"] .stButton > button {
        border-radius: 12px !important;
        border: 1px solid rgba(196, 181, 253, 0.18) !important;
        background:
            linear-gradient(
                180deg,
                rgba(255,255,255,0.020),
                rgba(255,255,255,0.007)
            ) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,0.026),
            0 7px 18px rgba(0,0,0,0.10) !important;
        margin-bottom: 8px !important;
    }

    [data-testid="stSidebar"] .stButton > button:hover {
        border-color: rgba(181, 156, 255, 0.40) !important;
        box-shadow:
            inset 0 1px 0 rgba(255,255,255,0.035),
            0 9px 24px rgba(0,0,0,0.14),
            0 0 18px rgba(124,58,237,0.08) !important;
    }

    .sidebar-footer {
        margin-top: 28px;
        padding: 16px 10px 4px;
        border-top: 1px solid rgba(255,255,255,0.055);
        color: #5f6579;
        font-size: 9px;
        line-height: 1.5;
        text-align: center;
        letter-spacing: 0.3px;
    }

    .main-footer {
        margin-top: 34px;
        padding: 18px 0 8px;
        border-top: 1px solid rgba(255,255,255,0.055);
        color: #5f6579;
        font-size: 10px;
        text-align: center;
        letter-spacing: 0.25px;
    }

    .main-footer strong,
    .sidebar-footer strong {
        color: #7f8599;
        font-weight: 650;
    }

</style>
    """,
    unsafe_allow_html=True,
)

# ============================================================
# SESSION STATE
# ============================================================

if "active_page" not in st.session_state:
    st.session_state.active_page = "Dashboard"

if "uploaded_file" not in st.session_state:
    st.session_state.uploaded_file = None
if "processed_df" not in st.session_state:
    st.session_state.processed_df = None

if "diagnostics" not in st.session_state:
    st.session_state.diagnostics = None

if "output_path" not in st.session_state:
    st.session_state.output_path = None

if "processing_error" not in st.session_state:
    st.session_state.processing_error = None
if "delete_history_file" not in st.session_state:
    st.session_state.delete_history_file = None
if "custom_rule_target" not in st.session_state:
    st.session_state.custom_rule_target = None

# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:
    st.markdown(
        """
        <div class="am-logo-wrap">
            <img src="data:image/png;base64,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" alt="Artistic Milliners">
            <div class="brand-subtitle">Fusion Data Cleaner</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sidebar-section">Navigation</div>', unsafe_allow_html=True)

    if st.button("⌂   Dashboard", use_container_width=True):
        st.session_state.active_page = "Dashboard"
        st.rerun()

    if st.button("▣   Process Data", use_container_width=True):
        st.session_state.active_page = "Processing"
        st.rerun()

    if st.button("◷   History", use_container_width=True):
        st.session_state.active_page = "History"
        st.rerun()

    if st.button("⚙   Fusion Rules", use_container_width=True):
        st.session_state.active_page = "Rules"
        st.rerun()

    st.markdown('<div class="sidebar-section">System</div>', unsafe_allow_html=True)

    if st.button("ⓘ   System Info", use_container_width=True):
        st.session_state.active_page = "System"
        st.rerun()

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown(
        """
        <div class="history-card" style="padding:14px 15px;min-height:auto;">
            <div style="font-size:9px;color:#6e7488;letter-spacing:1.2px;font-weight:800;">
                HISTORY RETENTION
            </div>
            <div style="font-size:19px;font-weight:780;color:#fff;margin-top:5px;">15 Days</div>
            <div style="font-size:10px;color:#666c80;margin-top:3px;">Automatic cleanup enabled</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


    st.markdown(
        """
        <div class="sidebar-footer">
            © 2026 <strong>Artistic Milliners</strong><br>
            All rights reserved.
        </div>
        """,
        unsafe_allow_html=True,
    )


# ============================================================
# DASHBOARD
# ============================================================

if st.session_state.active_page == "Dashboard":

    # --------------------------------------------------------
    # Real dashboard statistics from the app's local history
    # --------------------------------------------------------
    history_items_dashboard = sorted(
        [
            item for item in HISTORY_DIR.iterdir()
            if item.is_file() and item.suffix.lower() == ".txt"
        ],
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )

    total_files_processed = len(history_items_dashboard)
    total_rows_processed = 0

    recent_records = []
    for history_item in history_items_dashboard:
        rows = 0
        original_file = history_item.stem
        processed_at = datetime.fromtimestamp(history_item.stat().st_mtime)

        try:
            body = history_item.read_text(encoding="utf-8", errors="ignore")

            file_match = re.search(r"^Original File:\s*(.+)$", body, flags=re.M)
            rows_match = re.search(r"^Rows:\s*([\d,]+)", body, flags=re.M)
            date_match = re.search(r"^Processed At:\s*(.+)$", body, flags=re.M)

            if file_match:
                original_file = file_match.group(1).strip()

            if rows_match:
                rows = int(rows_match.group(1).replace(",", ""))
                total_rows_processed += rows

            if date_match:
                try:
                    processed_at = datetime.strptime(
                        date_match.group(1).strip(),
                        "%Y-%m-%d %H:%M:%S",
                    )
                except Exception:
                    pass

        except Exception:
            pass

        recent_records.append(
            {
                "file": original_file,
                "rows": rows,
                "date": processed_at,
            }
        )

    now = datetime.now()

    # --------------------------------------------------------
    # Header
    # --------------------------------------------------------
    header_left, header_right = st.columns([0.78, 0.22])

    with header_left:
        st.markdown(
            """
            <div class="dashboard-welcome">Welcome back! </div>
            <div class="dashboard-title">Dashboard</div>
            <div class="dashboard-subtitle">
                Monitor your data cleaning activity and manage the Fusion workflow.
            </div>
            """,
            unsafe_allow_html=True,
        )

    with header_right:
        st.markdown(
            f"""
            <div class="date-card">
                <div class="date-label">Current Date</div>
                <div class="date-main">{now.strftime("%B %d, %Y")}</div>
                <div class="date-sub">{now.strftime("%A")}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)

    # --------------------------------------------------------
    # KPI cards — Storage Used intentionally replaced by History
    # --------------------------------------------------------
    c1, c2, c3, c4 = st.columns(4)

    with c1:
        st.markdown(
            f"""
            <div class="metric-card">
                <div class="metric-icon">▱</div>
                <div class="metric-label">Total Files Processed</div>
                <div class="metric-value">{total_files_processed:,}</div>
                <div class="metric-note">Available processing history</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c2:
        st.markdown(
            f"""
            <div class="metric-card">
                <div class="metric-icon">✓</div>
                <div class="metric-label">Successful Processing</div>
                <div class="metric-value">{total_files_processed:,}</div>
                <div class="metric-note">Completed exports</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c3:
        rows_display = (
            f"{total_rows_processed / 1_000_000:.2f}M"
            if total_rows_processed >= 1_000_000
            else f"{total_rows_processed / 1_000:.1f}K"
            if total_rows_processed >= 1_000
            else f"{total_rows_processed:,}"
        )
        st.markdown(
            f"""
            <div class="metric-card">
                <div class="metric-icon">◷</div>
                <div class="metric-label">Total Rows Processed</div>
                <div class="metric-value">{rows_display}</div>
                <div class="metric-note">Across saved processing records</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with c4:
        st.markdown(
            """
            <div class="metric-card">
                <div class="metric-icon">◴</div>
                <div class="metric-label">History</div>
                <div class="metric-value">15 Days</div>
                <div class="metric-note">Automatic retention window</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)

    # --------------------------------------------------------
    # Recent processing + processing statistics
    # --------------------------------------------------------
    left_panel, right_panel = st.columns([0.62, 0.38])

    with left_panel:
        recent_html = (
            '<div class="dashboard-panel">'
            '<div class="panel-title">Recent Processing</div>'
        )

        if not recent_records:
            recent_html += (
                '<div class="recent-empty">'
                'No processing history yet. Upload your first Excel file below.'
                '</div>'
            )
        else:
            for record in recent_records[:5]:
                row_text = f"{record['rows']:,} rows" if record["rows"] else "Processed"
                safe_file = html.escape(str(record["file"]))
                safe_date = html.escape(
                    record["date"].strftime("%b %d, %Y • %I:%M %p")
                )

                recent_html += textwrap.dedent(
                    f"""
                    <div class="recent-row">
                        <div class="recent-file-wrap">
                            <div class="recent-file-icon">▦</div>
                            <div>
                                <div class="recent-name">{safe_file}</div>
                                <div class="recent-meta">{safe_date}</div>
                            </div>
                        </div>
                        <div class="recent-rows">{row_text}</div>
                        <div class="status-pill">
                            <span class="status-dot"></span>Completed
                        </div>
                    </div>
                    """
                ).strip()

        recent_html += "</div>"
        st.markdown(recent_html, unsafe_allow_html=True)

        if recent_records and st.button(
            "View All History  →",
            key="dashboard_view_history",
            use_container_width=True,
        ):
            st.session_state.active_page = "History"
            st.rerun()

    with right_panel:
        success_percent = 100 if total_files_processed else 0
        ring_degrees = 360 if total_files_processed else 0

        st.markdown(
            f"""
            <div class="dashboard-panel">
                <div class="panel-title">Processing Statistics</div>
                <div class="success-ring"
                     style="background:conic-gradient(#7c3aed 0deg,#a35cff {ring_degrees}deg,#202337 {ring_degrees}deg 360deg);">
                    <div class="success-ring-inner">
                        <div>
                            <div class="ring-value">{success_percent}%</div>
                            <div class="ring-label">Completed</div>
                        </div>
                    </div>
                </div>
                <div class="stats-legend">
                    <span><span class="legend-dot"></span>{total_files_processed} completed</span>
                    <span>15-day history</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # --------------------------------------------------------
    # Upload CTA + actual uploader
    # --------------------------------------------------------
    st.markdown(
        """
        <div class="upload-cta">
            <div class="cta-title">Ready to clean your data?</div>
            <div class="cta-copy">
                Upload an Excel file and let the configured Fusion rules transform your inventory data.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    uploaded_file = st.file_uploader(
        "Upload Excel file",
        type=["xlsx", "xls", "csv"],
        label_visibility="collapsed",
        key="dashboard_uploader",
    )

    if uploaded_file:
        st.session_state.uploaded_file = uploaded_file
        file_size_mb = uploaded_file.size / (1024 * 1024)

        st.success(f"File ready: {uploaded_file.name}  •  {file_size_mb:.2f} MB")

        action_a, action_b = st.columns([0.80, 0.20])

        with action_a:
            if st.button(
                "⚡ Analyze & Process Excel",
                type="primary",
                use_container_width=True,
                key="dashboard_process",
            ):
                st.session_state.active_page = "Processing"
                st.rerun()

        with action_b:
            if st.button(
                "Clear",
                use_container_width=True,
                key="dashboard_clear",
            ):
                st.session_state.uploaded_file = None
                st.rerun()

# ============================================================
# PROCESSING PAGE
# ============================================================

elif st.session_state.active_page == "Processing":

    st.markdown(
        '<div class="page-kicker">PROCESSING</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="page-title">Process Excel File</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            The processing engine analyzes THREAD and ZIPPER item descriptions,
            fills the active Fusion fields, and preserves existing workbook data.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --------------------------------------------------------
    # NO FILE
    # --------------------------------------------------------

    if st.session_state.uploaded_file is None:

        st.markdown(
            """
            <div class="empty-state">
                <div class="empty-icon">📂</div>
                <div class="empty-title">No file selected</div>
                <div class="empty-description">
                    Return to Dashboard and upload an Excel file.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if st.button("← Back to Dashboard"):
            st.session_state.active_page = "Dashboard"
            st.rerun()

    # --------------------------------------------------------
    # FILE READY
    # --------------------------------------------------------

    else:

        file = st.session_state.uploaded_file

        st.markdown(
            f"""
            <div class="history-card">
                <div class="history-file">📄 {file.name}</div>
                <div class="history-meta">
                    Ready for processing •
                    {file.size / (1024 * 1024):.2f} MB
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # ----------------------------------------------------
        # PROCESS BUTTON
        # ----------------------------------------------------

        st.markdown("### Excel Transformation")

        st.markdown(
            """
            <div class="section-description">
                The processor will work directly on the uploaded file's
                structure. Existing non-blank Fusion values will be preserved.
            </div>
            """,
            unsafe_allow_html=True,
        )

        col_process, col_back = st.columns([3, 1])

        with col_process:

            process_clicked = st.button(
                "⚡ Analyze & Process Excel",
                type="primary",
                use_container_width=True,
            )

        with col_back:

            if st.button(
                "← Dashboard",
                use_container_width=True,
            ):
                st.session_state.active_page = "Dashboard"
                st.rerun()

        # ----------------------------------------------------
        # PROCESS FILE
        # ----------------------------------------------------

        if process_clicked:

            try:

                # Reset previous result
                st.session_state.processed_df = None
                st.session_state.diagnostics = None
                st.session_state.output_path = None
                st.session_state.processing_error = None

                progress = st.progress(0)

                status = st.empty()

                status.info("Scanning ITEMNAME rows and applying cleaning rules...")
                progress.progress(15)

                # IMPORTANT:
                # Streamlit UploadedFile is file-like.
                # process_file loads it without modifying it.

                _process_started = time.perf_counter()
                print(
                    f"[APP PERF] starting process_file for {file.name}",
                    flush=True,
                )

                processed_df, diagnostics = process_file(
                    file_source=file,
                    filename=file.name,
                )

                print(
                    f"[APP PERF] process_file finished in "
                    f"{time.perf_counter() - _process_started:.2f}s",
                    flush=True,
                )

                custom_rules = load_custom_rules()
                processed_df, custom_rule_stats = apply_custom_rules(
                    processed_df,
                    custom_rules,
                )
                diagnostics["custom_rules"] = custom_rule_stats

                progress.progress(70)

                status.info("Validating processed data...")

                # ------------------------------------------------
                # OUTPUT FILE NAME
                # ------------------------------------------------

                original_name = Path(file.name)

                output_name = (
                    f"{original_name.stem}_cleaned.xlsx"
                )

                output_path = DATA_DIR / output_name

                # ------------------------------------------------
                # EXPORT
                # ------------------------------------------------

                _export_started = time.perf_counter()
                status.info("Writing cleaned Excel file...")

                export_data_path = export_dataframe(
                    df=processed_df,
                    output_path=output_path,
                    diagnostics=diagnostics,
                )

                print(
                    f"[APP PERF] export finished in "
                    f"{time.perf_counter() - _export_started:.2f}s",
                    flush=True,
                )

                # ------------------------------------------------
                # IMPORTANT:
                # The processor may temporarily keep the openpyxl
                # workbook inside DataFrame.attrs so export can
                # preserve the original workbook formatting.
                #
                # pandas .head() / .copy() deep-copies attrs.
                # openpyxl workbook objects cannot be deep-copied
                # safely and can raise:
                #
                # DimensionHolder.__init__() missing 'worksheet'
                #
                # Export is already complete at this point, so the
                # workbook metadata is no longer needed by the UI.
                # ------------------------------------------------
                processed_df.attrs.clear()

                progress.progress(90)

                status.info("Saving processing history...")

                # ------------------------------------------------
                # SAVE HISTORY DIAGNOSTICS
                # ------------------------------------------------

                timestamp = datetime.now().strftime(
                    "%Y%m%d_%H%M%S"
                )

                history_file = (
                    HISTORY_DIR
                    / f"{original_name.stem}_{timestamp}.txt"
                )

                filled = diagnostics.get(
                    "filled",
                    {},
                )

                history_text = (
                    "Fusion Data Cleaner Processing History\n"
                    "========================================\n\n"
                    f"Original File: {file.name}\n"
                    f"Processed At: "
                    f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n"
                    f"Rows: {len(processed_df)}\n"
                    f"Columns: {len(processed_df.columns)}\n\n"
                    "Filled Cells:\n"
                    f"Fusion Itemname: "
                    f"{filled.get('Fusion Itemname', 0)}\n"
                    f"Fusion Size: "
                    f"{filled.get('Fusion Size', 0)}\n"
                    f"Fusion Color: "
                    f"{filled.get('Fusion Color', 0)}\n"
                    f"Fusion Part: "
                    f"{filled.get('Fusion Part', 0)}\n"
                    f"Fusion Brand: "
                    f"{filled.get('Fusion Brand', 0)}\n"
                    f"Fusion Others: "
                    f"{filled.get('Fusion Others', 0)}\n\n"
                    "Disabled Field:\n"
                    "Fusion Specification\n"
                )

                history_file.write_text(
                    history_text,
                    encoding="utf-8",
                )

                progress.progress(100)

                status.success(
                    "Excel processing completed successfully."
                )

                # Save result in session
                st.session_state.processed_df = processed_df
                st.session_state.diagnostics = diagnostics
                st.session_state.output_path = export_data_path

                st.rerun()

            except Exception as exc:

                st.session_state.processing_error = str(exc)

                st.error(
                    f"Processing failed: {exc}"
                )

        # ----------------------------------------------------
        # ERROR
        # ----------------------------------------------------

        if st.session_state.processing_error:

            st.error(
                "The Excel file could not be processed."
            )

            with st.expander("Technical details"):

                st.code(
                    st.session_state.processing_error
                )

        # ----------------------------------------------------
        # PROCESSING RESULT
        # ----------------------------------------------------

        if st.session_state.processed_df is not None:

            processed_df = st.session_state.processed_df
            diagnostics = st.session_state.diagnostics

            st.markdown("---")

            st.markdown("### ✅ Processing Complete")

            # ------------------------------------------------
            # DOWNLOAD
            # ------------------------------------------------

            st.markdown("### Export")

            output_path = st.session_state.output_path

            if output_path and Path(output_path).exists():

                with open(
                    output_path,
                    "rb",
                ) as output_file:

                    st.download_button(
                        label="⬇ Download Cleaned Excel",
                        data=output_file.read(),
                        file_name=Path(
                            output_path
                        ).name,
                        mime=(
                            "application/vnd.openxmlformats-"
                            "officedocument.spreadsheetml.sheet"
                        ),
                        type="primary",
                        use_container_width=True,
                    )



# ============================================================
# HISTORY PAGE
# ============================================================

elif st.session_state.active_page == "History":

    st.markdown(
        '<div class="page-kicker">FILE HISTORY</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="page-title">Processing History</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Processed files and their records are retained for 15 days and
            automatically removed after expiry.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # --------------------------------------------------------
    # DELETE CONFIRMATION
    # --------------------------------------------------------

    delete_file = st.session_state.delete_history_file

    if delete_file is not None:

        history_path = Path(delete_file)

        # Original Excel filename is everything before timestamp.
        # Example:
        #
        # PR Items (1)_20260811_143339.txt
        #
        # becomes:
        #
        # PR Items (1)_cleaned.xlsx
        #
        history_stem = history_path.stem

        match = re.match(
            r"^(.*)_\d{8}_\d{6}$",
            history_stem,
        )

        if match:
            original_stem = match.group(1)
            cleaned_path = DATA_DIR / f"{original_stem}_cleaned.xlsx"
        else:
            cleaned_path = None

        st.warning(
            "Are you sure you want to delete cleaned file?"
        )

        confirm_col, cancel_col = st.columns([1, 1])

        with confirm_col:

            if st.button(
                "Yes",
                type="primary",
                use_container_width=True,
                key="confirm_delete_history",
            ):

                # Delete cleaned Excel file
                if cleaned_path and cleaned_path.exists():

                    try:
                        cleaned_path.unlink()
                    except Exception as exc:

                        st.error(
                            f"Could not delete cleaned file: {exc}"
                        )

                # Delete history record
                if history_path.exists():

                    try:
                        history_path.unlink()
                    except Exception as exc:

                        st.error(
                            f"Could not delete history record: {exc}"
                        )

                st.session_state.delete_history_file = None

                st.success(
                    "Cleaned file deleted successfully."
                )

                st.rerun()

        with cancel_col:

            if st.button(
                "No",
                use_container_width=True,
                key="cancel_delete_history",
            ):

                st.session_state.delete_history_file = None

                st.rerun()

    # --------------------------------------------------------
    # HISTORY FILES
    # --------------------------------------------------------

    history_items = sorted(
        [
            item
            for item in HISTORY_DIR.iterdir()
            if item.is_file() and item.suffix.lower() == ".txt"
        ],
        key=lambda item: item.stat().st_mtime,
        reverse=True,
    )

    if not history_items:

        st.markdown(
            """
            <div class="empty-state">
                <div class="empty-icon">◷</div>
                <div class="empty-title">
                    No processing history yet
                </div>
                <div class="empty-description">
                    Once you process an Excel file, its history will appear here.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    else:

        for item in history_items:

            # ------------------------------------------------
            # Determine cleaned Excel file
            # ------------------------------------------------

            match = re.match(
                r"^(.*)_\d{8}_\d{6}$",
                item.stem,
            )

            cleaned_path = None

            if match:

                original_stem = match.group(1)

                cleaned_path = (
                    DATA_DIR
                    / f"{original_stem}_cleaned.xlsx"
                )
            # History card + action buttons

            history_col, download_col, delete_col = st.columns([0.88, 0.06, 0.06])

            # ------------------------------------------------
            # HISTORY CARD
            # ------------------------------------------------

            with history_col:

                st.components.v1.html(
                    f"""
                    <style>
                        .history-card {{
                            padding: 12px 8px;
                            border-radius: 10px;
                            background: rgba(255,255,255,0.01);
                        }}
                        .history-file {{
                            color: #eef2f7;
                            font-weight: 650;
                            font-size: 13px;
                        }}
                        .history-meta {{
                            color: #9aa6b4;
                            font-size: 12px;
                            margin-top: 4px;
                        }}
                    </style>

                    <div class="history-card">

                        <div class="history-file">
                            📄 {item.name}
                        </div>

                        <div class="history-meta">
                            Stored in local history
                        </div>

                    </div>
                    """,
                    height=84,
                    scrolling=False,
                )

            # ------------------------------------------------
            # DOWNLOAD BUTTON
            # ------------------------------------------------

            with download_col:

                if cleaned_path and cleaned_path.exists():

                    with open(
                        cleaned_path,
                        "rb",
                    ) as cleaned_file:

                        st.download_button(
                            label="↓",
                            data=cleaned_file.read(),
                            file_name=cleaned_path.name,
                            mime=(
                                "application/vnd.openxmlformats-"
                                "officedocument.spreadsheetml.sheet"
                            ),
                            key=f"download_{item.name}",
                            help="Download cleaned Excel",
                            use_container_width=True,
                        )

                else:

                    st.button(
                        "↓",
                        disabled=True,
                        key=f"download_disabled_{item.name}",
                        help="Cleaned file is not available",
                        use_container_width=True,
                    )

            # ------------------------------------------------
            # DELETE BUTTON
            # ------------------------------------------------

            with delete_col:

                if st.button(
                    "🗑",
                    key=f"delete_{item.name}",
                    help="Delete cleaned file",
                    use_container_width=True,
                ):

                    st.session_state.delete_history_file = str(item)

                    st.rerun()
    # --------------------------------------------------------
    # FOOTER
    # --------------------------------------------------------

# ============================================================
# RULES PAGE
# ============================================================

elif st.session_state.active_page == "Rules":

    st.markdown('<div class="page-kicker">CONFIGURATION</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-title">Fusion Rules Studio</div>', unsafe_allow_html=True)

    st.markdown(
        """
        <div class="saas-hero">
            <div class="saas-hero-title">Build company-specific cleaning rules without editing code.</div>
            <div class="saas-hero-copy">
                Open any Fusion field below to add a rule. Rules are stored locally and applied
                automatically after the built-in cleaning engine whenever a file is processed.
                You can also create your own target column for customer-specific workflows.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    builtin_rules = [
        ("Fusion Itemname", "ISEG2NAME / ITEMNAME", "Built-in item-family extraction"),
        ("Fusion Size", "ITEMNAME", "Built-in size extraction"),
        ("Fusion Color", "ITEMNAME", "Built-in color extraction"),
        ("Fusion Part", "ITEMNAME", "Built-in part/code extraction"),
        ("Fusion Brand", "ITEMNAME", "Built-in brand extraction"),
        ("Fusion Others", "ITEMNAME", "Built-in remaining-description extraction"),
    ]

    def render_rule_form(target_column: str, form_key: str):
        st.markdown(
            f'<span class="rule-chip">TARGET</span> <strong>{target_column}</strong>',
            unsafe_allow_html=True,
        )
        with st.form(form_key, clear_on_submit=True):
            c1, c2 = st.columns(2)
            with c1:
                rule_name = st.text_input(
                    "Rule name",
                    placeholder="e.g. Customer color-code override",
                )
                source_column = st.text_input(
                    "Source column",
                    value="ITEMNAME",
                    help="Any column present in the uploaded file, e.g. ITEMNAME, ISEG2NAME, MAJOR.",
                )
                condition = st.selectbox(
                    "When source",
                    ["Contains", "Equals", "Starts with", "Ends with", "Regex", "Always"],
                )
                match_value = st.text_input(
                    "Match value / regex",
                    placeholder="e.g. COL\\.\\s*([A-Z]+-?\\d+)",
                    disabled=(condition == "Always"),
                )

            with c2:
                action = st.selectbox(
                    "Action",
                    ["Set value", "Copy source"],
                )
                output_value = st.text_input(
                    "Output value / template",
                    placeholder="e.g. PMC-250 or {g1}",
                    disabled=(action == "Copy source"),
                    help="Regex rules can use {match}, {g1} ... {g9}. {source} inserts the full source value.",
                )
                priority = st.number_input(
                    "Priority",
                    min_value=1,
                    max_value=9999,
                    value=100,
                    step=1,
                )
                overwrite = st.checkbox(
                    "Overwrite existing target value",
                    value=False,
                )

            submitted = st.form_submit_button(
                "＋ Save custom rule",
                type="primary",
                use_container_width=True,
            )

            if submitted:
                if not rule_name.strip():
                    st.error("Please enter a rule name.")
                elif not source_column.strip():
                    st.error("Please enter a source column.")
                elif condition != "Always" and not match_value.strip():
                    st.error("Please enter a match value or regex.")
                elif action == "Set value" and not output_value.strip():
                    st.error("Please enter an output value.")
                else:
                    add_custom_rule({
                        "name": rule_name.strip(),
                        "target_column": target_column.strip(),
                        "source_column": source_column.strip(),
                        "condition": condition,
                        "match_value": match_value.strip(),
                        "action": action,
                        "output_value": output_value.strip(),
                        "priority": int(priority),
                        "overwrite": bool(overwrite),
                        "enabled": True,
                    })
                    st.success("Rule saved. It will apply to future processing runs.")
                    st.rerun()

    for name, source, method in builtin_rules:
        with st.expander(f"{name}   ·   click to configure", expanded=False):
            st.caption(f"Built-in source: {source}  •  {method}")
            render_rule_form(name, f"form_{name.replace(' ', '_')}")

    with st.expander("＋ Custom target column   ·   create your own column", expanded=False):
        custom_target = st.text_input(
            "Custom target column name",
            placeholder="e.g. Customer Category, ERP Code, Clean Description",
            key="custom_target_column_name",
        )
        if custom_target.strip():
            render_rule_form(custom_target.strip(), "form_custom_target")
        else:
            st.caption("Enter a target column name to configure its rule builder.")

    st.markdown("### Saved Custom Rules")
    saved_rules = load_custom_rules()

    if not saved_rules:
        st.markdown(
            """
            <div class="empty-state" style="padding:34px 20px;">
                <div class="empty-title">No custom rules yet</div>
                <div class="empty-description">
                    Open a Fusion field above and save your first company-specific rule.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        for rule in sorted(saved_rules, key=lambda r: int(r.get("priority", 100))):
            left, middle, right = st.columns([0.72, 0.18, 0.10])
            with left:
                st.markdown(
                    f"**{rule.get('name', 'Custom rule')}**  \n"
                    f"`{rule.get('source_column')}` → `{rule.get('target_column')}`  ·  "
                    f"{rule.get('condition')} `{rule.get('match_value', '')}`  ·  "
                    f"Priority {rule.get('priority', 100)}"
                )
            with middle:
                enabled = st.toggle(
                    "Enabled",
                    value=bool(rule.get("enabled", True)),
                    key=f"toggle_{rule.get('id')}",
                )
                if enabled != bool(rule.get("enabled", True)):
                    toggle_custom_rule(rule.get("id"), enabled)
                    st.rerun()
            with right:
                if st.button("Delete", key=f"delete_rule_{rule.get('id')}", use_container_width=True):
                    delete_custom_rule(rule.get("id"))
                    st.rerun()
            st.divider()


# ============================================================
# SYSTEM PAGE
# ============================================================

elif st.session_state.active_page == "System":

    st.markdown('<div class="page-kicker">SYSTEM</div>', unsafe_allow_html=True)

    st.markdown(
        '<div class="page-title">System Information</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="page-description">
            Fusion Data Cleaner workspace configuration.
        </div>
        """,
        unsafe_allow_html=True,
    )

    info = [
        ("Application", "Fusion Data Cleaner"),
        ("Version", "0.1.0"),
        ("Platform", "Windows"),
        ("History retention", "15 days"),
        ("Original files", "Never overwritten"),
        ("Active Fusion fields", "6"),
    ]

    for label, value in info:
        st.markdown(
            f"""
            <div class="rule-card">
                <span style="color:#788494;font-size:12px;">{label}</span>
                <span style="float:right;color:#e5eaf1;font-size:12px;font-weight:650;">
                    {value}
                </span>
            </div>
            """,
            unsafe_allow_html=True,
        )


# ============================================================
# FOOTER
# ============================================================

st.markdown(
    """
    <div class="main-footer">
        © 2026 <strong>Artistic Milliners</strong> · All rights reserved.
    </div>
    """,
    unsafe_allow_html=True,
)
