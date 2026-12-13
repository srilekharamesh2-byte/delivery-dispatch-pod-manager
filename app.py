"""
Delivery Dispatch & Proof-of-Delivery Manager
Streamlit Frontend Application — Modern Logistics SaaS UI

Modules:
1. Dashboard
2. Customer Management
3. Zone Management
4. Order Management
5. Rider Management
6. Rider Assignment (Fair Workload-Based)
7. Delivery Tracking & Proof-of-Delivery
8. Reports & Excel Export
"""

from __future__ import annotations

from datetime import datetime, time, timedelta
from typing import Optional

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
import os

import database as db

# ---------------------------------------------------------------------------
# PAGE CONFIG & LOGISTICS SAAS DESIGN SYSTEM
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Delivery Dispatch & Proof-of-Delivery Manager",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    }

    /* Main Light-Blue & Crisp White Canvas */
    .stApp {
        background: linear-gradient(180deg, #EFF6FF 0%, #F4F7FB 220px, #F8FAFC 100%);
        color: #0F172A;
    }

    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2.5rem;
        max-width: 1380px;
    }

    /* Dark Navy-Blue Sidebar */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #071324 0%, #0B1D36 52%, #102A4C 100%);
        border-right: 1px solid rgba(148, 163, 184, 0.16);
        color: #F8FAFC;
    }

    section[data-testid="stSidebar"] > div:first-child {
        padding-top: 1.15rem;
    }

    section[data-testid="stSidebar"] * {
        color: #E2E8F0;
    }

    .sidebar-brand {
        background: linear-gradient(135deg, rgba(37, 99, 235, 0.25) 0%, rgba(14, 165, 233, 0.12) 100%);
        border: 1px solid rgba(96, 165, 250, 0.28);
        border-radius: 14px;
        padding: 0.95rem 1rem;
        margin-bottom: 0.95rem;
    }

    .sidebar-brand-eyebrow {
        display: inline-block;
        font-size: 0.68rem;
        font-weight: 700;
        letter-spacing: 0.09em;
        text-transform: uppercase;
        color: #7DD3FC !important;
        background: rgba(56, 189, 248, 0.14);
        padding: 2px 8px;
        border-radius: 999px;
        margin-bottom: 0.4rem;
    }

    .sidebar-brand-title {
        font-size: 1.15rem;
        font-weight: 800;
        color: #FFFFFF !important;
        line-height: 1.25;
        margin: 0;
    }

    .sidebar-brand-sub {
        font-size: 0.76rem;
        color: #93C5FD !important;
        margin-top: 0.25rem;
    }

    .sidebar-section-label {
        font-size: 0.69rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #94A3B8 !important;
        margin: 0.4rem 0 0.45rem 0.25rem;
    }

    /* Sidebar Navigation Pills */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        gap: 4px;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label {
        background-color: transparent;
        border: 1px solid transparent;
        border-radius: 10px;
        padding: 9px 12px;
        margin-bottom: 2px;
        transition: all 0.18s ease;
        cursor: pointer;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label > div:first-child {
        display: none;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background-color: rgba(59, 130, 246, 0.16);
        border-color: rgba(96, 165, 250, 0.24);
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label[data-checked="true"],
    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) {
        background: linear-gradient(90deg, rgba(37, 99, 235, 0.42) 0%, rgba(56, 189, 248, 0.20) 100%);
        border: 1px solid rgba(96, 165, 250, 0.50);
        box-shadow: inset 3px 0 0 #38BDF8, 0 4px 12px rgba(2, 6, 23, 0.28);
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label p {
        font-size: 0.9rem !important;
        font-weight: 600 !important;
        color: #E2E8F0 !important;
    }

    section[data-testid="stSidebar"] div[role="radiogroup"] label:has(input:checked) p {
        color: #FFFFFF !important;
    }

    .sidebar-snapshot-card {
        background: rgba(15, 23, 42, 0.55);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 12px;
        padding: 0.85rem 0.95rem;
        margin-top: 0.5rem;
    }

    .snapshot-row {
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 0.26rem 0;
        font-size: 0.82rem;
        border-bottom: 1px dashed rgba(148, 163, 184, 0.16);
    }

    .snapshot-row:last-child {
        border-bottom: none;
    }

    .snapshot-key {
        color: #94A3B8 !important;
    }

    .snapshot-val {
        color: #FFFFFF !important;
        font-weight: 700;
        font-variant-numeric: tabular-nums;
    }

    section[data-testid="stSidebar"] .stButton button {
        background: linear-gradient(135deg, #EFF6FF 0%, #FFFFFF 100%) !important;
        color: #000000 !important;
        font-weight: 700 !important;
        border: none !important;
        border-radius: 10px !important;
        box-shadow: 0 2px 8px rgba(2, 6, 23, 0.25);
    }

    section[data-testid="stSidebar"] .stButton button:hover {
        background: #DBEAFE !important;
    }

    section[data-testid="stSidebar"] details {
        background: rgba(15, 23, 42, 0.45);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 12px;
        padding: 0.2rem 0.4rem;
    }

    /* SaaS Page Header Card */
    .hero-banner {
        background: linear-gradient(135deg, #FFFFFF 0%, #EFF6FF 65%, #DBEAFE 100%);
        border: 1px solid #BFDBFE;
        border-left: 5px solid #2563EB;
        padding: 1.25rem 1.55rem;
        border-radius: 16px;
        margin-bottom: 1.25rem;
        box-shadow: 0 6px 20px -4px rgba(30, 58, 138, 0.10), 0 2px 6px rgba(15, 23, 42, 0.04);
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 1rem;
        flex-wrap: wrap;
    }

    .hero-eyebrow {
        font-size: 0.72rem;
        font-weight: 700;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #2563EB;
        margin-bottom: 0.25rem;
    }

    .hero-banner h1 {
        margin: 0;
        font-size: 1.58rem;
        font-weight: 800;
        color: #0B1D36;
        letter-spacing: -0.02em;
    }

    .hero-banner p {
        margin: 0.3rem 0 0 0;
        font-size: 0.92rem;
        color: #475569;
    }

    .hero-pill {
        background: #0B1D36;
        color: #FFFFFF;
        font-size: 0.78rem;
        font-weight: 600;
        padding: 0.45rem 0.9rem;
        border-radius: 999px;
        white-space: nowrap;
        box-shadow: 0 4px 10px rgba(11, 29, 54, 0.16);
    }

    /* Modern Rounded KPI Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 15px;
        padding: 1rem 1.1rem;
        box-shadow: 0 4px 14px -2px rgba(15, 23, 42, 0.05), 0 1px 3px rgba(15, 23, 42, 0.03);
        margin-bottom: 0.75rem;
        position: relative;
        overflow: hidden;
        transition: transform 0.16s ease, box-shadow 0.16s ease;
    }

    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 10px 22px -4px rgba(37, 99, 235, 0.12);
    }

    .kpi-top-bar {
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        height: 4px;
    }

    .kpi-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-top: 0.15rem;
    }

    .kpi-label {
        font-size: 0.74rem;
        font-weight: 700;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }

    .kpi-icon {
        width: 30px;
        height: 30px;
        border-radius: 9px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 0.95rem;
    }

    .kpi-value {
        font-size: 1.85rem;
        font-weight: 800;
        color: #0F172A;
        margin: 0.35rem 0 0.2rem 0;
        line-height: 1.1;
        font-variant-numeric: tabular-nums;
    }

    .kpi-sub {
        font-size: 0.78rem;
        font-weight: 500;
        color: #64748B;
    }

    /* Section Header Bar */
    .section-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin: 0.35rem 0 0.75rem 0;
        padding-bottom: 0.4rem;
        border-bottom: 1px solid #E2E8F0;
    }

    .section-header-title {
        font-size: 1.05rem;
        font-weight: 700;
        color: #0F172A;
        margin: 0;
    }

    .section-header-badge {
        font-size: 0.75rem;
        font-weight: 600;
        color: #1D4ED8;
        background: #EFF6FF;
        border: 1px solid #BFDBFE;
        padding: 2px 10px;
        border-radius: 999px;
    }

    /* White SaaS Cards & Snapshot Panels */
    .section-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 1.15rem 1.3rem;
        margin-bottom: 1rem;
        box-shadow: 0 4px 14px -2px rgba(15, 23, 42, 0.04);
    }

    .snapshot-grid-row {
        display: flex;
        justify-content: space-between;
        align-items: flex-start;
        gap: 0.75rem;
        padding: 0.45rem 0;
        border-bottom: 1px solid #F1F5F9;
        font-size: 0.88rem;
    }

    .snapshot-grid-row:last-child {
        border-bottom: none;
    }

    .snapshot-grid-label {
        color: #64748B;
        font-weight: 600;
        min-width: 130px;
    }

    .snapshot-grid-val {
        color: #0F172A;
        font-weight: 500;
        text-align: right;
    }

    /* Status Pill Badges */
    .status-badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        font-weight: 700;
        letter-spacing: 0.02em;
    }

    /* Tracking Pipeline */
    .pipeline-wrap {
        display: flex;
        gap: 0.75rem;
        flex-wrap: wrap;
        margin: 0.65rem 0 1.15rem 0;
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 0.9rem;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
    }

    .pipeline-step {
        flex: 1;
        min-width: 125px;
        text-align: center;
        padding: 0.68rem 0.6rem;
        border-radius: 10px;
        font-size: 0.85rem;
        font-weight: 700;
        border: 1px solid #E2E8F0;
        background: #F8FAFC;
        color: #64748B;
    }

    .pipeline-done {
        background: #EFF6FF;
        border-color: #3B82F6;
        color: #1D4ED8;
    }

    .pipeline-delivered {
        background: #ECFDF5;
        border-color: #10B981;
        color: #047857;
    }

    .pipeline-failed {
        background: #FEF2F2;
        border-color: #EF4444;
        color: #B91C1C;
    }

    /* Forms, Inputs, Tabs, Buttons & Dataframes */
    div[data-testid="stForm"],
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0 !important;
        border-radius: 14px !important;
        box-shadow: 0 4px 14px -2px rgba(15, 23, 42, 0.04);
    }

    div[data-testid="stForm"] {
        padding: 1.2rem 1.25rem !important;
    }

    /* Pill Tabs */
    .stTabs [data-baseweb="tab-list"] {
        background-color: #EFF6FF;
        border: 1px solid #DBEAFE;
        border-radius: 12px;
        padding: 4px;
        gap: 4px;
        margin-bottom: 0.85rem;
    }

    .stTabs [data-baseweb="tab"] {
        border-radius: 9px;
        padding: 8px 16px;
        font-weight: 600;
        font-size: 0.88rem;
        color: #475569;
        background-color: transparent;
        border: none !important;
    }

    .stTabs [aria-selected="true"] {
        background-color: #FFFFFF !important;
        color: #1D4ED8 !important;
        box-shadow: 0 2px 6px rgba(30, 58, 138, 0.10);
    }

    .stTabs [data-baseweb="tab-highlight"] {
        display: none;
    }

    /* Buttons */
    .stButton > button,
    .stDownloadButton > button,
    div[data-testid="stFormSubmitButton"] > button {
        border-radius: 10px !important;
        font-weight: 600 !important;
        padding: 0.5rem 1.05rem !important;
        transition: all 0.16s ease !important;
    }

    .stButton > button[kind="primary"],
    .stDownloadButton > button[kind="primary"],
    div[data-testid="stFormSubmitButton"] > button[kind="primary"] {
        background: linear-gradient(135deg, #2563EB 0%, #1D4ED8 100%) !important;
        border: none !important;
        color: #FFFFFF !important;
        box-shadow: 0 4px 12px rgba(37, 99, 235, 0.24) !important;
    }

    .stButton > button[kind="primary"]:hover,
    .stDownloadButton > button[kind="primary"]:hover,
    div[data-testid="stFormSubmitButton"] > button[kind="primary"]:hover {
        box-shadow: 0 6px 16px rgba(37, 99, 235, 0.34) !important;
        transform: translateY(-1px);
    }

    .stButton > button[kind="secondary"],
    .stDownloadButton > button[kind="secondary"],
    div[data-testid="stFormSubmitButton"] > button[kind="secondary"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        color: #1E293B !important;
    }

    .stButton > button[kind="secondary"]:hover,
    .stDownloadButton > button[kind="secondary"]:hover,
    div[data-testid="stFormSubmitButton"] > button[kind="secondary"]:hover {
        background-color: #EFF6FF !important;
        border-color: #93C5FD !important;
        color: #1D4ED8 !important;
    }

    /* Inputs */
    .stTextInput input,
    .stTextArea textarea,
    .stDateInput input,
    .stTimeInput input,
    div[data-baseweb="select"] > div {
        border-radius: 10px !important;
        border-color: #CBD5E1 !important;
        background-color: #FFFFFF !important;
    }

    /* Tables */
    div[data-testid="stDataFrame"] {
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        overflow: hidden;
        background: #FFFFFF;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03);
    }

    /* Alert banners */
    div[data-testid="stAlert"] {
        border-radius: 12px;
    }

    /* Responsive adjustments */
    @media (max-width: 768px) {
        .hero-banner {
            padding: 1rem 1.1rem;
        }
        .hero-banner h1 {
            font-size: 1.28rem;
        }
        .kpi-value {
            font-size: 1.5rem;
        }
    }
    section[data-testid="stSidebar"] .stButton button {
    color: #000000 !important;
    background: #FFFFFF !important;
    font-weight: 700 !important;
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# Initialize database & sample demonstration data
db.init_db(seed=True)
admin_user = st.secrets.get("ADMIN_USERNAME", "")
admin_pass = st.secrets.get("ADMIN_PASSWORD", "")

if admin_user and admin_pass:
    try:
        db.create_user_account(admin_user, admin_pass, "admin")
    except Exception:
        pass
if "user" not in st.session_state:
    st.session_state.user = None

if st.session_state.user is None:
    st.title("Delivery Dispatch & Proof-of-Delivery Manager")
    st.subheader("Login")

    role = st.selectbox("Login as", ["Admin", "Rider"])
    username = st.text_input("Username")
    password = st.text_input("Password", type="password")

    if st.button("Login"):
        if not username.strip() or not password:
            st.error("Please enter both username and password.")
        else:
            account = db.authenticate_user(username.strip(), password)

            if account and account["role"] == role.lower():
                st.session_state.user = account
                st.rerun()
            else:
                st.error("Invalid username or password.")

    st.stop()


# ---------------------------------------------------------------------------
# UI HELPERS & DESIGN COMPONENTS
# ---------------------------------------------------------------------------

STATUS_BADGE_MAP = {
    "Delivered": ("#ECFDF5", "#047857", "#A7F3D0"),
    "Available": ("#ECFDF5", "#047857", "#A7F3D0"),
    "In Transit": ("#EFF6FF", "#1D4ED8", "#BFDBFE"),
    "Pickup": ("#F0F9FF", "#0369A1", "#BAE6FD"),
    "Assigned": ("#EEF2FF", "#4338CA", "#C7D2FE"),
    "Pending": ("#FFFBEB", "#B45309", "#FDE68A"),
    "Failed": ("#FEF2F2", "#B91C1C", "#FECACA"),
    "Unavailable": ("#FEF2F2", "#B91C1C", "#FECACA"),
    "Delivered Late": ("#FFFBEB", "#B45309", "#FDE68A"),
    "Overdue (In Progress / Pending)": ("#FEF2F2", "#B91C1C", "#FECACA"),
}


def set_flash(message: str, level: str = "success") -> None:
    st.session_state["flash_message"] = (level, message)


def show_flash() -> None:
    flash = st.session_state.pop("flash_message", None)
    if not flash:
        return
    level, message = flash
    if level == "success":
        st.success(message)
    elif level == "warning":
        st.warning(message)
    elif level == "error":
        st.error(message)
    else:
        st.info(message)


def render_header(title: str, subtitle: str, eyebrow: str = "LOGISTICS OPERATIONS", badge: str = "") -> None:
    badge_html = f'<div class="hero-pill">{badge}</div>' if badge else ""
    st.markdown(
        f"""
        <div class="hero-banner">
            <div>
                <div class="hero-eyebrow">{eyebrow}</div>
                <h1>{title}</h1>
                <p>{subtitle}</p>
            </div>
            {badge_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_kpi_card(
    label: str,
    value: str | int | float,
    subtext: str,
    color: str = "#2563EB",
    icon: str = "📦",
    icon_bg: str = "#EFF6FF",
) -> None:
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-top-bar" style="background: {color};"></div>
            <div class="kpi-header">
                <div class="kpi-label">{label}</div>
                <div class="kpi-icon" style="background: {icon_bg}; color: {color};">{icon}</div>
            </div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-sub">{subtext}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_section_header(title: str, badge_text: str = "") -> None:
    badge_html = f'<span class="section-header-badge">{badge_text}</span>' if badge_text else ""
    st.markdown(
        f"""
        <div class="section-header">
            <div class="section-header-title">{title}</div>
            {badge_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def status_badge_html(status: str) -> str:
    bg, fg, border = STATUS_BADGE_MAP.get(str(status), ("#F1F5F9", "#334155", "#CBD5E1"))
    return (
        f'<span class="status-badge" '
        f'style="background:{bg}; color:{fg}; border:1px solid {border};">{status}</span>'
    )


def _status_cell_style(val: object) -> str:
    text = str(val)
    if text in STATUS_BADGE_MAP:
        bg, fg, _ = STATUS_BADGE_MAP[text]
        return f"background-color: {bg}; color: {fg}; font-weight: 700;"
    return ""


def style_dataframe(df: pd.DataFrame, status_columns: tuple[str, ...]):
    styler = df.style
    apply_fn = styler.map if hasattr(styler, "map") else styler.applymap
    present_cols = [c for c in status_columns if c in df.columns]
    if present_cols:
        styler = apply_fn(_status_cell_style, subset=present_cols)
    return styler


def configure_axes(ax, title: str, xlabel: str = "", ylabel: str = "") -> None:
    ax.set_facecolor("#FFFFFF")
    ax.set_title(title, fontsize=11, fontweight="bold", color="#0B1D36", pad=12, loc="left")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=8.8, color="#475569", labelpad=6)
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=8.8, color="#475569", labelpad=6)
    ax.tick_params(colors="#475569", labelsize=8.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#E2E8F0")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.grid(axis="y", linestyle="--", alpha=0.6, color="#E2E8F0")
    ax.set_axisbelow(True)


def parse_dt_parts(dt_str: Optional[str]) -> tuple[datetime.date, time]:
    if dt_str:
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
            try:
                parsed = datetime.strptime(str(dt_str), fmt)
                return parsed.date(), parsed.time()
            except ValueError:
                continue
    now = datetime.now()
    return now.date(), now.time().replace(second=0, microsecond=0)


# ---------------------------------------------------------------------------
# SIDEBAR NAVIGATION (DARK NAVY-BLUE)
# ---------------------------------------------------------------------------

    NAV_ITEMS = {
    "📊  Dashboard": "Dashboard",
    "👥  Customer Management": "Customer Management",
    "🗺️  Zone Management": "Zone Management",
    "📦  Order Management": "Order Management",
    "🚴  Rider Management": "Rider Management",
    "⚡  Rider Assignment": "Rider Assignment",
    "📍  Delivery Tracking": "Delivery Tracking",
    "📈  Reports & Export": "Reports & Export",
}

if isinstance(st.session_state.user, dict) and st.session_state.user.get("role") == "rider":
    st.title("Rider Dashboard")
    st.write(f"Welcome, {st.session_state.user['username']}")
    st.info("Rider login is active.")

    if st.button("Logout"):
        st.session_state.user = None
        st.rerun()

    st.stop()

NAV_ITEMS = {
    "📊 Dashboard": "Dashboard",
    "👥 Customer Management": "Customer Management",
    "🗺️ Zone Management": "Zone Management",
    "📦 Order Management": "Order Management",
    "🚴 Rider Management": "Rider Management",
    "⚡ Rider Assignment": "Rider Assignment",
    "📍 Delivery Tracking": "Delivery Tracking",
    "📈 Reports & Export": "Reports & Export",
}
with st.sidebar:
    st.markdown("### 👤 Admin")
    st.caption("Srilekha")
    st.divider()
     
    st.markdown(    
        """
        <div class="sidebar-brand">
            <div class="sidebar-brand-eyebrow">Logistics Control Tower</div>
            <div class="sidebar-brand-title">🚚 Dispatch & POD</div>
            <div class="sidebar-brand-sub">Delivery Dispatch & Proof-of-Delivery Manager</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="sidebar-section-label">Workspace Navigation</div>', unsafe_allow_html=True)

    selected_nav = st.radio(
        "Navigation",
        options=list(NAV_ITEMS.keys()),
        label_visibility="collapsed",
    )
    page = NAV_ITEMS[selected_nav]
    sidebar_metrics = db.get_dashboard_metrics()
    st.markdown('<div class="sidebar-section-label" style="margin-top:0.85rem;">Live Operations Pulse</div>', unsafe_allow_html=True)
    st.markdown(
        f"""
        <div class="sidebar-snapshot-card">
            <div class="snapshot-row">
                <span class="snapshot-key">Total Orders</span>
                <span class="snapshot-val">{sidebar_metrics['total_orders']}</span>
            </div>
            <div class="snapshot-row">
                <span class="snapshot-key">Pending Dispatch</span>
                <span class="snapshot-val">{sidebar_metrics['pending_orders']}</span>
            </div>
            <div class="snapshot-row">
                <span class="snapshot-key">Active In-Progress</span>
                <span class="snapshot-val">{sidebar_metrics['active_orders']}</span>
            </div>
            <div class="snapshot-row">
                <span class="snapshot-key">Available Riders</span>
                <span class="snapshot-val">{sidebar_metrics['available_riders']} / {sidebar_metrics['total_riders']}</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
         st.divider()
         if st.button("🚪 Logout", use_container_width=True):
             st.session_state.user = None
             st.rerun()
    st.markdown("<div style='height:0.65rem'></div>", unsafe_allow_html=True)
    with st.expander("⚙️ Demo Data Controls"):
        confirm_reset = st.checkbox("Confirm reset to sample data")
        if st.button("Reset Sample Data", use_container_width=True):
            if confirm_reset:
                db.seed_sample_data(force_reset=True)
                set_flash("Sample demonstration data has been restored.", "success")
                st.rerun()
            else:
                st.warning("Tick the confirmation box first.")

show_flash()


# ---------------------------------------------------------------------------
# 1. DASHBOARD
# ---------------------------------------------------------------------------

def render_dashboard() -> None:
    metrics = db.get_dashboard_metrics()
    render_header(
        "Delivery Dispatch & Proof-of-Delivery Dashboard",
        "Real-time operational overview of orders, rider availability, and delivery performance.",
        eyebrow="CONTROL TOWER OVERVIEW",
        badge=f"Success Rate: {metrics['success_rate']}%",
    )

    orders_df = db.get_orders_df()
    riders_df = db.get_riders_df()
    daily_df = db.get_daily_summary_df()
    zone_df = db.get_outcome_summary_by_zone_df()

    # Primary 6 KPIs in crisp SaaS cards
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    with c1:
        render_kpi_card("Total Orders", metrics["total_orders"], "All recorded orders", "#2563EB", "📦", "#EFF6FF")
    with c2:
        render_kpi_card("Delivered Orders", metrics["delivered_orders"], f"{metrics['success_rate']}% completion", "#059669", "✅", "#ECFDF5")
    with c3:
        render_kpi_card("Pending Orders", metrics["pending_orders"], f"{metrics['active_orders']} in progress", "#D97706", "⏳", "#FFFBEB")
    with c4:
        render_kpi_card("Failed Orders", metrics["failed_orders"], "Needs attention", "#DC2626", "⚠️", "#FEF2F2")
    with c5:
        render_kpi_card("Total Riders", metrics["total_riders"], f"Avg load: {metrics['avg_available_workload']}", "#0284C7", "🚴", "#F0F9FF")
    with c6:
        render_kpi_card("Available Riders", metrics["available_riders"], f"{metrics['delayed_orders']} delayed order(s)", "#4F46E5", "🟢", "#EEF2FF")

    st.markdown("")

    # Charts Row 1 inside bordered SaaS containers
    col_left, col_right = st.columns(2)

    with col_left:
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(6.2, 3.7), facecolor="#FFFFFF")
            status_order = ["Pending", "Assigned", "Pickup", "In Transit", "Delivered", "Failed"]
            counts = [int((orders_df["status"] == s).sum()) if not orders_df.empty else 0 for s in status_order]
            colors = ["#F59E0B", "#4F46E5", "#0EA5E9", "#2563EB", "#10B981", "#EF4444"]
            bars = ax.bar(status_order, counts, color=colors, width=0.54, edgecolor="none")
            ax.set_ylim(0, max(counts + [1]) * 1.2)
            configure_axes(ax, "Order Status Distribution", ylabel="Number of Orders")
            ax.tick_params(axis="x", rotation=16)
            for bar in bars:
                h = bar.get_height()
                ax.text(
                    bar.get_x() + bar.get_width() / 2,
                    h + 0.14,
                    f"{int(h)}",
                    ha="center",
                    va="bottom",
                    fontsize=8.5,
                    fontweight="bold",
                    color="#0F172A",
                )
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)

    with col_right:
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(6.2, 3.7), facecolor="#FFFFFF")
            if not daily_df.empty:
                x = np.arange(len(daily_df))
                ax.plot(x, daily_df["total_orders"], marker="o", linewidth=2.5, color="#1D4ED8", label="Total Orders")
                ax.fill_between(x, daily_df["total_orders"], alpha=0.07, color="#2563EB")
                ax.plot(x, daily_df["delivered"], marker="s", linewidth=2.2, color="#10B981", label="Delivered")
                ax.plot(x, daily_df["failed"], marker="^", linewidth=2.0, color="#EF4444", label="Failed")
                ax.set_xticks(x)
                ax.set_xticklabels(daily_df["order_date"], rotation=18, ha="right")
                ax.legend(frameon=False, fontsize=8.5, loc="upper left")
            configure_axes(ax, "Daily Delivery Performance Trend", ylabel="Orders")
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)

    # Charts Row 2 inside bordered SaaS containers
    col_z, col_r = st.columns(2)

    with col_z:
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(6.2, 3.6), facecolor="#FFFFFF")
            if not zone_df.empty:
                y = np.arange(len(zone_df))
                max_val = max(zone_df["total_orders"].max(), 1)
                ax.barh(y, zone_df["total_orders"], color="#2563EB", height=0.52)
                ax.set_xlim(0, max_val * 1.18)
                ax.set_yticks(y)
                ax.set_yticklabels(zone_df["zone_name"])
                ax.invert_yaxis()
                for i, val in enumerate(zone_df["total_orders"]):
                    ax.text(val + 0.12, i, f"{int(val)}", va="center", fontsize=8.5, fontweight="bold", color="#0F172A")
            configure_axes(ax, "Orders by Delivery Zone", xlabel="Total Orders")
            ax.grid(axis="x", linestyle="--", alpha=0.6, color="#E2E8F0")
            ax.grid(axis="y", visible=False)
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)

    with col_r:
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(6.2, 3.6), facecolor="#FFFFFF")
            if not riders_df.empty:
                x = np.arange(len(riders_df))
                width = 0.34
                ax.bar(x - width / 2, riders_df["active_workload"], width=width, color="#2563EB", label="Active Workload")
                ax.bar(x + width / 2, riders_df["delivered_count"], width=width, color="#10B981", label="Delivered")
                ax.set_xticks(x)
                ax.set_xticklabels(riders_df["name"], rotation=16, ha="right")
                ax.legend(frameon=False, fontsize=8.5, loc="upper right")
            configure_axes(ax, "Rider Active Workload vs Completed Deliveries", ylabel="Orders")
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)

    st.markdown("")
    render_section_header("Recent Orders & Live Dispatch Status", f"Showing latest {min(len(orders_df), 10)} orders")
    if orders_df.empty:
        st.info("No orders available yet. Go to Order Management to create your first order.")
    else:
        view_cols = [
            "order_id",
            "customer_name",
            "zone_name",
            "delivery_address",
            "expected_delivery_time",
            "rider_name",
            "status",
            "pod_reference",
        ]
        st.dataframe(
            style_dataframe(orders_df[view_cols].head(10), ("status",)),
            use_container_width=True,
            hide_index=True,
        )


# ---------------------------------------------------------------------------
# 2. CUSTOMER MANAGEMENT
# ---------------------------------------------------------------------------

def render_customer_management() -> None:
    zones_df = db.get_zones_df()
    customers_df = db.get_customers_df()

    assigned_zone_cnt = int((customers_df["zone_id"].astype(str).str.len() > 0).sum()) if not customers_df.empty else 0
    total_cust_orders = int(customers_df["total_orders"].sum()) if not customers_df.empty else 0

    render_header(
        "Customer Management",
        "Add, update, search, and import/export customer records with zone assignments.",
        eyebrow="CUSTOMER DIRECTORY",
        badge=f"{len(customers_df)} Customers",
    )

    s1, s2, s3 = st.columns(3)
    with s1:
        render_kpi_card("Registered Customers", len(customers_df), "Active directory records", "#2563EB", "👥", "#EFF6FF")
    with s2:
        render_kpi_card("Assigned to Zones", assigned_zone_cnt, f"{len(customers_df) - assigned_zone_cnt} unassigned", "#059669", "🗺️", "#ECFDF5")
    with s3:
        render_kpi_card("Total Customer Orders", total_cust_orders, "Linked historical & live orders", "#0284C7", "📦", "#F0F9FF")

    zone_options = {f"{r['zone_id']} - {r['zone_name']}": r["zone_id"] for _, r in zones_df.iterrows()}

    tab_add, tab_manage, tab_excel = st.tabs(["➕ Add Customer", "✏️ Edit / Delete Customer", "📊 Excel Import & Export"])

    with tab_add:
        with st.form("add_customer_form", clear_on_submit=True):
            st.markdown("##### New Customer Details")
            col1, col2 = st.columns(2)
            with col1:
                default_cid = db.generate_customer_id()
                customer_id = st.text_input("Customer ID", value=default_cid, help="Unique identifier such as CUST-009")
                name = st.text_input("Customer Name *", placeholder="e.g., Rahul Mehta")
            with col2:
                phone = st.text_input("Phone Number *", placeholder="e.g., +91-9876543299")
                zone_label = st.selectbox(
                    "Assign Delivery Zone",
                    options=["(None)"] + list(zone_options.keys()),
                )
            address = st.text_area("Delivery Address *", placeholder="House/Flat No, Street, Landmark")

            submitted = st.form_submit_button("Add Customer", type="primary")
            if submitted:
                try:
                    selected_zid = None if zone_label == "(None)" else zone_options[zone_label]
                    new_id = db.add_customer(customer_id, name, phone, address, selected_zid)
                    set_flash(f"Customer '{new_id}' ({name.strip()}) added successfully!")
                    st.rerun()
                except db.ValidationError as exc:
                    st.error(str(exc))
                except Exception as exc:
                    st.error(f"Unexpected error adding customer: {exc}")

    with tab_manage:
        if customers_df.empty:
            st.info("No customers found.")
        else:
            cust_map = {f"{r['customer_id']} - {r['name']}": r for _, r in customers_df.iterrows()}
            chosen_label = st.selectbox("Select Customer to Update or Delete", list(cust_map.keys()))
            rec = cust_map[chosen_label]

            with st.form(f"edit_customer_form_{rec['customer_id']}"):
                st.markdown(f"##### Editing `{rec['customer_id']}`")
                col1, col2 = st.columns(2)
                with col1:
                    st.text_input("Customer ID", value=rec["customer_id"], disabled=True)
                    u_name = st.text_input("Customer Name *", value=rec["name"])
                with col2:
                    u_phone = st.text_input("Phone Number *", value=rec["phone"])
                    zone_labels = ["(None)"] + list(zone_options.keys())
                    current_z_label = (
                        f"{rec['zone_id']} - {rec['zone_name']}"
                        if rec["zone_id"] and f"{rec['zone_id']} - {rec['zone_name']}" in zone_labels
                        else "(None)"
                    )
                    u_zone_label = st.selectbox(
                        "Delivery Zone",
                        options=zone_labels,
                        index=zone_labels.index(current_z_label),
                    )
                u_address = st.text_area("Address *", value=rec["address"])

                b1, b2 = st.columns(2)
                save_btn = b1.form_submit_button("Save Changes", type="primary", use_container_width=True)
                del_btn = b2.form_submit_button("Delete Customer", use_container_width=True)

                if save_btn:
                    try:
                        zid = None if u_zone_label == "(None)" else zone_options[u_zone_label]
                        db.update_customer(rec["customer_id"], u_name, u_phone, u_address, zid)
                        set_flash(f"Customer '{rec['customer_id']}' updated successfully!")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error updating customer: {exc}")

                if del_btn:
                    try:
                        db.delete_customer(rec["customer_id"])
                        set_flash(f"Customer '{rec['customer_id']}' deleted.")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error deleting customer: {exc}")

    with tab_excel:
        col_exp, col_imp = st.columns(2)
        with col_exp:
            with st.container(border=True):
                st.markdown("#### 📤 Export Customers to Excel")
                st.caption("Download the complete customer roster or a blank import-ready Excel template.")
                if not customers_df.empty:
                    excel_bytes = db.export_dataframes_to_excel({"Customers": customers_df})
                    st.download_button(
                        label="Download Customers (.xlsx)",
                        data=excel_bytes,
                        file_name="customers_export.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        type="primary",
                    )
                template_df = pd.DataFrame(
                    [
                        {
                            "customer_id": "CUST-099",
                            "name": "Sample Customer",
                            "phone": "+91-9800000099",
                            "address": "101 Sample Street",
                            "zone_id": zones_df.iloc[0]["zone_id"] if not zones_df.empty else "ZN-001",
                        }
                    ]
                )
                st.download_button(
                    label="Download Import Template (.xlsx)",
                    data=db.export_dataframes_to_excel({"Customer_Template": template_df}),
                    file_name="customer_import_template.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

        with col_imp:
            with st.container(border=True):
                st.markdown("#### 📥 Import Customers from Excel")
                st.caption("Upload an `.xlsx` sheet matching the template columns (`name`, `phone`, `address`, optional `customer_id`, `zone_id`).")
                uploaded = st.file_uploader("Upload `.xlsx` file", type=["xlsx"], key="cust_excel_upload")
                if uploaded is not None and st.button("Import Customers Now", type="primary", use_container_width=True):
                    try:
                        import_df = pd.read_excel(uploaded)
                        inserted, errors = db.import_customers_from_df(import_df)
                        if inserted > 0:
                            st.success(f"Imported {inserted} customer(s) successfully.")
                        if errors:
                            st.warning("Some rows were skipped:\n" + "\n".join(f"- {e}" for e in errors))
                        if inserted > 0 and not errors:
                            set_flash(f"Imported {inserted} customer(s) from Excel.")
                            st.rerun()
                    except Exception as exc:
                        st.error(f"Import failed: {exc}")

    st.markdown("")
    render_section_header("Customer Directory", f"{len(customers_df)} Total")
    search_q = st.text_input("Search customers by ID, name, phone, address, or zone", placeholder="🔍 Type to filter customers...")
    filtered_df = customers_df
    if search_q.strip():
        q = search_q.strip().lower()
        mask = filtered_df.apply(lambda r: q in str(r.values).lower(), axis=1)
        filtered_df = filtered_df[mask]

    if filtered_df.empty:
        st.info("No matching customer records found.")
    else:
        st.dataframe(filtered_df, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# 3. ZONE MANAGEMENT
# ---------------------------------------------------------------------------

def render_zone_management() -> None:
    zones_df = db.get_zones_df()
    customers_df = db.get_customers_df()
    orders_df = db.get_orders_df()

    render_header(
        "Zone Management",
        "Create delivery zones and assign customers or orders to service zones.",
        eyebrow="SERVICE TERRITORIES",
        badge=f"{len(zones_df)} Active Zones",
    )

    covered_customers = int(zones_df["customer_count"].sum()) if not zones_df.empty else 0
    covered_orders = int(zones_df["order_count"].sum()) if not zones_df.empty else 0

    z1, z2, z3 = st.columns(3)
    with z1:
        render_kpi_card("Delivery Zones", len(zones_df), "Configured service territories", "#2563EB", "🗺️", "#EFF6FF")
    with z2:
        render_kpi_card("Zone-Assigned Customers", covered_customers, "Mapped to delivery zones", "#059669", "👥", "#ECFDF5")
    with z3:
        render_kpi_card("Zone Orders", covered_orders, "Routed across zones", "#0284C7", "📦", "#F0F9FF")

    col_form, col_assign = st.columns([1, 1.25])

    with col_form:
        render_section_header("Add Delivery Zone", "New Territory")
        with st.form("add_zone_form", clear_on_submit=True):
            zone_id = st.text_input("Zone ID *", value=db.generate_zone_id(), help="e.g., ZN-006")
            zone_name = st.text_input("Zone Name *", placeholder="e.g., Airport Logistics Hub")
            description = st.text_area("Description", placeholder="Coverage area, landmarks, or notes")
            if st.form_submit_button("Create Zone", type="primary", use_container_width=True):
                try:
                    created_id = db.add_zone(zone_id, zone_name, description)
                    set_flash(f"Zone '{created_id} - {zone_name.strip()}' created!")
                    st.rerun()
                except db.ValidationError as exc:
                    st.error(str(exc))
                except Exception as exc:
                    st.error(f"Error creating zone: {exc}")

    with col_assign:
        render_section_header("Assign Customers & Orders to Zones", "Routing")
        zone_map = {f"{r['zone_id']} - {r['zone_name']}": r["zone_id"] for _, r in zones_df.iterrows()}

        if zones_df.empty:
            st.warning("Create a zone first before assigning customers or orders.")
        else:
            t_cust, t_ord = st.tabs(["👥 Assign Customer to Zone", "📦 Assign Order to Zone"])

            with t_cust:
                if customers_df.empty:
                    st.info("No customers available.")
                else:
                    cust_map = {
                        f"{r['customer_id']} - {r['name']} (Current: {r['zone_name']})": r["customer_id"]
                        for _, r in customers_df.iterrows()
                    }
                    with st.form("assign_cust_zone_form"):
                        c_choice = st.selectbox("Select Customer", list(cust_map.keys()))
                        z_choice = st.selectbox("Target Zone", list(zone_map.keys()))
                        if st.form_submit_button("Assign Customer to Zone", type="primary", use_container_width=True):
                            try:
                                db.assign_customer_to_zone(cust_map[c_choice], zone_map[z_choice])
                                set_flash(f"Customer '{cust_map[c_choice]}' assigned to zone '{zone_map[z_choice]}'.")
                                st.rerun()
                            except Exception as exc:
                                st.error(str(exc))

            with t_ord:
                if orders_df.empty:
                    st.info("No orders available.")
                else:
                    ord_map = {
                        f"{r['order_id']} - {r['customer_name']} (Current: {r['zone_name']})": r["order_id"]
                        for _, r in orders_df.iterrows()
                    }
                    with st.form("assign_ord_zone_form"):
                        o_choice = st.selectbox("Select Order", list(ord_map.keys()))
                        z_choice_o = st.selectbox("Target Zone", list(zone_map.keys()), key="ord_zone_target")
                        if st.form_submit_button("Assign Order to Zone", type="primary", use_container_width=True):
                            try:
                                db.assign_order_to_zone(ord_map[o_choice], zone_map[z_choice_o])
                                set_flash(f"Order '{ord_map[o_choice]}' assigned to zone '{zone_map[z_choice_o]}'.")
                                st.rerun()
                            except Exception as exc:
                                st.error(str(exc))

    st.markdown("")
    render_section_header("All Delivery Zones", f"{len(zones_df)} Zones")
    st.dataframe(zones_df, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# 4. ORDER MANAGEMENT
# ---------------------------------------------------------------------------

def render_order_management() -> None:
    customers_df = db.get_customers_df()
    zones_df = db.get_zones_df()
    orders_df = db.get_orders_df()

    pending_cnt = int((orders_df["status"] == "Pending").sum()) if not orders_df.empty else 0
    in_prog_cnt = int(orders_df["status"].isin(["Assigned", "Pickup", "In Transit"]).sum()) if not orders_df.empty else 0
    delivered_cnt = int((orders_df["status"] == "Delivered").sum()) if not orders_df.empty else 0

    render_header(
        "Order Management",
        "Create orders with auto-generated unique IDs, update delivery details, and import/export via Excel.",
        eyebrow="ORDER LIFECYCLE",
        badge=f"{len(orders_df)} Orders",
    )

    o1, o2, o3, o4 = st.columns(4)
    with o1:
        render_kpi_card("Total Orders", len(orders_df), "All orders in system", "#2563EB", "📦", "#EFF6FF")
    with o2:
        render_kpi_card("Pending", pending_cnt, "Awaiting dispatch", "#D97706", "⏳", "#FFFBEB")
    with o3:
        render_kpi_card("In Progress", in_prog_cnt, "Assigned / Pickup / Transit", "#0284C7", "🚚", "#F0F9FF")
    with o4:
        render_kpi_card("Delivered", delivered_cnt, "Completed with POD", "#059669", "✅", "#ECFDF5")

    tab_create, tab_update, tab_excel = st.tabs(["📦 Create Order", "✏️ Update / Delete Order", "📊 Excel Import & Export"])

    with tab_create:
        if customers_df.empty or zones_df.empty:
            st.warning("Please add at least one customer and one delivery zone before creating orders.")
        else:
            cust_records = {f"{r['customer_id']} - {r['name']}": r for _, r in customers_df.iterrows()}
            zone_records = {f"{r['zone_id']} - {r['zone_name']}": r["zone_id"] for _, r in zones_df.iterrows()}
            zone_labels = list(zone_records.keys())

            next_oid = db.generate_order_id()
            st.info(f"🆔 Auto-Generated Order ID: **{next_oid}**")

            # Live selector outside form so address & default zone auto-populate
            selected_cust_label = st.selectbox("Select Customer *", list(cust_records.keys()), key="create_ord_cust")
            selected_cust = cust_records[selected_cust_label]

            default_zone_idx = 0
            if selected_cust["zone_id"]:
                candidate = f"{selected_cust['zone_id']} - {selected_cust['zone_name']}"
                if candidate in zone_labels:
                    default_zone_idx = zone_labels.index(candidate)

            with st.form(f"create_order_form_{selected_cust['customer_id']}"):
                st.markdown(f"##### Dispatch Details for `{selected_cust['name']}`")
                c1, c2 = st.columns(2)
                with c1:
                    selected_zone_label = st.selectbox("Delivery Zone *", zone_labels, index=default_zone_idx)
                    order_date = st.date_input("Order Date *", value=datetime.now().date())
                with c2:
                    exp_date = st.date_input("Expected Delivery Date *", value=datetime.now().date())
                    default_exp_time = (datetime.now() + timedelta(hours=4)).time().replace(second=0, microsecond=0)
                    exp_time = st.time_input("Expected Delivery Time *", value=default_exp_time)

                delivery_address = st.text_area(
                    "Delivery Address *",
                    value=selected_cust["address"],
                    help="Auto-filled from customer's saved address; edit if delivering elsewhere.",
                )

                if st.form_submit_button("Create Order", type="primary", use_container_width=True):
                    try:
                        exp_dt_str = f"{exp_date.strftime('%Y-%m-%d')} {exp_time.strftime('%H:%M:%S')}"
                        created_oid = db.create_order(
                            customer_id=selected_cust["customer_id"],
                            zone_id=zone_records[selected_zone_label],
                            delivery_address=delivery_address,
                            order_date=order_date.strftime("%Y-%m-%d"),
                            expected_delivery_time=exp_dt_str,
                        )
                        set_flash(f"Order '{created_oid}' created successfully!")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error creating order: {exc}")

    with tab_update:
        if orders_df.empty:
            st.info("No orders available to update.")
        else:
            ord_records = {
                f"{r['order_id']} | {r['customer_name']} | {r['status']}": r
                for _, r in orders_df.iterrows()
            }
            chosen_ord_label = st.selectbox("Select Order", list(ord_records.keys()))
            ord_rec = ord_records[chosen_ord_label]

            zone_records = {f"{r['zone_id']} - {r['zone_name']}": r["zone_id"] for _, r in zones_df.iterrows()}
            zone_labels = list(zone_records.keys())
            cur_z_label = f"{ord_rec['zone_id']} - {ord_rec['zone_name']}"
            z_idx = zone_labels.index(cur_z_label) if cur_z_label in zone_labels else 0

            cust_records = {f"{r['customer_id']} - {r['name']}": r["customer_id"] for _, r in customers_df.iterrows()}
            cust_labels = list(cust_records.keys())
            cur_c_label = f"{ord_rec['customer_id']} - {ord_rec['customer_name']}"
            c_idx = cust_labels.index(cur_c_label) if cur_c_label in cust_labels else 0

            cur_exp_date, cur_exp_time = parse_dt_parts(ord_rec["expected_delivery_time"])
            cur_ord_date, _ = parse_dt_parts(ord_rec["order_date"])

            with st.form(f"update_order_form_{ord_rec['order_id']}"):
                st.markdown(f"##### Editing `{ord_rec['order_id']}`")
                u1, u2 = st.columns(2)
                with u1:
                    st.text_input("Order ID", value=ord_rec["order_id"], disabled=True)
                    u_cust_label = st.selectbox("Customer", cust_labels, index=c_idx)
                    u_ord_date = st.date_input("Order Date", value=cur_ord_date)
                with u2:
                    u_zone_label = st.selectbox("Delivery Zone", zone_labels, index=z_idx)
                    u_exp_date = st.date_input("Expected Delivery Date", value=cur_exp_date)
                    u_exp_time = st.time_input("Expected Delivery Time", value=cur_exp_time)

                u_addr = st.text_area("Delivery Address *", value=ord_rec["delivery_address"])

                b1, b2 = st.columns(2)
                update_btn = b1.form_submit_button("Update Order", type="primary", use_container_width=True)
                delete_btn = b2.form_submit_button("Delete Pending Order", use_container_width=True)

                if update_btn:
                    try:
                        exp_str = f"{u_exp_date.strftime('%Y-%m-%d')} {u_exp_time.strftime('%H:%M:%S')}"
                        db.update_order(
                            order_id=ord_rec["order_id"],
                            zone_id=zone_records[u_zone_label],
                            delivery_address=u_addr,
                            expected_delivery_time=exp_str,
                            customer_id=cust_records[u_cust_label],
                            order_date=u_ord_date.strftime("%Y-%m-%d"),
                        )
                        set_flash(f"Order '{ord_rec['order_id']}' updated successfully!")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error updating order: {exc}")

                if delete_btn:
                    try:
                        db.delete_order(ord_rec["order_id"])
                        set_flash(f"Pending order '{ord_rec['order_id']}' deleted.")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error deleting order: {exc}")

    with tab_excel:
        col_exp, col_imp = st.columns(2)
        with col_exp:
            with st.container(border=True):
                st.markdown("#### 📤 Export Orders to Excel")
                st.caption("Download all orders with status and POD metadata, or grab a blank import template.")
                if not orders_df.empty:
                    st.download_button(
                        label="Download All Orders (.xlsx)",
                        data=db.export_dataframes_to_excel({"Orders": orders_df}),
                        file_name="orders_export.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        type="primary",
                    )
                sample_ord = pd.DataFrame(
                    [
                        {
                            "order_id": "",
                            "customer_id": customers_df.iloc[0]["customer_id"] if not customers_df.empty else "CUST-001",
                            "zone_id": zones_df.iloc[0]["zone_id"] if not zones_df.empty else "ZN-001",
                            "delivery_address": "55 Sample Park Avenue",
                            "order_date": datetime.now().strftime("%Y-%m-%d"),
                            "expected_delivery_time": (datetime.now() + timedelta(hours=5)).strftime("%Y-%m-%d %H:%M:%S"),
                        }
                    ]
                )
                st.download_button(
                    label="Download Order Import Template (.xlsx)",
                    data=db.export_dataframes_to_excel({"Order_Template": sample_ord}),
                    file_name="order_import_template.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

        with col_imp:
            with st.container(border=True):
                st.markdown("#### 📥 Import Orders from Excel")
                st.caption("Leave `order_id` blank to auto-generate unique IDs during bulk import.")
                up_orders = st.file_uploader("Upload `.xlsx` file", type=["xlsx"], key="ord_excel_upload")
                if up_orders is not None and st.button("Import Orders Now", type="primary", use_container_width=True):
                    try:
                        imp_df = pd.read_excel(up_orders)
                        inserted, errors = db.import_orders_from_df(imp_df)
                        if inserted > 0:
                            st.success(f"Imported {inserted} order(s) successfully.")
                        if errors:
                            st.warning("Some rows were skipped:\n" + "\n".join(f"- {e}" for e in errors))
                        if inserted > 0 and not errors:
                            set_flash(f"Imported {inserted} order(s) from Excel.")
                            st.rerun()
                    except Exception as exc:
                        st.error(f"Import failed: {exc}")

    st.markdown("")
    render_section_header("All Orders", f"{len(orders_df)} Total Records")
    f1, f2, f3 = st.columns([1, 1, 1.5])
    with f1:
        status_filter = st.multiselect("Filter Status", options=list(db.ORDER_STATUSES), default=[])
    with f2:
        zone_names = sorted(orders_df["zone_name"].unique().tolist()) if not orders_df.empty else []
        zone_filter = st.multiselect("Filter Zone", options=zone_names, default=[])
    with f3:
        text_filter = st.text_input("Search Orders", placeholder="🔍 Order ID, customer, address, rider...")

    view_df = orders_df.copy()
    if status_filter:
        view_df = view_df[view_df["status"].isin(status_filter)]
    if zone_filter:
        view_df = view_df[view_df["zone_name"].isin(zone_filter)]
    if text_filter.strip():
        q = text_filter.strip().lower()
        view_df = view_df[view_df.apply(lambda r: q in str(r.values).lower(), axis=1)]

    display_cols = [
        "order_id",
        "customer_name",
        "zone_name",
        "delivery_address",
        "order_date",
        "expected_delivery_time",
        "status",
        "rider_name",
        "pod_reference",
    ]
    if view_df.empty:
        st.info("No orders match the current filter criteria.")
    else:
        st.dataframe(
            style_dataframe(view_df[display_cols], ("status",)),
            use_container_width=True,
            hide_index=True,
        )


# ---------------------------------------------------------------------------
# 5. RIDER MANAGEMENT
# ---------------------------------------------------------------------------

def render_rider_management() -> None:
    riders_df = db.get_riders_df()

    avail_cnt = int((riders_df["availability"] == "Available").sum()) if not riders_df.empty else 0
    unavail_cnt = int((riders_df["availability"] == "Unavailable").sum()) if not riders_df.empty else 0
    total_active_load = int(riders_df["active_workload"].sum()) if not riders_df.empty else 0

    render_header(
        "Rider Management",
        "Register riders, manage availability status, and monitor real-time assigned workload.",
        eyebrow="FLEET ROSTER",
        badge=f"{avail_cnt} Available",
    )

    r1, r2, r3, r4 = st.columns(4)
    with r1:
        render_kpi_card("Total Riders", len(riders_df), "Registered fleet", "#2563EB", "🚴", "#EFF6FF")
    with r2:
        render_kpi_card("Available Riders", avail_cnt, "Ready for dispatch", "#059669", "🟢", "#ECFDF5")
    with r3:
        render_kpi_card("Unavailable Riders", unavail_cnt, "Off-duty / blocked", "#DC2626", "🔴", "#FEF2F2")
    with r4:
        render_kpi_card("Active Fleet Load", total_active_load, "Assigned / Pickup / Transit", "#0284C7", "📦", "#F0F9FF")

    col_add, col_edit = st.columns(2)

    with col_add:
        render_section_header("Add New Rider", "Onboarding")
        with st.form("add_rider_form", clear_on_submit=True):
            rider_id = st.text_input("Rider ID *", value=db.generate_rider_id(), help="e.g., RDR-006")
            name = st.text_input("Rider Name *", placeholder="e.g., Kiran Gowda")
            phone = st.text_input("Phone Number *", placeholder="e.g., +91-9123456799")
            availability = st.selectbox("Availability *", list(db.RIDER_AVAILABILITIES))
            if st.form_submit_button("Add Rider", type="primary", use_container_width=True):
                try:
                    new_rid = db.add_rider(rider_id, name, phone, availability)
                    set_flash(f"Rider '{new_rid}' ({name.strip()}) added successfully!")
                    st.rerun()
                except db.ValidationError as exc:
                    st.error(str(exc))
                except Exception as exc:
                    st.error(f"Error adding rider: {exc}")

    with col_edit:
        render_section_header("Update Rider Details & Availability", "Roster Control")
        if riders_df.empty:
            st.info("No riders registered yet.")
        else:
            rider_map = {
                f"{r['rider_id']} - {r['name']} ({r['availability']})": r
                for _, r in riders_df.iterrows()
            }
            chosen = st.selectbox("Select Rider", list(rider_map.keys()))
            r_rec = rider_map[chosen]
            with st.form(f"edit_rider_form_{r_rec['rider_id']}"):
                st.text_input("Rider ID", value=r_rec["rider_id"], disabled=True)
                u_name = st.text_input("Rider Name *", value=r_rec["name"])
                u_phone = st.text_input("Phone Number *", value=r_rec["phone"])
                u_avail = st.selectbox(
                    "Availability *",
                    list(db.RIDER_AVAILABILITIES),
                    index=list(db.RIDER_AVAILABILITIES).index(r_rec["availability"]),
                )
                if st.form_submit_button("Update Rider", type="primary", use_container_width=True):
                    try:
                        db.update_rider(r_rec["rider_id"], u_name, u_phone, u_avail)
                        set_flash(f"Rider '{r_rec['rider_id']}' updated ({u_avail}).")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Error updating rider: {exc}")

    st.markdown("")
    render_section_header("Rider Roster & Active Workload", f"{len(riders_df)} Riders")
    if not riders_df.empty:
        st.dataframe(
            style_dataframe(riders_df, ("availability",)),
            use_container_width=True,
            hide_index=True,
        )

        st.markdown("")
        with st.container(border=True):
            fig, ax = plt.subplots(figsize=(9, 3.4), facecolor="#FFFFFF")
            x = np.arange(len(riders_df))
            w = 0.25
            ax.bar(x - w, riders_df["active_workload"], width=w, color="#2563EB", label="Active Workload")
            ax.bar(x, riders_df["delivered_count"], width=w, color="#10B981", label="Delivered")
            ax.bar(x + w, riders_df["failed_count"], width=w, color="#EF4444", label="Failed")
            ax.set_xticks(x)
            ax.set_xticklabels([f"{r['rider_id']}\n{r['name']}" for _, r in riders_df.iterrows()])
            ax.legend(frameon=False, fontsize=9, loc="upper right")
            configure_axes(ax, "Rider Workload & Delivery Breakdown", ylabel="Order Count")
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)


# ---------------------------------------------------------------------------
# 6. RIDER ASSIGNMENT (FAIR WORKLOAD-BASED)
# ---------------------------------------------------------------------------

def render_rider_assignment() -> None:
    orders_df = db.get_orders_df()
    riders_df = db.get_riders_df()
    avail_ranked = db.get_available_riders_ranked()
    assignments_df = db.get_assignments_df()

    pending_df = orders_df[orders_df["status"] == "Pending"] if not orders_df.empty else pd.DataFrame()
    reassignable_df = orders_df[orders_df["status"].isin(["Pending", "Assigned"])] if not orders_df.empty else pd.DataFrame()
    unavailable_df = riders_df[riders_df["availability"] == "Unavailable"] if not riders_df.empty else pd.DataFrame()

    render_header(
        "Fair Workload-Based Rider Assignment",
        "Dispatch pending orders fairly to available riders while blocking unavailable riders.",
        eyebrow="SMART DISPATCH ENGINE",
        badge=f"{len(pending_df)} Pending Dispatch",
    )

    a1, a2, a3, a4 = st.columns(4)
    with a1:
        render_kpi_card("Pending Dispatch", len(pending_df), "Unassigned orders", "#D97706", "⏳", "#FFFBEB")
    with a2:
        render_kpi_card("Available Riders", len(avail_ranked), "Eligible for dispatch", "#059669", "🟢", "#ECFDF5")
    with a3:
        render_kpi_card("Blocked Riders", len(unavailable_df), "Marked Unavailable", "#DC2626", "🚫", "#FEF2F2")
    with a4:
        render_kpi_card("Total Assignments", len(assignments_df), "Dispatched records", "#2563EB", "⚡", "#EFF6FF")

    # Fair workload ranking overview
    col_rank, col_block = st.columns([1.6, 1])
    with col_rank:
        render_section_header("Available Riders (Fair Workload Ranking)", "Lowest Load First")
        if avail_ranked.empty:
            st.error("No riders are currently Available. Mark a rider Available in Rider Management first.")
        else:
            top_rider = avail_ranked.iloc[0]
            st.success(
                f"🏆 Next Fairest Rider: **{top_rider['rider_id']} - {top_rider['name']}** "
                f"(Active Workload: **{int(top_rider['active_workload'])}**, Total Assigned: **{int(top_rider['total_assigned'])}**)"
            )
            st.dataframe(
                style_dataframe(
                    avail_ranked[["rider_id", "name", "availability", "active_workload", "total_assigned", "last_assigned_at"]],
                    ("availability",),
                ),
                use_container_width=True,
                hide_index=True,
            )

    with col_block:
        render_section_header("Unavailable Riders (Blocked)", "Safety Guard")
        if unavailable_df.empty:
            st.info("All riders are currently Available.")
        else:
            st.warning("Unavailable riders cannot be assigned orders:")
            st.dataframe(
                style_dataframe(
                    unavailable_df[["rider_id", "name", "availability", "active_workload"]],
                    ("availability",),
                ),
                use_container_width=True,
                hide_index=True,
            )

    st.markdown("")
    c_auto, c_manual = st.columns(2)

    with c_auto:
        render_section_header("⚡ Fair Auto-Assignment", "Recommended")
        with st.container(border=True):
            if pending_df.empty:
                st.info("No Pending orders waiting for assignment.")
            else:
                pending_map = {
                    f"{r['order_id']} | {r['customer_name']} | {r['zone_name']}": r["order_id"]
                    for _, r in pending_df.iterrows()
                }
                selected_pending = st.selectbox("Select Pending Order", list(pending_map.keys()))
                if st.button("Auto-Assign Fairest Rider", type="primary", use_container_width=True):
                    try:
                        oid = pending_map[selected_pending]
                        chosen_rid = db.assign_order_to_rider(oid, rider_id=None)
                        set_flash(f"Order '{oid}' fairly assigned to available rider '{chosen_rid}'.")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Assignment error: {exc}")

                st.markdown("")
                if st.button(f"Fairly Auto-Assign All Pending Orders ({len(pending_df)})", use_container_width=True):
                    try:
                        pairs = db.auto_assign_all_pending()
                        summary = ", ".join(f"{o}→{r}" for o, r in pairs)
                        set_flash(f"Fairly assigned {len(pairs)} order(s): {summary}")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Batch assignment error: {exc}")

    with c_manual:
        render_section_header("🎯 Manual Rider Assignment / Reassignment", "Override")
        if reassignable_df.empty:
            with st.container(border=True):
                st.info("No Pending or Assigned orders available for manual assignment.")
        elif avail_ranked.empty:
            with st.container(border=True):
                st.warning("No Available riders to assign.")
        else:
            ord_opts = {
                f"{r['order_id']} ({r['status']}) - {r['zone_name']}": r["order_id"]
                for _, r in reassignable_df.iterrows()
            }
            rider_opts = {
                f"{r['rider_id']} - {r['name']} (Active: {int(r['active_workload'])})": r["rider_id"]
                for _, r in avail_ranked.iterrows()
            }
            with st.form("manual_assign_form"):
                sel_ord = st.selectbox("Select Order (Pending / Assigned)", list(ord_opts.keys()))
                sel_rider = st.selectbox("Select Available Rider", list(rider_opts.keys()))
                notes = st.text_input("Dispatch Notes (optional)", placeholder="e.g., Priority express parcel")
                if st.form_submit_button("Assign Selected Rider", type="primary", use_container_width=True):
                    try:
                        oid = ord_opts[sel_ord]
                        rid = rider_opts[sel_rider]
                        db.assign_order_to_rider(oid, rider_id=rid, notes=notes)
                        set_flash(f"Order '{oid}' assigned to rider '{rid}'.")
                        st.rerun()
                    except db.ValidationError as exc:
                        st.error(str(exc))
                    except Exception as exc:
                        st.error(f"Assignment failed: {exc}")

    st.markdown("")
    render_section_header("Delivery Assignment Details", f"{len(assignments_df)} Assignments")
    if assignments_df.empty:
        st.info("No delivery assignments recorded yet.")
    else:
        disp_cols = [
            "assignment_id",
            "order_id",
            "customer_name",
            "zone_name",
            "rider_id",
            "rider_name",
            "delivery_status",
            "assigned_at",
            "expected_delivery_time",
            "pod_reference",
        ]
        st.dataframe(
            style_dataframe(assignments_df[disp_cols], ("delivery_status",)),
            use_container_width=True,
            hide_index=True,
        )


# ---------------------------------------------------------------------------
# 7. DELIVERY TRACKING & PROOF-OF-DELIVERY
# ---------------------------------------------------------------------------

def render_pipeline(current_status: str) -> None:
    stages = [("Assigned", "📋 Assigned"), ("Pickup", "📦 Pickup"), ("In Transit", "🚚 In Transit"), ("Outcome", "🏁 Outcome")]
    order_rank = {"Assigned": 0, "Pickup": 1, "In Transit": 2, "Delivered": 3, "Failed": 3}
    cur_idx = order_rank.get(current_status, 0)

    html_parts = ['<div class="pipeline-wrap">']
    for idx, (_, label) in enumerate(stages):
        css = "pipeline-step"
        if idx < 3:
            if cur_idx >= idx:
                css += " pipeline-done"
        else:
            if current_status == "Delivered":
                label = "✅ Delivered"
                css += " pipeline-delivered"
            elif current_status == "Failed":
                label = "❌ Failed"
                css += " pipeline-failed"
            else:
                label = "🏁 Delivered / Failed"
        html_parts.append(f'<div class="{css}">{label}</div>')
    html_parts.append("</div>")
    st.markdown("".join(html_parts), unsafe_allow_html=True)


def render_delivery_tracking() -> None:
    render_header(
        "Delivery Tracking & Proof-of-Delivery (POD)",
        "Update Pickup, In Transit, Delivered, or Failed statuses with attempt notes, POD references, and timestamps.",
        eyebrow="LAST-MILE TELEMETRY & POD",
        badge="Live Tracking",
    )

    assignments_df = db.get_assignments_df()
    if assignments_df.empty:
        st.info("No dispatched orders yet. Assign an order to a rider in Rider Assignment first.")
        return

    assign_map = {
        f"{r['order_id']} | {r['customer_name']} | Rider: {r['rider_name']} | [{r['delivery_status']}]": r
        for _, r in assignments_df.iterrows()
    }

    with st.container(border=True):
        selected_label = st.selectbox("Select Assigned Order to Track / Update", list(assign_map.keys()))
    rec = assign_map[selected_label]

    render_pipeline(rec["delivery_status"])

    col_info, col_form = st.columns([1, 1.3])

    with col_info:
        render_section_header("Order & Rider Snapshot", rec["order_id"])
        st.markdown(
            f"""
            <div class="section-card">
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Order ID</span>
                    <span class="snapshot-grid-val"><strong>{rec['order_id']}</strong></span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Status</span>
                    <span class="snapshot-grid-val">{status_badge_html(rec['delivery_status'])}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Customer</span>
                    <span class="snapshot-grid-val">{rec['customer_name']}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Zone</span>
                    <span class="snapshot-grid-val">{rec['zone_name']}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Delivery Address</span>
                    <span class="snapshot-grid-val">{rec['delivery_address']}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Assigned Rider</span>
                    <span class="snapshot-grid-val">{rec['rider_id']} — {rec['rider_name']}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Expected Time</span>
                    <span class="snapshot-grid-val">{rec['expected_delivery_time']}</span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Current POD Ref</span>
                    <span class="snapshot-grid-val"><code>{rec['pod_reference'] or '—'}</code></span>
                </div>
                <div class="snapshot-grid-row">
                    <span class="snapshot-grid-label">Last Attempt Notes</span>
                    <span class="snapshot-grid-val">{rec['attempt_notes'] or '—'}</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_form:
        render_section_header("Update Delivery Status & Proof-of-Delivery", "POD Capture")
        default_status_idx = (
            list(db.TRACKING_STATUSES).index(rec["delivery_status"])
            if rec["delivery_status"] in db.TRACKING_STATUSES
            else 0
        )
        default_date, default_time = parse_dt_parts(rec["delivered_at"] or None)

        with st.form(f"tracking_update_form_{rec['order_id']}"):
            new_status = st.selectbox(
                "Delivery Status *",
                list(db.TRACKING_STATUSES),
                index=default_status_idx,
            )
            d_col, t_col = st.columns(2)
            with d_col:
                ev_date = st.date_input("Delivery / Event Date *", value=default_date)
            with t_col:
                ev_time = st.time_input("Delivery / Event Time *", value=default_time)

            pod_ref = st.text_input(
                "Proof-of-Delivery (POD) Reference",
                value=rec["pod_reference"],
                placeholder="Required for Delivered (e.g., POD-2026-4410 / Signed by Customer)",
            )
            attempt_notes = st.text_area(
                "Delivery Attempt Notes",
                value=rec["attempt_notes"],
                placeholder="Required for Failed (e.g., Door locked, customer asked to reschedule)",
            )

            if st.form_submit_button("Save Delivery Update", type="primary", use_container_width=True):
                try:
                    ev_ts = f"{ev_date.strftime('%Y-%m-%d')} {ev_time.strftime('%H:%M:%S')}"
                    db.update_delivery_tracking(
                        order_id=rec["order_id"],
                        new_status=new_status,
                        attempt_notes=attempt_notes,
                        pod_reference=pod_ref,
                        event_datetime=ev_ts,
                    )
                    set_flash(f"Order '{rec['order_id']}' updated to '{new_status}' at {ev_ts}.")
                    st.rerun()
                except db.ValidationError as exc:
                    st.error(str(exc))
                except Exception as exc:
                    st.error(f"Error updating tracking: {exc}")

    st.markdown("")
    t_hist, t_all = st.tabs([f"📜 Tracking Timeline ({rec['order_id']})", "📋 All Dispatched Orders"])
    with t_hist:
        hist_df = db.get_tracking_history_df(rec["order_id"])
        if hist_df.empty:
            st.info("No tracking history logged for this order yet.")
        else:
            st.dataframe(
                style_dataframe(hist_df, ("status",)),
                use_container_width=True,
                hide_index=True,
            )

    with t_all:
        cols = [
            "order_id",
            "customer_name",
            "rider_name",
            "delivery_status",
            "pickup_time",
            "in_transit_time",
            "delivered_at",
            "pod_reference",
            "attempt_notes",
        ]
        st.dataframe(
            style_dataframe(assignments_df[cols], ("delivery_status",)),
            use_container_width=True,
            hide_index=True,
        )


# ---------------------------------------------------------------------------
# 8. REPORTS & EXCEL EXPORT
# ---------------------------------------------------------------------------

def render_reports() -> None:
    delayed_df = db.get_delayed_orders_df()
    rider_rep_df = db.get_rider_workload_report_df()
    daily_df = db.get_daily_summary_df()
    zone_outcome_df = db.get_outcome_summary_by_zone_df()
    orders_df = db.get_orders_df()
    metrics = db.get_dashboard_metrics()

    render_header(
        "Reports & Excel Export Center",
        "Analyze delayed orders, rider workload, daily delivery summaries, success/failure metrics, and export to Excel.",
        eyebrow="OPERATIONAL ANALYTICS",
        badge=f"{len(orders_df)} Orders Analyzed",
    )

    tab_delay, tab_rider, tab_daily, tab_outcome, tab_export = st.tabs(
        [
            "⏱️ Delayed Orders",
            "🚴 Rider Workload",
            "📅 Daily Delivery Summary",
            "✅ Successful vs Failed",
            "📥 Export to Excel",
        ]
    )

    # 1. Delayed Orders Report
    with tab_delay:
        m1, m2, m3 = st.columns(3)
        avg_delay = float(np.round(delayed_df["delay_minutes"].mean(), 1)) if not delayed_df.empty else 0.0
        max_delay = float(np.round(delayed_df["delay_minutes"].max(), 1)) if not delayed_df.empty else 0.0
        with m1:
            render_kpi_card("Delayed Orders", len(delayed_df), "Late or overdue orders", "#DC2626", "⏱️", "#FEF2F2")
        with m2:
            render_kpi_card("Average Delay (min)", avg_delay, "Mean delay across flagged orders", "#D97706", "📊", "#FFFBEB")
        with m3:
            render_kpi_card("Max Delay (min)", max_delay, "Highest single-order delay", "#2563EB", "🚨", "#EFF6FF")

        if delayed_df.empty:
            st.success("Great news! There are currently no delayed or overdue orders.")
        else:
            st.dataframe(
                style_dataframe(delayed_df, ("status", "delay_type")),
                use_container_width=True,
                hide_index=True,
            )
            st.markdown("")
            with st.container(border=True):
                fig, ax = plt.subplots(figsize=(9, 4), facecolor="#F8FAFC")
                ax.set_facecolor("#F8FAFC")
                top_delayed = delayed_df.head(10)
                y = np.arange(len(top_delayed))
                max_d = max(top_delayed["delay_minutes"].max(), 1) 
                ax.barh(
                    y,
                    top_delayed["delay_minutes"],
                    color="#2563EB",
                    height=0.58,
                    edgecolor="#1D4ED8",
                    linewidth=0.8
                )
                
                ax.set_xlim(0, max_d * 1.18)
                ax.set_yticks(y)
                ax.set_yticklabels(top_delayed["order_id"])
                ax.invert_yaxis()
                for i, val in enumerate(top_delayed["delay_minutes"]):
                    ax.text(val + (max_d * 0.015), i, f"{val:.1f} min", va="center", fontsize=8.5, fontweight="bold", color="#0F172A")
                configure_axes(ax, "Top Delayed Orders (Minutes Past Expected Time)", xlabel="Delay (Minutes)")
                ax.grid(axis="x", linestyle="--", alpha=0.6, color="#E2E8F0")
                ax.grid(axis="y", visible=False)
                plt.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

    # 2. Rider Workload Report
    with tab_rider:
        if rider_rep_df.empty:
            st.info("No rider records available.")
        else:
            wl_arr = rider_rep_df["active_workload"].to_numpy()
            c1, c2, c3 = st.columns(3)
            with c1:
                render_kpi_card("Mean Active Workload", f"{np.mean(wl_arr):.2f}", "Orders per rider", "#2563EB", "⚖️", "#EFF6FF")
            with c2:
                render_kpi_card("Workload Std Dev", f"{np.std(wl_arr):.2f}", "Lower = fairer balance", "#0284C7", "📐", "#F0F9FF")
            with c3:
                top_r = rider_rep_df.iloc[0]
                render_kpi_card("Top Volume Rider", top_r["name"], f"{int(top_r['total_assigned'])} total orders", "#059669", "🏆", "#ECFDF5")

            st.dataframe(
                style_dataframe(rider_rep_df, ("availability",)),
                use_container_width=True,
                hide_index=True,
            )

            st.markdown("")
            with st.container(border=True):
                fig, ax = plt.subplots(figsize=(8.8, 3.8), facecolor="#FFFFFF")
                x = np.arange(len(rider_rep_df))
                w = 0.25
                ax.bar(x - w, rider_rep_df["active_workload"], width=w, color="#2563EB", label="Active")
                ax.bar(x, rider_rep_df["delivered_count"], width=w, color="#10B981", label="Delivered")
                ax.bar(x + w, rider_rep_df["failed_count"], width=w, color="#EF4444", label="Failed")
                ax.set_xticks(x)
                ax.set_xticklabels(rider_rep_df["name"], rotation=15, ha="right")
                ax.legend(frameon=False, fontsize=9, loc="upper right")
                configure_axes(ax, "Rider Workload & Outcomes Comparison", ylabel="Orders")
                plt.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

    # 3. Daily Delivery Summary
    with tab_daily:
        if daily_df.empty:
            st.info("No daily order records available.")
        else:
            st.dataframe(daily_df, use_container_width=True, hide_index=True)

            st.markdown("")
            with st.container(border=True):
                fig, ax = plt.subplots(figsize=(8.8, 3.8), facecolor="#FFFFFF")
                x = np.arange(len(daily_df))
                w = 0.26
                ax.bar(x - w, daily_df["total_orders"], width=w, color="#1D4ED8", label="Total Orders")
                ax.bar(x, daily_df["delivered"], width=w, color="#10B981", label="Delivered")
                ax.bar(x + w, daily_df["failed"], width=w, color="#EF4444", label="Failed")
                ax.set_xticks(x)
                ax.set_xticklabels(daily_df["order_date"], rotation=18, ha="right")
                ax.legend(frameon=False, fontsize=9, loc="upper left")
                configure_axes(ax, "Daily Delivery Summary", ylabel="Order Count")
                plt.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

    # 4. Successful vs Failed Deliveries
    with tab_outcome:
        delivered_cnt = metrics["delivered_orders"]
        failed_cnt = metrics["failed_orders"]
        c_pie, c_zone = st.columns(2)

        with c_pie:
            with st.container(border=True):
                fig, ax = plt.subplots(figsize=(5.5, 3.8), facecolor="#FFFFFF")
                if delivered_cnt + failed_cnt > 0:
                    ax.pie(
                        [delivered_cnt, failed_cnt],
                        labels=[f"Delivered ({delivered_cnt})", f"Failed ({failed_cnt})"],
                        colors=["#10B981", "#EF4444"],
                        autopct="%1.1f%%",
                        startangle=90,
                        wedgeprops={"width": 0.44, "edgecolor": "white", "linewidth": 2},
                        textprops={"fontsize": 9.5, "color": "#0F172A", "fontweight": "bold"},
                    )
                    ax.set_title("Completed Delivery Success vs Failure", fontsize=11, fontweight="bold", color="#0B1D36")
                else:
                    ax.text(0.5, 0.5, "No completed deliveries yet", ha="center", va="center", color="#64748B")
                    ax.axis("off")
                plt.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

        with c_zone:
            with st.container(border=True):
                fig, ax = plt.subplots(figsize=(6.2, 3.8), facecolor="#FFFFFF")
                if not zone_outcome_df.empty:
                    x = np.arange(len(zone_outcome_df))
                    w = 0.34
                    ax.bar(x - w / 2, zone_outcome_df["delivered"], width=w, color="#10B981", label="Delivered")
                    ax.bar(x + w / 2, zone_outcome_df["failed"], width=w, color="#EF4444", label="Failed")
                    ax.set_xticks(x)
                    ax.set_xticklabels(zone_outcome_df["zone_name"], rotation=18, ha="right")
                    ax.legend(frameon=False, fontsize=9, loc="upper right")
                configure_axes(ax, "Successful vs Failed Deliveries by Zone", ylabel="Orders")
                plt.tight_layout()
                st.pyplot(fig)
                plt.close(fig)

        st.markdown("")
        render_section_header("Completed Orders Ledger (Delivered & Failed)", f"{delivered_cnt + failed_cnt} Completed")
        completed_df = orders_df[orders_df["status"].isin(["Delivered", "Failed"])] if not orders_df.empty else pd.DataFrame()
        if completed_df.empty:
            st.info("No Delivered or Failed orders recorded yet.")
        else:
            st.dataframe(
                style_dataframe(
                    completed_df[
                        ["order_id", "customer_name", "zone_name", "rider_name", "status", "delivered_at", "pod_reference", "attempt_notes"]
                    ],
                    ("status",),
                ),
                use_container_width=True,
                hide_index=True,
            )

    # 5. Excel Export Center
    with tab_export:
        kpi_df = pd.DataFrame([metrics])
        completed_df = orders_df[orders_df["status"].isin(["Delivered", "Failed"])] if not orders_df.empty else pd.DataFrame()

        with st.container(border=True):
            st.markdown("#### 📥 Download Complete Multi-Sheet Operations Workbook")
            st.write("Export Executive KPIs, Delayed Orders, Rider Workload, Daily Summary, Completed Outcomes, Zone Summary, and All Orders into a formatted blue-and-white `.xlsx` report.")

            full_workbook = db.export_dataframes_to_excel(
                {
                    "Executive_KPIs": kpi_df,
                    "Delayed_Orders": delayed_df,
                    "Rider_Workload": rider_rep_df,
                    "Daily_Summary": daily_df,
                    "Completed_Outcomes": completed_df,
                    "Zone_Summary": zone_outcome_df,
                    "All_Orders": orders_df,
                }
            )

            st.download_button(
                label="📥 Download Complete Multi-Sheet Report (.xlsx)",
                data=full_workbook,
                file_name=f"Delivery_Dispatch_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

        st.markdown("")
        render_section_header("Individual Report Downloads", "Single Sheets")
        d1, d2, d3, d4 = st.columns(4)
        with d1:
            st.download_button(
                "⏱️ Delayed Orders (.xlsx)",
                data=db.export_dataframes_to_excel({"Delayed_Orders": delayed_df}),
                file_name="delayed_orders_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with d2:
            st.download_button(
                "🚴 Rider Workload (.xlsx)",
                data=db.export_dataframes_to_excel({"Rider_Workload": rider_rep_df}),
                file_name="rider_workload_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with d3:
            st.download_button(
                "📅 Daily Summary (.xlsx)",
                data=db.export_dataframes_to_excel({"Daily_Summary": daily_df}),
                file_name="daily_delivery_summary.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with d4:
            st.download_button(
                "✅ Outcomes Ledger (.xlsx)",
                data=db.export_dataframes_to_excel({"Outcomes": completed_df}),
                file_name="delivery_outcomes_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )


# ---------------------------------------------------------------------------
# ROUTER
# ---------------------------------------------------------------------------

PAGES = {
    "Dashboard": render_dashboard,
    "Customer Management": render_customer_management,
    "Zone Management": render_zone_management,
    "Order Management": render_order_management,
    "Rider Management": render_rider_management,
    "Rider Assignment": render_rider_assignment,
    "Delivery Tracking": render_delivery_tracking,
    "Reports & Export": render_reports,
}

PAGES[page]()
