from __future__ import annotations

import io
from datetime import datetime
import json
import os
import re
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

APP_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = APP_DIR / "CampusPulse_Student_Dataset.xlsx"
YEARS = ["2025", "2026"]
SERVICE_RATING_COLS = {
    "Teaching": "Teaching Rating",
    "Placement Support": "Placement Support Rating",
    "Campus Wi-Fi": "Campus Wi-Fi Rating",
    "Library": "Library Rating",
    "Cafeteria": "Cafeteria Rating",
    "Student Clubs": "Student Clubs Rating",
    "Administration": "Administration Rating",
}
RATING_ORDER = list(SERVICE_RATING_COLS)
NAV_ITEMS = [
    "Executive Overview",
    "Student Experience",
    "Service Performance",
    "Campus Life",
    "Settings & Downloads",
]

st.set_page_config(
    page_title="CampusPulse | Campus Intelligence",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

# -----------------------------------------------------------------------------
# Styling
# -----------------------------------------------------------------------------

st.markdown(
    """
    <style>
:root{--cp-bg:#F2F0EC;--cp-panel:#FFFFFF;--cp-panel2:#F8F7F4;--cp-border:#E7E3DE;--cp-text:#171923;--cp-muted:#777985;--cp-ink:#111522;--cp-coral:#F47762;--cp-pink:#E84F9B;--cp-purple:#7658D6;--cp-blue:#4E7CF6;--cp-teal:#26B7B0;--cp-yellow:#F2BE55}
.stApp{background:linear-gradient(135deg,#F5F3EF 0%,#EFEEEA 52%,#F8F7F4 100%);color:var(--cp-text)}
[data-testid="stHeader"]{background:rgba(245,243,239,.92);backdrop-filter:blur(12px)}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#111522 0%,#171B2B 100%);border-right:0;color:#F8F8FA}
[data-testid="stSidebar"]>div{padding-top:1.25rem}
[data-testid="stSidebar"] *{color:#E9EAF0}
[data-testid="stSidebar"] [data-testid="stRadio"] label{background:transparent;border-radius:12px;padding:9px 11px;margin:2px 0;color:#C7CAD5;transition:all .16s ease}
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover{background:#272D40;color:#FFFFFF}
[data-testid="stSidebar"] input[type="radio"]{accent-color:#F47762}
[data-testid="stSidebar"] [data-testid="stFileUploader"]{background:#1B2132;border:1px solid #33394B;border-radius:13px;padding:10px}
[data-testid="stSidebar"] [data-testid="stSelectbox"] div[data-baseweb="select"]>div{background:#202638;border-color:#343B50;color:white}
[data-testid="stSidebar"] hr{border-color:#34394A}
h1,h2,h3{letter-spacing:-.035em;color:#171923}
h1{font-weight:850}
h2,h3{font-weight:780}
p,label,.stCaption{color:#737783}
.cp-brand{padding:7px 5px 23px}
.cp-brand-name{font-size:1.65rem;font-weight:950;letter-spacing:-.07em;color:#FFFFFF}
.cp-brand-name:before{content:'✦';display:inline-flex;align-items:center;justify-content:center;width:31px;height:31px;margin-right:9px;border-radius:10px;background:linear-gradient(135deg,#F47762,#E84F9B);color:white;font-size:1rem;vertical-align:2px;box-shadow:0 6px 18px #E84F9B55}
.cp-brand-sub{color:#9299AD;font-size:.62rem;letter-spacing:.18em;font-weight:800;margin:5px 0 0 43px}
.cp-eyebrow{color:#D65D65;font-size:.67rem;letter-spacing:.16em;font-weight:900;text-transform:uppercase}
.cp-page-title{color:#171923;font-weight:900;font-size:2.1rem;letter-spacing:-.055em;margin:.12rem 0}
.cp-subtitle{color:#777985;font-size:.9rem;margin-bottom:1.05rem}
.cp-section{color:#20212A;font-size:1.02rem;font-weight:850;margin:.3rem 0 .7rem}
.cp-small{color:#858792;font-size:.75rem}
.cp-insight{background:linear-gradient(110deg,#FFF0E9 0%,#FCEAF1 52%,#F1EDFF 100%);border:1px solid #F2D7D8;border-radius:18px;padding:17px 19px;box-shadow:0 8px 25px rgba(32,24,40,.045)}
.cp-insight-title{color:#8F3F55;font-weight:850;font-size:.91rem;margin-bottom:5px}
.cp-insight-body{color:#55535F;font-size:.84rem;line-height:1.6}
.cp-tag{display:inline-block;background:#FFF0EA;color:#B34F4C;padding:5px 10px;border-radius:999px;font-size:.68rem;margin-right:5px}
.cp-footer{color:#92939A;font-size:.7rem;border-top:1px solid #E4E1DC;padding-top:12px;margin-top:24px}
div[data-testid="stMetric"]{position:relative;overflow:hidden;background:#FFFFFF;border:1px solid #E9E5E0;border-radius:19px;padding:17px 18px;min-height:112px;box-shadow:0 8px 22px rgba(28,26,32,.045);transition:transform .18s ease,box-shadow .18s ease}
div[data-testid="stMetric"]:hover{transform:translateY(-3px);box-shadow:0 14px 28px rgba(28,26,32,.09)}
div[data-testid="stMetricLabel"]{color:#777985;font-weight:700}
div[data-testid="stMetricValue"]{color:#171923;font-weight:900}
div[data-testid="stMetricDelta"]{font-weight:750}
div[data-testid="stVerticalBlockBorderWrapper"]>div{border-color:#E7E3DE!important;border-radius:18px!important;background:#FFFFFF}
.stButton>button,.stDownloadButton>button,div[data-testid="stFormSubmitButton"] button{border:0;border-radius:12px;background:linear-gradient(105deg,#F47762 0%,#E84F9B 100%);color:#FFFFFF;font-weight:850;box-shadow:0 7px 18px rgba(232,79,155,.18);transition:all .16s ease}
.stButton>button:hover,.stDownloadButton>button:hover,div[data-testid="stFormSubmitButton"] button:hover{filter:brightness(1.04);transform:translateY(-2px);box-shadow:0 10px 22px rgba(232,79,155,.25);color:#FFFFFF}
div[data-baseweb="select"]>div,div[data-baseweb="input"]>div,div[data-baseweb="textarea"]>div{background:#FFFFFF;border-color:#DEDAD4;border-radius:11px}
[data-testid="stDataFrame"]{border:1px solid #E7E3DE;border-radius:14px;overflow:hidden}
hr{border-color:#E7E3DE}
button[role="tab"]{color:#777985!important;font-weight:700}
button[role="tab"][aria-selected="true"]{color:#D85D70!important;border-bottom-color:#E85B8F!important}
[data-testid="stExpander"]{border:1px solid #E7E3DE;border-radius:14px;background:#FFFFFF}
[data-testid="stAlert"]{border-radius:13px}
/* Gradient hero and accent cards */
.cp-hero{background:linear-gradient(115deg,#F47762 0%,#EA5C91 55%,#D94FA7 100%);border-radius:23px;padding:23px 25px;color:white;box-shadow:0 14px 32px rgba(222,88,125,.18)}
.cp-hero *{color:white!important}
.cp-card{background:#FFFFFF;border:1px solid #E9E5E0;border-radius:18px;padding:18px;box-shadow:0 8px 22px rgba(28,26,32,.045)}
/* Floating assistant: compact dashboard-style panel */
div[data-testid="stPopover"]{position:fixed!important;right:24px!important;bottom:22px!important;z-index:99999!important;width:auto!important}
div[data-testid="stPopover"]>button{border:1px solid rgba(130,205,255,.42)!important;border-radius:999px!important;padding:.95rem 1.45rem!important;min-height:52px!important;color:#FFFFFF!important;background:linear-gradient(110deg,#1677E8 0%,#168CEB 52%,#13B8E8 100%)!important;box-shadow:0 12px 34px rgba(16,125,230,.42),0 0 0 5px rgba(40,155,245,.12)!important;font-weight:900!important;font-size:.98rem!important;letter-spacing:.01em!important}
div[data-testid="stPopover"]>button:hover{filter:brightness(1.12);transform:translateY(-2px);box-shadow:0 15px 38px rgba(16,125,230,.52)!important}
div[data-testid="stPopoverBody"]{width:min(440px,calc(100vw - 28px))!important;max-height:min(590px,calc(100vh - 92px))!important;overflow-y:auto!important;background:#0C1525!important;border:1px solid #2C4568!important;box-shadow:0 24px 70px rgba(0,0,0,.62)!important;border-radius:19px!important;padding:.55rem!important}
.cp-widget-head{background:linear-gradient(110deg,#172033 0%,#27314A 100%);margin:-.35rem -.35rem .75rem;padding:16px 17px;border-radius:14px}
.cp-widget-title{color:#FFFFFF;font-size:1.04rem;font-weight:900}
.cp-widget-subtitle{color:#D1D6E2;font-size:.73rem;margin-top:3px}
.cp-welcome-card{background:#F7F5F2;border:1px solid #EBE6DF;border-radius:14px;color:#555761;padding:17px;line-height:1.6;font-size:.85rem;margin:.45rem 0 .8rem}
div[data-testid="stPopoverBody"] div[data-testid="stChatMessage"]{background:#F7F5F2;border:1px solid #ECE7E1;border-radius:14px;padding:10px 12px;margin-bottom:.45rem}
div[data-testid="stPopoverBody"] .stTextInput input{min-height:2.7rem}
@media(max-width:700px){.cp-page-title{font-size:1.65rem}div[data-testid="stPopover"]{right:12px!important;bottom:12px!important}div[data-testid="stPopoverBody"]{width:calc(100vw - 24px)!important}}
</style>
    """,
    unsafe_allow_html=True,
)

# CampusPulse dark presentation theme: high contrast, black canvas and vivid accents.
st.markdown("""
<style>
:root{--cp-bg:#080A10;--cp-panel:#121722;--cp-panel2:#191F2D;--cp-border:#293246;--cp-text:#F4F6FB;--cp-muted:#AAB3C4;--cp-coral:#FF806B;--cp-pink:#FF4FA0;--cp-purple:#9B7BFF;--cp-blue:#53A5FF;--cp-teal:#39D8CF;--cp-yellow:#FFC857}
.stApp,[data-testid="stAppViewContainer"]{background:radial-gradient(ellipse at 78% 0%,#182039 0%,#0B0E17 42%,#07090F 100%)!important;color:#F4F6FB!important}
[data-testid="stHeader"]{background:rgba(8,10,16,.94)!important}
[data-testid="stMain"]{background:transparent!important}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#090C15 0%,#111727 100%)!important;border-right:1px solid #263047!important}
[data-testid="stSidebar"] *{color:#E9EDF6!important}
[data-testid="stSidebar"] [data-testid="stRadio"] label{background:transparent!important;color:#C5CCDA!important}
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover{background:#202A40!important;color:#FFFFFF!important}
[data-testid="stSidebar"] [data-testid="stFileUploader"], [data-testid="stSidebar"] [data-testid="stSelectbox"] div[data-baseweb="select"]>div{background:#171F30!important;border-color:#34405A!important}
h1,h2,h3,h4,p,label,.stMarkdown,.stCaption,[data-testid="stMarkdownContainer"]{color:#E9EDF6}
.cp-page-title{color:#FFFFFF!important}.cp-eyebrow{color:#FF82B4!important}.cp-subtitle,.cp-small{color:#AAB3C4!important}.cp-section{color:#F5F7FC!important}
.cp-insight{background:linear-gradient(110deg,#241B2C,#1C2036 55%,#17283A)!important;border:1px solid #46324F!important;box-shadow:0 12px 28px #0005!important}
.cp-insight-title{color:#FF9FC2!important}.cp-insight-body{color:#D3D9E5!important}
.cp-card{background:#151C2A!important;border:1px solid #2C3850!important;color:#F4F6FB!important}
div[data-testid="stMetric"]{background:linear-gradient(145deg,#171F30,#111722)!important;border:1px solid #303B53!important;box-shadow:0 12px 28px #0005!important}
div[data-testid="stMetricLabel"]{color:#AEB9CC!important}div[data-testid="stMetricValue"]{color:#FFFFFF!important}div[data-testid="stMetricDelta"]{color:#7CE3C4!important}
div[data-testid="stVerticalBlockBorderWrapper"]>div,[data-testid="stExpander"], [data-testid="stDataFrame"]{background:#121925!important;border-color:#303B50!important;color:#EAF0FA!important}
.stButton>button,.stDownloadButton>button,div[data-testid="stFormSubmitButton"] button{background:linear-gradient(105deg,#FF806B,#F14F9C 58%,#8665F5)!important;color:#FFFFFF!important;border:0!important}
div[data-baseweb="select"]>div,div[data-baseweb="input"]>div,div[data-baseweb="textarea"]>div{background:#171F2E!important;border-color:#3A465E!important;color:#F4F6FB!important}
input,textarea{color:#F4F6FB!important} [data-testid="stDateInput"] input{background:#171F2E!important;color:#F4F6FB!important}
hr{border-color:#30394B!important}button[role="tab"]{color:#AEB8C9!important}button[role="tab"][aria-selected="true"]{color:#FF83B6!important;border-bottom-color:#FF5B9E!important}
[data-testid="stAlert"]{background:#192338!important;color:#F2F5FA!important;border:1px solid #34435D!important}
/* Persistent assistant stays fixed on every page */
div[data-testid="stPopover"]{position:fixed!important;right:24px!important;bottom:22px!important;z-index:99999!important}
div[data-testid="stPopover"]>button{background:linear-gradient(110deg,#1677E8,#168CEB 52%,#13B8E8)!important;color:#fff!important;border:1px solid #63B8FF66!important;box-shadow:0 12px 34px #168CEB66,0 0 0 5px #168CEB1F!important;font-size:.98rem!important;font-weight:900!important}
div[data-testid="stPopoverBody"]{width:min(440px,calc(100vw - 28px))!important;max-height:min(590px,calc(100vh - 92px))!important;overflow-y:auto!important;background:#0C1525!important;border:1px solid #2C4568!important;color:#F4F6FB!important;box-shadow:0 24px 70px #000A!important;border-radius:19px!important;padding:.55rem!important}
.cp-widget-head{background:linear-gradient(110deg,#1769C2 0%,#174C91 55%,#172E59 100%)!important;margin:-.1rem -.1rem .55rem!important;padding:17px 17px!important;border-radius:14px!important}
.cp-widget-title{font-size:1.02rem!important;letter-spacing:.01em!important}
.cp-widget-subtitle{font-size:.72rem!important;color:#D9E9FF!important}
.cp-welcome-card{background:#17263D!important;border-color:#2B4262!important;color:#E7F0FC!important;padding:17px!important;min-height:155px!important;display:flex!important;flex-direction:column!important;justify-content:center!important}
div[data-testid="stPopoverBody"] div[data-testid="stChatMessage"]{background:#17243A!important;border:1px solid #2D4260!important;color:#F4F6FB!important}
div[data-testid="stPopoverBody"] div[data-testid="stChatMessage"]{padding:14px 16px!important;margin-bottom:10px!important}
div[data-testid="stPopoverBody"] [data-testid="stVerticalBlock"]{gap:.55rem!important}
div[data-testid="stPopoverBody"] button[kind="secondary"]{border:1px solid #2F4D73!important;background:#14243B!important;color:#CFE3FF!important;border-radius:999px!important;font-size:.72rem!important}
div[data-testid="stPopoverBody"] div[data-testid="stForm"]{border-top:1px solid #263A57!important;padding-top:.55rem!important}
div[data-testid="stPopoverBody"] div[data-testid="stFormSubmitButton"] button{background:linear-gradient(120deg,#1677E8,#12A9E8)!important;border-radius:11px!important;min-height:2.65rem!important}
div[data-testid="stPopoverBody"] input{background:#101D31!important;border:1px solid #34557C!important;border-radius:11px!important;color:#F4F8FF!important}

div[data-testid="stPopoverBody"] [data-testid="stMarkdownContainer"] p{color:#E8EDF6!important}
@media(max-width:700px){div[data-testid="stPopover"]{right:12px!important;bottom:12px!important}div[data-testid="stPopoverBody"]{width:calc(100vw - 24px)!important;max-height:calc(100vh - 82px)!important}}
</style>
""", unsafe_allow_html=True)


# -----------------------------------------------------------------------------
# Data loading and validation
# -----------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def load_workbook(file_bytes: bytes) -> dict[str, pd.DataFrame]:
    excel = pd.ExcelFile(io.BytesIO(file_bytes))
    required_sheets = [
        "Student Survey", "Annual Investment", "Service Usage", "Complaints", "Campus Activities"
    ]
    missing = [name for name in required_sheets if name not in excel.sheet_names]
    if missing:
        raise ValueError("Workbook is missing required sheets: " + ", ".join(missing))

    data = {name: pd.read_excel(io.BytesIO(file_bytes), sheet_name=name) for name in required_sheets}
    for frame in data.values():
        if "Academic Year" in frame.columns:
            frame["Academic Year"] = frame["Academic Year"].astype(str)
        if "Month" in frame.columns:
            frame["Month"] = frame["Month"].astype(str)

    numeric_columns = {
        "Student Survey": list(SERVICE_RATING_COLS.values()) + [
            "Stress Level", "Sense of Belonging", "Placement Confidence", "Overall Satisfaction"
        ],
        "Annual Investment": ["Annual Investment (INR lakh)"],
        "Service Usage": ["Month No", "Value"],
        "Complaints": ["Month No", "Complaint Count", "Mean Resolution Time (hours)"],
        "Campus Activities": ["Month No", "Events Held", "Total Attendances"],
    }
    for sheet, columns in numeric_columns.items():
        for column in columns:
            if column in data[sheet].columns:
                data[sheet][column] = pd.to_numeric(data[sheet][column], errors="coerce")
    return data


def get_workbook_bytes(uploaded_file: Any = None) -> bytes:
    if uploaded_file is not None:
        return uploaded_file.getvalue()
    if not DEFAULT_WORKBOOK.exists():
        raise FileNotFoundError(
            f"Could not find {DEFAULT_WORKBOOK.name}. Place it in the same folder as app.py or upload it in the sidebar."
        )
    return DEFAULT_WORKBOOK.read_bytes()


def validate_data(data: dict[str, pd.DataFrame]) -> list[str]:
    issues: list[str] = []
    for name, frame in data.items():
        if frame.empty:
            issues.append(f"{name} contains no records.")
        if frame.isna().any().any():
            issues.append(f"{name} contains missing values; review before interpreting results.")
    years = set(data["Student Survey"]["Academic Year"].dropna().astype(str))
    if not {"2025", "2026"}.issubset(years):
        issues.append("Expected survey years 2025 and 2026 were not both found.")
    return issues


def safe_pct_change(old: float, new: float) -> float | None:
    if old == 0:
        return None
    return ((new - old) / abs(old)) * 100


def annual_kpis(data: dict[str, pd.DataFrame]) -> pd.DataFrame:
    inv = data["Annual Investment"].groupby("Academic Year", as_index=False)["Annual Investment (INR lakh)"].sum()
    com = data["Complaints"].groupby("Academic Year", as_index=False).agg(
        complaints=("Complaint Count", "sum"),
        mean_resolution=("Mean Resolution Time (hours)", "mean"),
    )
    survey = data["Student Survey"].groupby("Academic Year", as_index=False).agg(
        satisfaction=("Overall Satisfaction", "mean"),
        responses=("Respondent ID", "count"),
    )
    activities = data["Campus Activities"].groupby("Academic Year", as_index=False).agg(
        attendance=("Total Attendances", "sum"), events=("Events Held", "sum")
    )
    result = inv.merge(com, on="Academic Year").merge(survey, on="Academic Year").merge(activities, on="Academic Year")
    return result.sort_values("Academic Year")


def service_ratings(data: dict[str, pd.DataFrame]) -> pd.DataFrame:
    survey = data["Student Survey"]
    pieces = []
    for service, column in SERVICE_RATING_COLS.items():
        tmp = survey.groupby("Academic Year", as_index=False)[column].mean()
        tmp = tmp.rename(columns={column: "Average Rating"})
        tmp["Service Area"] = service
        pieces.append(tmp)
    return pd.concat(pieces, ignore_index=True)


def service_comparison(data: dict[str, pd.DataFrame]) -> pd.DataFrame:
    ratings = service_ratings(data).pivot(index="Service Area", columns="Academic Year", values="Average Rating")
    investments = data["Annual Investment"].pivot(index="Service Area", columns="Academic Year", values="Annual Investment (INR lakh)")
    complaints = data["Complaints"].groupby(["Service Area", "Academic Year"])["Complaint Count"].sum().unstack()
    resolution = data["Complaints"].groupby(["Service Area", "Academic Year"])["Mean Resolution Time (hours)"].mean().unstack()

    result = pd.DataFrame(index=ratings.index)
    for year in YEARS:
        result[f"Rating {year}"] = ratings[year] if year in ratings.columns else pd.NA
        result[f"Investment {year}"] = investments[year] if year in investments.columns else pd.NA
        result[f"Complaints {year}"] = complaints[year] if year in complaints.columns else pd.NA
        result[f"Resolution {year}"] = resolution[year] if year in resolution.columns else pd.NA
    return result.reset_index()


def fmt_number(value: float, decimals: int = 0) -> str:
    if pd.isna(value):
        return "—"
    return f"{value:,.{decimals}f}"


def plotly_dark(fig: go.Figure, height: int = 340) -> go.Figure:
    fig.update_layout(
        template="plotly_dark",
        colorway=["#F47762", "#7658D6", "#35BFD0", "#E84F9B", "#F2BE55", "#4E7CF6", "#58A77B"],
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, Arial, sans-serif", color="#E3EAF5", size=11),
        title_font=dict(color="#FFFFFF", size=14),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=12, r=12, t=48, b=12),
        height=height,
        hoverlabel=dict(bgcolor="#20212A", bordercolor="#E9A0A8", font_color="#FFFFFF"),
    )
    fig.update_xaxes(showgrid=False, linecolor="rgba(148,163,184,.18)", zeroline=False)
    fig.update_yaxes(gridcolor="rgba(148,163,184,.18)", zeroline=False)
    return fig


def page_header(eyebrow: str, title: str, subtitle: str) -> None:
    st.markdown(f'<div class="cp-eyebrow">{eyebrow}</div><div class="cp-page-title">{title}</div><div class="cp-subtitle">{subtitle}</div>', unsafe_allow_html=True)


def insight_box(title: str, body: str) -> None:
    st.markdown(
        f'<div class="cp-insight"><div class="cp-insight-title">✦ {title}</div><div class="cp-insight-body">{body}</div></div>',
        unsafe_allow_html=True,
    )


def add_filter_label(label: str) -> None:
    st.markdown(f'<div class="cp-small" style="font-weight:700;margin-bottom:4px">{label}</div>', unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# Report generation
# -----------------------------------------------------------------------------

def build_executive_pdf(data: dict[str, pd.DataFrame]) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

    kpis = annual_kpis(data).set_index("Academic Year")
    a, b = kpis.loc["2025"], kpis.loc["2026"]
    comp = service_comparison(data).set_index("Service Area")
    placement = comp.loc["Placement Support"]
    admin_complaints = float(comp.loc["Administration", "Complaints 2026"])
    admin_old = float(comp.loc["Administration", "Complaints 2025"])
    wifi = comp.loc["Campus Wi-Fi"]
    placement_res = data["Complaints"].query("`Service Area` == 'Placement Support'").groupby("Academic Year")["Mean Resolution Time (hours)"].mean()
    wifi_res = data["Complaints"].query("`Service Area` == 'Campus Wi-Fi'").groupby("Academic Year")["Mean Resolution Time (hours)"].mean()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=17*mm, leftMargin=17*mm, topMargin=16*mm, bottomMargin=16*mm)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="CPTitle", parent=styles["Title"], textColor=colors.HexColor("#10243A"), fontSize=23, leading=27, spaceAfter=5))
    styles.add(ParagraphStyle(name="CPSub", parent=styles["Normal"], textColor=colors.HexColor("#557087"), fontSize=9, leading=13, spaceAfter=12))
    styles.add(ParagraphStyle(name="CPHead", parent=styles["Heading2"], textColor=colors.HexColor("#0E776E"), fontSize=12, leading=15, spaceBefore=10, spaceAfter=5))
    styles.add(ParagraphStyle(name="CPBody", parent=styles["BodyText"], textColor=colors.HexColor("#26384A"), fontSize=9, leading=13, spaceAfter=5))
    story = [
        Paragraph("CAMPUSPULSE", styles["CPTitle"]),
        Paragraph("Campus Intelligence & Student Experience | Executive snapshot | 2025–2026", styles["CPSub"]),
    ]
    table_data = [
        ["Metric", "2025", "2026", "Change"],
        ["Annual investment", f"INR {a['Annual Investment (INR lakh)']:,.0f} lakh", f"INR {b['Annual Investment (INR lakh)']:,.0f} lakh", f"{safe_pct_change(a['Annual Investment (INR lakh)'], b['Annual Investment (INR lakh)']):+.1f}%"],
        ["Complaints", f"{a['complaints']:,.0f}", f"{b['complaints']:,.0f}", f"{safe_pct_change(a['complaints'], b['complaints']):+.1f}%"],
        ["Overall satisfaction", f"{a['satisfaction']:.2f}/5", f"{b['satisfaction']:.2f}/5", f"{b['satisfaction']-a['satisfaction']:+.2f} pts"],
        ["Event attendances", f"{a['attendance']:,.0f}", f"{b['attendance']:,.0f}", f"{safe_pct_change(a['attendance'], b['attendance']):+.1f}%"],
        ["Mean service-month resolution", f"{a['mean_resolution']:.1f} hrs", f"{b['mean_resolution']:.1f} hrs", f"{b['mean_resolution']-a['mean_resolution']:+.1f} hrs"],
    ]
    t = Table(table_data, colWidths=[57*mm, 35*mm, 35*mm, 35*mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#16334B")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("BACKGROUND", (0,1), (-1,-1), colors.HexColor("#F3F7FA")),
        ("TEXTCOLOR", (0,1), (-1,-1), colors.HexColor("#21364A")),
        ("GRID", (0,0), (-1,-1), .4, colors.HexColor("#D7E1E8")),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTNAME", (0,1), (0,-1), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), 8),
        ("TOPPADDING", (0,0), (-1,-1), 7), ("BOTTOMPADDING", (0,0), (-1,-1), 7),
    ]))
    story.extend([t, Paragraph("What the data is telling us", styles["CPHead"])])
    story.append(Paragraph(
        f"Annual investment increased by {safe_pct_change(a['Annual Investment (INR lakh)'], b['Annual Investment (INR lakh)']):.1f}%, while overall satisfaction moved only from {a['satisfaction']:.2f} to {b['satisfaction']:.2f} out of 5. This is an observed pattern, not proof that investment caused a satisfaction outcome.", styles["CPBody"]))
    story.append(Paragraph("Priority areas", styles["CPHead"]))
    story.append(Paragraph(
        f"- Placement Support: rating changed from {placement['Rating 2025']:.2f} to {placement['Rating 2026']:.2f}; complaints changed from {placement['Complaints 2025']:.0f} to {placement['Complaints 2026']:.0f}; mean resolution time increased from {placement_res['2025']:.1f} to {placement_res['2026']:.1f} hours.", styles["CPBody"]))
    story.append(Paragraph(
        f"- Administration: complaints changed from {admin_old:.0f} to {admin_complaints:.0f}; investigate ticket prioritisation and escalation.", styles["CPBody"]))
    story.append(Paragraph(
        f"- Campus Wi-Fi: rating improved from {wifi['Rating 2025']:.2f} to {wifi['Rating 2026']:.2f}, while mean resolution time increased from {wifi_res['2025']:.1f} to {wifi_res['2026']:.1f} hours.", styles["CPBody"]))
    story.append(Paragraph("Recommended management response", styles["CPHead"]))
    story.append(Paragraph(
        "1. Review Placement Support capacity, appointment access and complaint handling. 2. Examine Administration ticket allocation and escalation. 3. Preserve Wi-Fi improvements while addressing slower complaint resolution. 4. Investigate rising student stress and declining placement confidence through targeted student feedback.", styles["CPBody"]))
    story.append(Spacer(1, 5))
    story.append(Paragraph(
        "Data note: The workbook is synthetic. The 2025 and 2026 survey samples are independent, not longitudinal. Usage metrics have different units across services. Mean resolution figures are averages of service-month means, not complaint-weighted resolution times.", styles["CPSub"]))
    doc.build(story)
    return buffer.getvalue()

# -----------------------------------------------------------------------------
# Chatbot: deterministic dashboard actions + optional Gemini analysis
# -----------------------------------------------------------------------------

def build_ai_context(data: dict[str, pd.DataFrame]) -> str:
    kpis = annual_kpis(data).round(3).to_dict(orient="records")
    compare = service_comparison(data).round(3).to_dict(orient="records")
    student = data["Student Survey"].groupby("Academic Year").agg(
        stress=("Stress Level", "mean"), belonging=("Sense of Belonging", "mean"),
        confidence=("Placement Confidence", "mean"), satisfaction=("Overall Satisfaction", "mean")
    ).round(3).to_dict(orient="index")
    activities = data["Campus Activities"].groupby(["Academic Year", "Activity Type"])["Total Attendances"].sum().unstack(fill_value=0).to_dict(orient="index")
    return json.dumps({"annual_kpis": kpis, "service_comparison": compare, "student_wellbeing": student, "activity_attendance": activities}, default=str)


def route_local_action(prompt: str) -> dict[str, Any] | None:
    text = prompt.lower().strip()
    action: dict[str, Any] = {}
    if any(word in text for word in ["student experience", "student survey", "student voice", "well-being", "wellbeing"]):
        action.update(page="Student Experience", message="Opened Student Experience. You can explore programme, residence and study-year differences.")
    elif any(word in text for word in ["campus life", "event attendance", "sports attendance", "activity trend", "activities"]):
        action.update(page="Campus Life", message="Opened Campus Life. The activity charts are ready to explore.")
    elif any(word in text for word in ["placement support", "placement service"]):
        action.update(page="Service Performance", service="Placement Support", message="Opened Service Performance with Placement Support selected.")
    elif any(word in text for word in ["wifi", "wi-fi"]):
        action.update(page="Service Performance", service="Campus Wi-Fi", message="Opened Service Performance with Campus Wi-Fi selected.")
    elif "administration" in text and any(w in text for w in ["show", "open", "focus", "filter", "service"]):
        action.update(page="Service Performance", service="Administration", message="Opened Service Performance with Administration selected.")
    elif any(word in text for word in ["service performance", "complaint trend", "complaints trend", "service comparison"]):
        action.update(page="Service Performance", chart="complaints", message="Opened Service Performance. Complaint trends and service comparisons are ready.")
    elif any(word in text for word in ["executive overview", "overview", "home page"]):
        action.update(page="Executive Overview", message="Returned to the Executive Overview.")

    if any(word in text for word in ["generate report", "download report", "executive summary", "pdf report"]):
        action.update(page="Settings & Downloads", message="The executive summary PDF is available in the Management Report section below.")

    year_match = re.search(r"\b(2025|2026)\b", text)
    if year_match and any(w in text for w in ["show", "filter", "only", "focus", "select", "set"]):
        action["year"] = year_match.group(1)
        action["message"] = action.get("message", "") + f" Focus year set to {year_match.group(1)}."
    if "both years" in text or "compare years" in text or "year-on-year" in text or "year on year" in text:
        action["year"] = "Both years"
        action["message"] = action.get("message", "") + " Comparison mode selected."
    return action or None


def local_answer(prompt: str, data: dict[str, pd.DataFrame]) -> str:
    text = prompt.lower()
    kpis = annual_kpis(data).set_index("Academic Year")
    y25, y26 = kpis.loc["2025"], kpis.loc["2026"]
    service = service_comparison(data).set_index("Service Area")

    if "lowest" in text or "bottom" in text or "worst" in text:
        low = service.sort_values("Rating 2026").head(5)["Rating 2026"]
        return "The five lowest-rated services in 2026 are: " + "; ".join([f"{name} ({value:.2f}/5)" for name, value in low.items()]) + ". Cafeteria and Campus Wi-Fi are the two lowest."
    if "top" in text or "highest" in text or "best rated" in text:
        top = service.sort_values("Rating 2026", ascending=False).head(5)["Rating 2026"]
        return "The five highest-rated services in 2026 are: " + "; ".join([f"{name} ({value:.2f}/5)" for name, value in top.items()]) + "."
    if "placement" in text:
        r = service.loc["Placement Support"]
        pct = safe_pct_change(r["Complaints 2025"], r["Complaints 2026"])
        return (f"Placement Support is a priority for investigation. Its rating fell from {r['Rating 2025']:.2f} to {r['Rating 2026']:.2f} (−{r['Rating 2025']-r['Rating 2026']:.2f} points). "
                f"Complaints increased from {r['Complaints 2025']:.0f} to {r['Complaints 2026']:.0f} ({pct:+.1f}%). Mean resolution time also increased from 58.8 to 71.9 hours. "
                "Review service capacity, appointment access and complaint handling; the workbook does not establish the cause.")
    if "wifi" in text or "wi-fi" in text:
        r = service.loc["Campus Wi-Fi"]
        return (f"Campus Wi-Fi shows a mixed but improving picture: its rating rose from {r['Rating 2025']:.2f} to {r['Rating 2026']:.2f}, and complaints declined from {r['Complaints 2025']:.0f} to {r['Complaints 2026']:.0f}. "
                "However, mean resolution time increased from 22.2 to 32.8 hours, so response speed remains an improvement area.")
    if "administration" in text:
        r = service.loc["Administration"]
        return (f"Administration complaints increased from {r['Complaints 2025']:.0f} to {r['Complaints 2026']:.0f}, and mean resolution time rose from 70.9 to 84.7 hours. "
                f"The 2026 service rating was {r['Rating 2026']:.2f}/5. Review ticket allocation, prioritisation and escalation paths.")
    if "stress" in text or "belonging" in text or "confidence" in text or "wellbeing" in text or "well-being" in text:
        s = data["Student Survey"].groupby("Academic Year")[["Stress Level", "Sense of Belonging", "Placement Confidence"]].mean()
        return (f"From 2025 to 2026, average stress increased from {s.loc['2025','Stress Level']:.2f} to {s.loc['2026','Stress Level']:.2f}; "
                f"belonging moved from {s.loc['2025','Sense of Belonging']:.2f} to {s.loc['2026','Sense of Belonging']:.2f}; "
                f"placement confidence moved from {s.loc['2025','Placement Confidence']:.2f} to {s.loc['2026','Placement Confidence']:.2f}. "
                "These are independent survey samples, so they describe differences between samples, not changes in the same students.")
    if "investment" in text or "spending" in text or "budget" in text:
        growth = safe_pct_change(y25["Annual Investment (INR lakh)"], y26["Annual Investment (INR lakh)"])
        return (f"Total annual investment increased from ₹{y25['Annual Investment (INR lakh)']:.0f} lakh in 2025 to ₹{y26['Annual Investment (INR lakh)']:.0f} lakh in 2026 ({growth:+.1f}%). "
                f"Overall satisfaction moved only from {y25['satisfaction']:.2f} to {y26['satisfaction']:.2f}/5. This is a comparison, not evidence that spending caused the satisfaction result.")
    if "complaint" in text or "resolution" in text:
        return (f"Total complaints fell from {y25['complaints']:,.0f} in 2025 to {y26['complaints']:,.0f} in 2026 ({safe_pct_change(y25['complaints'],y26['complaints']):+.1f}%). "
                f"However, the unweighted mean of service-month resolution times increased from {y25['mean_resolution']:.1f} to {y26['mean_resolution']:.1f} hours. Both indicators should be monitored together.")
    if "report" in text or "executive summary" in text or "pdf" in text:
        return ("The CampusPulse executive summary covers year-on-year investment, complaints, overall satisfaction, event attendance, mean resolution time and the priority service areas. "
                "The downloadable PDF is available in the Management Report section on this page.")
    if "recommend" in text or "management" in text or "action" in text or "priority" in text or "investigate" in text:
        return ("Three management priorities stand out: (1) investigate Placement Support capacity and complaint handling; "
                "(2) review Administration ticket allocation and escalation; (3) respond to rising stress and declining placement confidence with targeted student feedback. "
                "Wi-Fi is a positive example, although its resolution time also needs attention.")
    return (f"I can help explore CampusPulse. The main finding is that investment rose {safe_pct_change(y25['Annual Investment (INR lakh)'], y26['Annual Investment (INR lakh)']):.1f}% while overall satisfaction remained almost flat at {y26['satisfaction']:.2f}/5 in 2026. "
            "Try asking about Placement Support, Administration, Wi-Fi, complaints, student well-being or campus activities. You can also ask me to open a dashboard page or change the year focus.")



GEMINI_MODEL = "gemini-2.5-flash"
OPENAI_MODEL = "gpt-4.1-mini"
AI_PROVIDER_OPTIONS = ["Google Gemini", "OpenAI", "Local CampusPulse"]


def get_secret_value(name: str) -> str | None:
    """Read a secret from Streamlit secrets first, then environment variables."""
    value = None
    try:
        value = st.secrets.get(name, None)
    except Exception:
        value = None
    value = value or os.getenv(name)
    return str(value).strip() if value else None


def get_provider_api_key(provider: str) -> str | None:
    if provider == "Google Gemini":
        return get_secret_value("GEMINI_API_KEY")
    if provider == "OpenAI":
        return get_secret_value("OPENAI_API_KEY")
    return None


def get_default_ai_provider() -> str:
    configured = (get_secret_value("AI_PROVIDER") or "").strip().lower()
    if configured in {"gemini", "google gemini"}:
        return "Google Gemini"
    if configured == "openai":
        return "OpenAI"
    if configured in {"local", "local campuspulse"}:
        return "Local CampusPulse"
    if get_provider_api_key("Google Gemini"):
        return "Google Gemini"
    if get_provider_api_key("OpenAI"):
        return "OpenAI"
    return "Local CampusPulse"


def get_connection_state(provider: str) -> dict[str, Any] | None:
    return st.session_state.get(f"ai_connection_{provider}")


def provider_status(provider: str) -> tuple[str, str, str]:
    """Return (label, detail, kind); never treat key presence as a verified connection."""
    if provider == "Local CampusPulse":
        return "LOCAL MODE · NO EXTERNAL API", "The built-in CampusPulse analyst is active. Gemini/OpenAI is not generating these replies.", "info"
    if not get_provider_api_key(provider):
        return "API KEY MISSING", f"No {provider} key was found in Streamlit secrets or environment variables.", "error"
    state = get_connection_state(provider)
    if not state:
        return "KEY FOUND · NOT TESTED", "A key is configured, but the API connection has not yet been verified.", "warning"
    if state.get("ok"):
        checked = state.get("checked_at", "")
        return "CONNECTED · VERIFIED", f"The API replied successfully. Last checked: {checked}.", "success"
    checked = state.get("checked_at", "")
    detail = state.get("detail", "The connection test failed.")
    return "CONNECTION FAILED", f"{detail} Last checked: {checked}.", "error"


def connection_status_answer(prompt: str) -> tuple[str, str] | None:
    """Answer API status questions from the app's real key/test state, not from the LLM."""
    text = prompt.lower()
    asks_status = any(word in text for word in ["connected", "connection", "api key", "key present", "working", "online", "status"])
    if not asks_status:
        return None

    target = None
    if "gemini" in text:
        target = "Google Gemini"
    elif "openai" in text or "gpt" in text:
        target = "OpenAI"
    elif "api" in text or "provider" in text:
        target = st.session_state.get("ai_provider", get_default_ai_provider())
    if target is None:
        return None

    label, detail, kind = provider_status(target)
    if target == "Local CampusPulse":
        answer = "CampusPulse is currently using its built-in local analysis engine. No external AI API is being called."
    elif label == "API KEY MISSING":
        answer = (f"{target} is **not connected**. CampusPulse cannot detect its API key. "
                  "Check that `.streamlit/secrets.toml` is inside the same project folder as `app.py`, "
                  "and that the key name is correct.")
    elif label == "KEY FOUND · NOT TESTED":
        answer = (f"CampusPulse has detected your {target} API key, but the connection has **not been verified yet**. "
                  "Use **Test connection** in the sidebar to send a real test request.")
    elif label == "CONNECTED · VERIFIED":
        answer = f"Yes. **{target} is connected and verified.** The provider successfully responded to the last connection test."
    else:
        answer = f"{target} is **not currently verified**. {detail}"
    return answer, "CampusPulse Connection Monitor"


def _record_connection(provider: str, ok: bool, detail: str) -> None:
    from datetime import datetime
    st.session_state[f"ai_connection_{provider}"] = {
        "ok": bool(ok),
        "detail": detail,
        "checked_at": datetime.now().astimezone().strftime("%d %b %Y, %I:%M:%S %p %Z"),
    }


def _gemini_text_request(api_key: str, prompt: str) -> str:
    from google import genai
    client = genai.Client(api_key=api_key)
    response = client.interactions.create(model=GEMINI_MODEL, input=prompt)
    output = getattr(response, "output_text", None)
    if not output:
        raise RuntimeError("Gemini returned an empty response.")
    return str(output).strip()


def _openai_text_request(api_key: str, instructions: str, user_input: str, max_output_tokens: int = 850) -> str:
    from openai import OpenAI
    client = OpenAI(api_key=api_key, timeout=35.0, max_retries=1)
    response = client.responses.create(
        model=OPENAI_MODEL,
        instructions=instructions,
        input=user_input,
        max_output_tokens=max_output_tokens,
    )
    output = getattr(response, "output_text", None)
    if not output:
        raise RuntimeError("OpenAI returned an empty response.")
    return str(output).strip()


def test_ai_connection(provider: str) -> tuple[bool, str]:
    """Make a real, small request so the UI can distinguish configured from connected."""
    if provider == "Local CampusPulse":
        return True, "The built-in CampusPulse analysis engine is ready."
    api_key = get_provider_api_key(provider)
    if not api_key:
        _record_connection(provider, False, "API key not found. Check .streamlit/secrets.toml.")
        return False, "API key not found. Check .streamlit/secrets.toml."
    try:
        if provider == "Google Gemini":
            reply = _gemini_text_request(api_key, "Reply with exactly: CAMPUSPULSE_OK")
        elif provider == "OpenAI":
            reply = _openai_text_request(
                api_key,
                "You are performing a connection test. Reply with exactly the requested text.",
                "Reply with exactly: CAMPUSPULSE_OK",
                max_output_tokens=20,
            )
        else:
            raise ValueError("Unsupported AI provider.")
        if not reply:
            raise RuntimeError("The provider returned an empty reply.")
        _record_connection(provider, True, "Connection test passed.")
        return True, f"Connection successful. {provider} is responding."
    except Exception as exc:
        # Keep diagnostic details useful without ever displaying credentials.
        err_name = type(exc).__name__
        safe_detail = {
            "AuthenticationError": "The API rejected the key. Check that it is correct and active.",
            "PermissionDeniedError": "The key does not have permission to use this model or project.",
            "RateLimitError": "The provider rate limit or available quota was reached.",
            "APIConnectionError": "Could not reach the provider. Check your internet connection.",
            "Timeout": "The provider did not respond before the request timed out.",
            "APITimeoutError": "The provider did not respond before the request timed out.",
        }.get(err_name, f"Connection test failed ({err_name}). Check provider access, model availability and quota.")
        _record_connection(provider, False, safe_detail)
        return False, safe_detail


def build_ai_instructions(data: dict[str, pd.DataFrame]) -> str:
    context = build_ai_context(data)
    return (
        "You are CampusPulse Copilot, an evidence-based campus business analyst. "
        "Use only the supplied aggregate workbook context. Do not invent figures, explanations or causes. "
        "Distinguish association from causation. State that 2025 and 2026 student survey samples are independent. "
        "Usage measures have different units by service and must not be summed across services. "
        "Mean resolution hours are unweighted averages of monthly service means, not complaint-weighted case-level averages. "
        "The workbook is synthetic. Be concise and structure answers with: Finding, Evidence, What it may mean, Recommended action. "
        "When evidence is insufficient, say so. Never claim that a recommendation is proven to work.\n\n"
        f"WORKBOOK AGGREGATES (source of truth):\n{context}"
    )


def generate_ai_answer(
    prompt: str,
    data: dict[str, pd.DataFrame],
    provider: str,
    recent_messages: list[dict[str, str]] | None = None,
) -> tuple[str, str, str | None]:
    """Return answer, source label, and optional warning. Local analytics is the safe fallback."""
    if provider == "Local CampusPulse":
        return local_answer(prompt, data), "CampusPulse Local Engine", None

    api_key = get_provider_api_key(provider)
    if not api_key:
        warning = f"{provider} API key is missing. I answered using the built-in CampusPulse analysis instead."
        return local_answer(prompt, data), "CampusPulse Local Engine", warning

    instructions = build_ai_instructions(data)
    history_lines: list[str] = []
    for item in (recent_messages or [])[-6:]:
        role = "User" if item.get("role") == "user" else "CampusPulse"
        content = str(item.get("content", "")).strip()
        if content:
            history_lines.append(f"{role}: {content[:1200]}")
    history = "\n".join(history_lines)
    user_input = (f"Recent conversation:\n{history}\n\n" if history else "") + f"Current question: {prompt}"

    try:
        if provider == "Google Gemini":
            full_prompt = instructions + "\n\n" + user_input
            answer = _gemini_text_request(api_key, full_prompt)
        elif provider == "OpenAI":
            answer = _openai_text_request(api_key, instructions, user_input)
        else:
            return local_answer(prompt, data), "CampusPulse Local Engine", "Unsupported provider selected; using local analysis."
        _record_connection(provider, True, "API request succeeded.")
        return answer, f"{provider} · {GEMINI_MODEL if provider == 'Google Gemini' else OPENAI_MODEL}", None
    except Exception as exc:
        err_name = type(exc).__name__
        safe_detail = {
            "AuthenticationError": "The API rejected the key. Check that it is correct and active.",
            "PermissionDeniedError": "The key does not have permission to use this model or project.",
            "RateLimitError": "The provider rate limit or available quota was reached.",
            "APIConnectionError": "Could not reach the provider. Check your internet connection.",
            "Timeout": "The provider did not respond before the request timed out.",
            "APITimeoutError": "The provider did not respond before the request timed out.",
        }.get(err_name, f"The provider request failed ({err_name}). Check model access and available quota.")
        _record_connection(provider, False, safe_detail)
        warning = f"{provider} could not respond: {safe_detail} I used the built-in CampusPulse analysis instead."
        return local_answer(prompt, data), "CampusPulse Local Engine", warning

# -----------------------------------------------------------------------------
# Page implementations
# -----------------------------------------------------------------------------

def render_overview(data: dict[str, pd.DataFrame]) -> None:
    page_header("CAMPUS INTELLIGENCE / 01", "Executive Overview", "A management-level snapshot of investment, student experience, service pressure and campus engagement.")
    kpis = annual_kpis(data).set_index("Academic Year")
    a, b = kpis.loc["2025"], kpis.loc["2026"]
    metrics = [
        (f"₹{b['Annual Investment (INR lakh)']:,.0f} L", "Annual investment · 2026", f"{safe_pct_change(a['Annual Investment (INR lakh)'],b['Annual Investment (INR lakh)']):+.1f}% vs 2025"),
        (f"{b['complaints']:,.0f}", "Complaints · 2026", f"{safe_pct_change(a['complaints'],b['complaints']):+.1f}% vs 2025"),
        (f"{b['satisfaction']:.2f} / 5", "Overall satisfaction · 2026", f"{b['satisfaction']-a['satisfaction']:+.2f} points vs 2025"),
        (f"{b['attendance']:,.0f}", "Event attendances · 2026", f"{safe_pct_change(a['attendance'],b['attendance']):+.1f}% vs 2025"),
    ]
    cols = st.columns(4)
    for col, (value, label, delta) in zip(cols, metrics):
        with col:
            st.metric(label, value, delta)

    st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
    insight_box(
        "The central story: spending is rising faster than satisfaction",
        f"Investment increased from INR {a['Annual Investment (INR lakh)']:.0f} lakh to INR {b['Annual Investment (INR lakh)']:.0f} lakh ({safe_pct_change(a['Annual Investment (INR lakh)'],b['Annual Investment (INR lakh)']):+.1f}%), while overall satisfaction changed by only {b['satisfaction']-a['satisfaction']:+.2f} points. Treat this as a signal for investigation, not proof of a causal relationship."
    )

    c1, c2 = st.columns([1.05, 1])
    with c1:
        st.markdown('<div class="cp-section">Investment by service area</div>', unsafe_allow_html=True)
        inv = data["Annual Investment"].copy()
        fig = px.bar(inv, x="Service Area", y="Annual Investment (INR lakh)", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"}, labels={"Annual Investment (INR lakh)":"Investment (₹ lakh)"})
        fig.update_layout(xaxis_tickangle=-28)
        st.plotly_chart(plotly_dark(fig, 350), use_container_width=True)
    with c2:
        st.markdown('<div class="cp-section">Student satisfaction by service</div>', unsafe_allow_html=True)
        rating = service_ratings(data)
        fig = px.bar(rating, x="Average Rating", y="Service Area", color="Academic Year", barmode="group", orientation="h", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"}, range_x=[0,5], labels={"Average Rating":"Average rating / 5"})
        fig.update_layout(yaxis={"categoryorder":"array", "categoryarray":RATING_ORDER})
        st.plotly_chart(plotly_dark(fig, 350), use_container_width=True)

    c3, c4 = st.columns(2)
    with c3:
        st.markdown('<div class="cp-section">Complaints by service</div>', unsafe_allow_html=True)
        comp = data["Complaints"].groupby(["Academic Year", "Service Area"], as_index=False)["Complaint Count"].sum()
        fig = px.bar(comp, x="Service Area", y="Complaint Count", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_layout(xaxis_tickangle=-28)
        st.plotly_chart(plotly_dark(fig, 315), use_container_width=True)
    with c4:
        st.markdown('<div class="cp-section">Annual engagement</div>', unsafe_allow_html=True)
        act = data["Campus Activities"].groupby("Academic Year", as_index=False).agg(Attendances=("Total Attendances","sum"), Events=("Events Held","sum"))
        fig = go.Figure()
        fig.add_trace(go.Bar(x=act["Academic Year"], y=act["Attendances"], name="Attendances", marker_color="#F47762"))
        fig.add_trace(go.Scatter(x=act["Academic Year"], y=act["Events"], name="Events held", mode="lines+markers", yaxis="y2", line=dict(color="#7658D6", width=3)))
        fig.update_layout(yaxis_title="Attendances", yaxis2=dict(title="Events held", overlaying="y", side="right", showgrid=False))
        st.plotly_chart(plotly_dark(fig, 315), use_container_width=True)

    st.markdown("<div class='cp-section'>Management signals</div>", unsafe_allow_html=True)
    left, right = st.columns(2)
    with left:
        insight_box("Investigate Placement Support", "Its student rating fell, complaints rose and mean resolution time increased. Review capacity, appointment access and issue handling.")
    with right:
        insight_box("Preserve Wi-Fi progress", "Student ratings improved and complaints declined, but mean resolution time increased. Retain service improvements while addressing response speed.")


def render_student_experience(data: dict[str, pd.DataFrame]) -> None:
    page_header("STUDENT VOICE / 02", "Student Experience", "Explore how satisfaction and well-being differ across programmes, residence types and academic years.")
    survey = data["Student Survey"].copy()
    with st.container(border=True):
        f1, f2, f3, f4 = st.columns(4)
        with f1:
            years = st.multiselect("Academic year", YEARS, default=YEARS, key="survey_years")
        with f2:
            programmes = sorted(survey["Programme"].dropna().unique().tolist())
            selected_programmes = st.multiselect("Programme", programmes, default=programmes, key="survey_programmes")
        with f3:
            residences = sorted(survey["Residence"].dropna().unique().tolist())
            selected_residences = st.multiselect("Residence", residences, default=residences, key="survey_residences")
        with f4:
            study_years = sorted(survey["Year of Study"].dropna().unique().tolist())
            selected_study = st.multiselect("Year of study", study_years, default=study_years, key="survey_study_years")
    filtered = survey[
        survey["Academic Year"].isin(years)
        & survey["Programme"].isin(selected_programmes)
        & survey["Residence"].isin(selected_residences)
        & survey["Year of Study"].isin(selected_study)
    ]
    if filtered.empty:
        st.warning("No records match the selected filters. Select at least one option in each filter.")
        return
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Survey responses", f"{len(filtered):,}")
    m2.metric("Overall satisfaction", f"{filtered['Overall Satisfaction'].mean():.2f} / 5")
    m3.metric("Average stress", f"{filtered['Stress Level'].mean():.2f} / 5")
    m4.metric("Placement confidence", f"{filtered['Placement Confidence'].mean():.2f} / 5")

    long_parts = []
    for service, column in SERVICE_RATING_COLS.items():
        temp = filtered.groupby("Academic Year", as_index=False)[column].mean().rename(columns={column:"Average Rating"})
        temp["Service Area"] = service
        long_parts.append(temp)
    rating = pd.concat(long_parts, ignore_index=True)
    a, b = st.columns([1.15, 1])
    with a:
        st.markdown('<div class="cp-section">Average rating by service</div>', unsafe_allow_html=True)
        fig = px.bar(rating, x="Average Rating", y="Service Area", color="Academic Year", barmode="group", orientation="h", range_x=[0,5], color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        st.plotly_chart(plotly_dark(fig, 390), use_container_width=True)
    with b:
        st.markdown('<div class="cp-section">Student well-being indicators</div>', unsafe_allow_html=True)
        well_cols = ["Stress Level", "Sense of Belonging", "Placement Confidence"]
        well = filtered.groupby("Academic Year", as_index=False)[well_cols].mean().melt(id_vars="Academic Year", var_name="Indicator", value_name="Average score")
        fig = px.bar(well, x="Indicator", y="Average score", color="Academic Year", barmode="group", range_y=[0,5], color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_layout(xaxis_tickangle=-15)
        st.plotly_chart(plotly_dark(fig, 390), use_container_width=True)

    a, b = st.columns(2)
    with a:
        st.markdown('<div class="cp-section">Overall satisfaction distribution</div>', unsafe_allow_html=True)
        dist = filtered.groupby(["Academic Year", "Overall Satisfaction"]).size().reset_index(name="Responses")
        fig = px.bar(dist, x="Overall Satisfaction", y="Responses", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_xaxes(dtick=1)
        st.plotly_chart(plotly_dark(fig, 310), use_container_width=True)
    with b:
        st.markdown('<div class="cp-section">Programme comparison</div>', unsafe_allow_html=True)
        prog = filtered.groupby(["Academic Year", "Programme"], as_index=False).agg(
            Satisfaction=("Overall Satisfaction","mean"), Stress=("Stress Level","mean"), Responses=("Respondent ID","count")
        )
        fig = px.bar(prog, x="Programme", y="Satisfaction", color="Academic Year", barmode="group", range_y=[0,5], color_discrete_map={"2025":"#7658D6", "2026":"#F47762"}, hover_data=["Stress","Responses"])
        st.plotly_chart(plotly_dark(fig, 310), use_container_width=True)

    insight_box("How to interpret this page", "The year comparison uses independent survey samples, not repeat observations of the same students. Segment differences can highlight where to investigate, but should not be treated as proof of why a student feels a certain way.")
    with st.expander("Explore the filtered survey records"):
        st.dataframe(filtered, use_container_width=True, hide_index=True)
        st.download_button("Download filtered survey CSV", filtered.to_csv(index=False).encode("utf-8"), file_name="campuspulse_filtered_survey.csv", mime="text/csv")


def render_service_performance(data: dict[str, pd.DataFrame]) -> None:
    page_header("SERVICE OPERATIONS / 03", "Service Performance", "Connect investment, demand, complaints, resolution time and student ratings for each service area.")
    service_options = ["All services"] + sorted(data["Complaints"]["Service Area"].unique().tolist())
    with st.container(border=True):
        f1, f2, f3 = st.columns([1,1,1.2])
        with f1:
            selected_service = st.selectbox("Service area", service_options, index=0, key="service_focus")
        with f2:
            year_mode = st.selectbox("Time comparison", ["Both years", "2025 only", "2026 only"], key="service_year_mode")
        with f3:
            usage_service_options = sorted(data["Service Usage"]["Service Area"].unique().tolist())
            usage_service = st.selectbox("Monthly usage metric", usage_service_options, index=usage_service_options.index("Placement Support"), key="usage_focus")
    years = YEARS if year_mode == "Both years" else (["2025"] if year_mode == "2025 only" else ["2026"])
    comp = service_comparison(data)
    filtered_comp = comp if selected_service == "All services" else comp[comp["Service Area"] == selected_service]

    if selected_service == "All services":
        total = data["Complaints"][data["Complaints"]["Academic Year"].isin(years)]["Complaint Count"].sum()
        inv = data["Annual Investment"][data["Annual Investment"]["Academic Year"].isin(years)]["Annual Investment (INR lakh)"].sum()
        res = data["Complaints"][data["Complaints"]["Academic Year"].isin(years)]["Mean Resolution Time (hours)"].mean()
        responses = data["Student Survey"][data["Student Survey"]["Academic Year"].isin(years)]["Overall Satisfaction"].mean()
    else:
        c = data["Complaints"][(data["Complaints"]["Service Area"] == selected_service) & data["Complaints"]["Academic Year"].isin(years)]
        i = data["Annual Investment"][(data["Annual Investment"]["Service Area"] == selected_service) & data["Annual Investment"]["Academic Year"].isin(years)]
        total = c["Complaint Count"].sum(); inv = i["Annual Investment (INR lakh)"].sum()
        res = c["Mean Resolution Time (hours)"].mean()
        col = SERVICE_RATING_COLS.get(selected_service)
        responses = data["Student Survey"].groupby("Academic Year")[col].mean().reindex(years).mean() if col else float("nan")
    k1,k2,k3,k4 = st.columns(4)
    k1.metric("Investment in selection", f"₹{inv:,.0f} L")
    k2.metric("Complaints in selection", f"{total:,.0f}")
    k3.metric("Mean resolution", f"{res:.1f} hrs")
    k4.metric("Student rating", f"{responses:.2f} / 5" if pd.notna(responses) else "N/A")

    c1,c2 = st.columns([1.05,1])
    with c1:
        st.markdown('<div class="cp-section">Complaints by service area</div>', unsafe_allow_html=True)
        c = data["Complaints"][data["Complaints"]["Academic Year"].isin(years)]
        if selected_service != "All services": c = c[c["Service Area"] == selected_service]
        chart_data = c.groupby(["Academic Year","Service Area"], as_index=False)["Complaint Count"].sum()
        fig = px.bar(chart_data, x="Service Area", y="Complaint Count", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_layout(xaxis_tickangle=-25)
        st.plotly_chart(plotly_dark(fig, 350), use_container_width=True)
    with c2:
        st.markdown('<div class="cp-section">Monthly complaint trend</div>', unsafe_allow_html=True)
        month_data = data["Complaints"][data["Complaints"]["Academic Year"].isin(years)]
        if selected_service != "All services": month_data = month_data[month_data["Service Area"] == selected_service]
        month_data = month_data.groupby(["Month","Academic Year"], as_index=False)["Complaint Count"].sum().sort_values("Month")
        fig = px.line(month_data, x="Month", y="Complaint Count", color="Academic Year", markers=True, color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_layout(xaxis_tickangle=-35)
        st.plotly_chart(plotly_dark(fig, 350), use_container_width=True)

    c1,c2 = st.columns(2)
    with c1:
        st.markdown(f'<div class="cp-section">Monthly usage · {usage_service}</div>', unsafe_allow_html=True)
        use = data["Service Usage"][(data["Service Usage"]["Service Area"] == usage_service) & data["Service Usage"]["Academic Year"].isin(years)].sort_values("Month")
        fig = px.line(use, x="Month", y="Value", color="Academic Year", markers=True, color_discrete_map={"2025":"#7658D6", "2026":"#F47762"}, hover_data=["Usage Metric"])
        metric_name = use["Usage Metric"].iloc[0] if not use.empty else "Usage"
        fig.update_layout(yaxis_title=metric_name, xaxis_tickangle=-35)
        st.plotly_chart(plotly_dark(fig, 325), use_container_width=True)
    with c2:
        st.markdown('<div class="cp-section">Investment change vs rating change</div>', unsafe_allow_html=True)
        scatter = comp.copy()
        scatter["Investment change (%)"] = scatter.apply(lambda r: safe_pct_change(r["Investment 2025"],r["Investment 2026"]), axis=1)
        scatter["Rating change (points)"] = scatter["Rating 2026"] - scatter["Rating 2025"]
        if selected_service != "All services": scatter = scatter[scatter["Service Area"] == selected_service]
        fig = px.scatter(scatter, x="Investment change (%)", y="Rating change (points)", text="Service Area", size="Complaints 2026", color="Rating change (points)", color_continuous_scale=["#F47762","#F2BE55","#58A77B"], hover_data=["Investment 2025","Investment 2026","Rating 2025","Rating 2026"])
        fig.add_hline(y=0, line_dash="dot", line_color="#8295aa")
        fig.update_traces(textposition="top center")
        st.plotly_chart(plotly_dark(fig, 325), use_container_width=True)

    st.markdown('<div class="cp-section">Monthly mean complaint resolution time</div>', unsafe_allow_html=True)
    resolution_data = data["Complaints"][data["Complaints"]["Academic Year"].isin(years)].copy()
    if selected_service != "All services":
        resolution_data = resolution_data[resolution_data["Service Area"] == selected_service]
    resolution_monthly = resolution_data.groupby(["Month", "Academic Year"], as_index=False)["Mean Resolution Time (hours)"].mean().sort_values("Month")
    resolution_fig = px.line(resolution_monthly, x="Month", y="Mean Resolution Time (hours)", color="Academic Year", markers=True, color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
    resolution_fig.update_layout(xaxis_tickangle=-35, yaxis_title="Mean resolution time (hours)")
    st.plotly_chart(plotly_dark(resolution_fig, 320), use_container_width=True)

    with st.expander("Service-level comparison table"):
        table = filtered_comp.copy()
        st.dataframe(table.round(2), use_container_width=True, hide_index=True)
        st.download_button("Download service comparison CSV", table.to_csv(index=False).encode("utf-8"), file_name="campuspulse_service_comparison.csv", mime="text/csv")


def render_campus_life(data: dict[str, pd.DataFrame]) -> None:
    page_header("CAMPUS ENGAGEMENT / 04", "Campus Life", "Understand how event volume, attendance and participation patterns are changing across activity categories.")
    activities = data["Campus Activities"].copy()
    with st.container(border=True):
        f1, f2 = st.columns(2)
        with f1:
            years = st.multiselect("Academic year", YEARS, default=YEARS, key="activity_years")
        with f2:
            types = sorted(activities["Activity Type"].dropna().unique().tolist())
            selected_types = st.multiselect("Activity category", types, default=types, key="activity_types")
    filtered = activities[activities["Academic Year"].isin(years) & activities["Activity Type"].isin(selected_types)]
    if filtered.empty:
        st.warning("No activities match the selected filters.")
        return
    summary = filtered.groupby("Academic Year", as_index=False).agg(
        Events=("Events Held","sum"), Attendances=("Total Attendances","sum")
    )
    summary["Attendance per event"] = summary["Attendances"] / summary["Events"].replace(0,pd.NA)
    latest = summary.sort_values("Academic Year").iloc[-1]
    k1,k2,k3,k4 = st.columns(4)
    k1.metric("Events held", f"{latest['Events']:,.0f}")
    k2.metric("Total attendances", f"{latest['Attendances']:,.0f}")
    k3.metric("Attendances per event", f"{latest['Attendance per event']:.1f}")
    k4.metric("Activity categories", f"{filtered['Activity Type'].nunique()}")

    c1,c2 = st.columns(2)
    with c1:
        st.markdown('<div class="cp-section">Attendance by activity category</div>', unsafe_allow_html=True)
        by_type = filtered.groupby(["Academic Year","Activity Type"], as_index=False)["Total Attendances"].sum()
        fig = px.bar(by_type, x="Activity Type", y="Total Attendances", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        st.plotly_chart(plotly_dark(fig, 355), use_container_width=True)
    with c2:
        st.markdown('<div class="cp-section">Attendance per event</div>', unsafe_allow_html=True)
        by_type2 = filtered.groupby(["Academic Year","Activity Type"], as_index=False).agg(Events=("Events Held","sum"), Attendances=("Total Attendances","sum"))
        by_type2["Attendance per event"] = by_type2["Attendances"] / by_type2["Events"].replace(0,pd.NA)
        fig = px.bar(by_type2, x="Activity Type", y="Attendance per event", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        st.plotly_chart(plotly_dark(fig, 355), use_container_width=True)

    c1,c2 = st.columns(2)
    with c1:
        st.markdown('<div class="cp-section">Monthly attendance trend</div>', unsafe_allow_html=True)
        monthly = filtered.groupby(["Month","Academic Year"], as_index=False)["Total Attendances"].sum().sort_values("Month")
        fig = px.line(monthly, x="Month", y="Total Attendances", color="Academic Year", markers=True, color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        fig.update_layout(xaxis_tickangle=-35)
        st.plotly_chart(plotly_dark(fig, 330), use_container_width=True)
    with c2:
        st.markdown('<div class="cp-section">Event volume by category</div>', unsafe_allow_html=True)
        event_mix = filtered.groupby(["Academic Year","Activity Type"], as_index=False)["Events Held"].sum()
        fig = px.bar(event_mix, x="Activity Type", y="Events Held", color="Academic Year", barmode="group", color_discrete_map={"2025":"#7658D6", "2026":"#F47762"})
        st.plotly_chart(plotly_dark(fig, 330), use_container_width=True)

    insight_box("Engagement is not moving equally across categories", "Total campus attendance increased between 2025 and 2026, but Sports attendance declined. Look at category-level attendance per event before deciding whether the issue is event volume, timing or student interest.")
    with st.expander("Explore filtered activity records"):
        st.dataframe(filtered, use_container_width=True, hide_index=True)
        st.download_button("Download activity CSV", filtered.to_csv(index=False).encode("utf-8"), file_name="campuspulse_activities.csv", mime="text/csv")


def sync_ai_provider_from_settings() -> None:
    """Synchronise the Settings page provider selector with the sidebar selector.

    Streamlit invokes this callback before rerunning the script, so it is safe
    to update the separate sidebar state key here.
    """
    st.session_state["ai_provider"] = st.session_state["ai_provider_settings"]


def render_ai_copilot(data: dict[str, pd.DataFrame]) -> None:
    """Simple settings, data-period and download centre. Chat remains floating on every page."""
    page_header("CAMPUSPULSE / SETTINGS", "Settings & Downloads", "Choose the data period, check your AI connection and download the information you need.")

    st.markdown("<div class='cp-section'>1. Choose the data period</div>", unsafe_allow_html=True)
    years = sorted(set().union(*(set(df.get("Academic Year", pd.Series(dtype=str)).dropna().astype(str)) for df in data.values())))
    years = [y for y in years if y]
    c1, c2 = st.columns(2)
    with c1:
        selected_year = st.selectbox("Academic year", ["All years"] + years, index=0, key="settings_export_year")
    all_periods = sorted(set().union(*(set(df.get("Month", pd.Series(dtype=str)).dropna().astype(str)) for df in data.values())))
    all_periods = [period for period in all_periods if re.fullmatch(r"\d{4}-\d{2}", period)]
    with c2:
        if all_periods:
            selected_periods = st.select_slider("Month range", options=all_periods, value=(all_periods[0], all_periods[-1]), key="settings_export_period")
        else:
            selected_periods = None
            st.caption("No monthly date field in this workbook.")
    st.caption("These choices are used for downloads. Monthly records use YYYY-MM dates; survey and investment records use academic year.")

    st.divider()
    st.markdown("<div class='cp-section'>2. Gemini connection</div>", unsafe_allow_html=True)
    current_provider = st.session_state.get("ai_provider", get_default_ai_provider())
    provider = st.selectbox(
        "AI assistant",
        AI_PROVIDER_OPTIONS,
        key="ai_provider_settings",
        index=AI_PROVIDER_OPTIONS.index(current_provider),
        on_change=sync_ai_provider_from_settings,
    )
    label, detail, kind = provider_status(provider)
    status_cols = st.columns([2,1])
    with status_cols[0]:
        if kind == "success": st.success(f"{provider}: {label}\n\n{detail}")
        elif kind == "warning": st.warning(f"{provider}: {label}\n\n{detail}")
        elif kind == "error": st.error(f"{provider}: {label}\n\n{detail}")
        else: st.info(f"{provider}: {label}\n\n{detail}")
    with status_cols[1]:
        if st.button("Test connection", type="primary", use_container_width=True, key="settings_test_connection"):
            with st.spinner("Checking the selected assistant..."):
                ok, message = test_ai_connection(provider)
            st.success(message) if ok else st.error(message)
            st.rerun()

    gemini_label, gemini_detail, _ = provider_status("Google Gemini")
    if gemini_label == "CONNECTED · VERIFIED":
        st.success("Gemini is connected and has successfully replied to a test request.")
    elif gemini_label == "KEY FOUND · NOT TESTED":
        st.warning("Gemini key found. Press Test connection to check that it works.")
    else:
        st.info("Gemini is not verified yet. Follow the three steps below to connect it.")

    with st.expander("How to connect your Gemini key", expanded=(gemini_label != "CONNECTED · VERIFIED")):
        st.markdown("**Step 1 — Create the key**")
        st.write("Open Google AI Studio and create a Gemini API key. Keep the key private.")
        st.link_button("Open Google AI Studio", "https://aistudio.google.com/app/apikey", use_container_width=False)
        st.markdown("**Step 2 — Add it to your project**")
        st.write("In VS Code, open the `.streamlit` folder beside `app.py`. Create or open `secrets.toml` and add:")
        st.code('GEMINI_API_KEY = "paste_your_key_here"\nAI_PROVIDER = "Gemini"', language="toml")
        st.markdown("**Step 3 — Restart and test**")
        st.write("Save the file, press Ctrl+C in the terminal, run `python -m streamlit run app.py`, return here, select Google Gemini and press Test connection.")
        st.caption("Do not put the key in config.toml, app.py, screenshots or a public repository. A ChatGPT Go subscription does not include an OpenAI API key.")

    st.divider()
    st.markdown("<div class='cp-section'>3. Download your data and reports</div>", unsafe_allow_html=True)
    sheet_options = {
        "Student Survey": "Student Survey",
        "Annual Investment": "Annual Investment",
        "Service Usage": "Service Usage",
        "Complaints": "Complaints",
        "Campus Activities": "Campus Activities",
    }
    d1, d2 = st.columns(2)
    with d1:
        selected_sheet = st.selectbox("Choose data", list(sheet_options), key="settings_download_sheet")
    with d2:
        file_format = st.selectbox("File format", ["Excel (.xlsx)", "CSV (.csv)"], key="settings_download_format")

    export_df = data[selected_sheet].copy()
    if selected_year != "All years" and "Academic Year" in export_df.columns:
        export_df = export_df[export_df["Academic Year"].astype(str) == selected_year]
    if selected_periods and "Month" in export_df.columns:
        month_values = export_df["Month"].astype(str)
        export_df = export_df[(month_values >= selected_periods[0]) & (month_values <= selected_periods[1])]
    st.caption(f"Ready to download: {len(export_df):,} rows from {selected_sheet}.")
    if file_format.startswith("CSV"):
        st.download_button("Download selected data (CSV)", export_df.to_csv(index=False).encode("utf-8-sig"), file_name=f"CampusPulse_{selected_sheet.replace(' ','_')}.csv", mime="text/csv", use_container_width=True)
    else:
        excel_buffer = io.BytesIO()
        with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
            export_df.to_excel(writer, sheet_name=selected_sheet[:31], index=False)
        st.download_button("Download selected data (Excel)", excel_buffer.getvalue(), file_name=f"CampusPulse_{selected_sheet.replace(' ','_')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    c_pdf, c_all = st.columns(2)
    with c_pdf:
        try:
            pdf_bytes = build_executive_pdf(data)
            st.download_button("Download executive PDF", pdf_bytes, file_name="CampusPulse_Executive_Summary.pdf", mime="application/pdf", use_container_width=True)
        except Exception:
            st.warning("PDF export needs the report dependencies. Run: pip install -r requirements.txt")
    with c_all:
        all_buffer = io.BytesIO()
        with pd.ExcelWriter(all_buffer, engine="openpyxl") as writer:
            for sheet_name, frame in data.items():
                frame.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        st.download_button("Download complete workbook", all_buffer.getvalue(), file_name="CampusPulse_Complete_Data.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.divider()
    st.markdown("<div class='cp-insight'><div class='cp-insight-title'>Your AI assistant is available on every page</div><div class='cp-insight-body'>Use the floating <b>Ask CampusPulse AI</b> button at the bottom-right to ask questions while exploring the dashboard. You do not need to open a separate chatbot page.</div></div>", unsafe_allow_html=True)

def submit_campus_chat(prompt: str, data: dict[str, pd.DataFrame]) -> None:
    """Process one chat turn, including status questions and dashboard actions."""
    prompt = (prompt or "").strip()
    if not prompt:
        return
    if "chat_messages" not in st.session_state:
        st.session_state.chat_messages = []
    st.session_state.chat_messages.append({"role": "user", "content": prompt})

    status_result = connection_status_answer(prompt)
    action = route_local_action(prompt)
    if status_result:
        answer, source = status_result
        warning = None
    else:
        provider = st.session_state.get("ai_provider", get_default_ai_provider())
        history_before_answer = st.session_state.chat_messages[:-1]
        answer, source, warning = generate_ai_answer(prompt, data, provider, history_before_answer)

    action_text = None
    if action:
        if action.get("page"):
            st.session_state.page = action["page"]
        if action.get("service"):
            st.session_state.service_focus = action["service"]
        if action.get("year"):
            year_value = action["year"]
            st.session_state.overview_year = year_value
            if year_value in YEARS:
                st.session_state["service_year_mode"] = f"{year_value} only"
                st.session_state["survey_years"] = [year_value]
                st.session_state["activity_years"] = [year_value]
            else:
                st.session_state["service_year_mode"] = "Both years"
                st.session_state["survey_years"] = YEARS.copy()
                st.session_state["activity_years"] = YEARS.copy()
        action_text = action.get("message")

    full_answer = answer + ("\n\n" + action_text if action_text else "")
    st.session_state.chat_messages.append({
        "role": "assistant", "content": full_answer, "source": source,
        "warning": warning, "action": action_text,
    })
    if action_text:
        st.session_state.last_action = action_text


def render_floating_assistant(data: dict[str, pd.DataFrame]) -> None:
    """Floating, persistent assistant inspired by compact business dashboard copilots."""
    if "chat_messages" not in st.session_state:
        st.session_state.chat_messages = []

    provider = st.session_state.get("ai_provider", get_default_ai_provider())
    label, detail, kind = provider_status(provider)
    if kind == "success":
        connection_line = f"● Connected to {provider}"
    elif kind == "warning":
        connection_line = f"● {provider}: key found · not tested"
    elif kind == "error":
        connection_line = f"● {provider}: not connected"
    else:
        connection_line = "● Connected to CampusPulse local analytics · no external API"

    with st.popover("✦  Ask CampusPulse AI", help="Open the CampusPulse AI Analyst"):
        st.markdown(
            "<div class='cp-widget-head'><div class='cp-widget-title'>✦ CampusPulse AI Analyst</div>"
            "<div class='cp-widget-subtitle'>Intelligent Campus Data Assistant</div></div>",
            unsafe_allow_html=True,
        )
        top_left, top_right = st.columns([3.15, 1])
        with top_left:
            status_color = "#22C58B" if kind == "success" else ("#F4B942" if kind == "warning" else ("#F05B67" if kind == "error" else "#6FA8E8"))
            st.markdown(
                f"<div style='background:#123C3A;border:1px solid #226D63;border-radius:11px;padding:11px 13px;color:#E8FFF8;font-size:.83rem;font-weight:650'>"
                f"<span style='color:{status_color};font-size:1.1rem'>●</span>&nbsp; {connection_line}</div>",
                unsafe_allow_html=True,
            )
        with top_right:
            if st.button("Clear conversation", key="floating_clear_chat", use_container_width=True):
                st.session_state.chat_messages = []
                st.rerun()

        if not st.session_state.chat_messages:
            st.markdown(
                "<div class='cp-welcome-card'><b>Welcome to CampusPulse.</b><br><br>"
                "I can explore your campus data, compare academic years, identify service issues and explain important trends.<br><br>"
                "Ask me anything about your dataset. I will look up the relevant figures and explain them in simple language.</div>",
                unsafe_allow_html=True,
            )

        with st.container(height=245, border=False):
            for message in st.session_state.chat_messages[-12:]:
                with st.chat_message(message["role"]):
                    st.markdown(message["content"])
                    if message.get("source"):
                        st.caption("Response source: " + message["source"])
                    if message.get("warning"):
                        st.warning(message["warning"])
                    if message.get("action"):
                        st.caption("Dashboard action: " + message["action"])

        st.markdown("<div class='cp-small' style='font-weight:800;letter-spacing:.08em;margin:4px 0 7px'>SUGGESTED QUESTIONS</div>", unsafe_allow_html=True)
        quick_prompts = [
            ("Service Summary", "Summarise campus service performance in 2026."),
            ("Student Experience", "Which service has the lowest student satisfaction in 2026?"),
            ("Year Comparison", "Compare overall campus performance in 2025 and 2026."),
            ("Top Concern", "What is the biggest issue management should address?"),
        ]
        qcols = st.columns(2)
        for idx, (label_text, prompt_text) in enumerate(quick_prompts):
            with qcols[idx % 2]:
                if st.button(label_text, key=f"floating_quick_{idx}", use_container_width=True):
                    submit_campus_chat(prompt_text, data)
                    st.rerun()

        with st.form("floating_campus_chat_form", clear_on_submit=True):
            input_col, send_col = st.columns([5, 1])
            with input_col:
                prompt_value = st.text_input(
                    "Ask CampusPulse", label_visibility="collapsed",
                    placeholder="Ask anything about your campus data...",
                )
            with send_col:
                submitted = st.form_submit_button("➤", use_container_width=True)
        if submitted and prompt_value.strip():
            with st.spinner("CampusPulse is analysing your question..."):
                submit_campus_chat(prompt_value, data)
            st.rerun()


# -----------------------------------------------------------------------------
# App shell
# -----------------------------------------------------------------------------

if "page" not in st.session_state:
    st.session_state.page = "Executive Overview"
if "ai_provider" not in st.session_state:
    st.session_state.ai_provider = get_default_ai_provider()

with st.sidebar:
    st.markdown(
        '<div class="cp-brand"><div class="cp-brand-name">◈ CampusPulse</div><div class="cp-brand-sub">CAMPUS INTELLIGENCE</div></div>',
        unsafe_allow_html=True,
    )
    st.markdown('<div class="cp-small" style="font-weight:800;letter-spacing:.1em;margin-bottom:6px">WORKSPACE</div>', unsafe_allow_html=True)
    st.session_state.page = st.radio("Navigation", NAV_ITEMS, index=NAV_ITEMS.index(st.session_state.page), label_visibility="collapsed")
    st.divider()
    st.markdown('<div class="cp-small" style="font-weight:800;letter-spacing:.1em;margin-bottom:6px">DATA SOURCE</div>', unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Replace workbook",
        type=["xlsx"],
        help="Upload an updated CampusPulse workbook with the same five analytical sheet names.",
    )
    st.caption("Default source: CampusPulse_Student_Dataset.xlsx")
    if st.button("↻ Refresh data", key="refresh_workbook", use_container_width=True):
        # Clear cached workbook data so the next read picks up the latest saved Excel file.
        load_workbook.clear()
        st.session_state["data_refreshed_at"] = datetime.now().strftime("%d %b %Y, %I:%M:%S %p")
        st.rerun()
    st.divider()
    st.markdown('<div class="cp-small" style="font-weight:800;letter-spacing:.1em;margin-bottom:6px">AI CONNECTION</div>', unsafe_allow_html=True)
    st.selectbox(
        "AI provider",
        AI_PROVIDER_OPTIONS,
        key="ai_provider",
        help="Choose Google Gemini, OpenAI API, or the built-in local CampusPulse analyst.",
    )
    active_provider = st.session_state.get("ai_provider", get_default_ai_provider())
    if st.button("Test connection", key="sidebar_test_ai", use_container_width=True, type="primary"):
        with st.spinner(f"Testing {active_provider}..."):
            ok, message = test_ai_connection(active_provider)
        if ok:
            st.success(message)
        else:
            st.error(message)
    ai_label, ai_detail, ai_kind = provider_status(active_provider)
    if ai_kind == "success":
        st.success(f"{active_provider}: {ai_label}")
    elif ai_kind == "warning":
        st.warning(f"{active_provider}: {ai_label}")
    elif ai_kind == "info":
        st.info(f"{active_provider}: {ai_label}")
    else:
        st.error(f"{active_provider}: {ai_label}")
    st.caption(ai_detail)
    gemini_label, _, _ = provider_status("Google Gemini")
    if gemini_label == "API KEY MISSING":
        st.caption("Gemini key detection: **Not found**")
    elif gemini_label == "KEY FOUND · NOT TESTED":
        st.caption("Gemini key detection: **Found · test required**")
    elif gemini_label == "CONNECTED · VERIFIED":
        st.caption("Gemini status: **Connected · verified**")
    else:
        st.caption("Gemini status: **Connection failed**")
    st.divider()
    st.markdown('<div class="cp-small">Ask CampusPulse AI from the floating button on any page.</div>', unsafe_allow_html=True)

try:
    workbook_bytes = get_workbook_bytes(uploaded)
    data = load_workbook(workbook_bytes)
    source_name = uploaded.name if uploaded is not None else DEFAULT_WORKBOOK.name
    refresh_label = st.session_state.get("data_refreshed_at", "When the app was started")
    with st.sidebar:
        st.caption(f"Current workbook: {source_name}")
        st.caption(f"Last refreshed: {refresh_label}")
except Exception as exc:
    st.error(f"Unable to load the CampusPulse workbook: {exc}")
    st.stop()

last_action_notice = st.session_state.pop("last_action", None)
if last_action_notice:
    st.info(last_action_notice)

issues = validate_data(data)
if issues:
    with st.expander("Data validation notices", expanded=True):
        for issue in issues:
            st.warning(issue)

if st.session_state.page == "Executive Overview":
    render_overview(data)
elif st.session_state.page == "Student Experience":
    render_student_experience(data)
elif st.session_state.page == "Service Performance":
    render_service_performance(data)
elif st.session_state.page == "Campus Life":
    render_campus_life(data)
else:
    render_ai_copilot(data)

st.markdown(
    '<div class="cp-footer">CAMPUSPULSE · Synthetic academic dataset · 2025–2026 · Findings are descriptive, not causal.</div>',
    unsafe_allow_html=True,
)

render_floating_assistant(data)
