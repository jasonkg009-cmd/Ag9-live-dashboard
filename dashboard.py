"""
AG9 Restaurant Intelligence — Dashboard (UI Layer)
====================================================
Streamlit + Plotly presentation layer.
"""

import io
import sys
from pathlib import Path
from string import Template
from typing import Optional

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))
import data_layer as dl  # noqa: E402

DEFAULT_FILENAME = "AG9_Optimized_Dashboard_Data.xlsx"
GSHEET_URL = "https://docs.google.com/spreadsheets/d/1ykgbnBPchbwFqRK1082_dts1tcqmj823/edit?usp=sharing"

# ============================================================================
# 0. PAGE CONFIG + DESIGN TOKENS
# ============================================================================
st.set_page_config(
    page_title="AG9 | Restaurant Intelligence",
    page_icon="🍷",
    layout="wide",
    initial_sidebar_state="expanded",
)

COLORS = {
    "bg": "#0A0E18",
    "bg_grad": "#0D1320",
    "panel": "#0E1424",
    "card": "#161D33",
    "card_alt": "#131A2E",
    "border": "#242E4D",
    "text": "#E8ECF7",
    "text_dim": "#8C9AB8",
    "text_faint": "#5C6886",
    "teal": "#2DD4BF",
    "emerald": "#34D399",
    "coral": "#FB7185",
    "amber": "#FBBF24",
    "violet": "#A78BFA",
    "blue": "#60A5FA",
}

PLOTLY_COLORWAY = [COLORS["teal"], COLORS["emerald"], COLORS["coral"], COLORS["amber"],
                   COLORS["violet"], COLORS["blue"], "#F472B6", "#94A3B8"]

CUSTOM_CSS = Template("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@500;600;700;800&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@500;600;700&display=swap');
html, body, [class*="css"] { font-family: 'Inter', sans-serif; }
.stApp { background: radial-gradient(circle at 15% 0%, $bg_grad 0%, $bg 55%) fixed; color: $text; }
section[data-testid="stSidebar"] { background: $panel; border-right: 1px solid $border; }
h1, h2, h3 { font-family: 'Sora', sans-serif; color: $text; letter-spacing: -0.01em; }
.brand { font-family: 'Sora', sans-serif; font-weight: 700; font-size: 1.25rem; color: $text; padding: 0.4rem 0 0.6rem 0; line-height: 1.3; }
.brand small { font-family: 'Inter', sans-serif; font-weight: 500; color: $text_dim; font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.08em; }
.page-title { font-family: 'Sora', sans-serif; font-weight: 700; font-size: 1.6rem; color: $text; display: flex; align-items: center; gap: 0.7rem; margin-bottom: 0.2rem; }
.source-badge { font-family: 'JetBrains Mono', monospace; font-size: 0.7rem; font-weight: 500; color: $teal; background: rgba(45,212,191,0.10); border: 1px solid rgba(45,212,191,0.35); padding: 0.18rem 0.6rem; border-radius: 999px; }
.kpi-card { background: linear-gradient(165deg, $card 0%, $card_alt 100%); border: 1px solid $border; border-radius: 14px; padding: 1rem 1.1rem 0.9rem 1.1rem; min-height: 108px; box-shadow: 0 4px 18px rgba(0,0,0,0.25); }
.kpi-icon { font-size: 1.1rem; opacity: 0.9; margin-bottom: 0.3rem; }
.kpi-label { font-family: 'Inter', sans-serif; font-weight: 500; font-size: 0.74rem; color: $text_dim; text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 0.25rem; }
.kpi-value { font-family: 'JetBrains Mono', monospace; font-weight: 700; font-size: 1.5rem; line-height: 1.15; }
.kpi-foot { font-family: 'JetBrains Mono', monospace; font-size: 0.74rem; color: $text_faint; margin-top: 0.3rem; }
.stTabs [data-baseweb="tab-list"] { gap: 4px; border-bottom: 1px solid $border; }
.stTabs [data-baseweb="tab"] { font-family: 'Sora', sans-serif; font-weight: 600; font-size: 0.85rem; color: $text_faint; padding: 0.6rem 1rem; }
.stTabs [aria-selected="true"] { color: $teal !important; border-bottom: 2px solid $teal !important; }
</style>
""").substitute(**COLORS)
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ============================================================================
# 1. REUSABLE UI COMPONENTS
# ============================================================================
def style_fig(fig, height: int = 380, legend: bool = True, is_currency: bool = False):
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color=COLORS["text"], size=12),
        height=height, margin=dict(l=8, r=8, t=36, b=8), showlegend=legend,
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color=COLORS["text_dim"]), orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
        colorway=PLOTLY_COLORWAY,
        hoverlabel=dict(bgcolor=COLORS["card"], font_color=COLORS["text"], bordercolor=COLORS["border"]),
    )
    if is_currency:
        fig.update_traces(hovertemplate="%{label}<br>%{value:,.0f} MMK<br>%{percent}")
    return fig

def kpi_card(column, label: str, value: str, icon: str = "", color: str = "teal", footnote: Optional[str] = None):
    hexcolor = COLORS.get(color, COLORS["teal"])
    footnote_html = f'<div class="kpi-foot" style="color:{hexcolor}">{footnote}</div>' if footnote else ""
    column.markdown(f'<div class="kpi-card"><div class="kpi-icon">{icon}</div><div class="kpi-label">{label}</div><div class="kpi-value" style="color:{hexcolor}">{value}</div>{footnote_html}</div>', unsafe_allow_html=True)

def fmt_money(x: float) -> str:
    return f"{'-' if x < 0 else ''}{abs(x):,.0f} MMK"

def fmt_pct(x: float) -> str:
    return f"{x:+.1f}%"

# ============================================================================
# 2. SESSION STATE & CACHED LOADERS
# ============================================================================
st.session_state.setdefault("data_source", "gsheet")
st.session_state.setdefault("dept_selection", [])

@st.cache_data(ttl=600, show_spinner="Fetching from Google Sheets...")
def cached_parse_gsheet(url: str) -> dict:
    return dl.parse_google_sheet(url)

@st.cache_data(show_spinner="Parsing workbook...")
def cached_parse_workbook(file_bytes: bytes, filename: str) -> dict:
    return dl.parse_workbook(file_bytes, filename)

# ============================================================================
# 3. SIDEBAR
# ============================================================================
with st.sidebar:
    st.markdown('<div class="brand">🍷 AG9<br><small>Restaurant Intelligence</small></div>', unsafe_allow_html=True)
    st.markdown("---")
    st.markdown("##### 📤 Data Source")
    
    source = st.radio("Source", ["Google Sheets", "Manual Upload"], label_visibility="collapsed")
    
    if source == "Google Sheets":
        st.session_state["data_source"] = "gsheet"
        if st.button("🔄 Sync Google Sheets", use_container_width=True):
            st.cache_data.clear()
            st.rerun()
    else:
        uploaded_file = st.file_uploader("Upload .xlsx", type=["xlsx", "csv"], label_visibility="collapsed")
        if uploaded_file:
            st.session_state["wb_bytes"] = uploaded_file.getvalue()
            st.session_state["wb_name"] = uploaded_file.name
            st.session_state["data_source"] = "uploaded"

    st.markdown("---")

# ============================================================================
# 4. RESOLVE DATA
# ============================================================================
model = None
source_label = ""

if st.session_state["data_source"] == "gsheet":
    try:
        model = cached_parse_gsheet(GSHEET_URL)
        source_label = "🔗 Google Sheets (Live)"
    except Exception as e:
        st.sidebar.error(f"Google Sheets Error: {e}")
        model = dl.empty_model()
elif st.session_state["data_source"] == "uploaded" and st.session_state.get("wb_bytes"):
    model = cached_parse_workbook(st.session_state["wb_bytes"], st.session_state["wb_name"])
    source_label = f"📁 {st.session_state['wb_name']}"
else:
    model = dl.empty_model()
    source_label = "⚠️ No Data Loaded"

# Filters
semantic = dl.build_semantic_model(model["tables"])
opts = dl.get_filter_options(semantic)

with st.sidebar:
    st.markdown("##### 🎚️ Global Filters")
    date_range = st.date_input("Date Range", value=(opts["date_min"], opts["date_max"]))
    if not (isinstance(date_range, (tuple, list)) and len(date_range) == 2):
        date_range = (opts["date_min"], opts["date_max"])

    dept_filter = st.multiselect("Department", options=opts["departments"], default=st.session_state["dept_selection"])
    if dept_filter != st.session_state["dept_selection"]:
        st.session_state["dept_selection"] = dept_filter
        st.rerun()

    year_filter = st.multiselect("Year", options=opts["years"])
    quarter_filter = st.multiselect("Quarter", options=opts["quarters"])
    month_filter = st.multiselect("Month", options=opts["months"])

    if st.button("🧹 Clear Filters", use_container_width=True):
        st.session_state["dept_selection"] = []
        st.rerun()

# Apply Filtering
filtered = dl.apply_filters(semantic, date_range, st.session_state["dept_selection"])
for key in filtered:
    df = filtered[key]
    if df is not None and not df.empty and "Date" in df.columns:
        if year_filter: df = df[df["Date"].dt.year.isin(year_filter)]
        if quarter_filter: df = df[df["Date"].dt.quarter.isin([int(q[1]) for q in quarter_filter])]
        if month_filter: df = df[df["Date"].dt.strftime("%B").isin(month_filter)]
        filtered[key] = df

kpis = dl.compute_kpis(filtered)

# ============================================================================
# 5. MAIN UI
# ============================================================================
st.markdown(f'<div class="page-title">🍷 Executive Overview <span class="source-badge">{source_label}</span></div>', unsafe_allow_html=True)

tabs = st.tabs(["📈 Performance", "💰 P&L", "🍽️ Menu", "🔍 Data"])

with tabs[0]:
    c1, c2, c3, c4 = st.columns(4)
    kpi_card(c1, "Net Sales", fmt_money(kpis["net_sales"]), "📈")
    kpi_card(c2, "Gross Profit", fmt_money(kpis["gross_profit"]), "💵", "emerald", f"Margin: {fmt_pct(kpis['gross_margin_pct'])}")
    kpi_card(c3, "Net Profit", fmt_money(kpis["net_profit"]), "🏦", "blue", f"Margin: {fmt_pct(kpis['net_margin_pct'])}")
    var_color = "emerald" if kpis["sales_variance"] >= 0 else "coral"
    kpi_card(c4, "Sales Variance", fmt_money(kpis["sales_variance"]), "📊", var_color, f"vs Target: {fmt_pct(kpis['target_variance_pct'])}")

    g1, g2 = st.columns([2, 1])
    with g1:
        trend_df = dl.sales_trend(filtered["sales"])
        fig_trend = px.area(trend_df, x="Date", y="Net_Amount", title="Daily Sales Trend")
        fig_trend.update_traces(hovertemplate="Date: %{x}<br>Sales: %{y:,.0f} MMK")
        st.plotly_chart(style_fig(fig_trend), use_container_width=True)
    with g2:
        dept_sales = dl.sales_by_department_subcategory(filtered["sales"])
        if not dept_sales.empty:
            fig_dept = px.pie(dept_sales, values="Net_Amount", names="Department", title="Sales by Department", hole=0.4)
            selected = st.plotly_chart(style_fig(fig_dept, is_currency=True), use_container_width=True, on_select="rerun")
            if selected and "selection" in selected and selected["selection"]["points"]:
                new_dept = selected["selection"]["points"][0]["label"]
                st.session_state["dept_selection"] = [] if [new_dept] == st.session_state["dept_selection"] else [new_dept]
                st.rerun()
        else:
            st.info("No data available.")
