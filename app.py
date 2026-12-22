"""
GoExplore Retailer Reporting – Interaktives Streamlit-Dashboard
==============================================================
Datenquelle: GoExplore-2.xlsx (Sheets: daily_sales, retailers, products)
Zweck: Visualisierung von Umsatz, Bruttogewinn, Händlerzahlen, regionalen
       Kennzahlen und Zeitreihen inklusive Vorjahresvergleich (YoY) und Zielwerten.

Hinweis für Dritte / Wartung:
- Alle Fachbegriffe im UI sind auf Englisch gehalten, Kommentare auf Deutsch.
- Die dynamische Farbgebung (Grün/Rot) richtet sich nach dem Umsatzvergleich
  gegenüber dem Vorjahr (YoY).
- Filter in der Sidebar: Klassisches Multiselect-Dropdown für Mehrfachauswahl.
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

# ------------------------------------------------------------------------------
# Grundkonfiguration der Streamlit-Seite
# ------------------------------------------------------------------------------
st.set_page_config(
    page_title="GoExplore Retailer Reporting",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# Farb- und Theme-Konstanten
# ==============================================================================
BG_COLOR = "#F2F4F8"
SIDEBAR_BG = "#E6EBF2"
CARD_BG = "#FFFFFF"
BORDER_COLOR = "#D6DEE8"
NAVY = "#1B365D"
BLUE_DARK = "#2C5E8A"
TEXT_DARK = "#1F2933"
TEXT_MUTED = "#3E4C59"
TARGET_COLOR = "#0F2537"

GREEN_UP = "#2E7D32"
GREEN_LIGHT = "#81C784"
RED_DOWN = "#C62828"
RED_LIGHT = "#E57373"

GREEN_PALETTE = ["#1B5E20", "#2E7D32", "#43A047", "#66BB6A", "#A5D6A7"]
RED_PALETTE = ["#7F1D1D", "#B91C1C", "#DC2626", "#EF4444", "#FCA5A5"]

MAP_SCALE_UP = [
    [0.0, "#E8F5E9"],
    [0.25, "#C8E6C9"],
    [0.5, "#81C784"],
    [0.75, "#43A047"],
    [1.0, "#1B5E20"],
]
MAP_SCALE_DOWN = [
    [0.0, "#FDECEC"],
    [0.25, "#F9C6C6"],
    [0.5, "#EF9A9A"],
    [0.75, "#E53935"],
    [1.0, "#7F1D1D"],
]

EU_COUNTRIES = {
    "Austria", "Belgium", "Bulgaria", "Croatia", "Cyprus", "Czechia",
    "Denmark", "Estonia", "Finland", "France", "Germany", "Greece",
    "Hungary", "Ireland", "Italy", "Latvia", "Lithuania", "Luxembourg",
    "Malta", "Netherlands", "Poland", "Portugal", "Romania", "Slovakia",
    "Slovenia", "Spain", "Sweden",
}
USA_NAMES = {"United States", "USA", "United States of America"}

# ==============================================================================
# Globales CSS (Layout, Dark-Mode-Schutz, Header, Tabellen & Buttons)
# ==============================================================================
st.markdown(
    f"""
    <style>
        /* Blendet den schwarzen Streamlit-Top-Header aus. */
        header[data-testid="stHeader"],
        div[data-testid="stDecoration"],
        div[data-testid="stToolbar"] {{
            display: none !important;
            height: 0 !important;
        }}

        /* Erzwingt dunkle Textfarben im Light-Layout. */
        .stApp, .stApp p, .stApp span, .stApp label, .stApp div,
        h1, h2, h3, h4, h5, h6 {{
            color: {TEXT_DARK};
        }}
        .stApp {{
            background-color: {BG_COLOR};
        }}

        /* Sidebar-Styling */
        section[data-testid="stSidebar"] {{
            background-color: {SIDEBAR_BG};
            border-right: 1px solid {BORDER_COLOR};
        }}
        section[data-testid="stSidebar"] * {{
            color: {TEXT_DARK} !important;
        }}

        /* Dropdowns, Multiselects und schlichte Tags */
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div,
        input, textarea {{
            background-color: {CARD_BG} !important;
            color: {TEXT_DARK} !important;
            border-color: {BORDER_COLOR} !important;
        }}
        span[data-baseweb="tag"] {{
            background-color: #E8EEF5 !important;
            color: {TEXT_DARK} !important;
            border: 1px solid #C5D1DF !important;
        }}
        div[data-baseweb="popover"] li,
        div[role="listbox"] div {{
            color: {TEXT_DARK} !important;
            background-color: {CARD_BG} !important;
        }}

        .block-container {{
            padding-top: 1.5rem;
            padding-bottom: 2rem;
        }}

        .kpi-card {{
            background-color: {CARD_BG};
            border: 1px solid {BORDER_COLOR};
            border-radius: 10px;
            padding: 0.75rem 1rem 0.5rem 1rem;
            box-shadow: 0 1px 3px rgba(27, 54, 93, 0.06);
        }}
        .summary-card {{
            background-color: {CARD_BG};
            border: 1px solid {BORDER_COLOR};
            border-radius: 10px;
            padding: 0.85rem 1rem;
            box-shadow: 0 1px 3px rgba(27, 54, 93, 0.05);
        }}
        .target-note {{
            font-size: 0.85rem;
            color: {TEXT_MUTED} !important;
            text-align: center;
            margin-top: -0.35rem;
            margin-bottom: 0.45rem;
        }}

        div[data-testid="stTabs"] button {{
            color: {TEXT_MUTED} !important;
            font-weight: 600;
        }}
        div[data-testid="stTabs"] button[aria-selected="true"] {{
            color: {NAVY} !important;
            border-bottom-color: {BLUE_DARK} !important;
        }}

        div[data-testid="stDataFrame"],
        div[data-testid="stDataFrame"] > div {{
            background-color: {CARD_BG} !important;
            color: {TEXT_DARK} !important;
            border: 1px solid {BORDER_COLOR};
            border-radius: 8px;
        }}

        div[data-testid="stDownloadButton"] > button,
        div[data-testid="stDownloadButton"] > button * {{
            background-color: {CARD_BG} !important;
            color: {TEXT_DARK} !important;
            border: 1px solid #B8C7D9 !important;
            font-weight: 600;
        }}
        div[data-testid="stDownloadButton"] > button:hover,
        div[data-testid="stDownloadButton"] > button:hover * {{
            background-color: #E8EEF5 !important;
            color: {NAVY} !important;
        }}

        .js-plotly-plot .plotly .modebar-btn path {{
            fill: {TEXT_MUTED} !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 1. Daten laden und zusammenführen
# ==============================================================================
@st.cache_data
def load_data():
    filepath = "GoExplore-2.xlsx"
    sales = pd.read_excel(filepath, sheet_name="daily_sales")
    retailers = pd.read_excel(filepath, sheet_name="retailers")
    products = pd.read_excel(filepath, sheet_name="products")

    df = sales.merge(
        retailers[["Retailer code", "Retailer name", "Country"]].drop_duplicates("Retailer code"),
        on="Retailer code",
        how="left",
    )
    df = df.merge(
        products[["Product number", "Product type"]].drop_duplicates("Product number"),
        on="Product number",
        how="left",
    )
    df["Date"] = pd.to_datetime(df["Date"])
    return df


df = load_data()

# ==============================================================================
# 2. Sidebar: Klassische Multiselect-Filter, Zielwerte und Anzeigeoptionen
# ==============================================================================
st.sidebar.title("Filters")

min_date = df["Date"].min().date()
max_date = df["Date"].max().date()

period_presets = {
    "H1 2018 (Jan - Jun 2018)": (
        pd.to_datetime("2018-01-01").date(),
        pd.to_datetime("2018-06-30").date(),
    ),
    "H2 2018 (Jul - Dec 2018)": (
        pd.to_datetime("2018-07-01").date(),
        pd.to_datetime("2018-12-31").date(),
    ),
    "Full Year 2017": (
        pd.to_datetime("2017-01-01").date(),
        pd.to_datetime("2017-12-31").date(),
    ),
    "Full Year 2018": (
        pd.to_datetime("2018-01-01").date(),
        pd.to_datetime("2018-12-31").date(),
    ),
    "Full Dataset Range": (min_date, max_date),
    "Custom Range": None,
}

selected_periods = st.sidebar.multiselect(
    "Date range",
    options=list(period_presets.keys()),
    default=["H1 2018 (Jan - Jun 2018)"],
)

custom_start, custom_end = min_date, max_date
if "Custom Range" in selected_periods:
    custom_start = st.sidebar.date_input(
        "Custom start date", value=min_date, min_value=min_date, max_value=max_date
    )
    custom_end = st.sidebar.date_input(
        "Custom end date", value=max_date, min_value=min_date, max_value=max_date
    )

retailer_types = sorted(df["Händlertyp"].dropna().unique().tolist())
selected_types = st.sidebar.multiselect(
    "Retailer type",
    options=retailer_types,
    default=[],
    placeholder="All",
)

raw_countries = sorted(df["Country"].dropna().unique().tolist())
country_options = ["EU & USA", "EU", "USA"] + raw_countries
selected_countries = st.sidebar.multiselect(
    "Country",
    options=country_options,
    default=[],
    placeholder="All",
)

st.sidebar.markdown("---")
st.sidebar.subheader("KPI Targets")
rev_target_m = st.sidebar.number_input("Revenue target (M)", min_value=1.0, value=260.0, step=10.0)
prof_target_m = st.sidebar.number_input("Profit target (M)", min_value=1.0, value=115.0, step=5.0)
ret_target = st.sidebar.number_input("Retailers target", min_value=1, value=300, step=10)

st.sidebar.markdown("---")
show_rolling = st.sidebar.checkbox("Show 3-month rolling average", value=True)

# ------------------------------------------------------------------------------
# Filter anwenden
# ------------------------------------------------------------------------------
active_periods = selected_periods if selected_periods else ["H1 2018 (Jan - Jun 2018)"]

intervals_cur = []
for p in active_periods:
    if p == "Custom Range":
        s_dt, e_dt = pd.to_datetime(custom_start), pd.to_datetime(custom_end)
        if s_dt > e_dt:
            s_dt, e_dt = e_dt, s_dt
        intervals_cur.append((s_dt, e_dt))
    else:
        p_start, p_end = period_presets[p]
        s_dt = max(pd.to_datetime(p_start), pd.to_datetime(min_date))
        e_dt = min(pd.to_datetime(p_end), pd.to_datetime(max_date))
        intervals_cur.append((s_dt, e_dt))

date_mask_cur = pd.Series(False, index=df.index)
date_mask_prev = pd.Series(False, index=df.index)
for s_dt, e_dt in intervals_cur:
    date_mask_cur |= (df["Date"] >= s_dt) & (df["Date"] <= e_dt)
    p_s = s_dt - pd.DateOffset(years=1)
    p_e = e_dt - pd.DateOffset(years=1)
    date_mask_prev |= (df["Date"] >= p_s) & (df["Date"] <= p_e)

mask = pd.Series(True, index=df.index)
if selected_types:
    mask &= df["Händlertyp"].isin(selected_types)

matched_countries = None
if selected_countries:
    allowed_countries = set()
    region_used = False
    for c in selected_countries:
        if c == "EU & USA":
            allowed_countries |= EU_COUNTRIES | USA_NAMES
            region_used = True
        elif c == "EU":
            allowed_countries |= EU_COUNTRIES
            region_used = True
        elif c == "USA":
            allowed_countries |= USA_NAMES
            region_used = True
        else:
            allowed_countries.add(c)
    if region_used:
        matched_countries = sorted(allowed_countries & set(raw_countries))
    mask &= df["Country"].isin(allowed_countries)

cur_df = df[mask & date_mask_cur]
prev_df = df[mask & date_mask_prev]

# ------------------------------------------------------------------------------
# Dynamische Trendfarben
# ------------------------------------------------------------------------------
rev_c, rev_p = cur_df["Umsatz"].sum(), prev_df["Umsatz"].sum()
rev_up = rev_c > rev_p
trend_color = GREEN_UP if rev_up else RED_DOWN
trend_light = GREEN_LIGHT if rev_up else RED_LIGHT
trend_palette = GREEN_PALETTE if rev_up else RED_PALETTE
map_scale = MAP_SCALE_UP if rev_up else MAP_SCALE_DOWN
trend_label = "Revenue Up vs. PY" if rev_up else "Revenue Not Up vs. PY"

# ==============================================================================
# Kopfbereich
# ==============================================================================
periods_label = ", ".join(active_periods)
types_label = ", ".join(selected_types) if selected_types else "All"
countries_label = ", ".join(selected_countries) if selected_countries else "All"

st.title("Retailer Reporting")
st.caption(
    f"Periods: {periods_label}  |  "
    f"Retailer types: {types_label}  |  "
    f"Countries: {countries_label}  |  "
    f"Status: {trend_label}"
)

if matched_countries is not None:
    st.caption(
        f"Matched countries ({len(matched_countries)}): "
        + (", ".join(matched_countries) if matched_countries else "None in dataset")
    )

if cur_df.empty:
    st.warning("No data available for the selected filters.")
    st.stop()


# ==============================================================================
# Hilfsfunktionen
# ==============================================================================
def pct_change(cur, prev):
    if prev == 0 or pd.isna(prev):
        return 0.0
    return (cur - prev) / prev * 100


def fmt_delta_triangle(cur, prev):
    pct = pct_change(cur, prev)
    if pct > 0:
        return f"▲ {pct:.1f}%"
    if pct < 0:
        return f"▼ {abs(pct):.1f}%"
    return "0.0%"


def style_delta_col(val):
    if isinstance(val, str) and val.startswith("▲"):
        return f"color: {GREEN_UP}; font-weight: 600;"
    if isinstance(val, str) and val.startswith("▼"):
        return f"color: {RED_DOWN}; font-weight: 600;"
    return f"color: {TEXT_MUTED};"


def make_gauge(title, value, prev_value, target_value, axis_max, suffix="", div=1.0):
    val_scaled = value / div
    prev_scaled = prev_value / div if prev_value > 0 else 0.0
    target_scaled = target_value / div
    max_scaled = max(axis_max / div, target_scaled * 1.15, val_scaled * 1.05, 1.0)
    gauge_bar_color = GREEN_UP if value > prev_value else RED_DOWN

    fig = go.Figure(
        go.Indicator(
            mode="gauge+number+delta",
            value=val_scaled,
            number={
                "suffix": suffix,
                "valueformat": ",.1f" if div > 1 else ",.0f",
                "font": {"color": NAVY, "size": 34},
            },
            delta={
                "reference": prev_scaled,
                "relative": True,
                "valueformat": ".1%",
                "increasing": {"color": GREEN_UP, "symbol": "▲ "},
                "decreasing": {"color": RED_DOWN, "symbol": "▼ "},
                "font": {"size": 16},
            },
            title={"text": title, "font": {"size": 16, "color": TEXT_DARK}},
            gauge={
                "axis": {
                    "range": [0, max_scaled],
                    "tickcolor": TEXT_DARK,
                    "tickfont": {"color": TEXT_DARK, "size": 11},
                },
                "bar": {"color": gauge_bar_color, "thickness": 0.72},
                "bgcolor": "#E2E8F0",
                "borderwidth": 0,
                "threshold": {
                    "line": {"color": TARGET_COLOR, "width": 4},
                    "thickness": 0.85,
                    "value": target_scaled,
                },
            },
        )
    )
    fig.update_layout(
        paper_bgcolor=CARD_BG,
        plot_bgcolor=CARD_BG,
        font={"color": TEXT_DARK},
        hoverlabel=dict(bgcolor=CARD_BG, bordercolor=BORDER_COLOR, font=dict(color=TEXT_DARK)),
        height=265,
        margin=dict(l=22, r=22, t=55, b=10),
    )
    return fig


def style_chart(fig, height=400, title=None):
    fig.update_layout(
        title=dict(text=title, font=dict(color=NAVY, size=16)) if title else None,
        paper_bgcolor=CARD_BG,
        plot_bgcolor=CARD_BG,
        font=dict(color=TEXT_DARK),
        height=height,
        margin=dict(l=24, r=24, t=56 if title else 28, b=32),
        hoverlabel=dict(bgcolor=CARD_BG, bordercolor=BORDER_COLOR, font=dict(color=TEXT_DARK)),
        legend=dict(
            bgcolor="rgba(255,255,255,0.95)",
            bordercolor=BORDER_COLOR,
            font=dict(color=TEXT_DARK),
            title=dict(font=dict(color=TEXT_DARK)),
        ),
    )
    return fig


# ==============================================================================
# 3. Dashboard-Seiten (Tabs)
# ==============================================================================
tab1, tab2, tab3 = st.tabs(["KPI Overview", "Regional Details", "Development Over Time"])

with tab1:
    st.subheader("Performance KPIs Overview")

    prof_c, prof_p = cur_df["Bruttogewinn"].sum(), prev_df["Bruttogewinn"].sum()
    ret_c, ret_p = cur_df["Retailer code"].nunique(), prev_df["Retailer code"].nunique()

    margin_c = (prof_c / rev_c * 100) if rev_c else 0.0
    margin_p = (prof_p / rev_p * 100) if rev_p else 0.0
    margin_diff = margin_c - margin_p

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown('<div class="kpi-card">', unsafe_allow_html=True)
        st.plotly_chart(
            make_gauge("Revenue", rev_c, rev_p, rev_target_m * 1e6, rev_target_m * 1.2 * 1e6, suffix="M", div=1e6),
            width="stretch",
        )
        rev_att = rev_c / (rev_target_m * 1e6)
        st.progress(min(max(rev_att, 0.0), 1.0))
        st.markdown(
            f'<div class="target-note">Target: {rev_target_m:.1f}M ({rev_att*100:.1f}% attained)</div></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown('<div class="kpi-card">', unsafe_allow_html=True)
        st.plotly_chart(
            make_gauge("Profit", prof_c, prof_p, prof_target_m * 1e6, prof_target_m * 1.2 * 1e6, suffix="M", div=1e6),
            width="stretch",
        )
        prof_att = prof_c / (prof_target_m * 1e6)
        st.progress(min(max(prof_att, 0.0), 1.0))
        st.markdown(
            f'<div class="target-note">Target: {prof_target_m:.1f}M ({prof_att*100:.1f}% attained)</div></div>',
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown('<div class="kpi-card">', unsafe_allow_html=True)
        st.plotly_chart(
            make_gauge("Number of Retailers", ret_c, ret_p, ret_target, ret_target * 1.2, suffix="", div=1.0),
            width="stretch",
        )
        ret_att = ret_c / ret_target
        st.progress(min(max(ret_att, 0.0), 1.0))
        st.markdown(
            f'<div class="target-note">Target: {ret_target} ({ret_att*100:.1f}% attained)</div></div>',
            unsafe_allow_html=True,
        )

    st.markdown("")
    m1, m2, m3 = st.columns(3)
    m_tri = "▲" if margin_diff > 0 else ("▼" if margin_diff < 0 else "")
    m_col = GREEN_UP if margin_diff > 0 else (RED_DOWN if margin_diff < 0 else TEXT_MUTED)
    with m1:
        st.markdown(
            f'<div class="summary-card"><b>Gross Margin %</b><br>'
            f'<span style="font-size:1.4rem;color:{NAVY};font-weight:700;">{margin_c:.1f}%</span> '
            f'<span style="color:{m_col};font-weight:600;">{m_tri} {abs(margin_diff):.1f} pp vs. PY</span></div>',
            unsafe_allow_html=True,
        )
    with m2:
        rev_gap_m = (rev_c - rev_target_m * 1e6) / 1e6
        g_col = GREEN_UP if rev_gap_m >= 0 else RED_DOWN
        st.markdown(
            f'<div class="summary-card"><b>Revenue Gap to Target</b><br>'
            f'<span style="font-size:1.4rem;color:{g_col};font-weight:700;">{rev_gap_m:+.1f}M</span> '
            f'<span style="color:{TEXT_MUTED};">vs. {rev_target_m:.1f}M</span></div>',
            unsafe_allow_html=True,
        )
    with m3:
        avg_rev_ret = (rev_c / ret_c / 1e3) if ret_c else 0.0
        st.markdown(
            f'<div class="summary-card"><b>Avg. Revenue per Retailer</b><br>'
            f'<span style="font-size:1.4rem;color:{NAVY};font-weight:700;">{avg_rev_ret:,.1f}K</span> '
            f'<span style="color:{TEXT_MUTED};">in selected period</span></div>',
            unsafe_allow_html=True,
        )

    st.markdown("")
    col_l, col_r = st.columns(2)

    with col_l:
        st.markdown("#### Top Retailers Worldwide")
        ret_cur = (
            cur_df.groupby(["Retailer name", "Country"], as_index=False)
            .agg(Revenue=("Umsatz", "sum"), Profit=("Bruttogewinn", "sum"))
        )
        ret_prev = (
            prev_df.groupby(["Retailer name", "Country"], as_index=False)
            .agg(Revenue_PY=("Umsatz", "sum"))
        )
        top_ret = ret_cur.merge(ret_prev, on=["Retailer name", "Country"], how="left").fillna({"Revenue_PY": 0.0})
        top_ret = top_ret.sort_values("Revenue", ascending=False).head(7).copy()
        top_ret["Share %"] = top_ret["Revenue"] / rev_c * 100 if rev_c else 0.0
        top_ret["Rev % Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(top_ret["Revenue"], top_ret["Revenue_PY"])]

        top_ret_export = top_ret[["Retailer name", "Country", "Revenue", "Profit", "Share %", "Rev % Δ"]].copy()
        top_ret_view = pd.DataFrame({
            "Retailer name": top_ret["Retailer name"],
            "Country": top_ret["Country"],
            "Revenue": (top_ret["Revenue"] / 1e6).map(lambda x: f"{x:.2f}M"),
            "Profit": (top_ret["Profit"] / 1e6).map(lambda x: f"{x:.2f}M"),
            "Share %": top_ret["Share %"].map(lambda x: f"{x:.1f}%"),
            "Rev % Δ": top_ret["Rev % Δ"],
        }).style.map(style_delta_col, subset=["Rev % Δ"])
        st.dataframe(top_ret_view, width="stretch", hide_index=True)
        st.download_button(
            "Download Top Retailers (CSV)",
            data=top_ret_export.to_csv(index=False).encode("utf-8"),
            file_name="top_retailers.csv",
            mime="text/csv",
        )

    with col_r:
        st.markdown("#### Fastest Growing Segments")
        seg_c = cur_df.groupby("Händlertyp")["Retailer code"].nunique().rename("Retailers")
        seg_p = prev_df.groupby("Händlertyp")["Retailer code"].nunique().rename("Retailers_PY")
        seg = pd.concat([seg_c, seg_p], axis=1).fillna(0)
        seg["pct_raw"] = seg.apply(lambda r: pct_change(r["Retailers"], r["Retailers_PY"]), axis=1)
        seg["% Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(seg["Retailers"], seg["Retailers_PY"])]
        seg = seg.sort_values("pct_raw", ascending=False).reset_index()
        seg.rename(columns={"Händlertyp": "Retailer type"}, inplace=True)
        seg["Retailers"] = seg["Retailers"].astype(int)
        seg_view = seg[["Retailer type", "Retailers", "% Δ"]].style.map(style_delta_col, subset=["% Δ"])
        st.dataframe(seg_view, width="stretch", hide_index=True)

with tab2:
    st.subheader("Regional Details")

    st.markdown("#### Average Retailer Profit per Country")
    country_kpi = (
        cur_df.groupby("Country", as_index=False)
        .agg(Profit=("Bruttogewinn", "sum"), Retailers=("Retailer code", "nunique"))
    )
    country_kpi["Avg Profit"] = country_kpi["Profit"] / country_kpi["Retailers"].replace(0, 1)

    fig_map = px.choropleth(
        country_kpi,
        locations="Country",
        locationmode="country names",
        color="Avg Profit",
        color_continuous_scale=map_scale,
        hover_name="Country",
        hover_data={"Profit": ":,.0f", "Retailers": True, "Avg Profit": ":,.0f"},
        labels={"Avg Profit": "Avg. Profit"},
    )
    fig_map.update_geos(
        projection_type="natural earth",
        showland=True,
        landcolor="#E8EEF5",
        showocean=True,
        oceancolor="#F7F9FC",
        showcountries=True,
        countrycolor="#9FB3C8",
        showframe=False,
        coastlinecolor="#829AB1",
    )
    fig_map.update_coloraxes(
        colorbar=dict(
            title=dict(text="Avg. Profit", font=dict(color=TEXT_DARK)),
            tickfont=dict(color=TEXT_DARK),
        )
    )
    fig_map = style_chart(fig_map, height=580)
    st.plotly_chart(fig_map, width="stretch")

    c_rank, c_heat = st.columns(2)
    with c_rank:
        st.markdown("#### Country Leaderboard (Avg. Profit)")
        top_countries = country_kpi.sort_values("Avg Profit", ascending=False).head(10).sort_values("Avg Profit", ascending=True)
        fig_rank = px.bar(
            top_countries,
            x="Avg Profit",
            y="Country",
            orientation="h",
            color_discrete_sequence=[trend_color],
        )
        fig_rank.update_xaxes(title=dict(text="Avg. Profit", font=dict(color=TEXT_DARK)), tickfont=dict(color=TEXT_DARK), gridcolor="#E2E8F0")
        fig_rank.update_yaxes(title="", tickfont=dict(color=TEXT_DARK))
        fig_rank = style_chart(fig_rank, height=380)
        st.plotly_chart(fig_rank, width="stretch")

    with c_heat:
        st.markdown("#### Heatmap: Retailer Type × Product Line")
        hm_grp = cur_df.groupby(["Händlertyp", "Produktlinie"], as_index=False)["Bruttogewinn"].sum()
        ret_cnt_h = cur_df.groupby("Händlertyp")["Retailer code"].nunique().rename("RetCnt")
        hm_grp = hm_grp.merge(ret_cnt_h, on="Händlertyp")
        hm_grp["Avg Profit"] = hm_grp["Bruttogewinn"] / hm_grp["RetCnt"].replace(0, 1)
        hm_pivot = hm_grp.pivot(index="Händlertyp", columns="Produktlinie", values="Avg Profit").fillna(0)
        fig_heat = px.imshow(
            hm_pivot,
            color_continuous_scale=map_scale,
            aspect="auto",
            text_auto=".0f",
            labels=dict(x="Product line", y="Retailer type", color="Avg. Profit"),
        )
        fig_heat.update_xaxes(tickfont=dict(color=TEXT_DARK))
        fig_heat.update_yaxes(tickfont=dict(color=TEXT_DARK))
        fig_heat = style_chart(fig_heat, height=380)
        st.plotly_chart(fig_heat, width="stretch")

    st.markdown("#### Average Profit of Product Lines Across Retailer Types")
    grp = cur_df.groupby(["Händlertyp", "Produktlinie"], as_index=False)["Bruttogewinn"].sum()
    ret_cnt = cur_df.groupby("Händlertyp")["Retailer code"].nunique().rename("RetCnt")
    grp = grp.merge(ret_cnt, on="Händlertyp")
    grp["Avg Profit"] = grp["Bruttogewinn"] / grp["RetCnt"].replace(0, 1)
    grp.rename(columns={"Händlertyp": "Retailer type", "Produktlinie": "Product line"}, inplace=True)

    fig_bar = px.bar(
        grp,
        x="Retailer type",
        y="Avg Profit",
        color="Product line",
        barmode="stack",
        color_discrete_sequence=trend_palette,
    )
    fig_bar.update_xaxes(
        title=dict(text="", font=dict(color=TEXT_DARK)),
        tickangle=-20,
        tickfont=dict(color=TEXT_DARK),
    )
    fig_bar.update_yaxes(
        title=dict(text="Avg. Profit per Retailer", font=dict(color=TEXT_DARK)),
        gridcolor="#E2E8F0",
        tickfont=dict(color=TEXT_DARK),
    )
    fig_bar = style_chart(fig_bar, height=420)
    st.plotly_chart(fig_bar, width="stretch")

    st.markdown("#### Top 5 Retailer Development vs. Previous Year")

    def ret_agg(d):
        return d.groupby("Retailer name").agg(
            Product_types=("Product type", "nunique"),
            Products=("Product number", "nunique"),
            Quantity=("Quantity", "sum"),
            Profit=("Bruttogewinn", "sum"),
            Revenue=("Umsatz", "sum"),
        )

    r_cur = ret_agg(cur_df)
    r_prev = ret_agg(prev_df)
    top5 = r_cur.sort_values("Profit", ascending=False).head(5).copy()
    joined = top5.join(r_prev, rsuffix="_PY").fillna(0)

    out = pd.DataFrame(index=joined.index)
    out["Product types"] = joined["Product_types"].astype(int)
    out["PT % Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(joined["Product_types"], joined["Product_types_PY"])]
    out["Products"] = joined["Products"].astype(int)
    out["Prod % Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(joined["Products"], joined["Products_PY"])]
    out["Quantity"] = joined["Quantity"].astype(int)
    out["Qty % Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(joined["Quantity"], joined["Quantity_PY"])]
    out["Margin %"] = [f"{(p/r*100):.1f}%" if r else "0.0%" for p, r in zip(joined["Profit"], joined["Revenue"])]
    out["Profit"] = joined["Profit"].map(lambda x: f"{x:,.0f}")
    out["Profit % Δ"] = [fmt_delta_triangle(a, b) for a, b in zip(joined["Profit"], joined["Profit_PY"])]

    delta_cols = ["PT % Δ", "Prod % Δ", "Qty % Δ", "Profit % Δ"]
    out_reset = out.reset_index().rename(columns={"Retailer name": "Retailer"})
    out_styled = out_reset.style.map(style_delta_col, subset=delta_cols)
    st.dataframe(out_styled, width="stretch", hide_index=True)
    st.download_button(
        "Download Top 5 Development (CSV)",
        data=out_reset.to_csv(index=False).encode("utf-8"),
        file_name="top5_retailer_development.csv",
        mime="text/csv",
    )

with tab3:
    st.subheader("Development Over Time")

    def monthly_agg(d):
        m = (
            d.assign(YM=d["Date"].dt.to_period("M").dt.to_timestamp())
            .groupby("YM", as_index=False)
            .agg(
                Revenue=("Umsatz", "sum"),
                Profit=("Bruttogewinn", "sum"),
                Retailers=("Retailer code", "nunique"),
            )
        )
        m["Avg Profit per Retailer"] = m["Profit"] / m["Retailers"].replace(0, 1)
        return m.sort_values("YM")

    m_cur = monthly_agg(cur_df)
    m_prev = monthly_agg(prev_df)
    m_prev_aligned = m_prev.copy()
    m_prev_aligned["YM"] = m_prev_aligned["YM"] + pd.DateOffset(years=1)

    all_y1 = list(m_cur["Avg Profit per Retailer"])
    if not m_prev_aligned.empty:
        all_y1 += list(m_prev_aligned["Avg Profit per Retailer"])
    y1_min = min(all_y1) * 0.78 if all_y1 else 0
    y1_max = max(all_y1) * 1.12 if all_y1 else 100000

    fig_line1 = go.Figure()
    fig_line1.add_trace(
        go.Scatter(
            x=m_cur["YM"],
            y=m_cur["Avg Profit per Retailer"],
            mode="lines+markers+text",
            name="Avg. profit per retailer",
            text=m_cur["Avg Profit per Retailer"].map(lambda v: f"{v/1000:.1f}K"),
            textposition="top center",
            cliponaxis=False,
            textfont=dict(color=TEXT_DARK, size=11),
            line=dict(color=trend_color, width=3, shape="spline"),
            marker=dict(size=7, color=trend_color),
        )
    )
    if show_rolling and len(m_cur) >= 2:
        roll = m_cur["Avg Profit per Retailer"].rolling(3, min_periods=1).mean()
        fig_line1.add_trace(
            go.Scatter(
                x=m_cur["YM"],
                y=roll,
                mode="lines",
                name="3-month rolling avg.",
                line=dict(color=NAVY, width=2, dash="dash"),
            )
        )
    if not m_prev_aligned.empty:
        fig_line1.add_trace(
            go.Scatter(
                x=m_prev_aligned["YM"],
                y=m_prev_aligned["Avg Profit per Retailer"],
                mode="lines+markers+text",
                name="Avg. profit per retailer (previous year)",
                text=m_prev_aligned["Avg Profit per Retailer"].map(lambda v: f"{v/1000:.1f}K"),
                textposition="bottom center",
                cliponaxis=False,
                textfont=dict(color=TEXT_DARK, size=11),
                line=dict(color=trend_light, width=2.5, shape="spline"),
                marker=dict(size=6, color=trend_light),
            )
        )
    fig_line1.update_xaxes(tickformat="%b %Y", tickfont=dict(color=TEXT_DARK), gridcolor="#EEF2F6")
    fig_line1.update_yaxes(
        title=dict(text="Avg. Profit per Retailer", font=dict(color=TEXT_DARK)),
        range=[y1_min, y1_max],
        gridcolor="#E2E8F0",
        tickfont=dict(color=TEXT_DARK),
    )
    fig_line1 = style_chart(fig_line1, height=430, title="Retailer Performance Over Time")
    fig_line1.update_layout(
        legend=dict(
            orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
            bgcolor="rgba(255,255,255,0.95)", bordercolor=BORDER_COLOR, font=dict(color=TEXT_DARK),
        ),
        margin=dict(l=24, r=24, t=84, b=36),
    )
    st.plotly_chart(fig_line1, width="stretch")

    y2_vals = list(m_cur["Retailers"])
    y2_min = max(0, int(min(y2_vals) * 0.85)) if y2_vals else 0
    y2_max = int(max(y2_vals) * 1.10) if y2_vals else 100

    fig_line2 = go.Figure()
    fig_line2.add_trace(
        go.Scatter(
            x=m_cur["YM"],
            y=m_cur["Retailers"],
            mode="lines+markers+text",
            name="Number of contracted retailers",
            text=m_cur["Retailers"],
            textposition="top center",
            cliponaxis=False,
            textfont=dict(color=TEXT_DARK, size=11),
            line=dict(color=trend_color, width=3),
            marker=dict(size=7, color=trend_color),
        )
    )
    fig_line2.update_xaxes(tickformat="%b %Y", tickfont=dict(color=TEXT_DARK), gridcolor="#EEF2F6")
    fig_line2.update_yaxes(
        title=dict(text="Contracted Retailers", font=dict(color=TEXT_DARK)),
        range=[y2_min, y2_max],
        gridcolor="#E2E8F0",
        tickfont=dict(color=TEXT_DARK),
    )
    fig_line2 = style_chart(fig_line2, height=380, title="Number of Contracted Retailers")
    fig_line2.update_layout(showlegend=False, margin=dict(l=24, r=24, t=56, b=36))
    st.plotly_chart(fig_line2, width="stretch")

    c_yoy, c_churn = st.columns(2)
    with c_yoy:
        st.markdown("#### Monthly Revenue YoY % Change")
        m_cmp = m_cur[["YM", "Revenue"]].merge(
            m_prev_aligned[["YM", "Revenue"]].rename(columns={"Revenue": "Revenue_PY"}),
            on="YM",
            how="left",
        ).fillna({"Revenue_PY": 0.0})
        m_cmp["YoY %"] = [pct_change(a, b) for a, b in zip(m_cmp["Revenue"], m_cmp["Revenue_PY"])]
        bar_cols = [GREEN_UP if v >= 0 else RED_DOWN for v in m_cmp["YoY %"]]
        fig_yoy = go.Figure(
            go.Bar(
                x=m_cmp["YM"],
                y=m_cmp["YoY %"],
                marker_color=bar_cols,
                text=m_cmp["YoY %"].map(lambda v: f"{v:+.1f}%"),
                textposition="outside",
                cliponaxis=False,
                textfont=dict(color=TEXT_DARK, size=11),
            )
        )
        fig_yoy.update_xaxes(tickformat="%b %Y", tickfont=dict(color=TEXT_DARK))
        fig_yoy.update_yaxes(title=dict(text="YoY %", font=dict(color=TEXT_DARK)), tickfont=dict(color=TEXT_DARK), gridcolor="#E2E8F0")
        fig_yoy = style_chart(fig_yoy, height=340)
        st.plotly_chart(fig_yoy, width="stretch")

    with c_churn:
        st.markdown("#### Monthly Retailer New vs. Churned")
        months = sorted(cur_df["Date"].dt.to_period("M").unique())
        sets_by_m = {
            m: set(cur_df.loc[cur_df["Date"].dt.to_period("M") == m, "Retailer code"].unique())
            for m in months
        }
        rows = []
        prev_set = set()
        for idx_m, m in enumerate(months):
            cur_set = sets_by_m[m]
            new_cnt = len(cur_set - prev_set) if idx_m > 0 else 0
            churn_cnt = -len(prev_set - cur_set) if idx_m > 0 else 0
            rows.append({"YM": m.to_timestamp(), "New": new_cnt, "Churned": churn_cnt})
            prev_set = cur_set
        churn_df = pd.DataFrame(rows)
        fig_ch = go.Figure()
        fig_ch.add_trace(go.Bar(x=churn_df["YM"], y=churn_df["New"], name="New retailers", marker_color=GREEN_UP))
        fig_ch.add_trace(go.Bar(x=churn_df["YM"], y=churn_df["Churned"], name="Churned retailers", marker_color=RED_DOWN))
        fig_ch.update_layout(barmode="relative")
        fig_ch.update_xaxes(tickformat="%b %Y", tickfont=dict(color=TEXT_DARK))
        fig_ch.update_yaxes(title=dict(text="Retailers Δ", font=dict(color=TEXT_DARK)), tickfont=dict(color=TEXT_DARK), gridcolor="#E2E8F0")
        fig_ch = style_chart(fig_ch, height=340)
        st.plotly_chart(fig_ch, width="stretch")



