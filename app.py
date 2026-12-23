"""
app.py
======
Delivery delay analyzer — sidebar-navigated Streamlit app where every view
fits cleanly on one laptop screen without endless scrolling.

Run locally:
    streamlit run app.py
"""

from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

from excel_report import build_excel_report
from generate_data import generate_orders
from logic import (
    REQUIRED_COLUMNS,
    SLOT_ORDER,
    analyze_orders,
    area_slot_breakdown,
    compute_summary,
    group_performance,
    validate_columns,
)


# Restrained palette — color only carries data meaning
INK = "#14181F"
INK_MUTED = "#525B68"
BORDER = "#DDE1E6"
GRID = "#ECEFF2"
SURFACE = "#FFFFFF"
GREEN = "#15803D"
AMBER = "#B45309"
RED = "#B91C1C"
SLATE_BAR = "#334155"

SHORT_SLOTS = {
    "Morning (6 AM-12 PM)": "Morning",
    "Lunch Rush (12 PM-3 PM)": "Lunch",
    "Afternoon (3 PM-6 PM)": "Afternoon",
    "Evening Rush (6 PM-10 PM)": "Evening",
    "Late Night (10 PM-6 AM)": "Night",
}

PLOTLY_CONFIG = {"displayModeBar": False}


st.set_page_config(
    page_title="Delivery delay analyzer",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
        background-color: #F6F7F5 !important;
        color: #14181F !important;
    }

    #MainMenu, footer { visibility: hidden; }

    /* Compact top padding so Overview fits inside one laptop screen */
    .block-container {
        max-width: 1280px;
        padding-top: 0.9rem !important;
        padding-bottom: 0.8rem !important;
        padding-left: 1.4rem !important;
        padding-right: 1.4rem !important;
    }
    header[data-testid="stHeader"] {
        background: transparent !important;
        height: 2.2rem !important;
    }

    /* Crisp white left sidebar */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #DDE1E6 !important;
        min-width: 245px !important;
        max-width: 245px !important;
    }
    section[data-testid="stSidebar"] > div:first-child {
        padding-top: 1.1rem !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }
    .sb-brand {
        font-size: 1.05rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.02em;
        margin: 0 0 0.25rem 0;
        line-height: 1.3;
    }
    .sb-sub {
        font-size: 0.78rem;
        color: #525B68;
        margin: 0 0 0.9rem 0;
        line-height: 1.35;
    }
    .sb-label {
        font-size: 0.76rem;
        font-weight: 600;
        color: #525B68;
        margin: 0.75rem 0 0.25rem 0;
    }
    .sb-hr {
        border: 0;
        border-top: 1px solid #ECEFF2;
        margin: 0.75rem 0;
    }

    /* Make sidebar radio items look like clean nav rows */
    section[data-testid="stSidebar"] div[role="radiogroup"] {
        gap: 0.18rem;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label {
        padding: 0.36rem 0.55rem;
        border-radius: 6px;
        margin: 0;
        font-size: 0.88rem;
        font-weight: 500;
    }
    section[data-testid="stSidebar"] div[role="radiogroup"] label:hover {
        background-color: #F3F4F6;
    }

    /* Page header */
    .page-title {
        font-size: 1.38rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.025em;
        line-height: 1.15;
        margin: 0;
    }
    .page-sub {
        font-size: 0.82rem;
        color: #525B68;
        margin: 0.2rem 0 0.65rem 0;
        line-height: 1.4;
    }

    /* Compact hairline-divided KPI ledger strip */
    .kpi-strip {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-radius: 8px;
        overflow: hidden;
        margin-top: 0.55rem;
        margin-bottom: 0.5rem;
    }
    .kpi-cell {
        padding: 0.65rem 1rem;
        border-right: 1px solid #DDE1E6;
    }
    .kpi-cell:last-child { border-right: none; }
    .kpi-name {
        font-size: 0.74rem;
        font-weight: 500;
        color: #525B68;
        margin-bottom: 0.15rem;
    }
    .kpi-num {
        font-size: 1.48rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.02em;
        line-height: 1.1;
        font-variant-numeric: tabular-nums;
    }
    .kpi-meta {
        font-size: 0.72rem;
        color: #525B68;
        margin-top: 0.18rem;
        font-variant-numeric: tabular-nums;
    }
    .tone-green { color: #15803D !important; }
    .tone-amber { color: #B45309 !important; }
    .tone-red { color: #B91C1C !important; }

    /* One quiet focus callout */
    .focus-line {
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-left: 3px solid #14181F;
        border-radius: 6px;
        padding: 0.45rem 0.85rem;
        font-size: 0.82rem;
        color: #14181F;
        margin-bottom: 0.65rem;
    }
    .focus-line.is-breach { border-left-color: #B91C1C; }

    /* Chart panel headings */
    .chart-title {
        font-size: 0.88rem;
        font-weight: 600;
        color: #14181F;
        margin: 0;
        line-height: 1.25;
    }
    .chart-desc {
        font-size: 0.74rem;
        color: #525B68;
        margin: 0.05rem 0 0.15rem 0;
    }

    /* Crisp white flat borders for chart containers */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #DDE1E6 !important;
        border-radius: 8px !important;
        box-shadow: none !important;
        padding: 0.55rem 0.75rem 0.25rem 0.75rem !important;
    }

    /* Tight vertical rhythm between Streamlit widgets */
    div[data-testid="stVerticalBlock"] {
        gap: 0.45rem;
    }

    /* Primary Excel button */
    div.stDownloadButton > button[kind="primary"] {
        background-color: #14181F !important;
        border: 1px solid #14181F !important;
        color: #FFFFFF !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
        font-size: 0.82rem !important;
        padding: 0.42rem 0.85rem !important;
        box-shadow: none !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #27303F !important;
    }

    [data-testid="stDataFrame"] {
        font-variant-numeric: tabular-nums;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def style_figure(fig: go.Figure, height: int = 195) -> go.Figure:
    fig.update_layout(
        height=height,
        margin=dict(l=4, r=18, t=18, b=8),
        paper_bgcolor=SURFACE,
        plot_bgcolor=SURFACE,
        font=dict(family="Inter, Segoe UI, sans-serif", color=INK, size=11),
        showlegend=False,
        xaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK_MUTED, size=10)),
        yaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK, size=10)),
    )
    return fig


def status_color(pct: float, goal_pct: float) -> str:
    if pct >= goal_pct:
        return GREEN
    if pct >= goal_pct - 10:
        return AMBER
    return RED


@st.cache_data
def load_sample_data() -> pd.DataFrame:
    sample_path = Path(__file__).resolve().parent / "data" / "hyderabad_sample_orders.csv"
    if sample_path.exists():
        return pd.read_csv(sample_path, dtype=str)
    return generate_orders()


def read_uploaded_file(uploaded_file) -> pd.DataFrame:
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def build_focus_sentence(filtered_df: pd.DataFrame, summary: dict, goal_pct: float) -> tuple[str, bool]:
    if summary["late_orders"] == 0:
        return "All delivered orders in this view met the delivery promise.", False

    matrix = area_slot_breakdown(filtered_df)
    if matrix.empty:
        return f"Most common delay step across {summary['late_orders']} late orders: {summary['biggest_delay_cause']}.", True

    meaningful = matrix[matrix["Delivered"] >= 10]
    worst = (meaningful if not meaningful.empty else matrix).iloc[0]
    is_breach = worst["On-Time %"] < goal_pct

    step_avgs = {
        "picking": float(worst["Avg Pick (m)"]),
        "rider wait": float(worst["Avg Wait (m)"]),
        "road travel": float(worst["Avg Road (m)"]),
    }
    slowest_step = max(step_avgs, key=step_avgs.get)
    slowest_min = step_avgs[slowest_step]

    text = (
        f"<strong>Focus first on {worst['Area']} ({worst['Time Slot']}):</strong> "
        f"{worst['On-Time %']:.1f}% on-time ({int(worst['Late'])} late of {int(worst['Delivered'])}). "
        f"Slowest step is {slowest_step} at {slowest_min:.1f} min average."
    )
    return text, is_breach


def main() -> None:
    # Session-persisted source & targets so switching sidebar views never resets them
    st.session_state.setdefault("data_mode", "Hyderabad sample data")
    st.session_state.setdefault("target_minutes", 10)
    st.session_state.setdefault("goal_pct", 80)
    st.session_state.setdefault("manager_notes", {})

    # ---- SIDEBAR: Navigation + Global Filters + Report Download ----
    with st.sidebar:
        st.markdown('<p class="sb-brand">Delivery delay analyzer</p>', unsafe_allow_html=True)
        st.markdown('<p class="sb-sub">Hyderabad dark-store shift tool</p>', unsafe_allow_html=True)

        page = st.radio(
            "Navigation",
            ["Overview", "Late orders", "Area and shift", "All orders", "Data and settings"],
            label_visibility="collapsed",
        )

        st.markdown('<hr class="sb-hr">', unsafe_allow_html=True)

        # Load current dataset before rendering filter options
        target_minutes = int(st.session_state["target_minutes"])
        goal_pct = int(st.session_state["goal_pct"])
        raw_df = st.session_state.get("uploaded_df") if st.session_state["data_mode"] == "Upload CSV or Excel" else load_sample_data()
        if raw_df is None:
            raw_df = load_sample_data()

        raw_df = raw_df.copy()
        raw_df.columns = [str(c).strip().lower() for c in raw_df.columns]
        has_valid_cols = len(validate_columns(raw_df)) == 0

        if has_valid_cols:
            analyzed_all = analyze_orders(raw_df, target_minutes=float(target_minutes))
            st.markdown('<p class="sb-label">Filter view</p>', unsafe_allow_html=True)
            areas = sorted(analyzed_all["store_area"].dropna().unique().tolist())
            slots = [s for s in SLOT_ORDER if s in analyzed_all["time_slot"].unique()]
            categories = sorted(analyzed_all["category"].dropna().unique().tolist())

            sel_areas = st.multiselect("Area", areas, placeholder="All areas")
            sel_slots = st.multiselect("Time slot", slots, placeholder="All shifts")
            sel_cats = st.multiselect("Category", categories, placeholder="All categories")

            filtered_df = analyzed_all.copy()
            if sel_areas:
                filtered_df = filtered_df[filtered_df["store_area"].isin(sel_areas)]
            if sel_slots:
                filtered_df = filtered_df[filtered_df["time_slot"].isin(sel_slots)]
            if sel_cats:
                filtered_df = filtered_df[filtered_df["category"].isin(sel_cats)]
        else:
            analyzed_all = pd.DataFrame()
            filtered_df = pd.DataFrame()

        st.markdown('<hr class="sb-hr">', unsafe_allow_html=True)
        download_slot = st.empty()
        st.caption(f"Promise: {target_minutes} min · Goal: {goal_pct}% · Simulated data")

    # ---- PAGE: Data and settings (Upload CSV / Excel + Targets) ----
    if page == "Data and settings":
        st.markdown('<h1 class="page-title">Data and settings</h1>', unsafe_allow_html=True)
        st.markdown('<p class="page-sub">Choose sample data or upload your own daily order sheet, and set your store targets.</p>', unsafe_allow_html=True)

        with st.container(border=True):
            c1, c2 = st.columns([1.4, 1], gap="large")
            with c1:
                chosen_mode = st.radio(
                    "Order data source",
                    ["Hyderabad sample data", "Upload CSV or Excel"],
                    index=0 if st.session_state["data_mode"] == "Hyderabad sample data" else 1,
                )
                st.session_state["data_mode"] = chosen_mode

                if chosen_mode == "Upload CSV or Excel":
                    uploaded = st.file_uploader("Upload order file (.csv, .xlsx, .xls)", type=["csv", "xlsx", "xls"])
                    if uploaded is not None:
                        try:
                            up_df = read_uploaded_file(uploaded)
                            up_df.columns = [str(c).strip().lower() for c in up_df.columns]
                            missing = validate_columns(up_df)
                            if missing:
                                st.error(f"Missing required column(s): {', '.join(missing)}")
                            else:
                                st.session_state["uploaded_df"] = up_df
                                st.session_state["uploaded_name"] = uploaded.name
                                st.success(f"Loaded {len(up_df):,} rows from {uploaded.name}. Switch to Overview in the sidebar.")
                        except Exception as err:
                            st.error(f"Could not read file: {err}")
                    elif "uploaded_name" in st.session_state:
                        st.info(f"Currently using: {st.session_state['uploaded_name']}")
                    st.download_button(
                        label="Download blank CSV template",
                        data=(",".join(REQUIRED_COLUMNS) + ",rider_id\n").encode("utf-8"),
                        file_name="dark_store_orders_template.csv",
                        mime="text/csv",
                    )
                else:
                    st.caption("Using 1,200 simulated Hyderabad orders across 6 areas (Oct 5–11, 2026). Not real private company data.")

            with c2:
                st.number_input("Delivery promise (minutes)", min_value=5, max_value=30, step=1, key="target_minutes")
                st.number_input("On-time goal (%)", min_value=50, max_value=95, step=5, key="goal_pct")
                st.caption("Changes update Overview, tables, and the Excel report right away.")

        if not filtered_df.empty:
            xb = build_excel_report(
                filtered_df,
                target_minutes=float(st.session_state["target_minutes"]),
                goal_pct=float(st.session_state["goal_pct"]),
                manager_notes=st.session_state["manager_notes"],
            )
            download_slot.download_button(
                label="Download Excel report",
                data=xb,
                file_name="Dark_Store_SLA_Shift_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )
        return

    # Guard empty filters or missing columns
    if not has_valid_cols:
        st.error(f"Missing required column(s): {', '.join(validate_columns(raw_df))}. Open Data and settings to fix.")
        st.stop()

    if filtered_df.empty:
        st.warning("No orders match the current sidebar filters. Clear a filter to continue.")
        st.stop()

    summary = compute_summary(filtered_df, target_minutes=float(target_minutes), goal_pct=float(goal_pct))
    late_df = filtered_df[filtered_df["sla_result"] == "Late"]

    # Always wire the sidebar Excel download button to the active filtered view
    excel_bytes = build_excel_report(
        filtered_df,
        target_minutes=float(target_minutes),
        goal_pct=float(goal_pct),
        manager_notes=st.session_state["manager_notes"],
    )
    download_slot.download_button(
        label="Download Excel report",
        data=excel_bytes,
        file_name="Dark_Store_SLA_Shift_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    if summary["incomplete_orders"] > 0:
        st.warning(f"{summary['incomplete_orders']} row(s) had missing or invalid timestamps and were excluded from the on-time rate.")

    top_cause = summary["biggest_delay_cause"]
    top_cause_hits = (
        int(late_df["main_cause"].str.contains(top_cause, regex=False).sum())
        if not late_df.empty and top_cause != "None"
        else 0
    )

    # ---- PAGE 1: OVERVIEW (fits completely inside one laptop viewport) ----
    if page == "Overview":
        st.markdown('<h1 class="page-title">Overview</h1>', unsafe_allow_html=True)
        st.markdown(
            f'<p class="page-sub">{summary["delivered_orders"]:,} delivered orders ({summary["cancelled_orders"]} cancelled excluded) &middot; {target_minutes}-min promise &middot; {goal_pct}% goal</p>',
            unsafe_allow_html=True,
        )

        sla_tone = "tone-green" if summary["sla_pct"] >= goal_pct else ("tone-amber" if summary["sla_pct"] >= goal_pct - 10 else "tone-red")
        late_share = round((summary["late_orders"] / summary["delivered_orders"]) * 100, 1) if summary["delivered_orders"] else 0.0
        gap_word = "above" if summary["goal_gap_pct"] >= 0 else "below"
        total_tone = "tone-green" if summary["avg_total_min"] <= target_minutes else "tone-red"

        st.markdown(
            f"""
            <div class="kpi-strip">
                <div class="kpi-cell">
                    <div class="kpi-name">On-time rate</div>
                    <div class="kpi-num {sla_tone}">{summary['sla_pct']:.1f}%</div>
                    <div class="kpi-meta">{abs(summary['goal_gap_pct']):.1f} pts {gap_word} {goal_pct}% goal</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Late orders</div>
                    <div class="kpi-num">{summary['late_orders']:,}</div>
                    <div class="kpi-meta">{late_share:.1f}% of delivered orders</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Avg delivery time</div>
                    <div class="kpi-num {total_tone}">{summary['avg_total_min']:.1f} min</div>
                    <div class="kpi-meta">Target: {target_minutes} min or less</div>
                </div>
                <div class="kpi-cell">
                    <div class="kpi-name">Top late step</div>
                    <div class="kpi-num" style="font-size:1.3rem;padding-top:0.15rem;">{top_cause}</div>
                    <div class="kpi-meta">{top_cause_hits} of {summary['late_orders']} late orders</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        focus_html, is_breach = build_focus_sentence(filtered_df, summary, float(goal_pct))
        st.markdown(f'<div class="focus-line {"is-breach" if is_breach else ""}">{focus_html}</div>', unsafe_allow_html=True)

        # Row 1 of 2x2 compact chart grid
        c1, c2 = st.columns(2, gap="small")
        with c1:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Average minutes by step</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Red highlights the step causing the most late orders.</p>', unsafe_allow_html=True)
                step_df = pd.DataFrame({
                    "Step": list(summary["avg_steps"].keys()),
                    "Minutes": list(summary["avg_steps"].values()),
                })
                step_colors = [RED if s == top_cause and summary["late_orders"] > 0 else SLATE_BAR for s in step_df["Step"]]
                fig_steps = go.Figure(
                    go.Bar(
                        x=step_df["Minutes"],
                        y=step_df["Step"],
                        orientation="h",
                        marker_color=step_colors,
                        text=[f"{m:.2f}m" for m in step_df["Minutes"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        hovertemplate="%{y}: %{x:.2f} min<extra></extra>",
                    )
                )
                style_figure(fig_steps, height=188)
                fig_steps.update_xaxes(range=[0, max(step_df["Minutes"].max(), 1.0) * 1.28], title_text="")
                fig_steps.update_yaxes(autorange="reversed", title_text="")
                st.plotly_chart(fig_steps, width="stretch", config=PLOTLY_CONFIG)

        with c2:
            with st.container(border=True):
                st.markdown('<p class="chart-title">On-time rate by area</p>', unsafe_allow_html=True)
                st.markdown(f'<p class="chart-desc">Dotted line marks the {goal_pct}% goal.</p>', unsafe_allow_html=True)
                area_df = group_performance(filtered_df, "store_area")
                area_colors = [status_color(p, float(goal_pct)) for p in area_df["On-Time %"]]
                fig_area = go.Figure(
                    go.Bar(
                        x=area_df["store_area"],
                        y=area_df["On-Time %"],
                        marker_color=area_colors,
                        text=[f"{p:.1f}%" for p in area_df["On-Time %"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        cliponaxis=False,
                        hovertemplate="%{x}: %{y:.1f}%<extra></extra>",
                    )
                )
                fig_area.add_hline(y=goal_pct, line_dash="dot", line_color=INK_MUTED, line_width=1.2)
                fig_area.add_annotation(
                    xref="paper",
                    x=0.0,
                    y=1.08,
                    yref="paper",
                    text=f"Dotted line: {goal_pct}% goal",
                    showarrow=False,
                    xanchor="left",
                    font=dict(size=9.5, color=INK_MUTED),
                )
                style_figure(fig_area, height=188)
                fig_area.update_yaxes(range=[0, 118], ticksuffix="%", title_text="")
                fig_area.update_xaxes(title_text="")
                st.plotly_chart(fig_area, width="stretch", config=PLOTLY_CONFIG)

        # Row 2 of 2x2 compact chart grid
        c3, c4 = st.columns(2, gap="small")
        with c3:
            with st.container(border=True):
                st.markdown('<p class="chart-title">Late orders by time slot</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Peak shift shown in red.</p>', unsafe_allow_html=True)
                slot_df = group_performance(filtered_df, "time_slot")
                slot_x = [SHORT_SLOTS.get(s, s) for s in slot_df["time_slot"]]
                worst_late = int(slot_df["Late"].max()) if not slot_df.empty else 0
                slot_colors = [RED if v == worst_late and v > 0 else SLATE_BAR for v in slot_df["Late"]]
                fig_slot = go.Figure(
                    go.Bar(
                        x=slot_x,
                        y=slot_df["Late"],
                        marker_color=slot_colors,
                        text=[f"{int(v)}" for v in slot_df["Late"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        cliponaxis=False,
                        hovertemplate="%{x}: %{y} late<extra></extra>",
                    )
                )
                style_figure(fig_slot, height=188)
                fig_slot.update_yaxes(range=[0, max(worst_late * 1.28, 5)], title_text="")
                fig_slot.update_xaxes(title_text="")
                st.plotly_chart(fig_slot, width="stretch", config=PLOTLY_CONFIG)

        with c4:
            with st.container(border=True):
                st.markdown('<p class="chart-title">On-time rate by category</p>', unsafe_allow_html=True)
                st.markdown('<p class="chart-desc">Lower bars point to slower item groups.</p>', unsafe_allow_html=True)
                cat_df = group_performance(filtered_df, "category")
                cat_colors = [status_color(p, float(goal_pct)) for p in cat_df["On-Time %"]]
                fig_cat = go.Figure(
                    go.Bar(
                        x=cat_df["On-Time %"],
                        y=cat_df["category"],
                        orientation="h",
                        marker_color=cat_colors,
                        text=[f"{p:.1f}%" for p in cat_df["On-Time %"]],
                        textposition="outside",
                        textfont=dict(color=INK, size=10),
                        cliponaxis=False,
                        hovertemplate="%{y}: %{x:.1f}%<extra></extra>",
                    )
                )
                fig_cat.add_vline(x=goal_pct, line_dash="dot", line_color=INK_MUTED, line_width=1.2)
                style_figure(fig_cat, height=188)
                fig_cat.update_xaxes(range=[0, 118], ticksuffix="%", title_text="")
                fig_cat.update_yaxes(title_text="")
                st.plotly_chart(fig_cat, width="stretch", config=PLOTLY_CONFIG)

    # ---- PAGE 2: LATE ORDERS ----
    elif page == "Late orders":
        st.markdown('<h1 class="page-title">Late orders</h1>', unsafe_allow_html=True)
        st.markdown(f'<p class="page-sub">{summary["late_orders"]} orders exceeded {target_minutes} min. Type your own fix in the last column — saved into the Excel report.</p>', unsafe_allow_html=True)

        if late_df.empty:
            st.success("All delivered orders in this view arrived on time.")
            return

        shown = late_df.sort_values("total_min", ascending=False).copy()
        notes_map = st.session_state["manager_notes"]

        # Quick bulk-apply bar so managers don't type the same fix 17 times
        b_col1, b_col2 = st.columns([3.4, 1.0], vertical_alignment="bottom")
        with b_col1:
            bulk_note = st.text_input(
                "Apply same note to all shown rows",
                placeholder="e.g. Add extra packer (3–10 PM)",
                key="bulk_note_input",
            )
        with b_col2:
            if st.button("Apply to all", width="stretch"):
                clean_bulk = bulk_note.strip()
                if clean_bulk:
                    for oid in shown["order_id"].astype(str):
                        notes_map[oid] = clean_bulk
                    st.session_state["manager_notes"] = notes_map
                    # Force data_editor to refresh with the updated notes
                    st.session_state.pop("late_orders_editor", None)
                    st.rerun()

        display_late = shown[[
            "order_id", "store_area", "time_slot", "category",
            "pick_min", "pack_min", "wait_min", "road_min",
            "total_min", "delay_by_min",
        ]].rename(columns={
            "order_id": "Order",
            "store_area": "Area",
            "time_slot": "Shift",
            "category": "Category",
            "pick_min": "Pick (m)",
            "pack_min": "Pack (m)",
            "wait_min": "Wait (m)",
            "road_min": "Road (m)",
            "total_min": "Total (m)",
            "delay_by_min": "Late by (m)",
        }).reset_index(drop=True)
        display_late["Your action / note"] = display_late["Order"].astype(str).map(lambda oid: notes_map.get(oid, ""))

        read_only_cols = [c for c in display_late.columns if c != "Your action / note"]
        edited = st.data_editor(
            display_late,
            width="stretch",
            hide_index=True,
            height=470,
            disabled=read_only_cols,
            column_config={
                "Your action / note": st.column_config.TextColumn(
                    "Your action / note",
                    help="Double-click to type your action for this order. Saved automatically into the Excel export.",
                    width="large",
                ),
            },
            key="late_orders_editor",
        )

        # Save edited notes into session_state so they persist across filters & export to Excel
        updated_notes = False
        for oid, note_val in zip(edited["Order"].astype(str), edited["Your action / note"].fillna("").astype(str)):
            if notes_map.get(oid, "") != note_val:
                notes_map[oid] = note_val
                updated_notes = True
        if updated_notes:
            st.session_state["manager_notes"] = notes_map
            # Rebuild download button immediately with the newly saved notes
            excel_bytes = build_excel_report(
                filtered_df,
                target_minutes=float(target_minutes),
                goal_pct=float(goal_pct),
                manager_notes=notes_map,
            )
            download_slot.download_button(
                label="Download Excel report",
                data=excel_bytes,
                file_name="Dark_Store_SLA_Shift_Report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )

    # ---- PAGE 3: AREA AND SHIFT ----
    elif page == "Area and shift":
        st.markdown('<h1 class="page-title">Area and shift breakdown</h1>', unsafe_allow_html=True)
        st.markdown('<p class="page-sub">Compare every Hyderabad area and shift side by side, sorted worst on-time rate first.</p>', unsafe_allow_html=True)

        matrix_df = area_slot_breakdown(filtered_df)
        if matrix_df.empty:
            st.info("No delivered orders match the selected filters.")
            return
        st.dataframe(matrix_df, width="stretch", hide_index=True, height=560)

    # ---- PAGE 4: ALL ORDERS ----
    elif page == "All orders":
        st.markdown('<h1 class="page-title">All orders</h1>', unsafe_allow_html=True)
        st.markdown(f'<p class="page-sub">{len(filtered_df):,} orders matching current filters (cancelled and incomplete included).</p>', unsafe_allow_html=True)

        search_id = st.text_input("Search by order ID", placeholder="e.g. ORD-1025")
        view_df = filtered_df if not search_id.strip() else filtered_df[
            filtered_df["order_id"].astype(str).str.contains(search_id.strip(), case=False, na=False)
        ]

        all_view = view_df[[
            "order_id", "store_area", "order_date", "time_slot", "category",
            "sla_result", "pick_min", "pack_min", "wait_min", "road_min",
            "total_min", "main_cause",
        ]].head(500).rename(columns={
            "order_id": "Order",
            "store_area": "Area",
            "order_date": "Date",
            "time_slot": "Shift",
            "category": "Category",
            "sla_result": "Status",
            "pick_min": "Pick (m)",
            "pack_min": "Pack (m)",
            "wait_min": "Wait (m)",
            "road_min": "Road (m)",
            "total_min": "Total (m)",
            "main_cause": "Main cause",
        })
        st.dataframe(all_view, width="stretch", hide_index=True, height=520)


if __name__ == "__main__":
    main()
