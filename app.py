"""
app.py
======
Clean, focused Streamlit interface for the Dark-Store Delivery Delay & SLA Analyzer.

Design principles:
- Crisp light ledger layout (pinned via .streamlit/config.toml so OS dark mode never breaks contrast)
- One top metric strip with vertical hairlines instead of loud boxed cards
- Filters and controls stay in the main canvas — zero cramped sidebar clutter
- Color only carries data meaning: green = meets goal, amber = watch, red = late/breach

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


# Palette — restrained, high-contrast, data-first
INK = "#14181F"
INK_MUTED = "#525B68"
BORDER = "#DDE1E6"
GRID = "#ECEFF2"
SURFACE = "#FFFFFF"
GREEN = "#15803D"
AMBER = "#B45309"
RED = "#B91C1C"
SLATE_BAR = "#334155"


st.set_page_config(
    page_title="Delivery delay analyzer",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Minimal, disciplined CSS — zero gradients, zero shadows, crisp hairlines
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
        background-color: #F6F7F5 !important;
        color: #14181F !important;
    }

    /* Hide unused Streamlit chrome */
    #MainMenu, footer, [data-testid="stSidebarCollapsedControl"] {
        visibility: hidden;
    }

    .block-container {
        max-width: 1220px;
        padding-top: 1.75rem;
        padding-bottom: 3rem;
        padding-left: 2rem;
        padding-right: 2rem;
    }

    /* Page header */
    .page-title {
        font-size: 1.65rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.025em;
        line-height: 1.2;
        margin: 0;
    }
    .page-sub {
        font-size: 0.9rem;
        color: #525B68;
        margin-top: 0.25rem;
        margin-bottom: 0;
    }

    /* Quiet inline divider rule */
    .hairline {
        border: 0;
        border-top: 1px solid #DDE1E6;
        margin: 1rem 0 1.15rem 0;
    }

    /* Single hairline-divided KPI ledger strip */
    .kpi-strip {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-radius: 8px;
        overflow: hidden;
        margin-top: 0.75rem;
        margin-bottom: 0.75rem;
    }
    .kpi-cell {
        padding: 1rem 1.25rem;
        border-right: 1px solid #DDE1E6;
    }
    .kpi-cell:last-child {
        border-right: none;
    }
    .kpi-name {
        font-size: 0.8rem;
        font-weight: 500;
        color: #525B68;
        margin-bottom: 0.3rem;
    }
    .kpi-num {
        font-size: 1.8rem;
        font-weight: 700;
        color: #14181F;
        letter-spacing: -0.025em;
        line-height: 1.1;
        font-variant-numeric: tabular-nums;
    }
    .kpi-meta {
        font-size: 0.78rem;
        color: #525B68;
        margin-top: 0.3rem;
        font-variant-numeric: tabular-nums;
    }
    .tone-green { color: #15803D !important; }
    .tone-amber { color: #B45309 !important; }
    .tone-red { color: #B91C1C !important; }

    /* One quiet focus callout derived from the filtered data */
    .focus-line {
        background: #FFFFFF;
        border: 1px solid #DDE1E6;
        border-left: 3px solid #14181F;
        border-radius: 6px;
        padding: 0.65rem 1rem;
        font-size: 0.87rem;
        color: #14181F;
        margin-bottom: 1.25rem;
    }
    .focus-line.is-breach {
        border-left-color: #B91C1C;
    }
    .focus-line strong {
        font-weight: 600;
    }

    /* Section labels */
    .chart-title {
        font-size: 0.96rem;
        font-weight: 600;
        color: #14181F;
        margin: 0 0 0.1rem 0;
        letter-spacing: -0.01em;
    }
    .chart-desc {
        font-size: 0.8rem;
        color: #525B68;
        margin: 0 0 0.45rem 0;
    }

    /* Panel wrapper around bordered Streamlit containers */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #DDE1E6 !important;
        border-radius: 8px !important;
        box-shadow: none !important;
    }

    /* Clean primary button */
    div.stDownloadButton > button[kind="primary"] {
        background-color: #14181F !important;
        border: 1px solid #14181F !important;
        color: #FFFFFF !important;
        border-radius: 6px !important;
        font-weight: 500 !important;
        font-size: 0.86rem !important;
        padding: 0.48rem 0.95rem !important;
        box-shadow: none !important;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #27303F !important;
        border-color: #27303F !important;
    }

    /* Secondary buttons and expanders */
    div[data-testid="stExpander"] {
        background: #FFFFFF;
        border: 1px solid #DDE1E6 !important;
        border-radius: 8px !important;
        box-shadow: none !important;
    }
    div[data-testid="stExpander"] summary {
        font-size: 0.88rem !important;
        font-weight: 500 !important;
        color: #14181F !important;
    }

    /* Clean tabular alignment inside Streamlit dataframes */
    [data-testid="stDataFrame"] {
        font-variant-numeric: tabular-nums;
    }

    /* Subtle footer note */
    .footnote {
        font-size: 0.78rem;
        color: #6B7280;
        border-top: 1px solid #DDE1E6;
        padding-top: 0.85rem;
        margin-top: 1.5rem;
    }

    /* Responsive strip on narrow screens */
    @media (max-width: 820px) {
        .kpi-strip {
            grid-template-columns: repeat(2, 1fr);
        }
        .kpi-cell {
            border-bottom: 1px solid #DDE1E6;
        }
        .block-container {
            padding-left: 1rem;
            padding-right: 1rem;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


PLOTLY_CONFIG = {"displayModeBar": False}


def style_figure(fig: go.Figure, height: int = 265) -> go.Figure:
    """Apply consistent quiet ledger styling to every chart."""
    fig.update_layout(
        height=height,
        margin=dict(l=6, r=24, t=12, b=10),
        paper_bgcolor=SURFACE,
        plot_bgcolor=SURFACE,
        font=dict(family="Inter, Segoe UI, sans-serif", color=INK, size=12),
        showlegend=False,
        xaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK_MUTED, size=11)),
        yaxis=dict(gridcolor=GRID, linecolor=BORDER, zeroline=False, tickfont=dict(color=INK, size=11)),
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
    """Produce one plain sentence telling the shift lead where to look first."""
    if summary["late_orders"] == 0:
        return "All delivered orders in this view met the delivery promise.", False

    matrix = area_slot_breakdown(filtered_df)
    if matrix.empty:
        return f"Most frequent delay cause across {summary['late_orders']} late orders: {summary['biggest_delay_cause']}.", True

    # Pick the worst high-volume combination (at least 10 delivered orders when available)
    meaningful = matrix[matrix["Delivered"] >= 10]
    worst = (meaningful if not meaningful.empty else matrix).iloc[0]
    is_breach = worst["On-Time %"] < goal_pct

    # Identify slowest step for that exact area + slot
    step_avgs = {
        "picking": float(worst["Avg Pick (m)"]),
        "rider wait": float(worst["Avg Wait (m)"]),
        "road travel": float(worst["Avg Road (m)"]),
    }
    slowest_step = max(step_avgs, key=step_avgs.get)
    slowest_min = step_avgs[slowest_step]

    text = (
        f"<strong>Start with {worst['Area']} ({worst['Time Slot']}):</strong> "
        f"{worst['On-Time %']:.1f}% on-time ({int(worst['Late'])} late of {int(worst['Delivered'])}). "
        f"Slowest step there is {slowest_step} at {slowest_min:.1f} min average."
    )
    return text, is_breach


def main() -> None:
    # Default settings kept in session so controls behave predictably
    target_minutes = int(st.session_state.get("target_minutes", 10))
    goal_pct = int(st.session_state.get("goal_pct", 80))

    # Header row: direct title on left, primary report action on right
    head_left, head_right = st.columns([3.2, 1.3], vertical_alignment="center")
    with head_left:
        st.markdown('<h1 class="page-title">Delivery delay analyzer</h1>', unsafe_allow_html=True)
        st.markdown(
            '<p class="page-sub">Shift review for Hyderabad dark stores — breaks every order into pick, pack, rider wait, and road travel.</p>',
            unsafe_allow_html=True,
        )
    download_slot = head_right.empty()

    # Collapsible data source & target controls (keeps main view calm and full-width)
    with st.expander("Data source and targets", expanded=False):
        s_col1, s_col2, s_col3, s_col4 = st.columns([1.8, 2.0, 1.0, 1.0])
        with s_col1:
            data_mode = st.radio(
                "Order data",
                ["Hyderabad sample data", "Upload CSV or Excel"],
                horizontal=False,
            )
        with s_col2:
            uploaded = None
            if data_mode == "Upload CSV or Excel":
                uploaded = st.file_uploader("Choose order sheet", type=["csv", "xlsx", "xls"], label_visibility="collapsed")
                st.download_button(
                    label="Download CSV template",
                    data=(",".join(REQUIRED_COLUMNS) + ",rider_id\n").encode("utf-8"),
                    file_name="dark_store_orders_template.csv",
                    mime="text/csv",
                )
            else:
                st.caption("Using 1,200 simulated Hyderabad orders across 6 areas (Oct 5–11, 2026). Not real company data.")
        with s_col3:
            target_minutes = st.number_input("Promise (min)", min_value=5, max_value=30, value=10, step=1, key="target_minutes")
        with s_col4:
            goal_pct = st.number_input("On-time goal (%)", min_value=50, max_value=95, value=80, step=5, key="goal_pct")

    # Load chosen dataset
    if data_mode == "Upload CSV or Excel":
        if uploaded is None:
            st.info("Upload a CSV or Excel sheet inside Data source and targets, or switch back to Hyderabad sample data.")
            st.stop()
        try:
            raw_df = read_uploaded_file(uploaded)
        except Exception as err:
            st.error(f"Could not read that file: {err}")
            st.stop()
    else:
        raw_df = load_sample_data()

    raw_df.columns = [str(c).strip().lower() for c in raw_df.columns]
    missing_cols = validate_columns(raw_df)
    if missing_cols:
        st.error(
            f"Missing required column(s): {', '.join(missing_cols)}. "
            "Open Data source and targets to download the expected CSV template."
        )
        st.stop()

    analyzed_df = analyze_orders(raw_df, target_minutes=float(target_minutes))

    # Inline slim filter row directly inside the canvas
    f1, f2, f3 = st.columns(3)
    areas = sorted(analyzed_df["store_area"].dropna().unique().tolist())
    slots = [s for s in SLOT_ORDER if s in analyzed_df["time_slot"].unique()]
    categories = sorted(analyzed_df["category"].dropna().unique().tolist())

    with f1:
        sel_areas = st.multiselect("Area", areas, placeholder="All Hyderabad areas")
    with f2:
        sel_slots = st.multiselect("Time slot", slots, placeholder="All shifts")
    with f3:
        sel_cats = st.multiselect("Category", categories, placeholder="All categories")

    filtered_df = analyzed_df.copy()
    if sel_areas:
        filtered_df = filtered_df[filtered_df["store_area"].isin(sel_areas)]
    if sel_slots:
        filtered_df = filtered_df[filtered_df["time_slot"].isin(sel_slots)]
    if sel_cats:
        filtered_df = filtered_df[filtered_df["category"].isin(sel_cats)]

    if filtered_df.empty:
        st.warning("No orders match these filters. Clear one or more filters above.")
        st.stop()

    summary = compute_summary(filtered_df, target_minutes=float(target_minutes), goal_pct=float(goal_pct))

    # Place primary Excel download button cleanly in the header
    excel_bytes = build_excel_report(filtered_df, target_minutes=float(target_minutes), goal_pct=float(goal_pct))
    download_slot.download_button(
        label="Download Excel report",
        data=excel_bytes,
        file_name="Dark_Store_SLA_Shift_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )

    if summary["incomplete_orders"] > 0:
        st.warning(
            f"{summary['incomplete_orders']} row(s) had missing or invalid timestamps and were excluded from the on-time calculation."
        )

    # Compute top delay cause count for context
    late_df = filtered_df[filtered_df["sla_result"] == "Late"]
    top_cause = summary["biggest_delay_cause"]
    top_cause_hits = (
        int(late_df["main_cause"].str.contains(top_cause, regex=False).sum())
        if not late_df.empty and top_cause != "None"
        else 0
    )

    sla_tone = "tone-green" if summary["sla_pct"] >= goal_pct else ("tone-amber" if summary["sla_pct"] >= goal_pct - 10 else "tone-red")
    late_share = round((summary["late_orders"] / summary["delivered_orders"]) * 100, 1) if summary["delivered_orders"] else 0.0
    gap_word = "above" if summary["goal_gap_pct"] >= 0 else "below"
    total_tone = "tone-green" if summary["avg_total_min"] <= target_minutes else "tone-red"

    # Single calm KPI ledger strip (no 4 loud boxed pastel cards)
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
                <div class="kpi-meta">{late_share:.1f}% of {summary['delivered_orders']:,} delivered &middot; {summary['cancelled_orders']} cancelled</div>
            </div>
            <div class="kpi-cell">
                <div class="kpi-name">Average delivery time</div>
                <div class="kpi-num {total_tone}">{summary['avg_total_min']:.1f} min</div>
                <div class="kpi-meta">Promise: {target_minutes} min or less</div>
            </div>
            <div class="kpi-cell">
                <div class="kpi-name">Most common late step</div>
                <div class="kpi-num" style="font-size:1.45rem;padding-top:0.2rem;">{top_cause}</div>
                <div class="kpi-meta">{top_cause_hits} of {summary['late_orders']} late orders</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Single dynamic plain-English takeaway directly below the KPI strip
    focus_html, is_breach = build_focus_sentence(filtered_df, summary, float(goal_pct))
    st.markdown(
        f'<div class="focus-line {"is-breach" if is_breach else ""}">{focus_html}</div>',
        unsafe_allow_html=True,
    )

    # Row 1: Avg step duration + On-time rate by area
    left1, right1 = st.columns(2, gap="medium")

    with left1:
        with st.container(border=True):
            st.markdown('<p class="chart-title">Average minutes by step</p>', unsafe_allow_html=True)
            st.markdown('<p class="chart-desc">Shows where time is spent across all delivered orders.</p>', unsafe_allow_html=True)
            step_df = pd.DataFrame({
                "Step": list(summary["avg_steps"].keys()),
                "Minutes": list(summary["avg_steps"].values()),
            })
            # Highlight only the most common delay cause in signal red; keep other steps calm slate
            step_colors = [RED if s == top_cause and summary["late_orders"] > 0 else SLATE_BAR for s in step_df["Step"]]
            fig_steps = go.Figure(
                go.Bar(
                    x=step_df["Minutes"],
                    y=step_df["Step"],
                    orientation="h",
                    marker_color=step_colors,
                    text=[f"{m:.2f} min" for m in step_df["Minutes"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=11),
                    hovertemplate="%{y}: %{x:.2f} min<extra></extra>",
                )
            )
            style_figure(fig_steps, height=255)
            max_step = max(step_df["Minutes"].max(), 1.0)
            fig_steps.update_xaxes(range=[0, max_step * 1.28], title_text="")
            fig_steps.update_yaxes(autorange="reversed", title_text="")
            st.plotly_chart(fig_steps, width="stretch", config=PLOTLY_CONFIG)

    with right1:
        with st.container(border=True):
            st.markdown('<p class="chart-title">On-time rate by area</p>', unsafe_allow_html=True)
            st.markdown(f'<p class="chart-desc">Dashed line marks the {goal_pct}% store target.</p>', unsafe_allow_html=True)
            area_df = group_performance(filtered_df, "store_area")
            area_colors = [status_color(p, float(goal_pct)) for p in area_df["On-Time %"]]
            fig_area = go.Figure(
                go.Bar(
                    x=area_df["store_area"],
                    y=area_df["On-Time %"],
                    marker_color=area_colors,
                    text=[f"{p:.1f}%" for p in area_df["On-Time %"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=11),
                    hovertemplate="%{x}: %{y:.1f}% on-time<extra></extra>",
                )
            )
            fig_area.add_hline(
                y=goal_pct,
                line_dash="dot",
                line_color=INK,
                line_width=1.3,
                annotation_text=f"{goal_pct}% goal",
                annotation_position="top left",
                annotation_font=dict(color=INK_MUTED, size=10),
            )
            style_figure(fig_area, height=255)
            fig_area.update_yaxes(range=[0, 112], ticksuffix="%", title_text="")
            fig_area.update_xaxes(title_text="")
            st.plotly_chart(fig_area, width="stretch", config=PLOTLY_CONFIG)

    st.write("")

    # Row 2: Late orders by time slot + On-time rate by category
    left2, right2 = st.columns(2, gap="medium")

    with left2:
        with st.container(border=True):
            st.markdown('<p class="chart-title">Late orders by time slot</p>', unsafe_allow_html=True)
            st.markdown('<p class="chart-desc">Counts deliveries exceeding the promise window by shift.</p>', unsafe_allow_html=True)
            slot_df = group_performance(filtered_df, "time_slot")
            short_labels = {
                "Morning (6 AM-12 PM)": "Morning",
                "Lunch Rush (12 PM-3 PM)": "Lunch",
                "Afternoon (3 PM-6 PM)": "Afternoon",
                "Evening Rush (6 PM-10 PM)": "Evening",
                "Late Night (10 PM-6 AM)": "Night",
            }
            slot_x = [short_labels.get(s, s) for s in slot_df["time_slot"]]
            worst_late = int(slot_df["Late"].max()) if not slot_df.empty else 0
            slot_colors = [RED if v == worst_late and v > 0 else SLATE_BAR for v in slot_df["Late"]]
            fig_slot = go.Figure(
                go.Bar(
                    x=slot_x,
                    y=slot_df["Late"],
                    marker_color=slot_colors,
                    text=[f"{int(v)}" for v in slot_df["Late"]],
                    textposition="outside",
                    textfont=dict(color=INK, size=11),
                    hovertemplate="%{x}: %{y} late orders<extra></extra>",
                )
            )
            style_figure(fig_slot, height=255)
            fig_slot.update_yaxes(range=[0, max(worst_late * 1.24, 5)], title_text="")
            fig_slot.update_xaxes(title_text="")
            st.plotly_chart(fig_slot, width="stretch", config=PLOTLY_CONFIG)

    with right2:
        with st.container(border=True):
            st.markdown('<p class="chart-title">On-time rate by category</p>', unsafe_allow_html=True)
            st.markdown('<p class="chart-desc">Highlights item groups that slow down picking or packing.</p>', unsafe_allow_html=True)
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
                    textfont=dict(color=INK, size=11),
                    hovertemplate="%{y}: %{x:.1f}% on-time<extra></extra>",
                )
            )
            fig_cat.add_vline(x=goal_pct, line_dash="dot", line_color=INK, line_width=1.2)
            style_figure(fig_cat, height=255)
            fig_cat.update_xaxes(range=[0, 112], ticksuffix="%", title_text="")
            fig_cat.update_yaxes(title_text="")
            st.plotly_chart(fig_cat, width="stretch", config=PLOTLY_CONFIG)

    st.markdown('<hr class="hairline">', unsafe_allow_html=True)

    # Bottom detail area: clean tabs so the page stays compact and scannable
    tab_late, tab_matrix, tab_all = st.tabs([
        f"Late orders to review ({summary['late_orders']})",
        "Area and time breakdown",
        f"All orders ({summary['total_orders']:,})",
    ])

    with tab_late:
        if late_df.empty:
            st.success("All delivered orders in this view arrived on time.")
        else:
            st.caption("Showing the slowest 30 late orders first. Download the Excel report for the full list.")
            display_late = late_df.sort_values("total_min", ascending=False)[[
                "order_id", "store_area", "time_slot", "category",
                "pick_min", "pack_min", "wait_min", "road_min",
                "total_min", "delay_by_min", "main_cause", "suggested_fix",
            ]].head(30).rename(columns={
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
                "main_cause": "Main cause",
                "suggested_fix": "Recommended action",
            })
            st.dataframe(display_late, width="stretch", hide_index=True)

    with tab_matrix:
        matrix_df = area_slot_breakdown(filtered_df)
        if matrix_df.empty:
            st.info("No delivered orders match the selected filters.")
        else:
            st.dataframe(matrix_df, width="stretch", hide_index=True)

    with tab_all:
        all_view = filtered_df[[
            "order_id", "store_area", "order_date", "time_slot", "category",
            "sla_result", "pick_min", "pack_min", "wait_min", "road_min",
            "total_min", "main_cause",
        ]].head(200).rename(columns={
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
        st.caption("Showing up to 200 rows. Download the Excel report for the full dataset.")
        st.dataframe(all_view, width="stretch", hide_index=True)

    st.markdown(
        '<p class="footnote">Simulated Hyderabad dark-store practice data — not real private company records. '
        'Cancelled and incomplete rows are counted separately and excluded from the on-time rate.</p>',
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
