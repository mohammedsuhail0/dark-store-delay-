"""
app.py
======
Simple Streamlit web screen for the Dark-Store Delivery Delay & SLA Analyzer.

Run locally:
    streamlit run app.py
"""

from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from excel_report import build_excel_report
from generate_data import generate_orders
from logic import (
    REQUIRED_COLUMNS,
    analyze_orders,
    area_slot_breakdown,
    compute_summary,
    group_performance,
    validate_columns,
)


st.set_page_config(
    page_title="Dark-Store Delivery Delay & SLA Analyzer",
    page_icon="⚡",
    layout="wide",
)

# Clean, calm styling inspired by quick-commerce ops boards
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    .hero-banner {
        background: linear-gradient(120deg, #0f172a 0%, #1e3a8a 100%);
        color: #ffffff;
        padding: 1.25rem 1.5rem;
        border-radius: 14px;
        margin-bottom: 1.1rem;
    }
    .hero-banner h1 {
        color: #ffffff;
        font-size: 1.7rem;
        margin: 0 0 0.25rem 0;
        font-weight: 800;
    }
    .hero-banner p {
        color: #cbd5e1;
        margin: 0;
        font-size: 0.95rem;
    }
    .hero-tag {
        display: inline-block;
        background: rgba(250, 204, 21, 0.2);
        color: #fde047;
        border: 1px solid rgba(250, 204, 21, 0.45);
        font-size: 0.72rem;
        font-weight: 700;
        padding: 2px 10px;
        border-radius: 99px;
        letter-spacing: 0.8px;
        text-transform: uppercase;
        margin-bottom: 0.5rem;
    }
    .kpi-card {
        background: #ffffff;
        border: 1px solid #cbd5e1;
        border-radius: 12px;
        padding: 0.9rem 1rem;
        text-align: center;
    }
    .kpi-green { background: #f0fdf4; border-color: #86efac; }
    .kpi-red { background: #fef2f2; border-color: #fca5a5; }
    .kpi-amber { background: #fefce8; border-color: #fde047; }
    .kpi-label {
        font-size: 0.75rem;
        font-weight: 700;
        color: #64748b;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .kpi-value {
        font-size: 1.75rem;
        font-weight: 800;
        color: #0f172a;
        margin: 0.15rem 0;
    }
    .kpi-sub {
        font-size: 0.8rem;
        color: #475569;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data
def load_sample_data() -> pd.DataFrame:
    sample_path = Path(__file__).resolve().parent / "data" / "hyderabad_sample_orders.csv"
    if sample_path.exists():
        return pd.read_csv(sample_path, dtype=str)
    return generate_orders()


def read_uploaded_file(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file, dtype=str)
    return pd.read_excel(uploaded_file, dtype=str)


def main() -> None:
    st.markdown(
        """
        <div class="hero-banner">
            <div class="hero-tag">Quick-Commerce Operations Tool</div>
            <h1>Dark-Store Delivery Delay &amp; SLA Analyzer</h1>
            <p>Splits every order into Picking, Packing, Rider Wait, and Road Travel — so managers see exactly why orders go late and download a color-coded Excel shift report.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Sidebar: data input + simple settings
    st.sidebar.header("1. Choose Order Data")
    data_mode = st.sidebar.radio(
        "Source",
        ["Use Hyderabad sample data", "Upload my own CSV / Excel"],
    )

    raw_df = None
    if data_mode == "Use Hyderabad sample data":
        raw_df = load_sample_data()
        st.sidebar.caption("Simulated Hyderabad practice data (not real private company data).")
    else:
        uploaded = st.sidebar.file_uploader("Upload order sheet", type=["csv", "xlsx", "xls"])
        st.sidebar.download_button(
            label="Download blank CSV template",
            data=(",".join(REQUIRED_COLUMNS) + ",rider_id\n").encode("utf-8"),
            file_name="dark_store_orders_template.csv",
            mime="text/csv",
            width="stretch",
        )
        if uploaded is None:
            st.info(
                "Upload a CSV or Excel file from the sidebar — or switch back to **Use Hyderabad sample data** to explore right away."
            )
            st.stop()
        try:
            raw_df = read_uploaded_file(uploaded)
        except Exception as err:
            st.error(f"Could not read that file: {err}")
            st.stop()

    # Check required columns clearly before doing any math
    raw_df.columns = [str(c).strip().lower() for c in raw_df.columns]
    missing_cols = validate_columns(raw_df)
    if missing_cols:
        st.error(
            f"This file is missing required column(s): **{', '.join(missing_cols)}**. "
            "Use the blank CSV template in the sidebar to check the expected headers."
        )
        st.stop()

    st.sidebar.header("2. Promise & Goal")
    target_minutes = st.sidebar.slider("Delivery promise (minutes)", min_value=5, max_value=30, value=10, step=1)
    goal_pct = st.sidebar.slider("Store On-Time goal (%)", min_value=50, max_value=95, value=80, step=5)

    # Run all simple math once
    analyzed_df = analyze_orders(raw_df, target_minutes=float(target_minutes))

    st.sidebar.header("3. Filter View")
    areas = sorted(analyzed_df["store_area"].dropna().unique().tolist())
    slots = [s for s in [
        "Morning (6 AM-12 PM)",
        "Lunch Rush (12 PM-3 PM)",
        "Afternoon (3 PM-6 PM)",
        "Evening Rush (6 PM-10 PM)",
        "Late Night (10 PM-6 AM)",
    ] if s in analyzed_df["time_slot"].unique()]
    categories = sorted(analyzed_df["category"].dropna().unique().tolist())

    sel_areas = st.sidebar.multiselect("Hyderabad Area", areas, default=areas)
    sel_slots = st.sidebar.multiselect("Time Slot", slots, default=slots)
    sel_cats = st.sidebar.multiselect("Product Category", categories, default=categories)

    filtered_df = analyzed_df[
        analyzed_df["store_area"].isin(sel_areas)
        & analyzed_df["time_slot"].isin(sel_slots)
        & analyzed_df["category"].isin(sel_cats)
    ].copy()

    if filtered_df.empty:
        st.warning("No orders match these filters. Select more areas, time slots, or categories in the sidebar.")
        st.stop()

    summary = compute_summary(filtered_df, target_minutes=float(target_minutes), goal_pct=float(goal_pct))

    # Warn politely if any incomplete/broken rows were skipped
    if summary["incomplete_orders"] > 0:
        st.warning(
            f"{summary['incomplete_orders']} row(s) had missing or invalid timestamps and were excluded from On-Time % safely."
        )

    # Top 4 KPI cards
    c1, c2, c3, c4 = st.columns(4)
    sla_class = "kpi-green" if summary["sla_pct"] >= goal_pct else "kpi-red"
    sla_color = "#166534" if summary["sla_pct"] >= goal_pct else "#991b1b"

    with c1:
        st.markdown(
            f"""<div class="kpi-card">
                <div class="kpi-label">Delivered Orders</div>
                <div class="kpi-value">{summary['delivered_orders']:,}</div>
                <div class="kpi-sub">{summary['cancelled_orders']} cancelled excluded</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""<div class="kpi-card {sla_class}">
                <div class="kpi-label">On-Time % (Goal {goal_pct}%)</div>
                <div class="kpi-value" style="color:{sla_color};">{summary['sla_pct']:.1f}%</div>
                <div class="kpi-sub">{summary['goal_gap_pct']:+.1f}% vs. goal</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""<div class="kpi-card kpi-red">
                <div class="kpi-label">Late Orders (&gt;{target_minutes}m)</div>
                <div class="kpi-value" style="color:#991b1b;">{summary['late_orders']:,}</div>
                <div class="kpi-sub">Avg total: {summary['avg_total_min']:.1f} min</div>
            </div>""",
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""<div class="kpi-card kpi-amber">
                <div class="kpi-label">Biggest Delay Cause</div>
                <div class="kpi-value" style="color:#92400e;font-size:1.45rem;padding-top:0.2rem;">{summary['biggest_delay_cause']}</div>
                <div class="kpi-sub">Most common on late orders</div>
            </div>""",
            unsafe_allow_html=True,
        )

    st.write("")

    # Row 1 of charts: Avg Time per Step + On-Time % by Area
    chart_left, chart_right = st.columns(2)

    with chart_left:
        st.subheader("1. Average Minutes per Step")
        step_df = pd.DataFrame({
            "Step": list(summary["avg_steps"].keys()),
            "Minutes": list(summary["avg_steps"].values()),
        })
        fig_steps = px.bar(
            step_df,
            x="Minutes",
            y="Step",
            orientation="h",
            text="Minutes",
            color="Step",
            color_discrete_map={
                "Picking": "#2563eb",
                "Packing": "#0ea5e9",
                "Rider Wait": "#dc2626",
                "Road Travel": "#f59e0b",
            },
        )
        fig_steps.update_traces(texttemplate="%{text:.2f}m", textposition="outside")
        fig_steps.update_layout(showlegend=False, height=300, margin=dict(l=10, r=40, t=10, b=10), yaxis_title="")
        st.plotly_chart(fig_steps, width="stretch")

    with chart_right:
        st.subheader("2. On-Time % by Hyderabad Area")
        area_df = group_performance(filtered_df, "store_area")
        fig_area = px.bar(
            area_df,
            x="store_area",
            y="On-Time %",
            text="On-Time %",
            color="On-Time %",
            color_continuous_scale=["#dc2626", "#f59e0b", "#16a34a"],
            range_color=[max(0, goal_pct - 25), min(100, goal_pct + 15)],
        )
        fig_area.add_hline(
            y=goal_pct,
            line_dash="dash",
            line_color="#0f172a",
            annotation_text=f"Goal {goal_pct}%",
            annotation_position="top right",
        )
        fig_area.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        fig_area.update_layout(
            coloraxis_showscale=False,
            height=300,
            margin=dict(l=10, r=10, t=10, b=10),
            xaxis_title="",
            yaxis_range=[0, 108],
        )
        st.plotly_chart(fig_area, width="stretch")

    # Row 2 of charts: Late Orders by Time Slot + On-Time % by Category
    c_left2, c_right2 = st.columns(2)

    with c_left2:
        st.subheader("3. Late Orders by Time Slot")
        slot_df = group_performance(filtered_df, "time_slot")
        fig_slot = px.bar(
            slot_df,
            x="time_slot",
            y="Late",
            text="Late",
            color_discrete_sequence=["#dc2626"],
        )
        fig_slot.update_traces(textposition="outside")
        fig_slot.update_layout(height=300, margin=dict(l=10, r=10, t=10, b=10), xaxis_title="", yaxis_title="Late Orders")
        st.plotly_chart(fig_slot, width="stretch")

    with c_right2:
        st.subheader("4. On-Time % by Product Category")
        cat_df = group_performance(filtered_df, "category")
        fig_cat = px.bar(
            cat_df,
            x="On-Time %",
            y="category",
            orientation="h",
            text="On-Time %",
            color="On-Time %",
            color_continuous_scale=["#dc2626", "#f59e0b", "#16a34a"],
            range_color=[max(0, goal_pct - 25), min(100, goal_pct + 15)],
        )
        fig_cat.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        fig_cat.update_layout(
            coloraxis_showscale=False,
            height=300,
            margin=dict(l=10, r=40, t=10, b=10),
            yaxis_title="",
            xaxis_range=[0, 110],
        )
        st.plotly_chart(fig_cat, width="stretch")

    # Action section + Excel download button
    st.markdown("---")
    hdr_col, btn_col = st.columns([3, 1.3])
    with hdr_col:
        st.subheader("Fix These First — Worst Late Orders")
        st.caption("Sorted slowest-first so managers immediately see which orders went late, why, and what to fix.")
    with btn_col:
        excel_bytes = build_excel_report(filtered_df, target_minutes=float(target_minutes), goal_pct=float(goal_pct))
        st.download_button(
            label="Download 4-Tab Excel Report",
            data=excel_bytes,
            file_name="Dark_Store_SLA_Shift_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
        )

    late_only = filtered_df[filtered_df["sla_result"] == "Late"].sort_values("total_min", ascending=False)
    if late_only.empty:
        st.success("Every delivered order in this filter arrived on time!")
    else:
        display_late = late_only[[
            "order_id", "store_area", "time_slot", "category",
            "pick_min", "pack_min", "wait_min", "road_min",
            "total_min", "delay_by_min", "main_cause", "suggested_fix",
        ]].head(30).rename(columns={
            "order_id": "Order ID",
            "store_area": "Area",
            "time_slot": "Time Slot",
            "category": "Category",
            "pick_min": "Pick (m)",
            "pack_min": "Pack (m)",
            "wait_min": "Rider Wait (m)",
            "road_min": "Road (m)",
            "total_min": "Total (m)",
            "delay_by_min": "Late By (m)",
            "main_cause": "Main Delay Cause",
            "suggested_fix": "Suggested Fix",
        })
        st.dataframe(display_late, width="stretch", hide_index=True)

    with st.expander("See Worst Area + Time Slot Combinations"):
        st.dataframe(area_slot_breakdown(filtered_df), width="stretch", hide_index=True)

    st.caption(
        "Note: Built-in sample data is simulated Hyderabad dark-store practice data created for learning and demo purposes."
    )


if __name__ == "__main__":
    main()
