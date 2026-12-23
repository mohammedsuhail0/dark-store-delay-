"""
excel_report.py
===============
Builds a neat, color-coded 4-tab Excel Shift Report ready to download
and share over email or WhatsApp.

Tabs inside the Excel file:
    1. Summary            - Top KPIs and average minutes per step
    2. All Orders         - Every order with 4 step times + Green/Red status
    3. Late Orders Only   - Worst late orders first, with Main Cause & fix
    4. Area & Time Report - Hyderabad areas and rush-hour slots compared
"""

from __future__ import annotations

from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from logic import area_slot_breakdown, compute_summary, group_performance


# Clean color palette matching the web app
NAVY_FILL = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
SUBHDR_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
GREEN_FILL = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
RED_FILL = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
AMBER_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

WHITE_BOLD = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(color="FFFFFF", bold=True, size=14)
SECTION_FONT = Font(color="0F172A", bold=True, size=11)
GREEN_FONT = Font(color="166534", bold=True, size=10)
RED_FONT = Font(color="991B1B", bold=True, size=10)
AMBER_FONT = Font(color="92400E", bold=True, size=10)
NORMAL_FONT = Font(color="1F2937", size=10)

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def _auto_fit_columns(ws, max_width: int = 44) -> None:
    """Widen each column gently so text is never cut off."""
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = 10
        for row_idx in range(1, min(ws.max_row + 1, 250)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                best = max(best, len(str(val)) + 3)
        ws.column_dimensions[letter].width = min(best, max_width)


def _write_table_sheet(
    ws,
    df: pd.DataFrame,
    status_col: str | None = None,
    pct_col: str | None = None,
    goal_pct: float = 80.0,
) -> None:
    """Write a pandas DataFrame into a styled Excel sheet."""
    headers = list(df.columns)
    for c_idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=name)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        zebra = (r_idx % 2 == 1)
        for c_idx, value in enumerate(row, start=1):
            clean_val = None if pd.isna(value) else value
            cell = ws.cell(row=r_idx, column=c_idx, value=clean_val)
            cell.font = NORMAL_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if zebra:
                cell.fill = ZEBRA_FILL

            col_name = headers[c_idx - 1]
            if status_col and col_name == status_col:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if clean_val == "On Time":
                    cell.fill = GREEN_FILL
                    cell.font = GREEN_FONT
                elif clean_val == "Late":
                    cell.fill = RED_FILL
                    cell.font = RED_FONT
                elif clean_val in ("Cancelled", "Incomplete"):
                    cell.fill = AMBER_FILL
                    cell.font = AMBER_FONT

            if pct_col and col_name == pct_col and isinstance(clean_val, (int, float)):
                cell.number_format = '0.0"%"'
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if clean_val >= goal_pct:
                    cell.fill = GREEN_FILL
                    cell.font = GREEN_FONT
                elif clean_val >= goal_pct - 10:
                    cell.fill = AMBER_FILL
                    cell.font = AMBER_FONT
                else:
                    cell.fill = RED_FILL
                    cell.font = RED_FONT

    ws.freeze_panes = "A2"
    if len(df) > 0:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df) + 1}"
    _auto_fit_columns(ws)


def build_excel_report(
    df: pd.DataFrame,
    target_minutes: float = 10.0,
    goal_pct: float = 80.0,
    manager_notes: dict[str, str] | None = None,
) -> bytes:
    """Create the 4-tab Excel shift report and return it as bytes for download."""
    summary = compute_summary(df, target_minutes=target_minutes, goal_pct=goal_pct)
    notes_map = manager_notes or {}
    wb = Workbook()

    # ------------------------------------------------------------------
    # TAB 1: Summary
    # ------------------------------------------------------------------
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.sheet_view.showGridLines = True

    ws_sum.merge_cells("A1:D1")
    banner = ws_sum["A1"]
    banner.value = "Dark-Store Delivery Delay & SLA Shift Report"
    banner.fill = NAVY_FILL
    banner.font = TITLE_FONT
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 34

    ws_sum.merge_cells("A2:D2")
    note = ws_sum["A2"]
    note.value = (
        f"Promise: <= {target_minutes:g} min  |  Store Goal: {goal_pct:g}% On-Time  |  "
        "Note: Cancelled & Incomplete orders are excluded from On-Time %"
    )
    note.fill = SUBHDR_FILL
    note.font = Font(color="FFFFFF", size=9.5, italic=True)
    note.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 20

    # Key KPI table
    ws_sum["A4"] = "Key Metric"
    ws_sum["B4"] = "Value"
    for ref in ("A4", "B4"):
        c = ws_sum[ref]
        c.fill = NAVY_FILL
        c.font = WHITE_BOLD
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ref == "B4" else "left", vertical="center")

    kpis = [
        ("Total Orders in File", summary["total_orders"]),
        ("Delivered Orders Counted", summary["delivered_orders"]),
        ("On-Time Orders", summary["on_time_orders"]),
        ("Late Orders", summary["late_orders"]),
        ("Cancelled Orders (Excluded)", summary["cancelled_orders"]),
        ("Incomplete Rows (Excluded)", summary["incomplete_orders"]),
        ("On-Time % (SLA %)", f"{summary['sla_pct']:.1f}%"),
        ("Gap vs. Store Goal", f"{summary['goal_gap_pct']:+.1f}%"),
        ("Average Total Time (min)", summary["avg_total_min"]),
        ("Biggest Delay Cause", summary["biggest_delay_cause"]),
    ]

    for idx, (label, val) in enumerate(kpis, start=5):
        cl = ws_sum.cell(row=idx, column=1, value=label)
        cv = ws_sum.cell(row=idx, column=2, value=val)
        cl.border = THIN_BORDER
        cv.border = THIN_BORDER
        cl.font = Font(bold=True, size=10, color="0F172A")
        cv.font = NORMAL_FONT
        cv.alignment = Alignment(horizontal="center", vertical="center")

        if label == "On-Time % (SLA %)":
            cv.fill = GREEN_FILL if summary["sla_pct"] >= goal_pct else RED_FILL
            cv.font = GREEN_FONT if summary["sla_pct"] >= goal_pct else RED_FONT
        elif label == "Late Orders" and summary["late_orders"] > 0:
            cv.fill = RED_FILL
            cv.font = RED_FONT
        elif label == "Biggest Delay Cause" and val != "None":
            cv.fill = AMBER_FILL
            cv.font = AMBER_FONT

    # Average minutes per step
    ws_sum["D4"] = "Avg Minutes"
    ws_sum["C4"] = "Delivery Step"
    for ref in ("C4", "D4"):
        c = ws_sum[ref]
        c.fill = NAVY_FILL
        c.font = WHITE_BOLD
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if ref == "D4" else "left", vertical="center")

    for idx, (step_name, avg_val) in enumerate(summary["avg_steps"].items(), start=5):
        cs = ws_sum.cell(row=idx, column=3, value=step_name)
        ca = ws_sum.cell(row=idx, column=4, value=avg_val)
        cs.border = THIN_BORDER
        ca.border = THIN_BORDER
        cs.font = Font(bold=True, size=10, color="0F172A")
        ca.font = NORMAL_FONT
        ca.alignment = Alignment(horizontal="center", vertical="center")
        ca.number_format = "0.00"

    # Quick Area snapshot right below
    ws_sum["A17"] = "Quick Snapshot — On-Time % by Hyderabad Area"
    ws_sum["A17"].font = SECTION_FONT
    area_df = group_performance(df, "store_area").rename(columns={"store_area": "Area"})
    if not area_df.empty:
        area_headers = ["Area", "Delivered", "Late", "On-Time %"]
        for c_idx, h in enumerate(area_headers, start=1):
            cell = ws_sum.cell(row=18, column=c_idx, value=h)
            cell.fill = NAVY_FILL
            cell.font = WHITE_BOLD
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left")

        for r_idx, row in enumerate(area_df[area_headers].itertuples(index=False), start=19):
            for c_idx, val in enumerate(row, start=1):
                cell = ws_sum.cell(row=r_idx, column=c_idx, value=val)
                cell.border = THIN_BORDER
                cell.font = NORMAL_FONT
                cell.alignment = Alignment(horizontal="center" if c_idx > 1 else "left")
                if c_idx == 4:
                    cell.number_format = '0.0"%"'
                    if val >= goal_pct:
                        cell.fill = GREEN_FILL
                        cell.font = GREEN_FONT
                    elif val >= goal_pct - 10:
                        cell.fill = AMBER_FILL
                        cell.font = AMBER_FONT
                    else:
                        cell.fill = RED_FILL
                        cell.font = RED_FONT

    ws_sum.column_dimensions["A"].width = 30
    ws_sum.column_dimensions["B"].width = 18
    ws_sum.column_dimensions["C"].width = 20
    ws_sum.column_dimensions["D"].width = 16

    # ------------------------------------------------------------------
    # TAB 2: All Orders
    # ------------------------------------------------------------------
    all_cols = pd.DataFrame({
        "Order ID": df["order_id"],
        "Area": df["store_area"],
        "Date": df["order_date"],
        "Time Slot": df["time_slot"],
        "Category": df["category"],
        "Status": df["sla_result"],
        "Pick (m)": df["pick_min"],
        "Pack (m)": df["pack_min"],
        "Rider Wait (m)": df["wait_min"],
        "Road (m)": df["road_min"],
        "Total (m)": df["total_min"],
        "Late By (m)": df["delay_by_min"],
        "Main Delay Cause": df["main_cause"],
        "Action / Note": df["order_id"].astype(str).map(lambda oid: notes_map.get(oid, "")),
    })
    ws_all = wb.create_sheet("All Orders")
    _write_table_sheet(ws_all, all_cols, status_col="Status", goal_pct=goal_pct)

    # ------------------------------------------------------------------
    # TAB 3: Late Orders Only
    # ------------------------------------------------------------------
    late_df = (
        all_cols[all_cols["Status"] == "Late"]
        .drop(columns=["Main Delay Cause"])
        .sort_values("Total (m)", ascending=False)
        .reset_index(drop=True)
    )
    ws_late = wb.create_sheet("Late Orders Only")
    _write_table_sheet(ws_late, late_df, status_col="Status", goal_pct=goal_pct)

    # ------------------------------------------------------------------
    # TAB 4: Area & Time Report
    # ------------------------------------------------------------------
    area_slot_df = area_slot_breakdown(df)
    ws_area = wb.create_sheet("Area & Time Report")
    if not area_slot_df.empty:
        _write_table_sheet(ws_area, area_slot_df, pct_col="On-Time %", goal_pct=goal_pct)
    else:
        ws_area["A1"] = "No delivered orders found for this filter."

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
