"""
logic.py
========
All the simple math for the Dark-Store Delivery Delay & SLA Analyzer.

Nothing fancy here — just basic subtraction, addition, and averages:
    1. Picking Time    = Picked Time     - Order Time
    2. Packing Time    = Packed Time     - Picked Time
    3. Rider Wait Time = Dispatched Time - Packed Time
    4. Road Travel     = Delivered Time  - Dispatched Time
    5. Total Time      = Delivered Time  - Order Time
    6. On Time?        = Total Time <= target promise (default 10 minutes)
    7. On-Time %       = (On-Time Orders / Delivered Orders) * 100
    8. Main Cause      = whichever of the 4 steps took the MOST minutes
"""

from __future__ import annotations

import pandas as pd


REQUIRED_COLUMNS = [
    "order_id",
    "store_area",
    "order_date",
    "category",
    "status",
    "order_time",
    "picked_time",
    "packed_time",
    "dispatched_time",
    "delivered_time",
]

STEP_LABELS = {
    "pick_min": "Picking",
    "pack_min": "Packing",
    "wait_min": "Rider Wait",
    "road_min": "Road Travel",
}

SUGGESTED_FIXES = {
    "Picking": "Move fast-selling items closer to packing desk or add a picker.",
    "Packing": "Add an extra packing table or helper during busy hours.",
    "Rider Wait": "Schedule more riders during this time slot to reduce wait.",
    "Road Travel": "Check traffic/route distance or adjust promise during rain/rush.",
}


def get_time_slot(hour: float) -> str:
    """Turn an hour (0-23) into a simple everyday shift label."""
    if pd.isna(hour):
        return "Unknown"
    h = int(hour)
    if 6 <= h < 12:
        return "Morning (6 AM-12 PM)"
    if 12 <= h < 15:
        return "Lunch Rush (12 PM-3 PM)"
    if 15 <= h < 18:
        return "Afternoon (3 PM-6 PM)"
    if 18 <= h < 22:
        return "Evening Rush (6 PM-10 PM)"
    return "Late Night (10 PM-6 AM)"


SLOT_ORDER = [
    "Morning (6 AM-12 PM)",
    "Lunch Rush (12 PM-3 PM)",
    "Afternoon (3 PM-6 PM)",
    "Evening Rush (6 PM-10 PM)",
    "Late Night (10 PM-6 AM)",
]


def _combine_datetime(date_series: pd.Series, time_series: pd.Series) -> pd.Series:
    """Combine order_date + clock time cleanly into real timestamps."""
    date_str = date_series.astype(str).str.strip()
    time_str = time_series.astype(str).str.strip()

    # If a cell already looks blank or 'nan', treat it as missing
    blank_mask = time_series.isna() | time_str.isin(["", "nan", "NaT", "None"])
    combined = pd.to_datetime(date_str + " " + time_str, errors="coerce")

    # Fallback: if time column already contained a full date+time string
    fallback_mask = combined.isna() & ~blank_mask
    if fallback_mask.any():
        combined.loc[fallback_mask] = pd.to_datetime(time_str[fallback_mask], errors="coerce")

    combined[blank_mask] = pd.NaT
    return combined


def _find_main_cause(row: pd.Series) -> str:
    """Return whichever of the 4 steps took the MOST minutes (handles ties)."""
    vals = {
        "Picking": row["pick_min"],
        "Packing": row["pack_min"],
        "Rider Wait": row["wait_min"],
        "Road Travel": row["road_min"],
    }
    if any(pd.isna(v) for v in vals.values()):
        return "Incomplete"
    max_val = max(vals.values())
    winners = [name for name, v in vals.items() if abs(v - max_val) < 0.05]
    return " & ".join(winners)


def _suggest_fix(cause: str, result: str) -> str:
    """Give a plain, practical next step for late orders."""
    if result == "On Time":
        return "No action needed"
    if result == "Cancelled":
        return "Excluded from On-Time %"
    if result == "Incomplete":
        return "Check missing/wrong timestamps"
    parts = [p.strip() for p in cause.split("&")]
    return " / ".join(SUGGESTED_FIXES[p] for p in parts if p in SUGGESTED_FIXES)


def validate_columns(df: pd.DataFrame) -> list[str]:
    """Return any required column names missing from the uploaded sheet."""
    return [col for col in REQUIRED_COLUMNS if col not in df.columns]


def analyze_orders(df_raw: pd.DataFrame, target_minutes: float = 10.0) -> pd.DataFrame:
    """
    Take raw order rows and add the 4 step times, Total Time,
    On Time / Late result, Main Delay Cause, and Suggested Fix.
    """
    df = df_raw.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]

    missing = validate_columns(df)
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

    if "rider_id" not in df.columns:
        df["rider_id"] = ""

    # Clean text fields
    df["status_clean"] = df["status"].astype(str).str.strip().str.title()
    df["store_area"] = df["store_area"].astype(str).str.strip()
    df["category"] = df["category"].astype(str).str.strip()

    # Build real timestamps from date + clock time
    order_ts = _combine_datetime(df["order_date"], df["order_time"])
    picked_ts = _combine_datetime(df["order_date"], df["picked_time"])
    packed_ts = _combine_datetime(df["order_date"], df["packed_time"])
    dispatched_ts = _combine_datetime(df["order_date"], df["dispatched_time"])
    delivered_ts = _combine_datetime(df["order_date"], df["delivered_time"])

    # Handle orders that cross midnight (e.g., ordered 23:55, delivered 00:06)
    for ts in (picked_ts, packed_ts, dispatched_ts, delivered_ts):
        wrap_mask = ts.notna() & order_ts.notna() & ((ts - order_ts).dt.total_seconds() < -43200)
        ts.loc[wrap_mask] = ts.loc[wrap_mask] + pd.Timedelta(days=1)

    df["order_hour"] = order_ts.dt.hour
    df["time_slot"] = df["order_hour"].apply(get_time_slot)

    # Step durations in minutes (simple subtraction)
    df["pick_min"] = ((picked_ts - order_ts).dt.total_seconds() / 60).round(2)
    df["pack_min"] = ((packed_ts - picked_ts).dt.total_seconds() / 60).round(2)
    df["wait_min"] = ((dispatched_ts - packed_ts).dt.total_seconds() / 60).round(2)
    df["road_min"] = ((delivered_ts - dispatched_ts).dt.total_seconds() / 60).round(2)
    df["total_min"] = ((delivered_ts - order_ts).dt.total_seconds() / 60).round(2)

    # Classify each order: On Time, Late, Cancelled, or Incomplete
    is_cancelled = df["status_clean"].eq("Cancelled")
    step_cols = ["pick_min", "pack_min", "wait_min", "road_min", "total_min"]
    has_missing = df[step_cols].isna().any(axis=1)
    has_negative = (df[step_cols] < 0).any(axis=1)
    is_incomplete = ~is_cancelled & (has_missing | has_negative)

    df["sla_result"] = "On Time"
    df.loc[~is_cancelled & ~is_incomplete & (df["total_min"] > target_minutes), "sla_result"] = "Late"
    df.loc[is_cancelled, "sla_result"] = "Cancelled"
    df.loc[is_incomplete, "sla_result"] = "Incomplete"

    # Main cause only matters for delivered orders (especially late ones)
    df["main_cause"] = "None"
    valid_delivered = df["sla_result"].isin(["On Time", "Late"])
    late_mask = df["sla_result"].eq("Late")
    df.loc[is_cancelled, "main_cause"] = "Cancelled"
    df.loc[is_incomplete, "main_cause"] = "Incomplete"
    if late_mask.any():
        df.loc[late_mask, "main_cause"] = df.loc[late_mask].apply(_find_main_cause, axis=1)

    df["delay_by_min"] = 0.0
    if late_mask.any():
        df.loc[late_mask, "delay_by_min"] = (df.loc[late_mask, "total_min"] - target_minutes).round(2)

    df["suggested_fix"] = df.apply(lambda r: _suggest_fix(r["main_cause"], r["sla_result"]), axis=1)

    # Keep blank-safe numeric columns for cancelled/incomplete rows
    df.loc[~valid_delivered, step_cols] = float("nan")
    return df


def compute_summary(df: pd.DataFrame, target_minutes: float = 10.0, goal_pct: float = 80.0) -> dict:
    """Compute top-level KPI numbers shown at the top of the app and Excel Summary tab."""
    delivered = df[df["sla_result"].isin(["On Time", "Late"])]
    on_time = delivered[delivered["sla_result"] == "On Time"]
    late = delivered[delivered["sla_result"] == "Late"]
    cancelled = df[df["sla_result"] == "Cancelled"]
    incomplete = df[df["sla_result"] == "Incomplete"]

    delivered_count = len(delivered)
    on_time_count = len(on_time)
    late_count = len(late)
    sla_pct = round((on_time_count / delivered_count) * 100, 1) if delivered_count > 0 else 0.0

    avg_steps = {
        "Picking": round(float(delivered["pick_min"].mean()), 2) if delivered_count > 0 else 0.0,
        "Packing": round(float(delivered["pack_min"].mean()), 2) if delivered_count > 0 else 0.0,
        "Rider Wait": round(float(delivered["wait_min"].mean()), 2) if delivered_count > 0 else 0.0,
        "Road Travel": round(float(delivered["road_min"].mean()), 2) if delivered_count > 0 else 0.0,
    }
    avg_total = round(float(delivered["total_min"].mean()), 2) if delivered_count > 0 else 0.0

    # Biggest delay cause across late orders (count how often each step caused a late order)
    if late_count > 0:
        cause_counts: dict[str, int] = {}
        for cause_str in late["main_cause"]:
            for part in [p.strip() for p in str(cause_str).split("&")]:
                cause_counts[part] = cause_counts.get(part, 0) + 1
        biggest_cause = max(cause_counts, key=cause_counts.get)
    else:
        biggest_cause = "None"

    return {
        "total_orders": len(df),
        "delivered_orders": delivered_count,
        "on_time_orders": on_time_count,
        "late_orders": late_count,
        "cancelled_orders": len(cancelled),
        "incomplete_orders": len(incomplete),
        "sla_pct": sla_pct,
        "goal_pct": goal_pct,
        "target_minutes": target_minutes,
        "goal_gap_pct": round(sla_pct - goal_pct, 1),
        "avg_total_min": avg_total,
        "avg_steps": avg_steps,
        "biggest_delay_cause": biggest_cause,
    }


def group_performance(df: pd.DataFrame, group_col: str) -> pd.DataFrame:
    """Summarize On-Time %, Late orders, and average step times by area, slot, or category."""
    delivered = df[df["sla_result"].isin(["On Time", "Late"])].copy()
    if delivered.empty:
        return pd.DataFrame(columns=[
            group_col, "Delivered", "On Time", "Late", "On-Time %",
            "Avg Total (m)", "Avg Pick (m)", "Avg Pack (m)", "Avg Wait (m)", "Avg Road (m)"
        ])

    grouped = delivered.groupby(group_col, as_index=False).agg(
        Delivered=("order_id", "count"),
        **{
            "On Time": ("sla_result", lambda s: int((s == "On Time").sum())),
            "Late": ("sla_result", lambda s: int((s == "Late").sum())),
            "Avg Total (m)": ("total_min", lambda s: round(float(s.mean()), 2)),
            "Avg Pick (m)": ("pick_min", lambda s: round(float(s.mean()), 2)),
            "Avg Pack (m)": ("pack_min", lambda s: round(float(s.mean()), 2)),
            "Avg Wait (m)": ("wait_min", lambda s: round(float(s.mean()), 2)),
            "Avg Road (m)": ("road_min", lambda s: round(float(s.mean()), 2)),
        },
    )
    grouped["On-Time %"] = ((grouped["On Time"] / grouped["Delivered"]) * 100).round(1)

    if group_col == "time_slot":
        order_map = {name: i for i, name in enumerate(SLOT_ORDER)}
        grouped["_sort"] = grouped[group_col].map(lambda x: order_map.get(x, 99))
        grouped = grouped.sort_values("_sort").drop(columns=["_sort"])
    else:
        grouped = grouped.sort_values("On-Time %", ascending=True)

    return grouped[[
        group_col, "Delivered", "On Time", "Late", "On-Time %",
        "Avg Total (m)", "Avg Pick (m)", "Avg Pack (m)", "Avg Wait (m)", "Avg Road (m)"
    ]].reset_index(drop=True)


def area_slot_breakdown(df: pd.DataFrame) -> pd.DataFrame:
    """Summarize performance by Hyderabad Area + Time Slot together."""
    delivered = df[df["sla_result"].isin(["On Time", "Late"])].copy()
    if delivered.empty:
        return pd.DataFrame()

    grouped = delivered.groupby(["store_area", "time_slot"], as_index=False).agg(
        Delivered=("order_id", "count"),
        On_Time=("sla_result", lambda s: int((s == "On Time").sum())),
        Late=("sla_result", lambda s: int((s == "Late").sum())),
        Avg_Total=("total_min", lambda s: round(float(s.mean()), 2)),
        Avg_Pick=("pick_min", lambda s: round(float(s.mean()), 2)),
        Avg_Wait=("wait_min", lambda s: round(float(s.mean()), 2)),
        Avg_Road=("road_min", lambda s: round(float(s.mean()), 2)),
    )
    grouped["On-Time %"] = ((grouped["On_Time"] / grouped["Delivered"]) * 100).round(1)
    grouped = grouped.rename(columns={
        "store_area": "Area",
        "time_slot": "Time Slot",
        "On_Time": "On Time",
        "Avg_Total": "Avg Total (m)",
        "Avg_Pick": "Avg Pick (m)",
        "Avg_Wait": "Avg Wait (m)",
        "Avg_Road": "Avg Road (m)",
    })
    return grouped.sort_values("On-Time %", ascending=True).reset_index(drop=True)
