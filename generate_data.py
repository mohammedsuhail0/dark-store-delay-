"""
generate_data.py
================
Creates a realistic practice CSV file of quick-commerce dark-store orders
across 6 Hyderabad areas.

IMPORTANT: This data is 100% simulated (fake practice data) created only to
demonstrate how the analyzer works. It is NOT private company data.

Run:
    python generate_data.py
"""

from datetime import datetime, timedelta
from pathlib import Path
import random

import pandas as pd


# Fixed seed so you get the exact same sample dataset every time you run this
SEED = 42

# 6 Hyderabad dark-store areas
STORE_AREAS = [
    "Banjara Hills",
    "Madhapur",
    "Gachibowli",
    "Kondapur",
    "Kukatpally",
    "Bandlaguda",
]

CATEGORIES = [
    "Fruits & Veg",
    "Dairy & Breakfast",
    "Snacks & Drinks",
    "Grocery Staples",
    "Personal Care",
    "Instant Food",
]

RIDERS = [f"R-{i:02d}" for i in range(1, 25)]

# Each area gets a realistic delay personality so the charts show clear insights
AREA_PROFILE = {
    "Madhapur": {"pick": 0.0, "pack": 0.0, "wait": 0.0, "road": 0.0, "cancel": 0.04},
    "Kondapur": {"pick": 0.1, "pack": 0.0, "wait": 0.1, "road": 0.1, "cancel": 0.05},
    "Banjara Hills": {"pick": 0.1, "pack": 0.1, "wait": 0.2, "road": 0.6, "cancel": 0.05},
    "Gachibowli": {"pick": 0.2, "pack": 0.1, "wait": 0.7, "road": 0.3, "cancel": 0.05},
    "Bandlaguda": {"pick": 0.9, "pack": 0.2, "wait": 0.2, "road": 0.2, "cancel": 0.06},
    "Kukatpally": {"pick": 0.1, "pack": 0.1, "wait": 1.6, "road": 0.3, "cancel": 0.07},
}


def pick_order_hour(rng: random.Random) -> int:
    """Weighted hours so lunch and evening rushes have more orders."""
    hours = list(range(7, 24))
    weights = [
        2, 4, 5, 4, 4,       # 7 AM - 11 AM (morning)
        7, 9, 8,             # 12 PM - 2 PM (lunch rush)
        4, 4, 5,             # 3 PM - 5 PM (afternoon)
        9, 12, 13, 11, 7,    # 6 PM - 10 PM (evening rush)
        3,                   # 11 PM (late night)
    ]
    return rng.choices(hours, weights=weights, k=1)[0]


def generate_orders(num_orders: int = 1200, days: int = 7, seed: int = SEED) -> pd.DataFrame:
    """Build a DataFrame with 11 simple columns matching real dark-store logs."""
    rng = random.Random(seed)
    start_date = datetime(2026, 10, 5)
    rows = []

    for i in range(1, num_orders + 1):
        area = rng.choice(STORE_AREAS)
        profile = AREA_PROFILE[area]
        category = rng.choice(CATEGORIES)
        rider_id = rng.choice(RIDERS)

        day_offset = rng.randint(0, days - 1)
        hour = pick_order_hour(rng)
        minute = rng.randint(0, 59)
        second = rng.randint(0, 59)

        order_dt = start_date + timedelta(days=day_offset, hours=hour, minutes=minute, seconds=second)
        order_date_str = order_dt.strftime("%Y-%m-%d")

        # Small chance of customer cancellation
        if rng.random() < profile["cancel"]:
            rows.append({
                "order_id": f"ORD-{1000 + i}",
                "store_area": area,
                "order_date": order_date_str,
                "category": category,
                "status": "Cancelled",
                "order_time": order_dt.strftime("%H:%M:%S"),
                "picked_time": "",
                "packed_time": "",
                "dispatched_time": "",
                "delivered_time": "",
                "rider_id": "",
            })
            continue

        # Base step durations in minutes (realistic fast-delivery store)
        pick_min = rng.uniform(1.0, 2.1) + profile["pick"]
        pack_min = rng.uniform(0.5, 1.2) + profile["pack"]
        wait_min = rng.uniform(0.4, 1.5) + profile["wait"]
        road_min = rng.uniform(1.8, 3.2) + profile["road"]

        # Realistic bottlenecks:
        # 1) Evening rush (7 PM - 10 PM) causes rider shortages
        if 19 <= hour <= 21:
            wait_min += rng.uniform(1.2, 3.8) if area in ("Kukatpally", "Gachibowli") else rng.uniform(0.2, 1.4)
            road_min += rng.uniform(0.2, 0.9)

        # 2) Lunch rush (12 PM - 2 PM) slows down picking in busy hubs
        if 12 <= hour <= 14:
            pick_min += rng.uniform(0.6, 2.1)

        # 3) Fruits & Veg take a bit longer to pick and pack carefully
        if category == "Fruits & Veg":
            pick_min += rng.uniform(0.6, 1.7)
            pack_min += rng.uniform(0.1, 0.5)

        # Occasional real-world spike (rider delay, missing shelf item, traffic)
        if rng.random() < 0.09:
            spike = rng.choices(["wait", "pick", "road"], weights=[0.5, 0.3, 0.2], k=1)[0]
            if spike == "pick":
                pick_min += rng.uniform(2.5, 4.8)
            elif spike == "wait":
                wait_min += rng.uniform(3.2, 6.2)
            else:
                road_min += rng.uniform(2.4, 4.6)

        picked_dt = order_dt + timedelta(seconds=round(pick_min * 60))
        packed_dt = picked_dt + timedelta(seconds=round(pack_min * 60))
        dispatched_dt = packed_dt + timedelta(seconds=round(wait_min * 60))
        delivered_dt = dispatched_dt + timedelta(seconds=round(road_min * 60))

        rows.append({
            "order_id": f"ORD-{1000 + i}",
            "store_area": area,
            "order_date": order_date_str,
            "category": category,
            "status": "Delivered",
            "order_time": order_dt.strftime("%H:%M:%S"),
            "picked_time": picked_dt.strftime("%H:%M:%S"),
            "packed_time": packed_dt.strftime("%H:%M:%S"),
            "dispatched_time": dispatched_dt.strftime("%H:%M:%S"),
            "delivered_time": delivered_dt.strftime("%H:%M:%S"),
            "rider_id": rider_id,
        })

    df = pd.DataFrame(rows)
    df = df.sort_values(["order_date", "order_time"]).reset_index(drop=True)
    return df


def main() -> None:
    data_dir = Path(__file__).resolve().parent / "data"
    data_dir.mkdir(exist_ok=True)
    out_path = data_dir / "hyderabad_sample_orders.csv"

    df = generate_orders()
    df.to_csv(out_path, index=False)
    print(f"Created {len(df)} simulated orders at: {out_path}")


if __name__ == "__main__":
    main()
