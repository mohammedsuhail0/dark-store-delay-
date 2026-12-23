# Dark-Store Delivery Delay & SLA Analyzer

A simple **Python + Streamlit + Excel** tool for quick-commerce dark stores (10-minute delivery promise).

Instead of only saying *"Order was late"*, it breaks every order into **4 clear steps**:
1. **Picking** — Order placed → items collected from shelf
2. **Packing** — Items collected → bag packed and sealed
3. **Rider Wait** — Bag ready → rider picked it up and left
4. **Road Travel** — Rider left → customer received the order

That tells a store manager **where** delays happen, **when** rush-hour problems hit, **which area** needs help first, and exports a clean, color-coded **4-tab Excel Shift Report**.

> **Note:** The built-in dataset (`data/hyderabad_sample_orders.csv`) is **simulated practice data** styled around 6 Hyderabad dark-store areas. It is NOT private company data.

---

## Simple Math Used (No AI, No Complex Formulas)

- `Picking Time    = Picked Time     - Order Time`
- `Packing Time    = Packed Time     - Picked Time`
- `Rider Wait Time = Dispatched Time - Packed Time`
- `Road Travel     = Delivered Time  - Dispatched Time`
- `Total Time      = Delivered Time  - Order Time`
- **On Time?** → `Total Time <= 10 minutes` (adjustable in the sidebar)
- **On-Time %** → `(On-Time Orders / Delivered Orders) × 100` *(cancelled and incomplete rows are excluded)*
- **Main Delay Cause** → whichever of the 4 steps took the **most minutes** (ties are shown clearly, e.g., `Picking & Rider Wait`)

---

## What the Downloaded Excel Report Contains

1. **Summary** — Top KPIs, average time per step, and quick Hyderabad area snapshot
2. **All Orders** — Every order with 4 step times and color-coded status (Green = On Time, Red = Late)
3. **Late Orders Only** — Sorted slowest-first with Main Delay Cause and plain suggested fix
4. **Area & Time Report** — Compares each area and time slot (Morning, Lunch Rush, Afternoon, Evening Rush, Late Night)

---

## Files in This Project

```text
dark-store-delay-/
├── app.py              # Simple Streamlit web screen (filters, charts, fix list, download button)
├── logic.py            # Simple math: 4 step times, late flag, main delay cause, summaries
├── excel_report.py     # Builds the color-coded 4-tab Excel shift report
├── generate_data.py    # Creates simulated Hyderabad sample orders CSV
├── data/
│   └── hyderabad_sample_orders.csv
├── requirements.txt    # Python libraries needed
└── README.md           # This guide
```

---

## How to Run Locally

```bash
pip install -r requirements.txt
python generate_data.py
streamlit run app.py
```

Open the local URL shown in the terminal (usually `http://localhost:8501`).

---

## Input Columns (For Uploading Your Own CSV / Excel)

| Column | Example | Meaning |
|---|---|---|
| `order_id` | `ORD-1001` | Unique order number |
| `store_area` | `Banjara Hills` | Dark-store area |
| `order_date` | `2026-10-12` | Order date |
| `category` | `Dairy & Breakfast` | Product category |
| `status` | `Delivered` | `Delivered` or `Cancelled` |
| `order_time` | `19:10:00` | Time customer placed order |
| `picked_time` | `19:12:30` | Time items finished picking |
| `packed_time` | `19:14:00` | Time bag sealed |
| `dispatched_time` | `19:18:00` | Time rider left store |
| `delivered_time` | `19:23:00` | Time customer received order |
| `rider_id` | `R-07` | Optional rider code |

---

## Free Online Hosting (Streamlit Community Cloud)

1. Push this repo to GitHub.
2. Go to [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub.
3. Pick this repo, branch `main`, and main file `app.py`.
4. Click **Deploy** — you get a live public link for the portfolio.
