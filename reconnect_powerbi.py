"""
Zomato Dashboard – Power BI Data Source Reconnection Script
============================================================
Since the .pbix DataModel uses XPress9 compression (proprietary),
this script does the next best thing:

  1. Generates the exact Power Query M code for all three tables
  2. Creates a .pbids (Power BI Data Source) connection file
  3. Generates a ready-to-paste reconnection guide

Run:  python reconnect_powerbi.py
"""

import os, json, zipfile, shutil
from pathlib import Path

BASE     = Path(__file__).parent
CSV_DIR  = BASE
PBIX_ZIP = BASE / "Zomato_dashboard.pbix.zip"
OUT_PBIX = BASE / "Zomato_dashboard_reconnected.pbix"

# ── Absolute paths (forward-slash safe for Power Query) ──────────────────
def pq_path(filename):
    p = (CSV_DIR / filename).resolve()
    return str(p).replace("\\", "\\\\")

CUSTOMER_CSV    = pq_path("Zomato  Order Data.xlsx - Customer.csv")
ORDERS_CSV      = pq_path("Zomato  Order Data.xlsx - Orders.csv")
RESTAURANTS_CSV = pq_path("Zomato  Order Data.xlsx - Restaurants.csv")

# ── Power Query M expressions ─────────────────────────────────────────────
M_CUSTOMER = f"""let
    Source = Csv.Document(
        File.Contents("{CUSTOMER_CSV}"),
        [Delimiter=",", Columns=5, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{{
        {{"Customer_id",    type text}},
        {{"Customer_name",  type text}},
        {{"City",           type text}},
        {{"Signup_Time",    type date}},
        {{"Acquisition_channel", type text}}
    }})
in
    #"Changed Types\""""

M_ORDERS = f"""let
    Source = Csv.Document(
        File.Contents("{ORDERS_CSV}"),
        [Delimiter=",", Columns=9, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{{
        {{"order_id",         type text}},
        {{"customer_id",      type text}},
        {{"restaurant_id",    type text}},
        {{"order_timestamp",  type datetime}},
        {{"order_amount",     type number}},
        {{"discount_amount",  type number}},
        {{"delivery_fee",     type number}},
        {{"payment_mode",     type text}},
        {{"order_status",     type text}}
    }})
in
    #"Changed Types\""""

M_RESTAURANTS = f"""let
    Source = Csv.Document(
        File.Contents("{RESTAURANTS_CSV}"),
        [Delimiter=",", Columns=5, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    #"Changed Types" = Table.TransformColumnTypes(#"Promoted Headers",{{
        {{"restaurant_id",   type text}},
        {{"restaurant_name", type text}},
        {{"cuisine",         type text}},
        {{"city",            type text}},
        {{"avg_rating",      type number}}
    }})
in
    #"Changed Types\""""

# ── .pbids file (opens the data sources in Power BI) ─────────────────────
pbids = {
    "version": "0.1",
    "connections": [
        {
            "details": {
                "protocol": "file",
                "address": {"path": str(CUSTOMER_CSV.replace("\\\\", "\\"))}
            },
            "mode": "import"
        },
        {
            "details": {
                "protocol": "file",
                "address": {"path": str(ORDERS_CSV.replace("\\\\", "\\"))}
            },
            "mode": "import"
        },
        {
            "details": {
                "protocol": "file",
                "address": {"path": str(RESTAURANTS_CSV.replace("\\\\", "\\"))}
            },
            "mode": "import"
        }
    ]
}

pbids_path = BASE / "Zomato_sources.pbids"
with open(pbids_path, "w", encoding="utf-8") as f:
    json.dump(pbids, f, indent=2)
print(f"[✓] Created: {pbids_path}")

# ── Write M queries to text files for copy-paste ─────────────────────────
mq_dir = BASE / "PowerQuery_M_Scripts"
mq_dir.mkdir(exist_ok=True)

for name, script in [
    ("Customer.m",     M_CUSTOMER),
    ("Orders.m",       M_ORDERS),
    ("Restaurants.m",  M_RESTAURANTS),
]:
    p = mq_dir / name
    p.write_text(script, encoding="utf-8")
    print(f"[✓] Written M query: {p}")

# ── Print step-by-step guide ──────────────────────────────────────────────
guide = f"""
╔══════════════════════════════════════════════════════════════════╗
║     POWER BI DATA SOURCE RECONNECTION GUIDE                     ║
╚══════════════════════════════════════════════════════════════════╝

Your CSV files are located at:
  • {CSV_DIR / "Zomato  Order Data.xlsx - Customer.csv"}
  • {CSV_DIR / "Zomato  Order Data.xlsx - Orders.csv"}
  • {CSV_DIR / "Zomato  Order Data.xlsx - Restaurants.csv"}

─────────────────────────────────────────────────────────────────
METHOD 1 — Data Source Settings (easiest, 2 minutes)
─────────────────────────────────────────────────────────────────
1. Open  Zomato_dashboard.pbix  in Power BI Desktop
2. Click  Home → Transform Data → Data Source Settings
3. You'll see the three CSV sources listed
4. For each one: click it → "Change Source…" → browse to the
   matching CSV file above → OK
5. Click  "Refresh"  — all visuals will update

─────────────────────────────────────────────────────────────────
METHOD 2 — Power Query Editor (if Method 1 shows errors)
─────────────────────────────────────────────────────────────────
1. Open Power BI Desktop → Home → Transform Data
2. In the left panel you'll see three queries:
     • Zomato  Order Data xlsx - Customer
     • Zomato  Order Data xlsx - Orders
     • Zomato  Order Data xlsx - Restaurants
3. Click each query → click "Advanced Editor" (top ribbon)
4. Replace the entire M script with the contents from:
     PowerQuery_M_Scripts\\Customer.m
     PowerQuery_M_Scripts\\Orders.m
     PowerQuery_M_Scripts\\Restaurants.m
5. Click  Done → Close & Apply

─────────────────────────────────────────────────────────────────
METHOD 3 — .pbids shortcut (opens data browser)
─────────────────────────────────────────────────────────────────
1. Double-click  Zomato_sources.pbids
   (Power BI Desktop opens with the sources pre-configured)
2. Map the three tables to the existing query names
3. Close & Apply → Refresh

─────────────────────────────────────────────────────────────────
TABLE SCHEMAS REFERENCE
─────────────────────────────────────────────────────────────────
Customer (4,999 rows):
  Customer_id | Customer_name | City | Signup_Time | Acquisition_channel

Orders (50,000 rows):
  order_id | customer_id | restaurant_id | order_timestamp |
  order_amount | discount_amount | delivery_fee | payment_mode | order_status

Restaurants (200 rows):
  restaurant_id | restaurant_name | cuisine | city | avg_rating

─────────────────────────────────────────────────────────────────
KEY METRICS (for validation after refresh)
─────────────────────────────────────────────────────────────────
  Total Revenue   : ₹4,49,56,472.56
  Total Orders    : 50,000
  Delivered       : 29,837 (59.7%)
  Cancelled       : 10,095 (20.2%)
  Refunded        : 10,068 (20.1%)
  Top City        : Chennai (₹72.7L)
  Top Restaurant  : Barbeque Nation (₹45.4L)
  Date Range      : Jan 2024 – Apr 2026
"""

guide_path = BASE / "RECONNECTION_GUIDE.txt"
guide_path.write_text(guide, encoding="utf-8")
print(f"[✓] Written guide: {guide_path}")
print(guide)
