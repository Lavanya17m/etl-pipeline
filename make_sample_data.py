"""Generate 20 sample source files in data/ (mixed formats, with deliberate quirks)."""
import json
from pathlib import Path

import numpy as np
import pandas as pd

rng = np.random.default_rng(42)
D = Path("data")
D.mkdir(exist_ok=True)

def dates(n, start="2026-01-01", days=300):
    return pd.to_datetime(start) + pd.to_timedelta(rng.integers(0, days, n), unit="D")

def pick(items, n):
    return rng.choice(items, n)

first = ["Alice", "Bob", "Carla", "Dev", "Elena", "Femi", "Grace", "Hiro", "Ivan", "Jia"]
last = ["Smith", "Garcia", "Chen", "Patel", "Okafor", "Kim", "Silva", "Novak"]
cities = ["Dallas", "Austin", "Houston", "Denver", "Seattle", "Boston"]
cats = ["Electronics", "Home", "Toys", "Books", "Apparel"]

def names(n):
    return [f"{a} {b}" for a, b in zip(pick(first, n), pick(last, n))]

# ---------- CSV (10) ----------
n = 200
pd.DataFrame({"Customer ID": range(1, n + 1), "Full Name": [f"  {x} " for x in names(n)],
              "Email": [f"user{i}@example.com" for i in range(n)], "City": pick(cities, n),
              "Signup Date": dates(n).strftime("%Y-%m-%d")}).to_csv(D / "customers.csv", index=False)

n = 500
o = pd.DataFrame({"Order ID": range(1000, 1000 + n), "Customer ID": rng.integers(1, 201, n),
                  "Product ID": rng.integers(1, 51, n), "Quantity": rng.integers(1, 6, n),
                  "Order Date": dates(n).strftime("%m/%d/%Y"), "Amount ($)": rng.uniform(5, 500, n).round(2)})
pd.concat([o, o.head(10)]).to_csv(D / "orders.csv", index=False)  # 10 duplicate rows

pd.DataFrame({"product_id": range(1, 51), "Product Name": [f"Item {i}" for i in range(1, 51)],
              "Category": pick(cats, 50), "Unit Price": rng.uniform(3, 300, 50).round(2)}
             ).to_csv(D / "products.csv", index=False)

n = 40
pd.DataFrame({"EMP_ID": range(1, n + 1), "Name": names(n), "Department": pick(["Sales", "Ops", "IT", "HR"], n),
              "Hire Date": dates(n, "2019-01-01", 2000).strftime("%Y-%m-%d"),
              "Salary": rng.integers(45000, 140000, n)}).to_csv(D / "employees.csv", index=False)

n = 300
pd.DataFrame({"date": dates(n).strftime("%Y-%m-%d"), "page": pick(["/home", "/pricing", "/blog", "/docs"], n),
              "visits": rng.integers(10, 2000, n), "bounce_rate": rng.uniform(0.1, 0.9, n).round(3)}
             ).to_csv(D / "web_traffic.csv", index=False, sep=";")  # semicolon-delimited

n = 120
inv = pd.DataFrame({"  SKU ": [f"SKU-{i:04d}" for i in range(n)], "Warehouse Location!": pick(cities, n),
                    "QTY On Hand": rng.integers(0, 900, n), "Reorder-Level": rng.integers(10, 100, n)})
inv.loc[len(inv)] = [None] * 4  # fully empty row
inv.to_csv(D / "inventory.csv", index=False)

pd.DataFrame({"supplier_id": range(1, 16), "supplier_name": ["Müller GmbH", "Café Supplies", "Zoë & Co", "Nuñez Ltda", "Åsa AB"] * 3,
              "country": pick(["DE", "FR", "BR", "SE", "MX"], 15)}
             ).to_csv(D / "suppliers.csv", index=False, encoding="latin-1")  # latin-1 encoded

n = 60
pd.DataFrame({"return_id": range(1, n + 1), "order_id": rng.integers(1000, 1500, n),
              "reason": pick(["Damaged", "Wrong item", "Changed mind", "Late"], n),
              "refund_amount": rng.uniform(5, 300, n).round(2), "return_date": dates(n, "2026-03-01", 250).strftime("%Y-%m-%d")}
             ).to_csv(D / "returns.csv", index=False)

n = 150
pd.DataFrame({"Month": dates(n).strftime("%Y-%m"), "Channel": pick(["Google", "Meta", "Email", "TikTok"], n),
              "Spend": rng.uniform(500, 9000, n).round(2), "Clicks": rng.integers(100, 20000, n)}
             ).to_csv(D / "marketing_spend.csv", index=False)

n = 180
pd.DataFrame({"Ticket #": range(5000, 5000 + n), "Customer ID": rng.integers(1, 201, n),
              "Priority": pick(["low", "MEDIUM", "High", "urgent"], n), "Status": pick(["open", "closed", "pending"], n),
              "Created": dates(n).strftime("%Y-%m-%d")}).to_csv(D / "support_tickets.csv", index=False)

# ---------- Excel (4) ----------
n = 36
pd.DataFrame({"Department": pick(["Sales", "Ops", "IT", "HR"], n), "Month": pick(range(1, 13), n),
              "Budget": rng.integers(10000, 90000, n), "Actual": rng.integers(8000, 95000, n)}
             ).to_excel(D / "budget.xlsx", index=False)

with pd.ExcelWriter(D / "sales_targets.xlsx") as w:  # multi-sheet: loader reads "Targets"
    pd.DataFrame({"note": ["Read the Targets sheet"]}).to_excel(w, sheet_name="ReadMe", index=False)
    pd.DataFrame({"Region": ["North", "South", "East", "West"] * 3, "Quarter": ["Q1"] * 4 + ["Q2"] * 4 + ["Q3"] * 4,
                  "Target": rng.integers(100000, 500000, 12)}).to_excel(w, sheet_name="Targets", index=False)

n = 50
pd.DataFrame({"Employee": names(n), "Leave Type": pick(["Vacation", "Sick", "Parental"], n),
              "Start": dates(n).strftime("%Y-%m-%d"), "Days": rng.integers(1, 15, n)}
             ).to_excel(D / "hr_leave.xlsx", index=False)

n = 70  # title rows above the real header
exp = pd.DataFrame({"Date": dates(n).strftime("%Y-%m-%d"), "Category": pick(["Travel", "Meals", "Software", "Office"], n),
                    "Amount": rng.uniform(10, 1500, n).round(2)})
with pd.ExcelWriter(D / "expenses.xlsx", engine="openpyxl") as w:
    exp.to_excel(w, index=False, startrow=3)
    ws = w.sheets["Sheet1"]
    ws.cell(row=1, column=1, value="Company Expense Report")
    ws.cell(row=2, column=1, value="Generated automatically")

# ---------- JSON (4) ----------
n = 80
(D / "api_customers.json").write_text(json.dumps({"status": "ok", "data": {"customers": [
    {"id": i, "name": nm, "plan": str(rng.choice(["free", "pro", "team"])),
     "address": {"city": str(rng.choice(cities)), "zip": f"{rng.integers(10000, 99999)}"}}
    for i, nm in enumerate(names(n), 1)]}}, indent=1))

(D / "weather.json").write_text(json.dumps([
    {"city": str(c), "date": str(d.date()), "temp_c": round(float(t), 1), "rain_mm": round(float(r), 1)}
    for c, d, t, r in zip(pick(cities, 120), dates(120), rng.normal(18, 9, 120), rng.exponential(2, 120))]))

(D / "reviews.json").write_text(json.dumps({"results": [
    {"review_id": i, "product_id": int(rng.integers(1, 51)), "rating": int(rng.integers(1, 6)),
     "user": {"name": nm, "verified": bool(rng.integers(0, 2))}}
    for i, nm in enumerate(names(100), 1)]}))

(D / "shipments.json").write_text(json.dumps({"shipments": [
    {"tracking": f"TRK{100000 + i}", "carrier": str(rng.choice(["UPS", "FedEx", "USPS"])),
     "dest": {"city": str(rng.choice(cities)), "country": "US"}, "weight_kg": round(float(rng.uniform(0.2, 25)), 2),
     "delivered": str(dates(1)[0].date())} for i in range(90)]}))

# ---------- Parquet (2) ----------
n = 400
pd.DataFrame({"sensor_id": rng.integers(1, 11, n), "ts": pd.date_range("2026-06-01", periods=n, freq="h"),
              "temperature": rng.normal(22, 3, n).round(2), "humidity": rng.uniform(30, 70, n).round(1)}
             ).to_parquet(D / "sensor_readings.parquet")

n = 250
pd.DataFrame({"ticker": pick(["AAPL", "MSFT", "GOOG", "AMZN"], n), "date": dates(n),
              "close": rng.uniform(100, 400, n).round(2), "volume": rng.integers(1e6, 9e7, n)}
             ).to_parquet(D / "stock_prices.parquet")

print(f"Wrote {len(list(D.iterdir()))} files to {D}/")
