"""Generate synthetic Sales Tracking data (5,000 orders, ~10,000 order lines) as CSV files in /data.
Load into MySQL with LOAD DATA or MySQL Workbench's import wizard, or use the CSVs directly."""
import random, datetime as dt
from pathlib import Path
import pandas as pd

random.seed(42)
OUT = Path(__file__).resolve().parent.parent / "data"
OUT.mkdir(exist_ok=True)

depts = ["Sales North", "Sales South", "Sales East", "Sales West", "Online", "Key Accounts"]
cats = ["Electronics", "Furniture", "Stationery", "Appliances", "Accessories", "Networking", "Storage", "Software"]
cities = ["Chennai", "Bengaluru", "Hyderabad", "Mumbai", "Pune", "Delhi", "Coimbatore", "Kochi"]

departments = pd.DataFrame({"department_id": range(1, 7), "department_name": depts})
employees = pd.DataFrame({"employee_id": range(1, 31),
    "employee_name": [f"Employee {i:02d}" for i in range(1, 31)],
    "department_id": [random.randint(1, 6) for _ in range(30)],
    "monthly_target": [random.choice([150000, 200000, 250000, 300000]) for _ in range(30)]})
categories = pd.DataFrame({"category_id": range(1, 9), "category_name": cats})
suppliers = pd.DataFrame({"supplier_id": range(1, 16), "supplier_name": [f"Supplier {i:02d}" for i in range(1, 16)],
    "city": [random.choice(cities) for _ in range(15)]})
products = pd.DataFrame({"product_id": range(1, 81), "product_name": [f"Product {i:03d}" for i in range(1, 81)],
    "category_id": [random.randint(1, 8) for _ in range(80)], "supplier_id": [random.randint(1, 15) for _ in range(80)],
    "unit_price": [round(random.uniform(200, 25000), 2) for _ in range(80)]})
customers = pd.DataFrame({"customer_id": range(1, 501), "customer_name": [f"Customer {i:03d}" for i in range(1, 501)],
    "city": [random.choice(cities) for _ in range(500)],
    "segment": [random.choice(["Retail", "Corporate", "SME"]) for _ in range(500)]})

start = dt.date(2025, 1, 1); days = (dt.date(2026, 11, 30) - start).days
orders, lines, pays, ships = [], [], [], []
line_id = 1
for oid in range(1, 5001):
    od = start + dt.timedelta(days=random.randint(0, days))
    total = 0
    for _ in range(random.choice([1, 1, 2, 2, 2, 3, 3])):
        p = products.iloc[random.randint(0, 79)]
        q = random.randint(1, 5)
        lines.append([line_id, oid, int(p.product_id), q, float(p.unit_price)]); line_id += 1
        total += q * float(p.unit_price)
    total = round(total, 2)
    if random.random() < 0.01:  # a few deliberate data issues for validation checks
        total = round(total * 1.05, 2)
    orders.append([oid, random.randint(1, 500), random.randint(1, 30), od, total])
    pays.append([oid, oid, od + dt.timedelta(days=random.randint(0, 45)), total, random.choice(["UPI", "Card", "NEFT", "Cash"])])
    sd = od + dt.timedelta(days=random.randint(0, 3))
    status = random.choices(["Delivered", "In Transit", "Returned"], [0.9, 0.07, 0.03])[0]
    ships.append([oid, oid, sd, sd + dt.timedelta(days=random.choices(range(1, 11), [10,20,20,15,12,10,6,3,2,2])[0]) if status != "In Transit" else None, status])

tables = {
    "departments": departments, "employees": employees, "categories": categories, "suppliers": suppliers,
    "products": products, "customers": customers,
    "orders": pd.DataFrame(orders, columns=["order_id", "customer_id", "employee_id", "order_date", "order_total"]),
    "order_details": pd.DataFrame(lines, columns=["order_detail_id", "order_id", "product_id", "quantity", "unit_price"]),
    "payments": pd.DataFrame(pays, columns=["payment_id", "order_id", "payment_date", "amount", "payment_mode"]),
    "shipments": pd.DataFrame(ships, columns=["shipment_id", "order_id", "ship_date", "delivery_date", "status"]),
}
for name, df in tables.items():
    df.to_csv(OUT / f"{name}.csv", index=False)
print({k: len(v) for k, v in tables.items()})
