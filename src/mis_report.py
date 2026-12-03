"""
Automated MIS & KPI Reporting System
------------------------------------
One click -> a formatted Excel MIS workbook with Daily / Weekly / Monthly KPIs,
employee target-vs-actual, category performance and a data-validation Exceptions sheet.

Data source:
  * MySQL (set env var MIS_DB_URL, e.g. mysql+pymysql://user:pass@localhost/sales_tracking), or
  * the CSV files in /data (default, so the project runs anywhere).

Usage:  python src/mis_report.py [--date YYYY-MM-DD]
"""
import argparse, os, datetime as dt
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
TABLES = ["departments", "employees", "categories", "products", "customers", "orders", "order_details", "payments", "shipments"]


# ---------------------------------------------------------------- 1. Extract
def load_tables():
    url = os.getenv("MIS_DB_URL")
    if url:
        from sqlalchemy import create_engine
        eng = create_engine(url)
        return {t: pd.read_sql(f"SELECT * FROM {t}", eng) for t in TABLES}
    return {t: pd.read_csv(ROOT / "data" / f"{t}.csv") for t in TABLES}


# ---------------------------------------------------------------- 2. Clean & validate
def clean(t):
    for name, cols in {"orders": ["order_date"], "payments": ["payment_date"],
                       "shipments": ["ship_date", "delivery_date"]}.items():
        for c in cols:
            t[name][c] = pd.to_datetime(t[name][c], errors="coerce")
    for name, df in t.items():
        t[name] = df.drop_duplicates()
    return t


def validate(t):
    issues = []
    o, d, p = t["orders"], t["order_details"], t["payments"]
    line_tot = (d.assign(v=d.quantity * d.unit_price).groupby("order_id").v.sum().round(2))
    m = o.set_index("order_id").join(line_tot.rename("line_total"))
    for oid, r in m[(m.order_total - m.line_total).abs() > 1].iterrows():
        issues.append(["Order total mismatch", oid, f"Header {r.order_total:,.2f} vs lines {r.line_total:,.2f}"])
    pm = o.merge(p, on="order_id", how="left")
    for _, r in pm[(pm.amount - pm.order_total).abs() > 1].iterrows():
        issues.append(["Payment mismatch", r.order_id, f"Paid {r.amount:,.2f} vs order {r.order_total:,.2f}"])
    for col in ["customer_id", "employee_id", "order_date", "order_total"]:
        for oid in o[o[col].isna()].order_id:
            issues.append(["Missing value", oid, f"{col} is blank"])
    late = t["shipments"].assign(days=(t["shipments"].delivery_date - t["shipments"].ship_date).dt.days)
    for _, r in late[late.days > 7].iterrows():
        issues.append(["Late delivery (>7 days)", r.order_id, f"{int(r.days)} days"])
    return pd.DataFrame(issues, columns=["Check", "Order ID", "Detail"])


# ---------------------------------------------------------------- 3. KPIs
def build(t, run_date):
    o = t["orders"].merge(t["employees"], on="employee_id").merge(t["departments"], on="department_id")
    d = t["order_details"].merge(t["products"], on="product_id", suffixes=("", "_p")).merge(t["categories"], on="category_id")
    d = d.merge(t["orders"][["order_id", "order_date"]], on="order_id")
    d["revenue"] = d.quantity * d.unit_price

    def kpis(frame, label):
        rev, n = frame.order_total.sum(), frame.order_id.nunique()
        return {"Period": label, "Revenue": rev, "Orders": n, "Avg Order Value": rev / n if n else 0,
                "Customers": frame.customer_id.nunique()}

    day = o[o.order_date.dt.date == run_date]
    wk = o[(o.order_date.dt.date > run_date - dt.timedelta(days=7)) & (o.order_date.dt.date <= run_date)]
    mon = o[(o.order_date.dt.year == run_date.year) & (o.order_date.dt.month == run_date.month)]
    py = run_date.replace(year=run_date.year - 1)
    mon_ly = o[(o.order_date.dt.year == py.year) & (o.order_date.dt.month == py.month)]
    summary = pd.DataFrame([kpis(day, f"Day ({run_date})"), kpis(wk, "Last 7 days"),
                            kpis(mon, run_date.strftime("Month to date (%b %Y)")),
                            kpis(mon_ly, py.strftime("Same month last year (%b %Y)"))])

    monthly = (o.assign(Month=o.order_date.dt.to_period("M").astype(str))
                 .groupby("Month").agg(Revenue=("order_total", "sum"), Orders=("order_id", "nunique")).reset_index())
    monthly["MoM %"] = monthly.Revenue.pct_change()

    emp = (mon.groupby(["employee_name", "department_name", "monthly_target"]).order_total.sum()
              .reset_index().rename(columns={"employee_name": "Employee", "department_name": "Department",
                                             "monthly_target": "Target", "order_total": "Actual"}))
    emp = (t["employees"].merge(t["departments"], on="department_id")
           .rename(columns={"employee_name": "Employee", "department_name": "Department", "monthly_target": "Target"})
           [["Employee", "Department", "Target"]].merge(emp, on=["Employee", "Department", "Target"], how="left").fillna({"Actual": 0}))
    emp["Achievement %"] = emp.Actual / emp.Target
    emp = emp.sort_values("Achievement %", ascending=False)

    cat = (d[d.order_date.dt.year == run_date.year].groupby("category_name")
             .agg(Revenue=("revenue", "sum"), Units=("quantity", "sum")).reset_index()
             .rename(columns={"category_name": "Category"}).sort_values("Revenue", ascending=False))
    cat["Share %"] = cat.Revenue / cat.Revenue.sum()

    top = (d[(d.order_date.dt.year == run_date.year) & (d.order_date.dt.month == run_date.month)]
             .groupby("product_name").revenue.sum().nlargest(10).reset_index()
             .rename(columns={"product_name": "Product", "revenue": "Revenue"}))
    return {"Summary": summary, "Monthly Trend": monthly, "Target vs Actual": emp, "Category": cat, "Top Products": top}


# ---------------------------------------------------------------- 4. Write formatted Excel
HDR = PatternFill("solid", fgColor="1F4E79")
THIN = Border(*(Side(style="thin", color="BFBFBF"),) * 4)


def style_sheet(ws, money=(), pct=(), ints=()):
    for c in ws[1]:
        c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), HDR, Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = THIN
            h = ws.cell(1, c.column).value
            if h in money: c.number_format = '₹#,##,##0'
            elif h in pct: c.number_format = '0.0%'
            elif h in ints: c.number_format = '#,##0'
    for i, col in enumerate(ws.columns, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 3))
    ws.freeze_panes = "A2"


def write(sheets, issues, run_date):
    out = ROOT / "output" / f"MIS_Report_{run_date}.xlsx"
    out.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
        issues.to_excel(xw, sheet_name="Exceptions", index=False)
    wb = load_workbook(out)
    money = ("Revenue", "Avg Order Value", "Target", "Actual")
    pct = ("MoM %", "Achievement %", "Share %")
    ints = ("Orders", "Customers", "Units")
    for ws in wb.worksheets:
        style_sheet(ws, money, pct, ints)

    ws = wb["Target vs Actual"]
    rng = f"E2:E{ws.max_row}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.8"], fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=["1"], fill=PatternFill("solid", fgColor="C6EFCE")))

    ws = wb["Monthly Trend"]
    ch = LineChart(); ch.title = "Monthly Revenue"; ch.height, ch.width = 8, 18
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)); ws.add_chart(ch, "F2")

    ws = wb["Category"]
    bc = BarChart(); bc.title = "Revenue by Category (YTD)"; bc.height, bc.width = 8, 16
    bc.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)); ws.add_chart(bc, "F2")

    ws = wb["Summary"]
    ws.insert_rows(1, 2)
    ws["A1"] = f"MIS Report — generated {dt.datetime.now():%d %b %Y %H:%M} for {run_date:%d %b %Y}"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E79")
    ws.freeze_panes = "A4"
    wb.active = 0
    wb.save(out)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", help="report date YYYY-MM-DD (default: latest order date)")
    a = ap.parse_args()
    t = clean(load_tables())
    run_date = dt.date.fromisoformat(a.date) if a.date else t["orders"].order_date.max().date()
    issues = validate(t)
    out = write(build(t, run_date), issues, run_date)
    print(f"Report saved: {out}\nExceptions flagged: {len(issues)}")


if __name__ == "__main__":
    main()
