# Automated MIS & KPI Reporting System

One-click Python tool that turns raw sales data into a formatted **daily / weekly / monthly MIS workbook** in Excel, the kind of report management reviews every morning.

**Tools:** Python (Pandas, openpyxl), MySQL, Excel

## What it does
1. **Extract** data from the 10-table `sales_tracking` MySQL database (or the CSVs in `/data`)
2. **Clean & validate:** removes duplicates, fixes date types, and flags issues on an **Exceptions** sheet:
   - order header total ≠ sum of order lines
   - payment amount ≠ order total
   - missing customer / employee / date / amount
   - deliveries taking more than 7 days
3. **Calculate KPIs:** revenue, orders, average order value and customers for the day, the last 7 days, month to date and the same month last year
4. **Write a formatted Excel report**

| Sheet | Contents |
|---|---|
| Summary | Day / week / MTD / last-year KPI table |
| Monthly Trend | Revenue and orders by month, MoM %, line chart |
| Target vs Actual | Employee achievement % with conditional formatting (red < 80%, green ≥ 100%) |
| Category | Year-to-date revenue, units and share by category, bar chart |
| Top Products | Top 10 products this month |
| Exceptions | Every failed data-quality check |

## Run it
```bash
pip install -r requirements.txt
python src/generate_data.py      # optional: regenerate sample data (5,000 orders, ~10,000 order lines)
python src/mis_report.py         # latest date in the data
python src/mis_report.py --date 2026-11-15
```
On Windows, double-click `run_report.bat`. It can also be scheduled daily in Task Scheduler.

**Using MySQL instead of CSV:** create the tables with `sql/schema.sql`, load the CSVs, then set
`MIS_DB_URL=mysql+pymysql://user:password@localhost/sales_tracking`.

## Project structure
```
sql/schema.sql            10-table relational schema (PK/FK)
src/generate_data.py      synthetic data generator
src/mis_report.py         extract → validate → KPIs → formatted Excel
data/*.csv                sample data
output/sample_MIS_Report.xlsx
run_report.bat
```

## Sample output
See `output/sample_MIS_Report.xlsx`.

---
Author: **Jeevithan T** · [LinkedIn](https://www.linkedin.com/in/jeevithan-t-5638a5266/)
