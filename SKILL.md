---
name: sheets-kpi-dashboard
description: Turn raw sales CSV/XLSX data into a formatted Excel KPI dashboard with native charts and live formulas, plus Google Sheets-ready CSV exports and an Apps Script template. Use for executive sales reporting and monthly KPI workbooks.
---

# sheets-kpi-dashboard — skill brief

**What:** Turn a raw 2026 sales CSV into a formatted Excel KPI dashboard
(native openpyxl BarChart + LineChart, live SUM formulas over the Data sheet)
plus one-CSV-per-sheet exports ready to import into Google Sheets, and an
Apps Script template (`examples/apps_script/Code.gs`) that imports those CSVs
from Drive with a custom menu.

**Use when:** a client needs an executive KPI workbook/report from sales data,
or the same KPIs in both Excel and Google Sheets.

**Commands:**
- `sheets-kpi dashboard sales.csv -o dashboard.xlsx --sheets-dir exports/` — build workbook + CSVs, prints KPI JSON.
- `sheets-kpi demo` — offline demo on deterministic sample data (seed 42, 200 rows, Jan–Jun 2026).

**Input columns:** `date, product, category, region, units, unit_price` and
optional `unit_cost`. Invalid rows are dropped and counted (`dropped_rows`).

**Key API:** `sheets_kpi.compute_kpis(df)`, `clean_sales_data(df)`,
`top_products(df, n)`, `build_dashboard(df, path)`, `export_sheets_csv(df, kpis, dir)`.

**Sheets:** Dashboard (formula KPI cards + charts), Data, KPI_by_Month,
KPI_by_Category, Top_Products (color scales). Fully offline; no API keys.
