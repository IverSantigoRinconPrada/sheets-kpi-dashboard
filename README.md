# sheets-kpi-dashboard

![version](https://img.shields.io/badge/version-0.1.0-blue)
![license](https://img.shields.io/badge/license-MIT-green)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
[![CI](https://github.com/IverSantigoRinconPrada/sheets-kpi-dashboard/actions/workflows/ci.yml/badge.svg)](https://github.com/IverSantigoRinconPrada/sheets-kpi-dashboard/actions/workflows/ci.yml)
![tests](https://img.shields.io/badge/tests-38%20passed-brightgreen)
![offline](https://img.shields.io/badge/offline-yes-lightgrey)

Turn a raw 2026 sales dataset into a formatted **Excel KPI dashboard workbook**
(native openpyxl charts + live formulas) plus **Google Sheets-ready CSV exports**
and a documented **Apps Script** template — in one command, fully offline.

Built for client-facing executive reporting: hand a stakeholder a workbook whose
KPI cards recalculate when the data changes, and import the same numbers into
Google Sheets without rework.

## Before / After

**Before** — a raw sales export (`examples/sales_2026.csv`, 200 rows): dates,
products, categories, regions, units and prices, with no totals, no trends and
no formatting. Somebody has to pivot it by hand every month.

**After** — `sheets-kpi dashboard examples/sales_2026.csv -o dashboard.xlsx --sheets-dir exports/`
produces a workbook with a `Dashboard` sheet of KPI cards backed by live Excel
formulas (e.g. `=SUM(Data!I:I)`), a cleaned `Data` sheet, `KPI_by_Month`,
`KPI_by_Category` and `Top_Products` tables with conditional-formatting color
scales, plus a native **BarChart** (revenue by category) and **LineChart**
(monthly trend). The same run writes one CSV per sheet for Google Sheets.

### KPI example (from the offline demo, deterministic seed 42)

| KPI | Value |
| --- | --- |
| Total revenue (Jan–Jun 2026, 200 orders) | **$1,302,993.00** |
| Total units sold | **3,972** |
| Gross margin | **$482,767.00 (37.05%)** |
| Revenue per unit | **$328.04** |
| Average order value | **$6,514.97** |
| Top product | **Laptop Pro 14 — $697,563.00** |
| Top category | **Electronics — $769,828.00** |
| Best month | **2026-02 — $337,226.00** |

Monthly revenue: Jan $189,855 · Feb $337,226 · Mar $105,980 · Apr $150,759 ·
May $302,365 · Jun $216,808.

## Workbook layout

| Sheet | Contents |
| --- | --- |
| `Dashboard` | KPI cards (values + live SUM/COUNT formulas over `Data`), native BarChart (revenue by category) and LineChart (monthly trend) |
| `Data` | Cleaned sales rows with derived `revenue` and `cost` columns |
| `KPI_by_Month` | Revenue, units, orders and month-over-month growth per month |
| `KPI_by_Category` | Revenue, units, orders per category (color scale on revenue) |
| `Top_Products` | Top products by revenue (color scale on revenue) |

Invalid rows (bad dates, non-numeric or non-positive units/prices, negative
`unit_cost`, non-finite amounts, missing product/category/region) are dropped
during cleaning and counted in the KPI JSON output (`dropped_rows`) — negative
or zero sales rows are excluded, never netted into totals. Duplicate rows are
kept and counted individually. Empty or all-invalid input still produces zero
KPIs and a header-only workbook. If required columns are missing (after
alias normalisation), cleaning raises a `ValueError` listing the expected
columns vs the columns found; the CLI prints that error and exits with code 2.
The first month's month-over-month growth is `None` in the KPI dict and `0.0`
in the `KPI_by_Month` sheet, so Excel never shows `#DIV/0!`.

## Quick start

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows; on macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
pip install -e .
pytest                        # 38 tests, fully offline
```

### Offline demo

```bash
sheets-kpi demo
# or, without installing the entry point:
python examples/run_demo.py
```

Writes `demo_output/dashboard.xlsx` and `demo_output/exports/*.csv`, then prints
the KPI summary as JSON. Regenerate the sample data any time with
`python examples/generate_sample_data.py` (200 deterministic rows, Jan–Jun 2026,
seed 42, across Electronics/Furniture/Grocery/Sports and five regions).

### Build a dashboard from your own CSV

```bash
sheets-kpi dashboard sales.csv -o dashboard.xlsx --sheets-dir exports/
```

Expected input columns: `date, product, category, region, units, unit_price,
unit_cost` (`unit_cost` is optional; without it gross margin reports 0 cost).
The command prints the full KPI dictionary as JSON (`total_revenue`,
`total_units`, `avg_order`, `revenue_per_unit`, `gross_margin_pct`,
`revenue_by_month`, `by_category`, `by_region`, `top_products`,
`month_over_month_growth`, plus row-count diagnostics).

## Google Sheets / Apps Script setup

1. Export the Sheets CSVs:
   `sheets-kpi dashboard sales.csv -o dashboard.xlsx --sheets-dir exports/`
   (one CSV per sheet: `data.csv`, `kpi_by_month.csv`, `kpi_by_category.csv`,
   `kpi_by_region.csv`, `top_products.csv`).
2. Create a Drive folder (e.g. **Sheets KPI Exports**) and upload/sync the CSVs
   into it. Alternatively import each CSV directly via *File > Import* in Google
   Sheets.
3. Optional but recommended: use the template in
   [`examples/apps_script/Code.gs`](examples/apps_script/Code.gs). In Google
   Sheets choose *Extensions > Apps Script*, paste the file, and set
   `CONFIG.EXPORTS_FOLDER_ID` (or `EXPORTS_FOLDER_NAME`) and optionally
   `TEMPLATE_SPREADSHEET_ID`.
4. Reload the spreadsheet: the `onOpen()` handler adds a **KPI Dashboard** menu.
   Run **Import KPI Sheets** (`importKpiSheets()`) after every refresh of the
   CSV exports — it reads files with `DriveApp`, parses them with
   `Utilities.parseCsv`, and writes one formatted sheet per CSV with
   `SpreadsheetApp`. **Create Dashboard from Template** clones a template
   workbook via `DriveApp.makeCopy()` and imports into the copy.

No external APIs or network calls are required on either side.

## Library usage

```python
import pandas as pd
from sheets_kpi import build_dashboard, compute_kpis, export_sheets_csv

df = pd.read_csv("sales.csv")
kpis = compute_kpis(df)                      # KPI dictionary (see above)
build_dashboard(df, "dashboard.xlsx")        # formatted workbook
export_sheets_csv(df, kpis, "exports/")      # one CSV per sheet
```

## Project layout

```
src/sheets_kpi/     kpi.py (cleaning + compute_kpis), dashboard.py (workbook + CSV), cli.py
tests/              pytest suite (exact-value KPI assertions on a known fixture)
examples/           generate_sample_data.py, sales_2026.csv, run_demo.py, apps_script/Code.gs
```

## License

MIT © 2026 Iver Santiago Rincon Prada. See [LICENSE](LICENSE).
