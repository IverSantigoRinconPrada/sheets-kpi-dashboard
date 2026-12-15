"""Excel dashboard workbook builder and Google Sheets CSV exporter."""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from sheets_kpi.kpi import clean_sales_data, compute_kpis

NAVY = "1F3864"
ACCENT = "2E75B6"
LIGHT = "D9E2F3"
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
SUBTITLE_FONT = Font(name="Calibri", color="595959", size=10)
CARD_LABEL_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
CARD_VALUE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=14)
MONEY_FMT = '"$"#,##0.00'
PCT_FMT = '0.0"%"'
INT_FMT = '#,##0'

DATA_COLUMNS = [
    "date", "month", "product", "category", "region",
    "units", "unit_price", "unit_cost", "revenue", "cost",
]
# Column letters in the Data sheet (A..J in DATA_COLUMNS order).
COL = {name: get_column_letter(i + 1) for i, name in enumerate(DATA_COLUMNS)}


def _style_header_row(ws, row: int, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _write_table(ws, headers: list[str], rows: list[list[Any]], start_row: int = 1) -> int:
    for j, header in enumerate(headers, start=1):
        ws.cell(row=start_row, column=j, value=header)
    _style_header_row(ws, start_row, len(headers))
    for i, row in enumerate(rows, start=start_row + 1):
        for j, value in enumerate(row, start=1):
            ws.cell(row=i, column=j, value=value)
    widths = [max(len(str(headers[j])) + 4, 14) for j in range(len(headers))]
    for j, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = width
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1).coordinate
    ws.auto_filter.ref = (
        f"A{start_row}:{get_column_letter(len(headers))}{start_row + len(rows)}"
    )
    return start_row + len(rows)


def _monthly_frame(cleaned: pd.DataFrame, kpis: dict[str, Any]) -> pd.DataFrame:
    rows = []
    for month, revenue in sorted(kpis.get("revenue_by_month", {}).items()):
        subset = cleaned[cleaned["month"] == month]
        mom = kpis.get("month_over_month_growth", {}).get(month)
        try:
            mom_value = float(mom) if mom is not None else 0.0
        except (TypeError, ValueError):
            mom_value = 0.0
        if not math.isfinite(mom_value):
            # First/undefined month (single-month data, zero prior month):
            # write finite 0.0 so Excel never shows #DIV/0! from this cell.
            mom_value = 0.0
        rows.append({
            "month": month,
            "revenue": revenue,
            "units": float(subset["units"].sum()),
            "orders": int(len(subset)),
            "mom_growth_pct": mom_value,
        })
    return pd.DataFrame(rows, columns=["month", "revenue", "units", "orders", "mom_growth_pct"])


def _category_frame(kpis: dict[str, Any]) -> pd.DataFrame:
    return pd.DataFrame(
        kpis.get("category_breakdown", []) if kpis else [],
        columns=["category", "revenue", "units", "orders"],
    )


def _top_frame(kpis: dict[str, Any]) -> pd.DataFrame:
    return pd.DataFrame(
        kpis.get("top_products", []) if kpis else [],
        columns=["product", "revenue", "units", "orders"],
    )


def build_dashboard(df: pd.DataFrame, output: str | Path) -> Path:
    """Build the formatted KPI workbook and write it to ``output``.

    Sheets: ``Dashboard`` (KPI cards with live SUM formulas referencing
    ``Data`` plus native charts), ``Data``, ``KPI_by_Month``,
    ``KPI_by_Category`` and ``Top_Products``. Returns the output path.

    Empty or all-invalid input still builds a workbook (header-only
    sheets, zero-valued KPI formulas guarded with ``IF(...=0,0,...)``).
    Missing required columns raise ``ValueError`` from cleaning.
    """
    cleaned, _dropped = clean_sales_data(df)
    kpis = compute_kpis(df)
    monthly = _monthly_frame(cleaned, kpis)
    by_category = _category_frame(kpis)
    top = _top_frame(kpis)

    wb = Workbook()

    # --- Data ---
    ws_data = wb.active
    ws_data.title = "Data"
    data_rows: list[list[Any]] = []
    for _, row in cleaned.iterrows():
        data_rows.append([
            row["date"].date() if hasattr(row["date"], "date") else row["date"],
            str(row["month"]),
            str(row["product"]),
            str(row["category"]),
            str(row["region"]),
            float(row["units"]),
            float(row["unit_price"]),
            float(row["unit_cost"]),
            float(row["revenue"]),
            float(row["cost"]),
        ])
    last = _write_table(ws_data, DATA_COLUMNS, data_rows)
    for r in range(2, last + 1):
        ws_data.cell(row=r, column=1).number_format = "YYYY-MM-DD"
        for c in (7, 8, 9, 10):
            ws_data.cell(row=r, column=c).number_format = MONEY_FMT
        ws_data.cell(row=r, column=6).number_format = INT_FMT
    ws_data.column_dimensions["A"].width = 14

    # --- KPI_by_Month ---
    ws_month = wb.create_sheet("KPI_by_Month")
    m_last = _write_table(
        ws_month,
        ["month", "revenue", "units", "orders", "mom_growth_pct"],
        monthly.values.tolist(),
    )
    for r in range(2, m_last + 1):
        ws_month.cell(row=r, column=2).number_format = MONEY_FMT
        ws_month.cell(row=r, column=5).number_format = PCT_FMT

    # --- KPI_by_Category ---
    ws_cat = wb.create_sheet("KPI_by_Category")
    c_last = _write_table(
        ws_cat,
        ["category", "revenue", "units", "orders"],
        by_category.values.tolist(),
    )
    for r in range(2, c_last + 1):
        ws_cat.cell(row=r, column=2).number_format = MONEY_FMT
    if c_last >= 2:  # empty frame -> c_last==1, B2:B1 is an invalid range
        ws_cat.conditional_formatting.add(
            f"B2:B{c_last}",
            ColorScaleRule(start_type="min", start_color="F2F2F2",
                           end_type="max", end_color="2E75B6"),
        )

    # --- Top_Products ---
    ws_top = wb.create_sheet("Top_Products")
    t_last = _write_table(
        ws_top,
        ["product", "revenue", "units", "orders"],
        top.values.tolist(),
    )
    for r in range(2, t_last + 1):
        ws_top.cell(row=r, column=2).number_format = MONEY_FMT
    if t_last >= 2:  # empty frame -> t_last==1, B2:B1 is an invalid range
        ws_top.conditional_formatting.add(
            f"B2:B{t_last}",
            ColorScaleRule(start_type="min", start_color="FFF2CC",
                           end_type="max", end_color="548235"),
        )

    # --- Dashboard ---
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_properties.tabColor = ACCENT
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 22
    ws.merge_cells("A1:D1")
    ws["A1"] = "Sales KPI Dashboard — 2026"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A2:D2")
    ws["A2"] = (
        f"Executive summary · {kpis['cleaned_rows']} orders · "
        f"{kpis['dropped_rows']} invalid rows dropped · source: Data sheet"
    )
    ws["A2"].font = SUBTITLE_FONT

    rev_col, units_col, cost_col = COL["revenue"], COL["units"], COL["cost"]
    cards = [
        ("Total Revenue", f"=SUM(Data!{rev_col}:{rev_col})", MONEY_FMT),
        ("Total Units Sold", f"=SUM(Data!{units_col}:{units_col})", INT_FMT),
        ("Total Cost", f"=SUM(Data!{cost_col}:{cost_col})", MONEY_FMT),
        ("Gross Margin", f"=B4-B6", MONEY_FMT),
        ("Gross Margin %", "=IF(B4=0,0,B7/B4*100)", PCT_FMT),
        ("Revenue per Unit", "=IF(B5=0,0,B4/B5)", MONEY_FMT),
        ("Average Order Value", f"=IF(COUNT(Data!{rev_col}:{rev_col})=0,0,B4/COUNT(Data!{rev_col}:{rev_col}))", MONEY_FMT),
        ("Orders (cleaned rows)", f"=COUNT(Data!{rev_col}:{rev_col})", INT_FMT),
    ]
    # Cards occupy rows 4..11 in column A (label) / B (value).
    for i, (label, formula, fmt) in enumerate(cards):
        r = 4 + i
        c_label = ws.cell(row=r, column=1, value=label)
        c_label.fill = PatternFill("solid", fgColor=ACCENT)
        c_label.font = CARD_LABEL_FONT
        c_value = ws.cell(row=r, column=2, value=formula)
        c_value.font = CARD_VALUE_FONT
        c_value.number_format = fmt
        c_value.fill = PatternFill("solid", fgColor=LIGHT)

    ws["A13"] = "How to read"
    ws["A13"].font = Font(name="Calibri", bold=True, color=NAVY, size=12)
    notes = [
        "KPI cards in B4:B11 are live Excel formulas over the Data sheet — edit Data and the dashboard recalculates.",
        "KPI_by_Month, KPI_by_Category and Top_Products hold the aggregated series behind the charts.",
        "Charts below are native Excel charts (BarChart: revenue by category; LineChart: monthly trend).",
    ]
    for i, note in enumerate(notes):
        ws.cell(row=14 + i, column=1, value=note).font = SUBTITLE_FONT
        ws.merge_cells(start_row=14 + i, start_column=1, end_row=14 + i, end_column=4)

    # Native BarChart: revenue by category (from KPI_by_Category).
    bar = BarChart()
    bar.type = "col"
    bar.style = 10
    bar.title = "Revenue by Category (2026)"
    bar.y_axis.title = "Revenue ($)"
    bar.x_axis.title = "Category"
    bar.height = 7.5
    bar.width = 14
    bar.legend = None
    if c_last >= 2:
        data = Reference(ws_cat, min_col=2, min_row=1, max_row=c_last)
        cats = Reference(ws_cat, min_col=1, min_row=2, max_row=c_last)
        bar.add_data(data, titles_from_data=True)
        bar.set_categories(cats)
        bar.y_axis.number_format = MONEY_FMT
    ws.add_chart(bar, "A18")

    # Native LineChart: monthly revenue trend (from KPI_by_Month).
    line = LineChart()
    line.style = 10
    line.title = "Monthly Revenue Trend (2026)"
    line.y_axis.title = "Revenue ($)"
    line.x_axis.title = "Month"
    line.height = 7.5
    line.width = 14
    line.legend = None
    if m_last >= 2:
        data = Reference(ws_month, min_col=2, min_row=1, max_row=m_last)
        cats = Reference(ws_month, min_col=1, min_row=2, max_row=m_last)
        line.add_data(data, titles_from_data=True)
        line.set_categories(cats)
        line.y_axis.number_format = MONEY_FMT
        series = line.series[0]
        series.marker.symbol = "circle"
        series.smooth = True
    ws.add_chart(line, "A34")

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:2"

    out_path = Path(output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def export_sheets_csv(
    df: pd.DataFrame, kpis: dict[str, Any] | None, directory: str | Path
) -> dict[str, Path]:
    """Write one CSV per dashboard sheet into ``directory`` for Google Sheets import.

    Files: ``data.csv``, ``kpi_by_month.csv``, ``kpi_by_category.csv``,
    ``kpi_by_region.csv`` and ``top_products.csv``. Returns a mapping of
    sheet name to written path.
    """
    cleaned, _dropped = clean_sales_data(df)
    if kpis is None:
        kpis = compute_kpis(df)

    out = Path(directory)
    out.mkdir(parents=True, exist_ok=True)
    paths: dict[str, Path] = {}

    data_path = out / "data.csv"
    cleaned_out = cleaned.copy()
    if not cleaned_out.empty:
        cleaned_out["date"] = pd.to_datetime(cleaned_out["date"]).dt.strftime("%Y-%m-%d")
    cleaned_out.to_csv(data_path, index=False, columns=DATA_COLUMNS)
    paths["Data"] = data_path

    monthly = _monthly_frame(cleaned, kpis)
    p = out / "kpi_by_month.csv"
    monthly.to_csv(p, index=False)
    paths["KPI_by_Month"] = p

    p = out / "kpi_by_category.csv"
    _category_frame(kpis).to_csv(p, index=False)
    paths["KPI_by_Category"] = p

    region = pd.DataFrame(
        kpis.get("region_breakdown", []), columns=["region", "revenue", "units", "orders"]
    )
    p = out / "kpi_by_region.csv"
    region.to_csv(p, index=False)
    paths["KPI_by_Region"] = p

    p = out / "top_products.csv"
    _top_frame(kpis).to_csv(p, index=False)
    paths["Top_Products"] = p

    return paths
