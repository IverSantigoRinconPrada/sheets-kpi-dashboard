import pandas as pd
from openpyxl import load_workbook

from sheets_kpi.dashboard import build_dashboard, export_sheets_csv
from sheets_kpi.kpi import compute_kpis


def test_workbook_sheets_and_charts(tiny_sales, tmp_path):
    out = build_dashboard(tiny_sales, tmp_path / "dashboard.xlsx")
    wb = load_workbook(out)
    assert wb.sheetnames == [
        "Dashboard", "Data", "KPI_by_Month", "KPI_by_Category", "Top_Products",
    ]
    charts = wb["Dashboard"]._charts
    assert len(charts) >= 2
    chart_types = {type(c).__name__ for c in charts}
    assert "BarChart" in chart_types
    assert "LineChart" in chart_types


def test_dashboard_formula_cells_present(tiny_sales, tmp_path):
    out = build_dashboard(tiny_sales, tmp_path / "dashboard.xlsx")
    wb = load_workbook(out)
    ws = wb["Dashboard"]
    formulas = [
        ws.cell(row=r, column=2).value
        for r in range(4, 12)
    ]
    assert all(isinstance(v, str) and v.startswith("=") for v in formulas)
    assert any("SUM(Data!" in v for v in formulas)
    assert ws["A4"].value == "Total Revenue"
    assert ws["B4"].value == "=SUM(Data!I:I)"


def test_data_and_month_sheets_values(tiny_sales, tmp_path):
    out = build_dashboard(tiny_sales, tmp_path / "dashboard.xlsx")
    wb = load_workbook(out, data_only=False)
    data = wb["Data"]
    assert data.max_row == 5  # header + 4 rows
    assert data["I2"].value == 1000.0  # revenue of first row
    month = wb["KPI_by_Month"]
    assert month["A2"].value == "2026-01"
    assert month["B2"].value == 2000.0
    assert month["B3"].value == 2000.0
    cat = wb["KPI_by_Category"]
    assert cat["A2"].value == "Electronics"
    assert cat["B2"].value == 3000.0
    top = wb["Top_Products"]
    assert top["A2"].value == "Alpha"
    assert top["B2"].value == 2000.0


def test_conditional_formatting_on_top_products(tiny_sales, tmp_path):
    out = build_dashboard(tiny_sales, tmp_path / "dashboard.xlsx")
    wb = load_workbook(out)
    assert len(wb["Top_Products"].conditional_formatting._cf_rules) >= 1
    assert len(wb["KPI_by_Category"].conditional_formatting._cf_rules) >= 1


def test_export_sheets_csv(tiny_sales, tmp_path):
    kpis = compute_kpis(tiny_sales)
    paths = export_sheets_csv(tiny_sales, kpis, tmp_path / "exports")
    assert set(paths) == {
        "Data", "KPI_by_Month", "KPI_by_Category", "KPI_by_Region", "Top_Products",
    }
    for path in paths.values():
        assert path.exists()
    monthly = pd.read_csv(paths["KPI_by_Month"])
    assert monthly["revenue"].sum() == 4000.0
    assert list(monthly["month"]) == ["2026-01", "2026-02"]
    top = pd.read_csv(paths["Top_Products"])
    assert top.iloc[0]["product"] == "Alpha"
    region = pd.read_csv(paths["KPI_by_Region"])
    assert region["revenue"].sum() == 4000.0
    data = pd.read_csv(paths["Data"])
    assert len(data) == 4
    assert data["revenue"].sum() == 4000.0
