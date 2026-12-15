"""Audit edge cases: empty/all-invalid input, missing columns, negatives,
duplicates, single-month MoM, and non-finite amounts.

Intended behaviour pinned here (see kpi.py module docstring):
- None / column-less empty frame and 0-row frame -> zero KPIs, empty frames.
- All-invalid rows are dropped and counted; workbook still builds.
- Missing required columns (after aliases) -> ValueError expected vs found.
- Negative/zero units or price, negative cost: dropped+counted, never netted.
- Duplicate rows are kept and counted individually.
- Single-month MoM is None in the KPI dict and finite 0.0 in Excel.
"""

import json
import math
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from sheets_kpi.cli import main
from sheets_kpi.dashboard import build_dashboard, export_sheets_csv
from sheets_kpi.kpi import (
    clean_sales_data,
    compute_kpis,
    month_over_month_growth,
    top_products,
)

COLUMNS = ["date", "product", "category", "region", "units", "unit_price", "unit_cost"]
ROOT = Path(__file__).resolve().parents[1]


def _row(**kw):
    base = {
        "date": "2026-01-05", "product": "Alpha", "category": "Electronics",
        "region": "North", "units": 2, "unit_price": 100.0, "unit_cost": 50.0,
    }
    base.update(kw)
    return base


def _assert_zero_kpis(kpis):
    assert kpis["total_revenue"] == 0.0
    assert kpis["total_units"] == 0.0
    assert kpis["total_cost"] == 0.0
    assert kpis["orders"] == 0
    assert kpis["avg_order"] == 0.0
    assert kpis["revenue_per_unit"] == 0.0
    assert kpis["gross_margin"] == 0.0
    assert kpis["gross_margin_pct"] == 0.0
    assert kpis["revenue_by_month"] == {}
    assert kpis["by_category"] == {} and kpis["by_region"] == {}
    assert kpis["category_breakdown"] == [] and kpis["region_breakdown"] == []
    assert kpis["top_products"] == []
    assert kpis["month_over_month_growth"] == {}
    json.dumps(kpis, allow_nan=False)  # must be strict-JSON finite


# --- empty / all-invalid -------------------------------------------------

@pytest.mark.parametrize("df", [
    pd.DataFrame(columns=COLUMNS),
    pd.DataFrame(),
    None,
])
def test_empty_input_zero_kpis_no_crash(df):
    _assert_zero_kpis(compute_kpis(df))
    cleaned, dropped = clean_sales_data(df)
    assert len(cleaned) == 0 and dropped == 0
    assert list(cleaned.columns)[: len(COLUMNS)]  # has expected derived cols
    assert top_products(df) == []


@pytest.mark.parametrize("df", [
    pd.DataFrame(columns=COLUMNS),
    pd.DataFrame([_row(date="not-a-date"), _row(date="2026-13-40")]),
    pd.DataFrame([_row(units="bad", unit_price="bad", unit_cost="bad")]),
    None,
])
def test_empty_or_all_invalid_dashboard_builds(df, tmp_path):
    out = build_dashboard(df, tmp_path / "dash.xlsx")
    wb = load_workbook(out)
    assert wb.sheetnames == [
        "Dashboard", "Data", "KPI_by_Month", "KPI_by_Category", "Top_Products",
    ]
    assert wb["Data"].max_row == 1  # header only
    assert wb["KPI_by_Month"].max_row == 1
    # KPI card formulas are zero-guarded (no raw division by zero revenue).
    assert wb["Dashboard"]["B8"].value.startswith("=IF(")
    paths = export_sheets_csv(df, None, tmp_path / "exports")
    assert set(paths) == {
        "Data", "KPI_by_Month", "KPI_by_Category", "KPI_by_Region", "Top_Products",
    }
    for path in paths.values():
        assert path.exists()
    assert len(pd.read_csv(paths["Data"])) == 0


def test_all_invalid_dropped_counted():
    df = pd.DataFrame([
        _row(date="bad"), _row(units="bad"), _row(product=None),
        _row(units=float("inf")), _row(unit_price=float("nan")),
    ])
    kpis = compute_kpis(df)
    _assert_zero_kpis(kpis)
    assert (kpis["input_rows"], kpis["cleaned_rows"], kpis["dropped_rows"]) == (5, 0, 5)


# --- missing required columns --------------------------------------------

@pytest.mark.parametrize("cols", [
    ["date", "product"],
    ["date", "product", "category", "region", "units"],  # no unit_price
    ["product", "category", "region", "units", "unit_price"],  # no date
])
def test_missing_required_columns_valueerror_expected_vs_found(cols):
    df = pd.DataFrame([{c: "x" for c in cols}])
    with pytest.raises(ValueError) as exc:
        compute_kpis(df)
    msg = str(exc.value)
    assert "Expected required columns" in msg
    assert "unit_price" in msg and "found columns" in msg
    with pytest.raises(ValueError):
        clean_sales_data(df)
    with pytest.raises(ValueError):
        build_dashboard(df, "unused.xlsx")


def test_missing_columns_cli_exit2(tmp_path):
    bad = tmp_path / "bad.csv"
    bad.write_text("date,product\n2026-01-01,Alpha\n", encoding="utf-8")
    assert main(["dashboard", str(bad), "-o", str(tmp_path / "o.xlsx")]) == 2


def test_alias_columns_satisfy_required():
    df = pd.DataFrame([{
        "sale_date": "2026-01-05", "item": "Alpha", "category": "Electronics",
        "region": "North", "qty": 3, "price": 10.0, "cost": 4.0,
    }])
    assert compute_kpis(df)["total_revenue"] == 30.0


def test_cli_header_only_csv_builds(tmp_path):
    csv_path = tmp_path / "empty.csv"
    csv_path.write_text(",".join(COLUMNS) + "\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    assert main(["dashboard", str(csv_path), "-o", str(out)]) == 0
    assert out.exists()


# --- negatives / duplicates ------------------------------------------------

def test_negative_and_zero_rows_excluded_and_counted():
    df = pd.DataFrame([
        _row(),                                            # kept: 200
        _row(product="Return", units=-1),                  # dropped
        _row(product="NegPrice", unit_price=-100.0),       # dropped
        _row(product="ZeroUnits", units=0),                # dropped
        _row(product="ZeroPrice", unit_price=0.0),         # dropped
        _row(product="NegCost", unit_cost=-1.0),           # dropped
    ])
    kpis = compute_kpis(df)
    assert kpis["total_revenue"] == 200.0
    assert kpis["cleaned_rows"] == 1 and kpis["dropped_rows"] == 5
    assert [p["product"] for p in kpis["top_products"]] == ["Alpha"]


def test_duplicate_rows_kept_and_counted():
    df = pd.DataFrame([_row()] * 3)
    kpis = compute_kpis(df)
    assert (kpis["cleaned_rows"], kpis["dropped_rows"]) == (3, 0)
    assert kpis["total_revenue"] == 600.0 and kpis["orders"] == 3
    assert kpis["top_products"][0]["orders"] == 3


# --- single month / MoM ------------------------------------------------------

def test_single_month_mom_none_in_dict_finite_zero_in_excel(tmp_path):
    df = pd.DataFrame([_row(date="2026-03-05"), _row(date="2026-03-20", product="Beta")])
    kpis = compute_kpis(df)
    assert kpis["month_over_month_growth"] == {"2026-03": None}
    out = build_dashboard(df, tmp_path / "dash.xlsx")
    wb = load_workbook(out)
    mom_cell = wb["KPI_by_Month"]["E2"].value
    assert mom_cell == 0 and math.isfinite(float(mom_cell))
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert cell.value != "#DIV/0!"


def test_mom_nonfinite_inputs_yield_none():
    mom = month_over_month_growth(
        {"2026-01": float("nan"), "2026-02": 100.0, "2026-03": float("inf"), "2026-04": 50.0}
    )
    assert mom == {"2026-01": None, "2026-02": None, "2026-03": None, "2026-04": None}
    assert month_over_month_growth({}) == {}
    assert month_over_month_growth(None) == {}


def test_nonfinite_amounts_never_reach_kpis():
    df = pd.DataFrame([_row(units=float("inf")), _row(), _row(unit_price=float("nan"))])
    kpis = compute_kpis(df)
    assert kpis["total_revenue"] == 200.0 and kpis["dropped_rows"] == 2
    json.dumps(kpis, allow_nan=False)


# --- regression: sample totals unchanged -------------------------------------

def test_sample_csv_exact_total_regression():
    df = pd.read_csv(ROOT / "examples" / "sales_2026.csv")
    kpis = compute_kpis(df)
    assert kpis["total_revenue"] == 1302993.00
    assert kpis["cleaned_rows"] == 200 and kpis["dropped_rows"] == 0
