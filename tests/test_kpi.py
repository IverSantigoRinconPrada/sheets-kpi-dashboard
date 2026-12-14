import pandas as pd

from sheets_kpi.kpi import clean_sales_data, compute_kpis, top_products


def test_total_revenue_exact(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["total_revenue"] == 4000.0
    assert kpis["total_units"] == 27.0
    assert kpis["orders"] == 4


def test_avg_order_and_revenue_per_unit(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["avg_order"] == 1000.0
    assert kpis["revenue_per_unit"] == round(4000 / 27, 2)


def test_gross_margin_exact(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["total_cost"] == 2400.0
    assert kpis["gross_margin"] == 1600.0
    assert kpis["gross_margin_pct"] == 40.0


def test_revenue_by_month_and_mom(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["revenue_by_month"] == {"2026-01": 2000.0, "2026-02": 2000.0}
    assert kpis["month_over_month_growth"] == {"2026-01": None, "2026-02": 0.0}


def test_by_category_and_region(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["by_category"] == {"Electronics": 3000.0, "Furniture": 1000.0}
    assert kpis["by_region"] == {"North": 2000.0, "South": 2000.0}
    assert kpis["category_breakdown"][0]["category"] == "Electronics"
    assert kpis["region_breakdown"][0]["revenue"] == 2000.0


def test_top_products(tiny_sales):
    kpis = compute_kpis(tiny_sales)
    assert kpis["top_products"][0] == {
        "product": "Alpha", "revenue": 2000.0, "units": 20.0, "orders": 2,
    }
    top2 = top_products(tiny_sales, n=2)
    assert [p["product"] for p in top2] == ["Alpha", "Beta"] or \
           [p["product"] for p in top2][0] == "Alpha"
    assert len(top2) == 2
    assert top_products(tiny_sales, n=1)[0]["revenue"] == 2000.0


def test_clean_drops_invalid_rows_counted(tiny_sales):
    dirty = pd.concat([tiny_sales, pd.DataFrame([
        {"date": "not-a-date", "product": "X", "category": "Electronics",
         "region": "North", "units": 1, "unit_price": 10.0, "unit_cost": 5.0},
        {"date": "2026-01-01", "product": "X", "category": "Electronics",
         "region": "North", "units": "bad", "unit_price": 10.0, "unit_cost": 5.0},
        {"date": "2026-01-01", "product": "X", "category": "Electronics",
         "region": "North", "units": -3, "unit_price": 10.0, "unit_cost": 5.0},
        {"date": "2026-01-01", "product": None, "category": "Electronics",
         "region": "North", "units": 1, "unit_price": 10.0, "unit_cost": 5.0},
    ])], ignore_index=True)
    cleaned, dropped = clean_sales_data(dirty)
    assert dropped == 4
    assert len(cleaned) == 4
    kpis = compute_kpis(dirty)
    assert kpis["dropped_rows"] == 4
    assert kpis["input_rows"] == 8
    assert kpis["cleaned_rows"] == 4
    assert kpis["total_revenue"] == 4000.0


def test_clean_numeric_coercion_and_missing_cost():
    df = pd.DataFrame([
        {"date": "2026-01-05", "product": "Alpha", "category": "Electronics",
         "region": "North", "units": "10", "unit_price": "100"},
    ])
    cleaned, dropped = clean_sales_data(df)
    assert dropped == 0
    assert cleaned.iloc[0]["revenue"] == 1000.0
    kpis = compute_kpis(df)
    assert kpis["total_revenue"] == 1000.0
    assert kpis["total_cost"] == 0.0
    assert kpis["gross_margin_pct"] == 100.0
    assert compute_kpis(pd.DataFrame(
        columns=["date", "product", "category", "region", "units", "unit_price"]
    ))["total_revenue"] == 0.0
