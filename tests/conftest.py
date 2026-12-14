import pytest
import pandas as pd


@pytest.fixture
def tiny_sales() -> pd.DataFrame:
    """Known small fixture.

    Revenue: Alpha Jan 10x100=1000, Beta Jan 5x200=1000,
    Alpha Feb 10x100=1000, Gamma Feb 2x500=1000.
    Total revenue 4000, units 27, cost 2400, margin 40%.
    Jan 2000, Feb 2000 (MoM 0%). Electronics 3000, Furniture 1000.
    North 2000, South 2000. Alpha 2000, Beta 1000, Gamma 1000.
    """
    return pd.DataFrame([
        {"date": "2026-01-05", "product": "Alpha", "category": "Electronics",
         "region": "North", "units": 10, "unit_price": 100.0, "unit_cost": 60.0},
        {"date": "2026-01-20", "product": "Beta", "category": "Electronics",
         "region": "South", "units": 5, "unit_price": 200.0, "unit_cost": 120.0},
        {"date": "2026-02-03", "product": "Alpha", "category": "Electronics",
         "region": "South", "units": 10, "unit_price": 100.0, "unit_cost": 60.0},
        {"date": "2026-02-10", "product": "Gamma", "category": "Furniture",
         "region": "North", "units": 2, "unit_price": 500.0, "unit_cost": 300.0},
    ])


@pytest.fixture
def tiny_csv(tiny_sales, tmp_path):
    path = tmp_path / "sales_tiny.csv"
    tiny_sales.to_csv(path, index=False)
    return path
