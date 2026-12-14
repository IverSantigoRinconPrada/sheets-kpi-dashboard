import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "examples"))

from generate_sample_data import generate_dataframe  # noqa: E402


def test_sample_data_deterministic_200_rows():
    a = generate_dataframe()
    b = generate_dataframe()
    pd.testing.assert_frame_equal(a, b)
    assert len(a) == 200
    months = sorted(a["date"].str[:7].unique())
    assert months == ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]
    assert set(a["category"]) >= {"Electronics", "Furniture", "Grocery", "Sports"}
    assert set(a["region"]) >= {"North", "South", "East", "West", "Central"}
    assert list(a.columns) == [
        "date", "product", "category", "region", "units", "unit_price", "unit_cost",
    ]


def test_apps_script_template_contents():
    code = (ROOT / "examples" / "apps_script" / "Code.gs").read_text(encoding="utf-8")
    assert "function onOpen()" in code
    assert "function importKpiSheets()" in code
    assert "DriveApp" in code
    assert "SpreadsheetApp" in code
    assert "createMenu" in code
