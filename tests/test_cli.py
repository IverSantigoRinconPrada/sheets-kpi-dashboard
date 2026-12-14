import json

from openpyxl import load_workbook

from sheets_kpi.cli import main


def test_cli_dashboard_prints_kpi_json(tiny_csv, tmp_path, capsys):
    out = tmp_path / "dash.xlsx"
    exports = tmp_path / "exports"
    code = main([
        "dashboard", str(tiny_csv), "-o", str(out),
        "--sheets-dir", str(exports),
    ])
    assert code == 0
    assert out.exists()
    assert (exports / "kpi_by_month.csv").exists()
    text = capsys.readouterr().out
    payload = json.loads(text[text.index("{"):])
    assert payload["total_revenue"] == 4000.0
    assert payload["gross_margin_pct"] == 40.0
    wb = load_workbook(out)
    assert "Dashboard" in wb.sheetnames


def test_cli_dashboard_missing_file(tmp_path, capsys):
    code = main(["dashboard", str(tmp_path / "nope.csv")])
    assert code == 2
    assert "not found" in capsys.readouterr().err


def test_cli_demo_offline(tmp_path, capsys):
    code = main(["demo", "--output-dir", str(tmp_path / "demo")])
    assert code == 0
    workbook = tmp_path / "demo" / "dashboard.xlsx"
    assert workbook.exists()
    assert (tmp_path / "demo" / "exports" / "data.csv").exists()
    text = capsys.readouterr().out
    payload = json.loads(text[text.index("{"):])
    assert payload["cleaned_rows"] == 200
    assert payload["total_revenue"] > 0
    assert set(payload["revenue_by_month"]) == {
        "2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06",
    }
