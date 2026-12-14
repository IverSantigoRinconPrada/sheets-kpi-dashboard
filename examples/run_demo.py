"""Offline demo: sample data -> Excel dashboard + Google Sheets CSV exports.

Run from the repository root (no network, no API keys):

    python examples/run_demo.py

Outputs:
    examples/demo_output/dashboard.xlsx
    examples/demo_output/exports/*.csv

Prints the headline KPI totals as JSON.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "examples"))

import pandas as pd  # noqa: E402

from generate_sample_data import write_sample_csv  # noqa: E402
from sheets_kpi.dashboard import build_dashboard, export_sheets_csv  # noqa: E402
from sheets_kpi.kpi import compute_kpis  # noqa: E402


def main() -> int:
    csv_path = write_sample_csv()
    df = pd.read_csv(csv_path)
    kpis = compute_kpis(df)

    out_dir = ROOT / "examples" / "demo_output"
    workbook = build_dashboard(df, out_dir / "dashboard.xlsx")
    exports = export_sheets_csv(df, kpis, out_dir / "exports")

    print(f"Sample data: {csv_path} ({len(df)} rows)")
    print(f"Dashboard:   {workbook}")
    for name, path in sorted(exports.items()):
        print(f"  Sheet CSV [{name}]: {path}")
    print("\nKPI summary (JSON):")
    print(json.dumps(kpis, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
