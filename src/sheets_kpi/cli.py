"""Command-line interface: ``sheets-kpi dashboard`` and ``sheets-kpi demo``."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Sequence

import pandas as pd

from sheets_kpi.dashboard import build_dashboard, export_sheets_csv
from sheets_kpi.kpi import compute_kpis


def _print_kpis(kpis: dict) -> None:
    print(json.dumps(kpis, indent=2, sort_keys=True))


def _cmd_dashboard(args: argparse.Namespace) -> int:
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"error: input file not found: {input_path}", file=sys.stderr)
        return 2
    output = Path(args.output)
    try:
        df = pd.read_csv(input_path)
        kpis = compute_kpis(df)  # ValueError on missing required columns
        build_dashboard(df, output)
        if args.sheets_dir:
            export_sheets_csv(df, kpis, Path(args.sheets_dir))
    except (ValueError, OSError) as exc:
        # Covers missing-column ValueError, EmptyDataError/ParserError
        # (ValueError subclasses) and unreadable/unwritable paths.
        print(f"error: {exc}", file=sys.stderr)
        return 2
    print(f"Dashboard written to {output}")
    _print_kpis(kpis)
    return 0


def _sample_dataframe():
    """Deterministic offline sample (mirrors examples/generate_sample_data.py)."""
    sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "examples"))
    try:
        from generate_sample_data import generate_dataframe

        return generate_dataframe()
    except (ImportError, OSError) as exc:
        # Installed-layout fallback (examples/ not shipped): surface the
        # reason instead of silently swallowing the import failure.
        print(
            f"warning: could not import examples/generate_sample_data.py "
            f"({exc!r}); using built-in sample generator",
            file=sys.stderr,
        )
        import random
        from datetime import date, timedelta

        rng = random.Random(42)
        catalog = [
            ("Laptop Pro 14", "Electronics", 1299.0, 899.0),
            ("Wireless Headphones", "Electronics", 149.0, 79.0),
            ("Ergonomic Chair", "Furniture", 329.0, 189.0),
            ("Standing Desk", "Furniture", 549.0, 319.0),
            ("Coffee Beans 1kg", "Grocery", 24.0, 11.0),
            ("Organic Olive Oil", "Grocery", 19.0, 9.0),
            ("Yoga Mat Premium", "Sports", 59.0, 27.0),
            ("Dumbbell Set 20kg", "Sports", 129.0, 69.0),
        ]
        regions = ["North", "South", "East", "West", "Central"]
        rows = []
        for _ in range(200):
            month = rng.randint(1, 6)
            day = rng.randint(1, 28)
            product, category, price, cost = catalog[rng.randrange(len(catalog))]
            rows.append({
                "date": date(2026, month, day).isoformat(),
                "product": product,
                "category": category,
                "region": rng.choice(regions),
                "units": rng.randint(1, 40),
                "unit_price": price,
                "unit_cost": cost,
            })
        rows.sort(key=lambda r: (r["date"], r["product"]))
        return pd.DataFrame(rows)


def _cmd_demo(args: argparse.Namespace) -> int:
    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    df = _sample_dataframe()
    kpis = compute_kpis(df)
    build_dashboard(df, out_dir / "dashboard.xlsx")
    export_sheets_csv(df, kpis, out_dir / "exports")
    print(f"Demo dashboard written to {out_dir / 'dashboard.xlsx'}")
    print(f"Google Sheets CSV exports written to {out_dir / 'exports'}")
    _print_kpis(kpis)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheets-kpi",
        description="Turn a raw 2026 sales CSV into a formatted Excel KPI dashboard "
        "workbook plus Google Sheets-ready CSV exports.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_dash = sub.add_parser(
        "dashboard", help="Build a dashboard workbook from a sales CSV."
    )
    p_dash.add_argument("input", help="Path to the sales CSV (2026 data).")
    p_dash.add_argument(
        "-o", "--output", default="dashboard.xlsx",
        help="Output workbook path (default: dashboard.xlsx).",
    )
    p_dash.add_argument(
        "--sheets-dir", default=None,
        help="Optional directory for Google Sheets CSV exports (e.g. exports/).",
    )
    p_dash.set_defaults(func=_cmd_dashboard)

    p_demo = sub.add_parser(
        "demo", help="Run the offline demo on deterministic sample data."
    )
    p_demo.add_argument(
        "--output-dir", default="demo_output",
        help="Directory for demo outputs (default: demo_output).",
    )
    p_demo.set_defaults(func=_cmd_demo)
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
