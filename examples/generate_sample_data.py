"""Generate the deterministic 2026 sample sales dataset (~200 rows, Jan-Jun 2026).

Run from the repository root:

    python examples/generate_sample_data.py

Writes ``examples/sales_2026.csv``. The CLI ``sheets-kpi demo`` uses the
same generator (seed 42) so demo numbers are reproducible offline.
"""

from __future__ import annotations

import random
import sys
from datetime import date
from pathlib import Path

import pandas as pd

CATALOG = [
    ("Laptop Pro 14", "Electronics", 1299.0, 899.0),
    ("Wireless Headphones", "Electronics", 149.0, 79.0),
    ("Ergonomic Chair", "Furniture", 329.0, 189.0),
    ("Standing Desk", "Furniture", 549.0, 319.0),
    ("Coffee Beans 1kg", "Grocery", 24.0, 11.0),
    ("Organic Olive Oil", "Grocery", 19.0, 9.0),
    ("Yoga Mat Premium", "Sports", 59.0, 27.0),
    ("Dumbbell Set 20kg", "Sports", 129.0, 69.0),
]
REGIONS = ["North", "South", "East", "West", "Central"]
COLUMNS = ["date", "product", "category", "region", "units", "unit_price", "unit_cost"]


def generate_dataframe(n_rows: int = 200, seed: int = 42) -> pd.DataFrame:
    rng = random.Random(seed)
    rows = []
    for _ in range(n_rows):
        month = rng.randint(1, 6)
        day = rng.randint(1, 28)
        product, category, price, cost = CATALOG[rng.randrange(len(CATALOG))]
        rows.append({
            "date": date(2026, month, day).isoformat(),
            "product": product,
            "category": category,
            "region": rng.choice(REGIONS),
            "units": rng.randint(1, 40),
            "unit_price": price,
            "unit_cost": cost,
        })
    rows.sort(key=lambda r: (r["date"], r["product"]))
    return pd.DataFrame(rows, columns=COLUMNS)


def write_sample_csv(path: str | Path | None = None) -> Path:
    """Write the sample CSV (default: sales_2026.csv next to this file)."""
    if path is None:
        path = Path(__file__).resolve().parent / "sales_2026.csv"
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    generate_dataframe().to_csv(path, index=False)
    return path


def main() -> int:
    target = write_sample_csv()
    df = pd.read_csv(target)
    print(f"Wrote {len(df)} rows to {target}")
    print(f"Months: {sorted(df['date'].str[:7].unique())}")
    print(f"Categories: {sorted(df['category'].unique())}")
    print(f"Regions: {sorted(df['region'].unique())}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
