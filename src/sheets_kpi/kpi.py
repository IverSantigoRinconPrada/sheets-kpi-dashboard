"""KPI computation for raw 2026 sales data.

Input columns (case-insensitive):
    date, product, category, region, units, unit_price, unit_cost

``unit_cost`` is optional; when absent the gross margin is reported
as 0.0% and total cost as 0.0. A ``revenue`` column in the input is
ignored and always recomputed as ``units * unit_price`` so that
results are consistent with the Excel formulas in the dashboard.

Edge-case behaviour (intended, tested):
    * ``None`` or a completely column-less empty frame yields an empty
      cleaned frame and zero KPIs (no crash).
    * A frame with columns but missing required columns (after alias
      normalisation) raises ``ValueError`` listing expected vs found.
    * Rows with non-positive ``units``/``unit_price``, negative
      ``unit_cost``, or non-finite (NaN/inf) amounts are dropped and
      counted in ``dropped_rows`` -- negative/zero sales are excluded,
      never netted into totals. Duplicate rows are kept and counted
      individually (no de-duplication).
    * Empty or all-invalid input yields zero KPIs and empty breakdowns.
"""

from __future__ import annotations

import math
from typing import Any

import pandas as pd

REQUIRED_COLUMNS = ("date", "product", "category", "region", "units", "unit_price")
OPTIONAL_COLUMNS = ("unit_cost",)

COLUMN_ALIASES = {
    "sale_date": "date",
    "order_date": "date",
    "item": "product",
    "product_name": "product",
    "qty": "units",
    "quantity": "units",
    "price": "unit_price",
    "cost": "unit_cost",
}


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [str(c).strip().lower() for c in out.columns]
    out = out.rename(columns={k: v for k, v in COLUMN_ALIASES.items() if k in out.columns})
    return out


def clean_sales_data(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Clean raw sales data and return ``(cleaned_df, dropped_count)``.

    Dates are coerced to datetime, numeric columns are coerced with
    ``errors="coerce"``, and rows with a missing/invalid date, product,
    category, region, units or unit_price -- or non-positive units /
    unit_price, negative unit_cost, or non-finite amounts -- are
    dropped and counted. ``None``/column-less empty input returns an
    empty frame; missing required columns raise ``ValueError``.
    """
    if df is None or len(df.columns) == 0:
        return pd.DataFrame(
            columns=[*REQUIRED_COLUMNS, "unit_cost", "revenue", "cost", "month"]
        ), 0

    input_rows = len(df)
    out = _normalize_columns(df)

    missing = [col for col in REQUIRED_COLUMNS if col not in out.columns]
    if missing:
        raise ValueError(
            "Missing required column(s): "
            f"{missing}. Expected required columns: {list(REQUIRED_COLUMNS)} "
            f"(aliases: {COLUMN_ALIASES}); found columns: {list(out.columns)}."
        )
    if "unit_cost" not in out.columns:
        out["unit_cost"] = 0.0

    out["date"] = pd.to_datetime(out["date"], errors="coerce", format="mixed")
    for col in ("units", "unit_price", "unit_cost"):
        out[col] = pd.to_numeric(out[col], errors="coerce")
    out["unit_cost"] = out["unit_cost"].fillna(0.0)
    for col in ("units", "unit_price", "unit_cost"):
        # astype(float) turns pd.NA into NaN so isfinite checks are safe;
        # on an empty frame this is a no-op.
        out[col] = out[col].astype(float)

    for col in ("product", "category", "region"):
        out[col] = out[col].astype("string").str.strip()
        out.loc[out[col].isin(["", "nan", "None", "<NA>"]), col] = pd.NA

    valid = (
        out["date"].notna()
        & out["product"].notna()
        & out["category"].notna()
        & out["region"].notna()
        & out["units"].notna()
        & out["unit_price"].notna()
        & (out["units"] > 0)
        & (out["unit_price"] > 0)
        & (out["unit_cost"] >= 0)
        & out["units"].map(math.isfinite)
        & out["unit_price"].map(math.isfinite)
        & out["unit_cost"].map(math.isfinite)
    )
    dropped = int(input_rows - int(valid.sum()))
    cleaned = out.loc[valid].copy().reset_index(drop=True)

    cleaned["units"] = cleaned["units"].astype(float)
    cleaned["unit_price"] = cleaned["unit_price"].astype(float)
    cleaned["unit_cost"] = cleaned["unit_cost"].astype(float)
    cleaned["revenue"] = cleaned["units"] * cleaned["unit_price"]
    cleaned["cost"] = cleaned["units"] * cleaned["unit_cost"]
    cleaned["month"] = cleaned["date"].dt.strftime("%Y-%m")
    cleaned = cleaned.sort_values("date").reset_index(drop=True)
    return cleaned, dropped


def _group_revenue(cleaned: pd.DataFrame, column: str) -> dict[str, float]:
    if cleaned.empty:
        return {}
    grouped = cleaned.groupby(column, observed=True)["revenue"].sum().sort_values(ascending=False)
    return {str(k): round(float(v), 2) for k, v in grouped.items()}


def _breakdown(cleaned: pd.DataFrame, column: str) -> list[dict[str, Any]]:
    if cleaned.empty:
        return []
    grouped = (
        cleaned.groupby(column, observed=True)
        .agg(revenue=("revenue", "sum"), units=("units", "sum"), orders=("revenue", "size"))
        .reset_index()
        .sort_values("revenue", ascending=False)
    )
    return [
        {
            column: str(row[column]),
            "revenue": round(float(row["revenue"]), 2),
            "units": float(row["units"]),
            "orders": int(row["orders"]),
        }
        for _, row in grouped.iterrows()
    ]


def top_products(df: pd.DataFrame, n: int = 10) -> list[dict[str, Any]]:
    """Return the top ``n`` products by revenue from raw (or cleaned) data."""
    if df is None:
        return []
    if "month" in df.columns and "revenue" in df.columns:
        cleaned = df
    else:
        cleaned, _ = clean_sales_data(df)
    if cleaned.empty or "product" not in cleaned.columns or "revenue" not in cleaned.columns:
        return []
    grouped = (
        cleaned.groupby("product", observed=True)
        .agg(revenue=("revenue", "sum"), units=("units", "sum"), orders=("revenue", "size"))
        .reset_index()
        .sort_values("revenue", ascending=False)
        .head(max(int(n), 0))
    )
    return [
        {
            "product": str(row["product"]),
            "revenue": round(float(row["revenue"]), 2),
            "units": float(row["units"]),
            "orders": int(row["orders"]),
        }
        for _, row in grouped.iterrows()
    ]


def month_over_month_growth(revenue_by_month: dict[str, float]) -> dict[str, float | None]:
    """Month-over-month revenue growth in percent; first month is ``None``.

    Months with a missing, zero, or non-finite previous/current revenue
    also yield ``None`` (never NaN/inf), so JSON/Excel consumers stay finite.
    """
    result: dict[str, float | None] = {}
    if not revenue_by_month:
        return result
    previous: float | None = None
    for month in sorted(revenue_by_month):
        try:
            current = float(revenue_by_month[month])
        except (TypeError, ValueError):
            result[month] = None
            previous = None
            continue
        if (
            previous is None
            or previous == 0
            or not math.isfinite(previous)
            or not math.isfinite(current)
        ):
            result[month] = None
        else:
            result[month] = round((current - previous) / previous * 100.0, 2)
        previous = current if math.isfinite(current) else None
    return result


def compute_kpis(df: pd.DataFrame) -> dict[str, Any]:
    """Compute the headline KPI dictionary for a raw sales DataFrame.

    Keys: ``total_revenue``, ``total_units``, ``total_cost``,
    ``avg_order``, ``revenue_per_unit``, ``gross_margin``,
    ``gross_margin_pct``, ``revenue_by_month``, ``by_category``,
    ``by_region``, ``top_products``, ``month_over_month_growth``,
    plus breakdown lists and row-count diagnostics.
    """
    input_rows = 0 if df is None else len(df)
    cleaned, dropped = clean_sales_data(df)

    total_revenue = round(float(cleaned["revenue"].sum()), 2) if not cleaned.empty else 0.0
    total_units = float(cleaned["units"].sum()) if not cleaned.empty else 0.0
    total_cost = round(float(cleaned["cost"].sum()), 2) if not cleaned.empty else 0.0
    orders = int(len(cleaned))
    gross_margin = round(total_revenue - total_cost, 2)
    gross_margin_pct = round(gross_margin / total_revenue * 100.0, 2) if total_revenue else 0.0

    if not cleaned.empty:
        revenue_by_month = {
            str(k): round(float(v), 2)
            for k, v in cleaned.groupby("month")["revenue"].sum().sort_index().items()
        }
    else:
        revenue_by_month = {}

    return {
        "total_revenue": total_revenue,
        "total_units": total_units,
        "total_cost": total_cost,
        "orders": orders,
        "avg_order": round(total_revenue / orders, 2) if orders else 0.0,
        "revenue_per_unit": round(total_revenue / total_units, 2) if total_units else 0.0,
        "gross_margin": gross_margin,
        "gross_margin_pct": gross_margin_pct,
        "revenue_by_month": revenue_by_month,
        "by_category": _group_revenue(cleaned, "category"),
        "by_region": _group_revenue(cleaned, "region"),
        "category_breakdown": _breakdown(cleaned, "category"),
        "region_breakdown": _breakdown(cleaned, "region"),
        "top_products": top_products(cleaned) if not cleaned.empty else [],
        "month_over_month_growth": month_over_month_growth(revenue_by_month),
        "input_rows": int(input_rows),
        "cleaned_rows": orders,
        "dropped_rows": int(dropped),
    }
