"""sheets-kpi-dashboard: turn raw 2026 sales data into an Excel KPI dashboard."""

from sheets_kpi.dashboard import build_dashboard, export_sheets_csv
from sheets_kpi.kpi import clean_sales_data, compute_kpis, top_products

__version__ = "0.1.0"
__all__ = [
    "__version__",
    "build_dashboard",
    "clean_sales_data",
    "compute_kpis",
    "export_sheets_csv",
    "top_products",
]
