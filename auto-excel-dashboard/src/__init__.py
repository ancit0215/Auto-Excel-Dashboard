"""Auto Excel Dashboard core package."""

from .analyzer import ColumnProfile, DatasetProfile, KpiSpec, analyze_dataframe, load_tabular_file
from .excel_builder import ExcelDashboardBuilder, ThemePalette, THEMES
from .inference import ChartSpec, InsightItem, build_dashboard_plan

__all__ = [
    "ColumnProfile",
    "DatasetProfile",
    "KpiSpec",
    "ChartSpec",
    "InsightItem",
    "ThemePalette",
    "THEMES",
    "load_tabular_file",
    "analyze_dataframe",
    "build_dashboard_plan",
    "ExcelDashboardBuilder",
]
