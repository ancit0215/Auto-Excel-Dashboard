"""Automated pytest suite verifying profiling, chart inference, and native .xlsx generation."""

from __future__ import annotations

from io import BytesIO
from zipfile import ZipFile

import openpyxl
import pandas as pd
import pytest

from assets.generate_sample_data import build_sample_sales_dataframe
from src.analyzer import analyze_dataframe, clean_column_name
from src.excel_builder import ExcelDashboardBuilder
from src.inference import build_dashboard_plan


def test_clean_column_name_normalizes_headers() -> None:
    assert clean_column_name("revenue_usd", 0) == "Revenue USD"
    assert clean_column_name("discount_pct", 1) == "Discount (%)"
    assert clean_column_name("orderDate", 2) == "Order Date"
    assert clean_column_name("Unnamed: 3", 3) == "Column 4"


def test_analyzer_classifies_columns_and_generates_kpis() -> None:
    df = build_sample_sales_dataframe()
    profile = analyze_dataframe(df, source_name="sample_sales_data.xlsx")

    assert profile.row_count == 180
    assert profile.column_map["Order ID"].role == "identifier"
    assert profile.column_map["Order Date"].role == "datetime"
    assert profile.column_map["Region"].role == "categorical"
    assert profile.column_map["Revenue USD"].role == "numeric"
    assert profile.column_map["Revenue USD"].number_format == "currency"
    assert profile.column_map["Discount (%)"].number_format == "percent"
    assert 4 <= len(profile.kpis) <= 6


def test_inference_builds_top_10_plus_others_and_four_charts() -> None:
    df = build_sample_sales_dataframe()
    profile = analyze_dataframe(df, source_name="sample_sales_data.xlsx")
    charts, insights = build_dashboard_plan(profile)

    assert len(charts) == 4
    kinds = [c.kind for c in charts]
    assert "line" in kinds
    assert "column" in kinds
    assert "doughnut" in kinds
    assert "bar" in kinds

    topn_chart = next(c for c in charts if c.is_top_n_aggregated)
    assert len(topn_chart.data) == 11
    assert topn_chart.data.iloc[-1][topn_chart.dimension_column] == "Others"
    assert len(insights) >= 3


def test_excel_builder_produces_valid_native_ooxml_workbook() -> None:
    df = build_sample_sales_dataframe()
    profile = analyze_dataframe(df, source_name="sample_sales_data.xlsx")
    charts, insights = build_dashboard_plan(profile)

    builder = ExcelDashboardBuilder(profile, charts, insights, theme_key="executive-navy")
    xlsx_bytes = builder.build_bytes()
    assert len(xlsx_bytes) > 8000

    # Verify workbook structure with OpenPyXL
    wb = openpyxl.load_workbook(BytesIO(xlsx_bytes), data_only=False)
    assert wb.sheetnames == ["Executive_Dashboard", "Aggregated_Summary", "Cleaned_Data"]

    ws_dash = wb["Executive_Dashboard"]
    assert ws_dash.views.sheetView[0].showGridLines is False

    ws_data = wb["Cleaned_Data"]
    assert ws_data.freeze_panes == "A2"
    assert len(ws_data.tables) == 1
    assert len(ws_data.conditional_formatting) >= 1

    # Verify native OOXML chart XML parts inside the .xlsx archive
    with ZipFile(BytesIO(xlsx_bytes)) as zf:
        names = set(zf.namelist())
        assert "xl/drawings/drawing1.xml" in names
        assert "xl/charts/chart1.xml" in names
        assert "xl/charts/chart2.xml" in names
        assert "xl/charts/chart3.xml" in names
        assert "xl/charts/chart4.xml" in names
        chart1_xml = zf.read("xl/charts/chart1.xml").decode("utf-8")
        assert "Aggregated_Summary!" in chart1_xml


def test_role_override_excludes_dimension_from_charts() -> None:
    df = build_sample_sales_dataframe()
    profile = analyze_dataframe(df, role_overrides={"Category": "identifier"})
    charts, _ = build_dashboard_plan(profile)

    assert profile.column_map["Category"].role == "identifier"
    assert all(c.dimension_column != "Category" for c in charts)
