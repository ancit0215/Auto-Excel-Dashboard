"""Streamlit web application for Auto Excel Dashboard generation."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import streamlit as st

from src.analyzer import ColumnRole, analyze_dataframe, load_tabular_file
from src.excel_builder import ExcelDashboardBuilder, THEMES
from src.inference import build_dashboard_plan

st.set_page_config(
    page_title="Auto Excel Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def main() -> None:
    st.title("Auto Excel Dashboard Generator")
    st.caption(
        "Upload any raw Excel (.xlsx, .xls) or CSV spreadsheet to generate a styled, multi-sheet "
        "native Excel dashboard with live formulas, interactive charts, and conditional formatting."
    )

    with st.sidebar:
        st.header("Configuration")
        theme_key = st.selectbox(
            "Workbook Color Theme",
            options=list(THEMES.keys()),
            format_func=lambda k: THEMES[k].name,
        )
        uploaded_file = st.file_uploader(
            "Upload Raw Spreadsheet",
            type=["xlsx", "xls", "csv"],
            help="First row should contain column headers.",
        )

    if uploaded_file is None:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Records Loaded", "0")
        c2.metric("Profiled Columns", "0")
        c3.metric("Inferred Charts", "0")
        c4.metric("Completeness", "0%")
        st.info("No data loaded yet. Upload an .xlsx, .xls, or .csv spreadsheet from the sidebar to generate your dashboard.")
        return

    try:
        raw_df = load_tabular_file(uploaded_file, filename=uploaded_file.name)
        source_name = uploaded_file.name
    except Exception as exc:
        st.error(f"Could not parse uploaded file: {exc}")
        return

    # Initial analysis pass to populate schema override controls
    base_profile = analyze_dataframe(raw_df, source_name=source_name)

    with st.sidebar:
        st.divider()
        st.subheader("Column Role Overrides")
        overrides: dict[str, ColumnRole] = {}
        role_options: list[ColumnRole] = ["numeric", "categorical", "datetime", "identifier"]
        for col in base_profile.columns:
            selected = st.selectbox(
                col.clean_name,
                options=role_options,
                index=role_options.index(col.role),
                key=f"role_{source_name}_{col.clean_name}",
            )
            if selected != col.role:
                overrides[col.clean_name] = selected

    profile = analyze_dataframe(raw_df, source_name=source_name, role_overrides=overrides)
    charts, insights = build_dashboard_plan(profile)

    builder = ExcelDashboardBuilder(profile, charts, insights, theme_key=theme_key)
    xlsx_bytes = builder.build_bytes()
    output_filename = f"{Path(source_name).stem}_dashboard.xlsx"

    col_meta, col_dl = st.columns([3, 1])
    with col_meta:
        st.markdown(
            f"**Active File:** `{source_name}` · **{profile.row_count:,}** rows · "
            f"**{profile.column_count}** columns · **{profile.completeness_pct:.1f}%** completeness"
        )
    with col_dl:
        st.download_button(
            label="Download Native Excel Dashboard (.xlsx)",
            data=xlsx_bytes,
            file_name=output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    st.divider()

    # KPI Summary Cards
    kpi_cols = st.columns(len(profile.kpis))
    for idx, kpi in enumerate(profile.kpis):
        with kpi_cols[idx]:
            st.metric(label=kpi.title, value=kpi.formatted_value, help=kpi.subtitle)
            st.caption(kpi.subtitle)

    tab_dash, tab_schema, tab_data = st.tabs(
        ["Executive Dashboard Preview", "Column Profiler", "Cleaned Data Preview"]
    )

    with tab_dash:
        grid_rows = [charts[i : i + 2] for i in range(0, len(charts), 2)]
        for pair in grid_rows:
            cols = st.columns(2)
            for idx, chart in enumerate(pair):
                with cols[idx]:
                    st.subheader(chart.title)
                    st.caption(chart.subtitle)
                    chart_df = chart.data.set_index(chart.dimension_column)[[chart.metric_column]]
                    if chart.kind == "line":
                        st.line_chart(chart_df)
                    else:
                        st.bar_chart(chart_df)

        st.subheader("Automated Key Insights")
        for item in insights:
            st.info(f"**[{item.category}]** {item.headline} — {item.detail}")

    with tab_schema:
        schema_rows = [
            {
                "Clean Name": c.clean_name,
                "Original Header": c.original_name,
                "Detected Role": c.role.capitalize(),
                "Format": c.number_format or "Text/Date",
                "Missing %": f"{c.missing_pct:.1f}%",
                "Unique Values": c.unique_count,
            }
            for c in profile.columns
        ]
        st.dataframe(pd.DataFrame(schema_rows), use_container_width=True, hide_index=True)

    with tab_data:
        st.dataframe(profile.cleaned_df, use_container_width=True)


if __name__ == "__main__":
    main()
