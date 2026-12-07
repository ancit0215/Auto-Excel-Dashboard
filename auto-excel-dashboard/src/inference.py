"""Automated chart selection, Top-N + Others aggregation, and executive insight synthesis."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

import pandas as pd

from .analyzer import DatasetProfile, NumberFormat, format_metric, rank_metric_columns

ChartKind = Literal["line", "column", "bar", "doughnut"]


@dataclass
class ChartSpec:
    chart_id: str
    title: str
    subtitle: str
    kind: ChartKind
    dimension_column: str
    metric_column: str
    metric_format: NumberFormat
    is_top_n_aggregated: bool
    summary_table_title: str
    data: pd.DataFrame


@dataclass
class InsightItem:
    category: Literal["Trend", "Concentration", "Outlier", "Quality"]
    headline: str
    detail: str


def _aggregate_time_series(df: pd.DataFrame, date_col: str, metric_col: str) -> pd.DataFrame:
    subset = df[[date_col, metric_col]].dropna()
    if subset.empty:
        return pd.DataFrame(columns=[date_col, metric_col])

    unique_dates = subset[date_col].astype(str).nunique()
    if unique_dates > 24:
        period = subset[date_col].astype(str).str.slice(0, 7)
    else:
        period = subset[date_col].astype(str)

    grouped = (
        subset.assign(_period=period)
        .groupby("_period", as_index=False)[metric_col]
        .sum()
        .sort_values("_period")
        .rename(columns={"_period": date_col})
    )
    grouped[metric_col] = grouped[metric_col].round(2)
    return grouped.reset_index(drop=True)


def _aggregate_categorical(
    df: pd.DataFrame,
    cat_col: str,
    metric_col: str | None,
    top_n: int = 10,
) -> tuple[pd.DataFrame, bool]:
    if metric_col:
        grouped = (
            df.groupby(cat_col, as_index=False)[metric_col]
            .sum()
            .sort_values(metric_col, ascending=False)
        )
        val_col = metric_col
    else:
        grouped = df[cat_col].value_counts().reset_index()
        grouped.columns = [cat_col, "Record Count"]
        val_col = "Record Count"

    is_top_n = False
    if len(grouped) > top_n:
        is_top_n = True
        top_part = grouped.iloc[:top_n].copy()
        others_sum = float(grouped.iloc[top_n:][val_col].sum())
        others_row = pd.DataFrame([{cat_col: "Others", val_col: round(others_sum, 2)}])
        grouped = pd.concat([top_part, others_row], ignore_index=True)

    grouped[val_col] = grouped[val_col].round(2)
    total = float(grouped[val_col].sum())
    grouped["Share of Total"] = (grouped[val_col] / total).round(4) if total != 0 else 0.0
    return grouped.reset_index(drop=True), is_top_n


def build_dashboard_plan(profile: DatasetProfile) -> tuple[list[ChartSpec], list[InsightItem]]:
    """Select up to 4 optimal native Excel charts and synthesize executive insights."""
    df = profile.cleaned_df
    ranked_metrics = rank_metric_columns(profile.columns)
    primary_metric = ranked_metrics[0] if ranked_metrics else None
    secondary_metric = ranked_metrics[1] if len(ranked_metrics) > 1 else None
    date_col = next((c for c in profile.columns if c.role == "datetime"), None)

    cat_cols = sorted(
        [c for c in profile.columns if c.role == "categorical" and c.unique_count >= 2],
        key=lambda c: c.unique_count,
    )
    low_card_cats = [c for c in cat_cols if 2 <= c.unique_count <= 10]
    high_card_cats = [c for c in cat_cols if c.unique_count > 10]

    metric_name = primary_metric.clean_name if primary_metric else "Record Count"
    metric_fmt: NumberFormat = (primary_metric.number_format or "decimal") if primary_metric else "integer"

    charts: list[ChartSpec] = []
    used_cats: set[str] = set()

    # 1. Time-Series + Numeric -> Native Excel Line Chart
    if date_col and primary_metric:
        ts_df = _aggregate_time_series(df, date_col.clean_name, primary_metric.clean_name)
        if len(ts_df) >= 2:
            charts.append(
                ChartSpec(
                    chart_id="chart_trend_line",
                    title=f"{primary_metric.clean_name} Trend Over Time",
                    subtitle=f"Grouped by {date_col.clean_name} ({len(ts_df)} periods)",
                    kind="line",
                    dimension_column=date_col.clean_name,
                    metric_column=primary_metric.clean_name,
                    metric_format=metric_fmt,
                    is_top_n_aggregated=False,
                    summary_table_title=f"{primary_metric.clean_name} by {date_col.clean_name}",
                    data=ts_df,
                )
            )

    # 2. Low-Cardinality Categorical -> Native Excel Column Chart
    if low_card_cats:
        cat1 = low_card_cats[0]
        used_cats.add(cat1.clean_name)
        agg_df, is_top_n = _aggregate_categorical(
            df, cat1.clean_name, primary_metric.clean_name if primary_metric else None, top_n=10
        )
        charts.append(
            ChartSpec(
                chart_id="chart_category_column",
                title=f"{metric_name} by {cat1.clean_name}",
                subtitle=f"{len(agg_df)} segments ranked by {metric_name.lower()}",
                kind="column",
                dimension_column=cat1.clean_name,
                metric_column=metric_name,
                metric_format=metric_fmt,
                is_top_n_aggregated=is_top_n,
                summary_table_title=f"{metric_name} by {cat1.clean_name}",
                data=agg_df,
            )
        )

    # 3. Second Low-Cardinality Categorical -> Native Excel Doughnut Chart
    doughnut_cat = next((c for c in low_card_cats if c.clean_name not in used_cats), None)
    if doughnut_cat is None and low_card_cats:
        doughnut_cat = low_card_cats[0]
    if doughnut_cat and len(charts) < 4:
        used_cats.add(doughnut_cat.clean_name)
        chosen_metric = (
            secondary_metric
            if (doughnut_cat == low_card_cats[0] and secondary_metric and secondary_metric.number_format != "percent")
            else primary_metric
        )
        m_name = chosen_metric.clean_name if chosen_metric else "Record Count"
        m_fmt: NumberFormat = (chosen_metric.number_format or "decimal") if chosen_metric else "integer"
        agg_df, is_top_n = _aggregate_categorical(
            df, doughnut_cat.clean_name, chosen_metric.clean_name if chosen_metric else None, top_n=8
        )
        charts.append(
            ChartSpec(
                chart_id="chart_share_doughnut",
                title=f"{m_name} Share by {doughnut_cat.clean_name}",
                subtitle=f"Proportional distribution across {len(agg_df)} segments",
                kind="doughnut",
                dimension_column=doughnut_cat.clean_name,
                metric_column=m_name,
                metric_format=m_fmt,
                is_top_n_aggregated=is_top_n,
                summary_table_title=f"{m_name} Share ({doughnut_cat.clean_name})",
                data=agg_df,
            )
        )

    # 4. High-Cardinality Categorical -> Top 10 + Others Horizontal Bar Chart
    if high_card_cats and len(charts) < 4:
        high_cat = high_card_cats[0]
        used_cats.add(high_cat.clean_name)
        agg_df, is_top_n = _aggregate_categorical(
            df, high_cat.clean_name, primary_metric.clean_name if primary_metric else None, top_n=10
        )
        charts.append(
            ChartSpec(
                chart_id="chart_top10_bar",
                title=f"Top 10 {high_cat.clean_name} by {metric_name}",
                subtitle=f"Auto-aggregated {high_cat.unique_count} items into Top 10 + Others",
                kind="bar",
                dimension_column=high_cat.clean_name,
                metric_column=metric_name,
                metric_format=metric_fmt,
                is_top_n_aggregated=is_top_n,
                summary_table_title=f"Top 10 {high_cat.clean_name} + Others",
                data=agg_df,
            )
        )

    # Synthesize Key Insights
    insights: list[InsightItem] = []

    line_chart = next((c for c in charts if c.kind == "line"), None)
    if line_chart and len(line_chart.data) >= 2:
        first_row = line_chart.data.iloc[0]
        last_row = line_chart.data.iloc[-1]
        peak_idx = line_chart.data[line_chart.metric_column].idxmax()
        peak_row = line_chart.data.loc[peak_idx]
        first_val = float(first_row[line_chart.metric_column])
        last_val = float(last_row[line_chart.metric_column])
        pct = ((last_val - first_val) / abs(first_val)) * 100 if first_val != 0 else 0.0
        direction = "increased" if pct >= 0 else "decreased"
        insights.append(
            InsightItem(
                category="Trend",
                headline=f"{line_chart.metric_column} {direction} {abs(pct):.1f}% from {first_row[line_chart.dimension_column]} to {last_row[line_chart.dimension_column]}",
                detail=f"Peak period reached {format_metric(float(peak_row[line_chart.metric_column]), line_chart.metric_format, True)} in {peak_row[line_chart.dimension_column]}.",
            )
        )

    col_chart = next((c for c in charts if c.kind in {"column", "doughnut"}), None)
    if col_chart and not col_chart.data.empty:
        leader = col_chart.data.iloc[0]
        share = float(leader["Share of Total"]) * 100
        insights.append(
            InsightItem(
                category="Concentration",
                headline=f"{leader[col_chart.dimension_column]} leads {col_chart.dimension_column} with {share:.1f}% share",
                detail=f"Contributed {format_metric(float(leader[col_chart.metric_column]), col_chart.metric_format, True)} in total {col_chart.metric_column.lower()}.",
            )
        )

    topn_chart = next((c for c in charts if c.is_top_n_aggregated), None)
    if topn_chart and not topn_chart.data.empty:
        others_df = topn_chart.data[topn_chart.data[topn_chart.dimension_column] == "Others"]
        others_share = float(others_df["Share of Total"].iloc[0]) if not others_df.empty else 0.0
        top10_share = (1.0 - others_share) * 100
        leader = topn_chart.data.iloc[0]
        insights.append(
            InsightItem(
                category="Outlier",
                headline=f"Top 10 {topn_chart.dimension_column} drive {top10_share:.1f}% of {topn_chart.metric_column}",
                detail=f"Top performer '{leader[topn_chart.dimension_column]}' accounts for {format_metric(float(leader[topn_chart.metric_column]), topn_chart.metric_format, True)}.",
            )
        )

    id_count = sum(1 for c in profile.columns if c.role == "identifier")
    insights.append(
        InsightItem(
            category="Quality",
            headline=f"Dataset completeness is {profile.completeness_pct:.1f}% ({profile.total_missing_cells} missing cells handled)",
            detail=f"Detected {sum(1 for c in profile.columns if c.role == 'numeric')} metrics, {sum(1 for c in profile.columns if c.role == 'categorical')} dimensions, and excluded {id_count} ID column(s).",
        )
    )

    return charts[:4], insights[:4]
