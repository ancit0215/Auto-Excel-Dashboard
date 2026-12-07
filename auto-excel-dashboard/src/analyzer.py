"""Smart file loader, column cleaner, type classifier, and KPI calculation engine."""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import re
from typing import BinaryIO, Literal

import pandas as pd

ColumnRole = Literal["numeric", "categorical", "datetime", "identifier"]
NumberFormat = Literal["currency", "percent", "integer", "decimal"]

ID_PATTERN = re.compile(
    r"(^id$|_id$|\bid\b|uuid|guid|sku|code$|order.?no|invoice.?no|ref.?no|tracking|transaction|shipment|subscription)",
    re.IGNORECASE,
)
DATE_PATTERN = re.compile(
    r"(date|time|timestamp|month|year|day|created|updated|period|quarter|dispatch|billing)",
    re.IGNORECASE,
)
CURRENCY_PATTERN = re.compile(
    r"(revenue|sales|profit|cost|price|amount|mrr|arr|spend|budget|margin|income|usd|eur|gbp|freight)",
    re.IGNORECASE,
)
PERCENT_PATTERN = re.compile(
    r"(pct|percent|rate|ratio|discount|retention|on.?time|conversion|share|growth|yield)",
    re.IGNORECASE,
)
PRIORITY_METRIC_PATTERN = re.compile(
    r"(revenue|sales|mrr|arr|profit|amount|freight.?cost|cost|total|value|units|seats|weight)",
    re.IGNORECASE,
)
ACRONYMS = {"id", "usd", "eur", "gbp", "mrr", "arr", "nrr", "kpi", "sku", "sla", "roi", "kg", "ytd"}


@dataclass
class ColumnProfile:
    original_name: str
    clean_name: str
    role: ColumnRole
    number_format: NumberFormat | None
    total_count: int
    missing_count: int
    missing_pct: float
    unique_count: int
    total_sum: float | None = None
    mean: float | None = None
    minimum: float | None = None
    maximum: float | None = None
    min_date: str | None = None
    max_date: str | None = None


@dataclass
class KpiSpec:
    kpi_id: str
    title: str
    subtitle: str
    value: float
    formatted_value: str
    number_format: NumberFormat
    source_column: str
    formula_type: Literal["SUM", "AVERAGE", "COUNTA", "MAX", "MIN", "GROWTH"]


@dataclass
class DatasetProfile:
    source_name: str
    cleaned_df: pd.DataFrame
    columns: list[ColumnProfile]
    kpis: list[KpiSpec]
    row_count: int
    column_count: int
    total_missing_cells: int
    completeness_pct: float
    primary_metric: str | None
    primary_date: str | None
    column_map: dict[str, ColumnProfile] = field(default_factory=dict)


def clean_column_name(raw_name: object, index: int) -> str:
    """Normalize snake_case, camelCase, or messy headers into clean Title Case."""
    text = str(raw_name).strip() if raw_name is not None else ""
    if not text or text.lower().startswith("unnamed:"):
        return f"Column {index + 1}"

    spaced = re.sub(r"([a-z0-9])([A-Z])", r"\1 \2", text)
    spaced = re.sub(r"[_\-.]+", " ", spaced)
    spaced = re.sub(r"\s+", " ", spaced).strip()

    words: list[str] = []
    for word in spaced.split(" "):
        low = word.lower()
        if low == "pct":
            words.append("(%)")
        elif low in ACRONYMS:
            words.append(low.upper())
        else:
            words.append(word.capitalize())
    return " ".join(words)


def deduplicate_headers(raw_headers: list[object]) -> list[tuple[str, str]]:
    """Return unique (original_name, clean_name) pairs."""
    seen: dict[str, int] = {}
    pairs: list[tuple[str, str]] = []
    for idx, raw in enumerate(raw_headers):
        orig = str(raw)
        base = clean_column_name(raw, idx)
        count = seen.get(base, 0)
        seen[base] = count + 1
        clean = base if count == 0 else f"{base} ({count + 1})"
        pairs.append((orig, clean))
    return pairs


def load_tabular_file(file_obj: str | Path | BinaryIO, filename: str | None = None) -> pd.DataFrame:
    """Load .xlsx, .xls, or .csv from a filesystem path or binary stream."""
    resolved_name = filename or (str(file_obj) if isinstance(file_obj, (str, Path)) else "upload.xlsx")
    suffix = Path(resolved_name).suffix.lower()

    if suffix == ".csv":
        df = pd.read_csv(file_obj)
    elif suffix in {".xlsx", ".xls", ".xlsm"}:
        df = pd.read_excel(file_obj)
    else:
        raise ValueError(f"Unsupported file format '{suffix}'. Upload .xlsx, .xls, or .csv.")

    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty or len(df.columns) == 0:
        raise ValueError("The uploaded file contains no usable rows or columns.")
    return df


def format_metric(value: float, fmt: NumberFormat, compact: bool = False) -> str:
    """Format KPI display values cleanly for UI cards and summaries."""
    if fmt == "percent":
        return f"{value * 100:.1f}%"
    if fmt == "currency":
        if compact and abs(value) >= 1_000_000:
            return f"${value / 1_000_000:.2f}M"
        if compact and abs(value) >= 10_000:
            return f"${value / 1_000:.1f}K"
        return f"${value:,.0f}" if abs(value) >= 1000 else f"${value:,.2f}"
    if fmt == "integer":
        return f"{round(value):,}"
    return f"{value:,.2f}"


def _coerce_numeric_series(series: pd.Series) -> tuple[pd.Series, bool, bool]:
    """Attempt numeric parsing including '$1,234.50' and '12.5%' string formats."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce"), False, False

    str_vals = series.dropna().astype(str).str.strip()
    has_currency = bool(str_vals.str.match(r"^[$€£¥]").any())
    has_percent = bool(str_vals.str.endswith("%").any())

    cleaned = (
        series.astype(str)
        .str.strip()
        .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
        .str.replace(r"[$€£¥,%\s]", "", regex=True)
    )
    numeric = pd.to_numeric(cleaned, errors="coerce")
    if has_percent:
        numeric = numeric / 100.0
    return numeric, has_currency, has_percent


def _detect_column_role(
    series: pd.Series,
    original_name: str,
    clean_name: str,
) -> tuple[ColumnRole, pd.Series, NumberFormat | None]:
    """Classify a series into Identifier, Datetime, Numeric, or Categorical and return cleaned values."""
    non_null = series.dropna()
    non_null_count = len(non_null)
    if non_null_count == 0:
        return "categorical", series.fillna("Unknown").astype(str), None

    unique_ratio = non_null.astype(str).str.strip().nunique() / non_null_count
    id_hint = bool(ID_PATTERN.search(original_name) or ID_PATTERN.search(clean_name))
    date_hint = bool(DATE_PATTERN.search(original_name) or DATE_PATTERN.search(clean_name))

    # 1. Explicit ID columns
    if id_hint and (unique_ratio >= 0.7 or non_null_count <= 5):
        return "identifier", series.astype(str).str.strip(), None

    # 2. Datetime detection
    if pd.api.types.is_datetime64_any_dtype(series):
        iso = pd.to_datetime(series, errors="coerce").dt.strftime("%Y-%m-%d")
        return "datetime", iso, None

    if not pd.api.types.is_numeric_dtype(series) or date_hint:
        parsed_dates = pd.to_datetime(series, errors="coerce", format="mixed")
        if parsed_dates.notna().sum() / non_null_count >= 0.8:
            return "datetime", parsed_dates.dt.strftime("%Y-%m-%d"), None

    # 3. Numeric detection
    num_series, has_curr, has_pct = _coerce_numeric_series(series)
    if num_series.notna().sum() / non_null_count >= 0.8:
        if id_hint and unique_ratio >= 0.9:
            return "identifier", series.astype(str).str.strip(), None

        valid_nums = num_series.dropna()
        max_abs = float(valid_nums.abs().max()) if not valid_nums.empty else 0.0
        if has_pct or (PERCENT_PATTERN.search(original_name) and max_abs <= 2.5):
            fmt: NumberFormat = "percent"
        elif has_curr or CURRENCY_PATTERN.search(original_name):
            fmt = "currency"
        elif bool((valid_nums % 1 == 0).all()):
            fmt = "integer"
        else:
            fmt = "decimal"
        return "numeric", num_series.round(4), fmt

    # 4. High-uniqueness non-name strings treated as identifiers
    if unique_ratio >= 0.96 and non_null_count >= 25 and "name" not in clean_name.lower():
        return "identifier", series.astype(str).str.strip(), None

    # 5. Categorical fallback with clean missing handling
    cleaned_cat = series.where(series.notna(), "Unknown").astype(str).str.strip()
    cleaned_cat = cleaned_cat.replace({"": "Unknown", "nan": "Unknown", "None": "Unknown"})
    return "categorical", cleaned_cat, None


def rank_metric_columns(columns: list[ColumnProfile]) -> list[ColumnProfile]:
    """Prioritize primary financial/operational metrics over percentages and counts."""
    numeric_cols = [c for c in columns if c.role == "numeric" and c.total_sum is not None]

    def _score(col: ColumnProfile) -> int:
        score = 0
        if col.number_format == "currency":
            score += 40
        if PRIORITY_METRIC_PATTERN.search(col.original_name):
            score += 30
        if col.number_format == "percent":
            score -= 15
        if re.search(r"revenue|sales|mrr|arr", col.original_name, re.IGNORECASE):
            score += 25
        if re.search(r"profit|margin", col.original_name, re.IGNORECASE):
            score += 15
        return score

    return sorted(numeric_cols, key=_score, reverse=True)


def analyze_dataframe(
    df: pd.DataFrame,
    source_name: str = "dataset.xlsx",
    role_overrides: dict[str, ColumnRole] | None = None,
) -> DatasetProfile:
    """Profile columns, clean missing values, and build 4-6 dynamic KPI cards."""
    overrides = role_overrides or {}
    header_pairs = deduplicate_headers(list(df.columns))
    row_count = len(df)
    total_missing = 0
    cleaned_data: dict[str, pd.Series] = {}
    profiles: list[ColumnProfile] = []

    for orig_name, clean_name in header_pairs:
        series = df[orig_name]
        missing_count = int(series.isna().sum())
        total_missing += missing_count

        detected_role, cleaned_series, num_fmt = _detect_column_role(series, orig_name, clean_name)
        role = overrides.get(clean_name, detected_role)

        if role != detected_role:
            if role == "numeric":
                cleaned_series, has_curr, has_pct = _coerce_numeric_series(series)
                num_fmt = "percent" if has_pct else ("currency" if has_curr else "decimal")
            elif role == "datetime":
                cleaned_series = pd.to_datetime(series, errors="coerce", format="mixed").dt.strftime("%Y-%m-%d")
                num_fmt = None
            elif role == "categorical":
                cleaned_series = series.fillna("Unknown").astype(str).str.strip()
                num_fmt = None
            else:
                cleaned_series = series.astype(str).str.strip()
                num_fmt = None

        cleaned_data[clean_name] = cleaned_series

        total_sum = mean_val = min_val = max_val = None
        min_date = max_date = None

        if role == "numeric":
            valid = pd.to_numeric(cleaned_series, errors="coerce").dropna()
            if not valid.empty:
                total_sum = round(float(valid.sum()), 2)
                mean_val = round(float(valid.mean()), 4)
                min_val = round(float(valid.min()), 4)
                max_val = round(float(valid.max()), 4)
        elif role == "datetime":
            valid_dates = cleaned_series.dropna()
            if not valid_dates.empty:
                min_date = str(valid_dates.min())
                max_date = str(valid_dates.max())

        profiles.append(
            ColumnProfile(
                original_name=orig_name,
                clean_name=clean_name,
                role=role,
                number_format=num_fmt,
                total_count=row_count,
                missing_count=missing_count,
                missing_pct=round((missing_count / row_count) * 100, 1) if row_count else 0.0,
                unique_count=int(series.dropna().astype(str).str.strip().nunique()),
                total_sum=total_sum,
                mean=mean_val,
                minimum=min_val,
                maximum=max_val,
                min_date=min_date,
                max_date=max_date,
            )
        )

    cleaned_df = pd.DataFrame(cleaned_data)
    total_cells = max(1, row_count * len(profiles))
    completeness_pct = round(((total_cells - total_missing) / total_cells) * 100, 1)

    ranked_metrics = rank_metric_columns(profiles)
    primary_metric = ranked_metrics[0] if ranked_metrics else None
    secondary_metric = ranked_metrics[1] if len(ranked_metrics) > 1 else None
    percent_metric = next(
        (c for c in ranked_metrics if c.number_format == "percent" and c != primary_metric),
        None,
    )
    primary_date = next((c for c in profiles if c.role == "datetime"), None)

    kpis: list[KpiSpec] = []

    if primary_metric and primary_metric.total_sum is not None and primary_metric.mean is not None:
        fmt = primary_metric.number_format or "decimal"
        kpis.append(
            KpiSpec(
                kpi_id="kpi_primary_sum",
                title=f"Total {primary_metric.clean_name}",
                subtitle=f"Across {row_count:,} records",
                value=primary_metric.total_sum,
                formatted_value=format_metric(primary_metric.total_sum, fmt, compact=True),
                number_format=fmt,
                source_column=primary_metric.clean_name,
                formula_type="SUM",
            )
        )
        kpis.append(
            KpiSpec(
                kpi_id="kpi_primary_avg",
                title=f"Avg {primary_metric.clean_name}",
                subtitle=f"Min {format_metric(primary_metric.minimum or 0, fmt, True)} / Max {format_metric(primary_metric.maximum or 0, fmt, True)}",
                value=primary_metric.mean,
                formatted_value=format_metric(primary_metric.mean, fmt),
                number_format=fmt,
                source_column=primary_metric.clean_name,
                formula_type="AVERAGE",
            )
        )

    if secondary_metric and secondary_metric.total_sum is not None:
        fmt2 = secondary_metric.number_format or "decimal"
        is_pct = fmt2 == "percent"
        stat_val = (secondary_metric.mean or 0.0) if is_pct else secondary_metric.total_sum
        kpis.append(
            KpiSpec(
                kpi_id="kpi_secondary",
                title=f"{'Avg' if is_pct else 'Total'} {secondary_metric.clean_name}",
                subtitle="Mean rate across dataset" if is_pct else f"Peak {format_metric(secondary_metric.maximum or 0, fmt2, True)}",
                value=stat_val,
                formatted_value=format_metric(stat_val, fmt2, compact=not is_pct),
                number_format=fmt2,
                source_column=secondary_metric.clean_name,
                formula_type="AVERAGE" if is_pct else "SUM",
            )
        )

    # Period-over-period growth %
    if primary_date and primary_metric:
        tmp = cleaned_df[[primary_date.clean_name, primary_metric.clean_name]].dropna()
        if not tmp.empty:
            tmp = tmp.assign(period=tmp[primary_date.clean_name].astype(str).str.slice(0, 7))
            grouped = tmp.groupby("period")[primary_metric.clean_name].sum().sort_index()
            if len(grouped) >= 2 and grouped.iloc[0] != 0:
                growth = float((grouped.iloc[-1] - grouped.iloc[0]) / abs(grouped.iloc[0]))
                sign = "+" if growth >= 0 else ""
                kpis.append(
                    KpiSpec(
                        kpi_id="kpi_growth",
                        title=f"{primary_metric.clean_name} Growth",
                        subtitle=f"{grouped.index[0]} to {grouped.index[-1]}",
                        value=round(growth, 4),
                        formatted_value=f"{sign}{growth * 100:.1f}%",
                        number_format="percent",
                        source_column=primary_metric.clean_name,
                        formula_type="GROWTH",
                    )
                )

    if percent_metric and percent_metric != secondary_metric and percent_metric.mean is not None:
        kpis.append(
            KpiSpec(
                kpi_id="kpi_rate",
                title=f"Avg {percent_metric.clean_name}",
                subtitle=f"Peak {format_metric(percent_metric.maximum or 0, 'percent')}",
                value=percent_metric.mean,
                formatted_value=format_metric(percent_metric.mean, "percent"),
                number_format="percent",
                source_column=percent_metric.clean_name,
                formula_type="AVERAGE",
            )
        )

    count_source = primary_metric.clean_name if primary_metric else profiles[0].clean_name
    kpis.append(
        KpiSpec(
            kpi_id="kpi_count",
            title="Records Analyzed",
            subtitle=f"{len(profiles)} profiled columns",
            value=float(row_count),
            formatted_value=f"{row_count:,}",
            number_format="integer",
            source_column=count_source,
            formula_type="COUNTA",
        )
    )

    return DatasetProfile(
        source_name=source_name,
        cleaned_df=cleaned_df,
        columns=profiles,
        kpis=kpis[:6],
        row_count=row_count,
        column_count=len(profiles),
        total_missing_cells=total_missing,
        completeness_pct=completeness_pct,
        primary_metric=primary_metric.clean_name if primary_metric else None,
        primary_date=primary_date.clean_name if primary_date else None,
        column_map={p.clean_name: p for p in profiles},
    )
