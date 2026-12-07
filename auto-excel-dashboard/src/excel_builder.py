"""Native Excel Dashboard generator using XlsxWriter with live formulas, charts, tables, and conditional formatting."""

from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from .analyzer import DatasetProfile, NumberFormat
from .inference import ChartSpec, InsightItem


@dataclass(frozen=True)
class ThemePalette:
    name: str
    header_bg: str
    accent_primary: str
    card_bg: str
    card_border: str
    table_header_bg: str
    zebra_bg: str
    series_colors: tuple[str, ...]
    is_dark: bool = False


THEMES: dict[str, ThemePalette] = {
    "executive-navy": ThemePalette(
        name="Executive Navy",
        header_bg="#0F172A",
        accent_primary="#1D4ED8",
        card_bg="#F8FAFC",
        card_border="#CBD5E1",
        table_header_bg="#1E293B",
        zebra_bg="#F1F5F9",
        series_colors=("#1D4ED8", "#0EA5E9", "#0D9488", "#475569", "#D97706", "#6366F1"),
    ),
    "slate-emerald": ThemePalette(
        name="Slate Emerald",
        header_bg="#1E293B",
        accent_primary="#059669",
        card_bg="#F8FAFC",
        card_border="#CBD5E1",
        table_header_bg="#0F172A",
        zebra_bg="#ECFDF5",
        series_colors=("#059669", "#0284C7", "#0F766E", "#475569", "#CA8A04", "#2563EB"),
    ),
    "corporate-graphite": ThemePalette(
        name="Corporate Graphite",
        header_bg="#18181B",
        accent_primary="#3F3F46",
        card_bg="#FAFAFA",
        card_border="#D4D4D8",
        table_header_bg="#27272A",
        zebra_bg="#F4F4F5",
        series_colors=("#27272A", "#B45309", "#0F766E", "#52525B", "#1D4ED8", "#71717A"),
    ),
    "amoled-black": ThemePalette(
        name="AMOLED Black",
        header_bg="#000000",
        accent_primary="#10B981",
        card_bg="#0A0A0A",
        card_border="#262626",
        table_header_bg="#141414",
        zebra_bg="#111111",
        series_colors=("#10B981", "#38BDF8", "#F59E0B", "#A78BFA", "#FB7185", "#34D399"),
        is_dark=True,
    ),
}


def _excel_num_format(kind: NumberFormat | None) -> str:
    if kind == "currency":
        return "$#,##0.00"
    if kind == "percent":
        return "0.0%"
    if kind == "integer":
        return "#,##0"
    return "#,##0.00"


class ExcelDashboardBuilder:
    """Builds a 3-sheet native Excel workbook (Executive_Dashboard, Aggregated_Summary, Cleaned_Data)."""

    def __init__(
        self,
        profile: DatasetProfile,
        charts: list[ChartSpec],
        insights: list[InsightItem],
        theme_key: str = "executive-navy",
    ) -> None:
        self.profile = profile
        self.charts = charts[:4]
        self.insights = insights[:4]
        self.theme = THEMES.get(theme_key, THEMES["executive-navy"])

    def build_bytes(self) -> bytes:
        buffer = BytesIO()
        self._write_workbook(buffer)
        return buffer.getvalue()

    def save(self, output_path: str | Path) -> Path:
        path = Path(output_path)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(self.build_bytes())
        return path

    def _write_workbook(self, target: BytesIO) -> None:
        workbook = xlsxwriter.Workbook(target, {"in_memory": True, "nan_inf_to_errors": True})

        ws_dash = workbook.add_worksheet("Executive_Dashboard")
        ws_summary = workbook.add_worksheet("Aggregated_Summary")
        ws_data = workbook.add_worksheet("Cleaned_Data")

        formats = self._register_formats(workbook)

        # Build Sheet 3 first so column letters are known for live KPI formulas
        col_letter_map = self._populate_cleaned_data(ws_data, formats)

        # Build Sheet 2 so exact chart ranges are known
        table_ranges = self._populate_aggregated_summary(ws_summary, formats)

        # Build Sheet 1 with hidden gridlines, live KPI cards, 2x2 native charts, and Key Insights
        self._populate_executive_dashboard(workbook, ws_dash, formats, col_letter_map, table_ranges)

        workbook.close()

    def _register_formats(self, wb: xlsxwriter.Workbook) -> dict[str, object]:
        t = self.theme
        dark = t.is_dark
        text_primary = "#F5F5F5" if dark else "#0F172A"
        text_muted = "#A3A3A3" if dark else "#475569"
        text_subtle = "#737373" if dark else "#64748B"
        cell_bg = "#000000" if dark else "#FFFFFF"
        cell_border = "#262626" if dark else "#E2E8F0"
        hdr_border = "#262626" if dark else "#CBD5E1"
        section_text = "#F5F5F5" if dark else t.header_bg
        insights_hdr_text = "#000000" if dark else "#FFFFFF"

        return {
            "banner_title": wb.add_format(
                {"bold": True, "font_size": 16, "font_color": "#FFFFFF", "bg_color": t.header_bg, "valign": "vcenter", "indent": 1}
            ),
            "banner_sub": wb.add_format(
                {"font_size": 10, "font_color": "#A3A3A3" if dark else "#CBD5E1", "bg_color": t.header_bg, "valign": "vcenter", "indent": 1}
            ),
            "kpi_label": wb.add_format(
                {"bold": True, "font_size": 9, "font_color": text_muted, "bg_color": t.card_bg, "top": 2, "top_color": t.accent_primary, "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_val_currency": wb.add_format(
                {"bold": True, "font_size": 15, "font_color": text_primary, "bg_color": t.card_bg, "num_format": "$#,##0", "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_val_integer": wb.add_format(
                {"bold": True, "font_size": 15, "font_color": text_primary, "bg_color": t.card_bg, "num_format": "#,##0", "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_val_decimal": wb.add_format(
                {"bold": True, "font_size": 15, "font_color": text_primary, "bg_color": t.card_bg, "num_format": "#,##0.00", "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_val_percent": wb.add_format(
                {"bold": True, "font_size": 15, "font_color": text_primary, "bg_color": t.card_bg, "num_format": "0.0%", "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_val_growth": wb.add_format(
                {"bold": True, "font_size": 15, "font_color": t.accent_primary, "bg_color": t.card_bg, "num_format": "+0.0%;-0.0%;0.0%", "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "kpi_sub": wb.add_format(
                {"font_size": 8.5, "font_color": text_subtle, "bg_color": t.card_bg, "bottom": 1, "left": 1, "right": 1, "border_color": t.card_border, "valign": "vcenter", "indent": 1}
            ),
            "section_title": wb.add_format(
                {"bold": True, "font_size": 11, "font_color": section_text, "bg_color": cell_bg, "bottom": 2, "bottom_color": t.accent_primary, "valign": "vcenter"}
            ),
            "table_header": wb.add_format(
                {"bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": t.table_header_bg, "border": 1, "border_color": hdr_border, "valign": "vcenter"}
            ),
            "cell_text": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": cell_bg, "border": 1, "border_color": cell_border, "valign": "vcenter"}),
            "cell_currency": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": cell_bg, "num_format": "$#,##0.00", "border": 1, "border_color": cell_border, "valign": "vcenter"}),
            "cell_integer": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": cell_bg, "num_format": "#,##0", "border": 1, "border_color": cell_border, "valign": "vcenter"}),
            "cell_decimal": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": cell_bg, "num_format": "#,##0.00", "border": 1, "border_color": cell_border, "valign": "vcenter"}),
            "cell_percent": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": cell_bg, "num_format": "0.0%", "border": 1, "border_color": cell_border, "valign": "vcenter"}),
            "total_label": wb.add_format({"bold": True, "font_size": 10, "font_color": text_primary, "bg_color": t.zebra_bg, "top": 1, "bottom": 6, "border_color": cell_border, "valign": "vcenter"}),
            "total_currency": wb.add_format({"bold": True, "font_size": 10, "font_color": text_primary, "bg_color": t.zebra_bg, "num_format": "$#,##0.00", "top": 1, "bottom": 6, "border_color": cell_border, "valign": "vcenter"}),
            "total_integer": wb.add_format({"bold": True, "font_size": 10, "font_color": text_primary, "bg_color": t.zebra_bg, "num_format": "#,##0", "top": 1, "bottom": 6, "border_color": cell_border, "valign": "vcenter"}),
            "total_decimal": wb.add_format({"bold": True, "font_size": 10, "font_color": text_primary, "bg_color": t.zebra_bg, "num_format": "#,##0.00", "top": 1, "bottom": 6, "border_color": cell_border, "valign": "vcenter"}),
            "total_percent": wb.add_format({"bold": True, "font_size": 10, "font_color": text_primary, "bg_color": t.zebra_bg, "num_format": "0.0%", "top": 1, "bottom": 6, "border_color": cell_border, "valign": "vcenter"}),
            "insights_hdr": wb.add_format({"bold": True, "font_size": 10, "font_color": insights_hdr_text, "bg_color": t.accent_primary, "valign": "vcenter", "indent": 1}),
            "insights_row": wb.add_format({"font_size": 10, "font_color": text_primary, "bg_color": t.card_bg, "border": 1, "border_color": t.card_border, "text_wrap": True, "valign": "vcenter", "indent": 1}),
        }

    def _populate_cleaned_data(self, ws, formats: dict[str, object]) -> dict[str, str]:
        df = self.profile.cleaned_df
        col_letter_map: dict[str, str] = {}
        columns_spec = []

        for col_idx, col_prof in enumerate(self.profile.columns):
            letter = xl_col_to_name(col_idx)
            col_letter_map[col_prof.clean_name] = letter
            fmt_key = f"cell_{col_prof.number_format}" if col_prof.role == "numeric" and col_prof.number_format else "cell_text"
            columns_spec.append({"header": col_prof.clean_name, "format": formats[fmt_key]})

            max_len = max(
                len(col_prof.clean_name) + 3,
                int(df[col_prof.clean_name].astype(str).str.len().head(200).max() or 8) + 3,
            )
            ws.set_column(col_idx, col_idx, min(36, max(12, max_len)))

        data_matrix = df.where(df.notna(), None).values.tolist()
        ws.add_table(
            0,
            0,
            len(df),
            len(self.profile.columns) - 1,
            {
                "name": "CleanedDataTable",
                "style": "Table Style Dark 1" if self.theme.is_dark else "Table Style Medium 2",
                "autofilter": True,
                "columns": columns_spec,
                "data": data_matrix,
            },
        )
        ws.freeze_panes(1, 0)

        # Apply 3-color scale conditional formatting to up to 3 key numeric columns
        numeric_cols = [c for c in self.profile.columns if c.role == "numeric"][:3]
        for col_prof in numeric_cols:
            col_idx = self.profile.columns.index(col_prof)
            ws.conditional_format(
                1,
                col_idx,
                len(df),
                col_idx,
                {
                    "type": "3_color_scale",
                    "min_color": "#450A0A" if self.theme.is_dark else "#FEE2E2",
                    "mid_color": "#422006" if self.theme.is_dark else "#FEF9C3",
                    "max_color": "#052E16" if self.theme.is_dark else "#BBF7D0",
                },
            )

        return col_letter_map

    def _populate_aggregated_summary(self, ws, formats: dict[str, object]) -> list[dict[str, object]]:
        ws.merge_range(0, 0, 0, 2, "Aggregated Summary Tables (Chart Data Source)", formats["banner_title"])
        ws.set_row(0, 28)
        ws.set_column(0, 0, 32)
        ws.set_column(1, 1, 20)
        ws.set_column(2, 2, 16)
        ws.freeze_panes(1, 0)

        ranges: list[dict[str, object]] = []
        row = 2

        for chart in self.charts:
            ws.merge_range(row, 0, row, 2, chart.summary_table_title, formats["section_title"])
            ws.set_row(row, 22)
            row += 1

            header_row = row
            has_share = chart.kind != "line"
            ws.write(header_row, 0, chart.dimension_column, formats["table_header"])
            ws.write(header_row, 1, chart.metric_column, formats["table_header"])
            if has_share:
                ws.write(header_row, 2, "Share of Total", formats["table_header"])
            ws.set_row(header_row, 22)
            row += 1

            data_start = row
            val_fmt = formats[f"cell_{chart.metric_format}"]
            for _, item in chart.data.iterrows():
                ws.write(row, 0, str(item[chart.dimension_column]), formats["cell_text"])
                ws.write_number(row, 1, float(item[chart.metric_column]), val_fmt)
                row += 1
            data_end = row - 1
            total_row = row

            # Write Share formulas referencing the total row
            if has_share:
                for r in range(data_start, data_end + 1):
                    ws.write_formula(
                        r,
                        2,
                        f"=IF($B${total_row + 1}=0,0,B{r + 1}/$B${total_row + 1})",
                        formats["cell_percent"],
                    )

            total_fmt = formats[f"total_{chart.metric_format}"]
            ws.write(total_row, 0, "Total", formats["total_label"])
            ws.write_formula(total_row, 1, f"=SUM(B{data_start + 1}:B{data_end + 1})", total_fmt)
            if has_share:
                ws.write_formula(total_row, 2, f"=SUM(C{data_start + 1}:C{data_end + 1})", formats["total_percent"])
            ws.set_row(total_row, 22)

            ranges.append(
                {
                    "chart": chart,
                    "header_row": header_row,
                    "data_start": data_start,
                    "data_end": data_end,
                }
            )
            row = total_row + 3

        return ranges

    def _populate_executive_dashboard(
        self,
        wb: xlsxwriter.Workbook,
        ws,
        formats: dict[str, object],
        col_letter_map: dict[str, str],
        table_ranges: list[dict[str, object]],
    ) -> None:
        ws.hide_gridlines(2)
        ws.set_column(0, 0, 3)
        ws.set_column(1, 18, 11)

        # Header Banner (Rows 1-2)
        ws.set_row(0, 30)
        ws.set_row(1, 20)
        ws.set_row(2, 10)
        ws.merge_range(0, 1, 0, 18, f"Executive Dashboard — {self.profile.source_name}", formats["banner_title"])
        subtitle = (
            f"{self.profile.row_count:,} Records · {self.profile.column_count} Columns · "
            f"{self.profile.completeness_pct:.1f}% Completeness · Native Excel Dashboard"
        )
        ws.merge_range(1, 1, 1, 18, subtitle, formats["banner_sub"])

        # KPI Summary Cards (Rows 4-6)
        kpis = self.profile.kpis[:6]
        cols_per_card = max(2, 18 // max(1, len(kpis)))
        last_data_row = self.profile.row_count + 1
        trend_range = next((r for r in table_ranges if r["chart"].kind == "line"), None)

        ws.set_row(3, 20)
        ws.set_row(4, 30)
        ws.set_row(5, 18)

        for idx, kpi in enumerate(kpis):
            start_col = 1 + idx * cols_per_card
            end_col = 18 if idx == len(kpis) - 1 else min(18, start_col + cols_per_card - 1)
            letter = col_letter_map.get(kpi.source_column, "A")

            if kpi.formula_type == "GROWTH" and trend_range is not None:
                r0 = int(trend_range["data_start"]) + 1
                r1 = int(trend_range["data_end"]) + 1
                formula = f"=IF(Aggregated_Summary!B{r0}=0,0,(Aggregated_Summary!B{r1}-Aggregated_Summary!B{r0})/ABS(Aggregated_Summary!B{r0}))"
                val_fmt = formats["kpi_val_growth"]
            else:
                fn = kpi.formula_type
                formula = f"={fn}(Cleaned_Data!{letter}2:{letter}{last_data_row})"
                val_fmt = formats[f"kpi_val_{kpi.number_format}"]

            ws.merge_range(3, start_col, 3, end_col, kpi.title, formats["kpi_label"])
            ws.merge_range(4, start_col, 4, end_col, formula, val_fmt, kpi.value)
            ws.merge_range(5, start_col, 5, end_col, kpi.subtitle, formats["kpi_sub"])

        # 2x2 Native Excel Charts Grid (Rows 8..38, zero overlap)
        anchors = ["B8", "K8", "B24", "K24"]
        dark = self.theme.is_dark
        chart_bg = "#0A0A0A" if dark else "#FFFFFF"
        chart_title_color = "#F5F5F5" if dark else "#0F172A"
        axis_font_color = "#A3A3A3" if dark else "#475569"
        axis_line_color = "#262626" if dark else "#CBD5E1"
        gridline_color = "#1F1F1F" if dark else "#E2E8F0"

        for idx, r_info in enumerate(table_ranges[:4]):
            chart_spec: ChartSpec = r_info["chart"]
            excel_type = {
                "line": "line",
                "column": "column",
                "bar": "bar",
                "doughnut": "doughnut",
            }[chart_spec.kind]

            native_chart = wb.add_chart({"type": excel_type})
            series_color = self.theme.series_colors[idx % len(self.theme.series_colors)]

            series_cfg: dict[str, object] = {
                "name": ["Aggregated_Summary", int(r_info["header_row"]), 1],
                "categories": ["Aggregated_Summary", int(r_info["data_start"]), 0, int(r_info["data_end"]), 0],
                "values": ["Aggregated_Summary", int(r_info["data_start"]), 1, int(r_info["data_end"]), 1],
            }

            if chart_spec.kind == "line":
                series_cfg["line"] = {"color": series_color, "width": 2.25}
                series_cfg["marker"] = {"type": "circle", "size": 6, "fill": {"color": series_color}}
            elif chart_spec.kind == "doughnut":
                series_cfg["points"] = [
                    {"fill": {"color": self.theme.series_colors[i % len(self.theme.series_colors)]}}
                    for i in range(len(chart_spec.data))
                ]
                series_cfg["data_labels"] = {"percentage": True, "font": {"color": chart_title_color}}
            else:
                series_cfg["fill"] = {"color": series_color}

            native_chart.add_series(series_cfg)
            native_chart.set_title({"name": chart_spec.title, "name_font": {"size": 11, "bold": True, "color": chart_title_color}})
            native_chart.set_legend(
                {"position": "right", "font": {"color": axis_font_color}}
                if chart_spec.kind == "doughnut"
                else {"none": True}
            )
            native_chart.set_size({"width": 600, "height": 295})
            native_chart.set_chartarea({"border": {"color": self.theme.card_border}, "fill": {"color": chart_bg}})
            native_chart.set_plotarea({"border": {"none": True}, "fill": {"color": chart_bg}})

            if chart_spec.kind != "doughnut":
                num_fmt = _excel_num_format(chart_spec.metric_format)
                if chart_spec.kind == "bar":
                    native_chart.set_y_axis({"reverse": True, "line": {"color": axis_line_color}, "num_font": {"color": axis_font_color}})
                    native_chart.set_x_axis({"num_format": num_fmt, "num_font": {"color": axis_font_color}, "major_gridlines": {"visible": True, "line": {"color": gridline_color}}})
                else:
                    native_chart.set_x_axis({"line": {"color": axis_line_color}, "num_font": {"color": axis_font_color}})
                    native_chart.set_y_axis({"num_format": num_fmt, "num_font": {"color": axis_font_color}, "major_gridlines": {"visible": True, "line": {"color": gridline_color}}})

            ws.insert_chart(anchors[idx], native_chart)

        # Automated Key Insights Box (Rows 40..44)
        insights_row = 39
        ws.set_row(insights_row, 24)
        ws.merge_range(insights_row, 1, insights_row, 18, "Key Automated Insights & Executive Summary", formats["insights_hdr"])

        for offset, item in enumerate(self.insights, start=1):
            r = insights_row + offset
            ws.set_row(r, 24)
            ws.merge_range(r, 1, r, 18, f"[{item.category}] {item.headline} — {item.detail}", formats["insights_row"])
