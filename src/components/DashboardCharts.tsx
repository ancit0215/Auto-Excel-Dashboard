import React from 'react';
import {
  ResponsiveContainer,
  LineChart,
  Line,
  BarChart,
  Bar,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
} from 'recharts';
import { formatMetricValue } from '../engine/analyzer';
import { EXCEL_THEMES, type ChartSpec, type ExcelThemeId, type NumberFormatKind } from '../engine/types';

interface DashboardChartsProps {
  charts: ChartSpec[];
  themeId: ExcelThemeId;
}

const CHART_KIND_LABEL: Record<ChartSpec['kind'], string> = {
  line: 'Native Excel Line Chart',
  column: 'Native Excel Column Chart',
  bar: 'Native Excel Horizontal Bar Chart',
  doughnut: 'Native Excel Doughnut Chart',
};

function formatAxisTick(value: number, kind: NumberFormatKind): string {
  if (kind === 'percent') return `${(value * 100).toFixed(0)}%`;
  const prefix = kind === 'currency' ? '$' : '';
  if (Math.abs(value) >= 1_000_000) return `${prefix}${(value / 1_000_000).toFixed(1)}M`;
  if (Math.abs(value) >= 1_000) return `${prefix}${(value / 1_000).toFixed(0)}K`;
  return `${prefix}${value}`;
}

function truncateLabel(label: string, maxLen = 16): string {
  if (label.length <= maxLen) return label;
  return `${label.slice(0, maxLen - 1)}…`;
}

export const DashboardCharts: React.FC<DashboardChartsProps> = ({ charts, themeId }) => {
  const palette = EXCEL_THEMES[themeId] ?? EXCEL_THEMES['executive-navy'];
  const isDark = palette.isDark;
  const hexColors = palette.seriesColors.map((c) => `#${c}`);

  const gridStroke = isDark ? '#262626' : '#E2E8F0';
  const axisStroke = isDark ? '#262626' : '#CBD5E1';
  const tickFill = isDark ? '#A3A3A3' : '#475569';
  const categoryTickFill = isDark ? '#D4D4D4' : '#334155';
  const surfaceStroke = isDark ? '#0A0A0A' : '#FFFFFF';
  const othersBarColor = isDark ? '#525252' : '#94A3B8';
  const tooltipStyle: React.CSSProperties = {
    backgroundColor: isDark ? '#0A0A0A' : '#FFFFFF',
    borderColor: isDark ? '#262626' : '#CBD5E1',
    color: isDark ? '#F5F5F5' : '#0F172A',
    borderRadius: '6px',
    fontSize: '12px',
    fontFamily: 'JetBrains Mono, monospace',
  };
  const tooltipItemStyle: React.CSSProperties = {
    color: isDark ? '#F5F5F5' : '#0F172A',
  };
  const tooltipLabelStyle: React.CSSProperties = {
    color: isDark ? '#A3A3A3' : '#475569',
    marginBottom: '2px',
  };

  if (charts.length === 0) {
    return (
      <div className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg p-10 text-center">
        <p className="text-sm font-medium text-slate-900 dark:text-neutral-100">No charts could be inferred for the current schema</p>
        <p className="text-xs text-slate-500 dark:text-neutral-400 mt-1">
          Ensure at least one Categorical or Datetime column and one Numeric metric column are active in the Column Profiler.
        </p>
      </div>
    );
  }

  return (
    <div className="grid grid-cols-1 lg:grid-cols-2 gap-5" data-testid="dashboard-charts-grid">
      {charts.map((chart, idx) => {
        const seriesColor = hexColors[idx % hexColors.length];

        return (
          <article
            key={chart.id}
            className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg p-5 flex flex-col justify-between"
          >
            <div className="mb-4">
              <div className="flex items-baseline justify-between gap-3">
                <h3 className="text-sm font-semibold text-slate-900 dark:text-neutral-100 truncate">{chart.title}</h3>
                <span className="text-[11px] font-mono text-slate-500 dark:text-neutral-400 whitespace-nowrap shrink-0">
                  {CHART_KIND_LABEL[chart.kind]}
                </span>
              </div>
              <p className="text-xs text-slate-500 dark:text-neutral-400 mt-0.5">{chart.subtitle}</p>
            </div>

            <div className="h-[285px] w-full">
              {chart.kind === 'line' && (
                <ResponsiveContainer width="100%" height="100%">
                  <LineChart data={chart.data} margin={{ top: 8, right: 16, left: 4, bottom: 8 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} vertical={false} />
                    <XAxis
                      dataKey="label"
                      tick={{ fontSize: 11, fill: tickFill }}
                      axisLine={{ stroke: axisStroke }}
                      tickLine={false}
                      interval="preserveStartEnd"
                    />
                    <YAxis
                      tick={{ fontSize: 11, fill: tickFill, fontFamily: 'JetBrains Mono' }}
                      axisLine={false}
                      tickLine={false}
                      width={56}
                      tickFormatter={(v) => formatAxisTick(Number(v), chart.metricFormat)}
                    />
                    <Tooltip
                      formatter={(val) => [
                        formatMetricValue(Number(val), chart.metricFormat),
                        chart.metricColumn,
                      ]}
                      contentStyle={tooltipStyle}
                      itemStyle={tooltipItemStyle}
                      labelStyle={tooltipLabelStyle}
                    />
                    <Line
                      type="monotone"
                      dataKey="value"
                      stroke={seriesColor}
                      strokeWidth={2.25}
                      dot={{ r: 3.5, fill: seriesColor, strokeWidth: 1.5, stroke: surfaceStroke }}
                      activeDot={{ r: 5 }}
                    />
                  </LineChart>
                </ResponsiveContainer>
              )}

              {chart.kind === 'column' && (
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={chart.data} margin={{ top: 8, right: 16, left: 4, bottom: 8 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} vertical={false} />
                    <XAxis
                      dataKey="label"
                      tick={{ fontSize: 11, fill: tickFill }}
                      axisLine={{ stroke: axisStroke }}
                      tickLine={false}
                      tickFormatter={(v) =>
                        truncateLabel(String(v), chart.data.length <= 5 ? 24 : 15)
                      }
                    />
                    <YAxis
                      tick={{ fontSize: 11, fill: tickFill, fontFamily: 'JetBrains Mono' }}
                      axisLine={false}
                      tickLine={false}
                      width={56}
                      tickFormatter={(v) => formatAxisTick(Number(v), chart.metricFormat)}
                    />
                    <Tooltip
                      formatter={(val) => [
                        formatMetricValue(Number(val), chart.metricFormat),
                        chart.metricColumn,
                      ]}
                      contentStyle={tooltipStyle}
                      itemStyle={tooltipItemStyle}
                      labelStyle={tooltipLabelStyle}
                      cursor={{ fill: isDark ? 'rgba(255,255,255,0.05)' : 'rgba(15,23,42,0.05)' }}
                    />
                    <Bar dataKey="value" fill={seriesColor} radius={[3, 3, 0, 0]} maxBarSize={48} />
                  </BarChart>
                </ResponsiveContainer>
              )}

              {chart.kind === 'bar' && (
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart
                    data={chart.data}
                    layout="vertical"
                    margin={{ top: 4, right: 18, left: 6, bottom: 4 }}
                  >
                    <CartesianGrid strokeDasharray="3 3" stroke={gridStroke} horizontal={false} />
                    <XAxis
                      type="number"
                      tick={{ fontSize: 11, fill: tickFill, fontFamily: 'JetBrains Mono' }}
                      axisLine={{ stroke: axisStroke }}
                      tickLine={false}
                      tickFormatter={(v) => formatAxisTick(Number(v), chart.metricFormat)}
                    />
                    <YAxis
                      type="category"
                      dataKey="label"
                      width={148}
                      interval={0}
                      tick={{ fontSize: 10.5, fill: categoryTickFill }}
                      axisLine={false}
                      tickLine={false}
                      tickFormatter={(v) => truncateLabel(String(v), 22)}
                    />
                    <Tooltip
                      formatter={(val) => [
                        formatMetricValue(Number(val), chart.metricFormat),
                        chart.metricColumn,
                      ]}
                      contentStyle={tooltipStyle}
                      itemStyle={tooltipItemStyle}
                      labelStyle={tooltipLabelStyle}
                      cursor={{ fill: isDark ? 'rgba(255,255,255,0.05)' : 'rgba(15,23,42,0.05)' }}
                    />
                    <Bar dataKey="value" fill={seriesColor} radius={[0, 3, 3, 0]} barSize={14}>
                      {chart.data.map((entry, rowIdx) => (
                        <Cell
                          key={entry.label}
                          fill={entry.label === 'Others' ? othersBarColor : seriesColor}
                          fillOpacity={entry.label === 'Others' ? 0.85 : 1 - rowIdx * 0.03}
                        />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}

              {chart.kind === 'doughnut' && (
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={chart.data}
                      dataKey="value"
                      nameKey="label"
                      cx="40%"
                      cy="50%"
                      innerRadius={56}
                      outerRadius={92}
                      paddingAngle={2}
                      stroke={surfaceStroke}
                      strokeWidth={2}
                    >
                      {chart.data.map((entry, sliceIdx) => (
                        <Cell key={entry.label} fill={hexColors[sliceIdx % hexColors.length]} />
                      ))}
                    </Pie>
                    <Tooltip
                      formatter={(val, name) => [
                        formatMetricValue(Number(val), chart.metricFormat),
                        String(name),
                      ]}
                      contentStyle={tooltipStyle}
                      itemStyle={tooltipItemStyle}
                      labelStyle={tooltipLabelStyle}
                    />
                    <Legend
                      layout="vertical"
                      align="right"
                      verticalAlign="middle"
                      iconType="square"
                      iconSize={8}
                      wrapperStyle={{ fontSize: '11px', color: categoryTickFill, lineHeight: '20px' }}
                    />
                  </PieChart>
                </ResponsiveContainer>
              )}
            </div>

            <div className="mt-3 pt-3 border-t border-slate-100 dark:border-neutral-800 flex items-center justify-between text-[11px] text-slate-500 dark:text-neutral-400">
              <span>Source: Aggregated_Summary · {chart.summaryTableTitle}</span>
              <span className="font-mono tabular-nums">{chart.data.length} series points</span>
            </div>
          </article>
        );
      })}
    </div>
  );
};
