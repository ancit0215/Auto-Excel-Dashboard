import React from 'react';
import { TrendingUp, TrendingDown } from 'lucide-react';
import { EXCEL_THEMES, type AnalyzedDataset, type ExcelThemeId } from '../engine/types';
import { DashboardCharts } from './DashboardCharts';

interface ExecutiveDashboardViewProps {
  dataset: AnalyzedDataset;
  themeId: ExcelThemeId;
}

export const ExecutiveDashboardView: React.FC<ExecutiveDashboardViewProps> = ({
  dataset,
  themeId,
}) => {
  const theme = EXCEL_THEMES[themeId] ?? EXCEL_THEMES['executive-navy'];

  return (
    <div className="space-y-6">
      {/* Sheet 1 Workbook Header Preview Strip */}
      <div
        className="rounded-lg px-5 py-4 text-white flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 dark:border dark:border-neutral-800"
        style={{ backgroundColor: `#${theme.headerBg}` }}
      >
        <div className="min-w-0">
          <h1 className="text-lg font-semibold tracking-tight truncate">
            Executive Dashboard — {dataset.fileName}
          </h1>
          <p className="text-xs text-slate-300 dark:text-neutral-400 mt-0.5">
            Sheet 1 preview · Gridlines hidden · Live Excel formulas linked to Cleaned_Data and Aggregated_Summary
          </p>
        </div>
        <div className="text-xs font-mono text-slate-300 dark:text-neutral-400 whitespace-nowrap shrink-0 tabular-nums">
          {dataset.kpis.length} KPIs · {dataset.charts.length} Native Charts
        </div>
      </div>

      {/* KPI Summary Strip — Single-elevation grid with clean dividers (Zero nested cards) */}
      <section aria-label="Key Performance Indicators">
        <div
          data-testid="kpi-cards-grid"
          className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 divide-y sm:divide-y-0 sm:divide-x divide-slate-200 dark:divide-neutral-800 overflow-hidden"
        >
          {dataset.kpis.map((kpi) => {
            const isGrowth = kpi.aggregation === 'growth';
            const positive = kpi.deltaPositive !== false;

            return (
              <div key={kpi.id} className="px-4 py-3.5 flex flex-col justify-between min-w-0">
                <span className="text-xs font-medium text-slate-600 dark:text-neutral-400 leading-snug" title={kpi.title}>
                  {kpi.title}
                </span>

                <div className="mt-2 flex items-baseline gap-1.5">
                  <span
                    className={`text-xl font-bold font-mono tabular-nums tracking-tight ${
                      isGrowth
                        ? positive
                          ? 'text-emerald-700 dark:text-emerald-400'
                          : 'text-red-700 dark:text-red-400'
                        : 'text-slate-900 dark:text-neutral-100'
                    }`}
                  >
                    {kpi.formattedValue}
                  </span>
                  {isGrowth &&
                    (positive ? (
                      <TrendingUp className="w-4 h-4 text-emerald-600 dark:text-emerald-400 shrink-0" aria-hidden="true" />
                    ) : (
                      <TrendingDown className="w-4 h-4 text-red-600 dark:text-red-400 shrink-0" aria-hidden="true" />
                    ))}
                </div>

                <div className="mt-1.5 flex items-center justify-between gap-2 text-[11px] text-slate-500 dark:text-neutral-400">
                  <span className="truncate" title={kpi.subtitle}>
                    {kpi.subtitle}
                  </span>
                  <span className="text-[10px] font-mono text-slate-400 dark:text-neutral-500 shrink-0">
                    ={kpi.formulaType}
                  </span>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* 2x2 Interactive Native-Matched Chart Grid */}
      <section aria-label="Automated Chart Grid">
        <DashboardCharts charts={dataset.charts} themeId={themeId} />
      </section>

      {/* Automated Key Insights Executive Summary */}
      <section
        aria-label="Automated Key Insights"
        className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg overflow-hidden"
      >
        <div className="px-5 py-3 border-b border-slate-200 dark:border-neutral-800 bg-slate-50 dark:bg-neutral-950 flex items-center justify-between">
          <h2 className="text-sm font-semibold text-slate-900 dark:text-neutral-100">Key Automated Insights</h2>
          <span className="text-xs text-slate-500 dark:text-neutral-400">Included in Sheet 1 Rows 40–44</span>
        </div>
        <div className="divide-y divide-slate-200 dark:divide-neutral-800">
          {dataset.insights.map((item) => (
            <div
              key={item.id}
              className="px-5 py-3.5 flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-4"
            >
              <span className="text-xs font-mono font-semibold text-slate-500 dark:text-emerald-400 w-28 shrink-0">
                {item.category}
              </span>
              <div className="min-w-0 flex-1">
                <p className="text-sm font-medium text-slate-900 dark:text-neutral-100">{item.headline}</p>
                <p className="text-xs text-slate-500 dark:text-neutral-400 mt-0.5">{item.detail}</p>
              </div>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
};
