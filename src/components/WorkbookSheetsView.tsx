import React, { useMemo, useState } from 'react';
import { Search, ChevronLeft, ChevronRight } from 'lucide-react';
import { formatMetricValue } from '../engine/analyzer';
import { getNumericColumnBounds } from '../engine/excelBuilder';
import { EXCEL_THEMES, type AnalyzedDataset, type ExcelThemeId } from '../engine/types';

interface WorkbookSheetsViewProps {
  dataset: AnalyzedDataset;
  themeId: ExcelThemeId;
}

const PAGE_SIZE = 25;

function getColorScaleBg(value: number, min: number, max: number, isDark: boolean): string {
  if (!Number.isFinite(value) || max <= min) return 'transparent';
  const ratio = Math.max(0, Math.min(1, (value - min) / (max - min)));
  if (isDark) {
    if (ratio >= 0.72) return '#052E16'; // deep emerald top tier for crisp white text
    if (ratio >= 0.35) return '#422006'; // deep amber mid tier
    return '#450A0A'; // deep crimson low tier
  }
  if (ratio >= 0.72) return '#DCFCE7'; // soft green top tier
  if (ratio >= 0.35) return '#FEF9C3'; // soft amber mid tier
  return '#FEE2E2'; // soft red low tier
}

export const WorkbookSheetsView: React.FC<WorkbookSheetsViewProps> = ({ dataset, themeId }) => {
  const [activeSheet, setActiveSheet] = useState<'summary' | 'cleaned'>('summary');
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(0);
  const isDark = EXCEL_THEMES[themeId]?.isDark ?? false;

  const colorScaleCols = useMemo(
    () => new Set(dataset.columns.filter((c) => c.role === 'numeric').slice(0, 3).map((c) => c.cleanName)),
    [dataset.columns]
  );

  const boundsMap = useMemo(() => getNumericColumnBounds(dataset.columns), [dataset.columns]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return dataset.cleanedRows;
    return dataset.cleanedRows.filter((row) =>
      Object.values(row).some((v) => v !== null && String(v).toLowerCase().includes(q))
    );
  }, [dataset.cleanedRows, searchQuery]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages - 1);
  const pageRows = filteredRows.slice(safePage * PAGE_SIZE, (safePage + 1) * PAGE_SIZE);

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="text-lg font-semibold text-slate-900 dark:text-neutral-100">Workbook Sheets Preview</h1>
          <p className="text-xs text-slate-500 dark:text-neutral-400 mt-0.5">
            Inspect the live pivot summary tables (Sheet 2) and formatted Excel table with conditional color scales (Sheet 3)
          </p>
        </div>

        <div
          role="tablist"
          aria-label="Workbook data sheets"
          className="inline-flex items-center p-1 bg-slate-100 dark:bg-neutral-950 border border-slate-200 dark:border-neutral-800 rounded-md self-start"
        >
          <button
            type="button"
            role="tab"
            aria-selected={activeSheet === 'summary'}
            onClick={() => setActiveSheet('summary')}
            className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
              activeSheet === 'summary'
                ? 'bg-white dark:bg-neutral-900 text-slate-900 dark:text-neutral-100 shadow-xs'
                : 'text-slate-600 dark:text-neutral-400 hover:text-slate-900 dark:hover:text-neutral-100'
            }`}
          >
            Sheet 2: Aggregated_Summary
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={activeSheet === 'cleaned'}
            onClick={() => {
              setActiveSheet('cleaned');
              setPage(0);
            }}
            className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
              activeSheet === 'cleaned'
                ? 'bg-white dark:bg-neutral-900 text-slate-900 dark:text-neutral-100 shadow-xs'
                : 'text-slate-600 dark:text-neutral-400 hover:text-slate-900 dark:hover:text-neutral-100'
            }`}
          >
            Sheet 3: Cleaned_Data ({dataset.rowCount.toLocaleString()})
          </button>
        </div>
      </div>

      {activeSheet === 'summary' ? (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
          {dataset.charts.map((chart) => {
            const total = chart.data.reduce((acc, item) => acc + item.value, 0);
            const hasShare = chart.kind !== 'line';
            return (
              <div key={chart.id} className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg overflow-hidden">
                <div className="px-4 py-3 bg-slate-50 dark:bg-neutral-950 border-b border-slate-200 dark:border-neutral-800 flex items-center justify-between gap-2">
                  <h2 className="text-sm font-semibold text-slate-900 dark:text-neutral-100 truncate">{chart.summaryTableTitle}</h2>
                  <span className="text-[11px] font-mono text-slate-500 dark:text-neutral-400 whitespace-nowrap">
                    Feeds {chart.kind} chart
                  </span>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-[#1E293B] dark:bg-[#141414] text-white">
                        <th className="py-2.5 px-4 font-medium">{chart.dimensionColumn}</th>
                        <th className="py-2.5 px-4 font-medium text-right">{chart.metricColumn}</th>
                        {hasShare && <th className="py-2.5 px-4 font-medium text-right">Share of Total</th>}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-200 dark:divide-neutral-800 font-mono tabular-nums">
                      {chart.data.map((row) => (
                        <tr key={row.label} className="hover:bg-slate-50 dark:hover:bg-neutral-900/60">
                          <td className="py-2 px-4 font-sans text-slate-800 dark:text-neutral-200">{row.label}</td>
                          <td className="py-2 px-4 text-right text-slate-900 dark:text-neutral-100">
                            {formatMetricValue(row.value, chart.metricFormat)}
                          </td>
                          {hasShare && (
                            <td className="py-2 px-4 text-right text-slate-600 dark:text-neutral-400">
                              {total > 0 ? `${((row.value / total) * 100).toFixed(1)}%` : '0.0%'}
                            </td>
                          )}
                        </tr>
                      ))}
                      <tr className="bg-slate-100 dark:bg-[#111111] font-semibold text-slate-900 dark:text-neutral-100 border-t-2 border-slate-300 dark:border-neutral-700">
                        <td className="py-2.5 px-4 font-sans">Total (=SUM)</td>
                        <td className="py-2.5 px-4 text-right">
                          {formatMetricValue(total, chart.metricFormat)}
                        </td>
                        {hasShare && <td className="py-2.5 px-4 text-right">100.0%</td>}
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })}
        </div>
      ) : (
        <div className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg overflow-hidden">
          <div className="p-4 border-b border-slate-200 dark:border-neutral-800 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
            <div className="relative w-full sm:w-80">
              <Search
                className="w-4 h-4 text-slate-400 dark:text-neutral-500 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
                aria-hidden="true"
              />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setPage(0);
                }}
                placeholder="Filter Cleaned_Data rows..."
                aria-label="Filter Cleaned_Data rows"
                className="w-full pl-9 pr-3 py-1.5 text-sm text-slate-900 dark:text-neutral-100 placeholder:text-slate-400 dark:placeholder:text-neutral-500 bg-slate-50 dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded-md focus:bg-white dark:focus:bg-black focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-[#1D4ED8] dark:focus-visible:outline-emerald-400"
              />
            </div>

            <div className="text-xs text-slate-500 dark:text-neutral-400 font-mono tabular-nums">
              Showing {filteredRows.length === 0 ? 0 : safePage * PAGE_SIZE + 1}–
              {Math.min((safePage + 1) * PAGE_SIZE, filteredRows.length)} of{' '}
              {filteredRows.length.toLocaleString()} rows · Color-scale active on {colorScaleCols.size} numeric columns
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-[#1E293B] dark:bg-[#141414] text-white">
                  {dataset.columns.map((col) => (
                    <th
                      key={col.cleanName}
                      className={`py-2.5 px-3.5 font-medium whitespace-nowrap ${
                        col.role === 'numeric' ? 'text-right' : 'text-left'
                      }`}
                    >
                      {col.cleanName}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 dark:divide-neutral-800">
                {pageRows.length === 0 ? (
                  <tr>
                    <td colSpan={dataset.columns.length} className="py-8 text-center text-slate-500 dark:text-neutral-400">
                      No matching rows found for "{searchQuery}".
                    </td>
                  </tr>
                ) : (
                  pageRows.map((row, rowIdx) => (
                    <tr key={safePage * PAGE_SIZE + rowIdx} className="hover:bg-slate-50 dark:hover:bg-neutral-900/60">
                      {dataset.columns.map((col) => {
                        const val = row[col.cleanName];
                        const isNumeric = col.role === 'numeric' && typeof val === 'number';
                        const hasScale = isNumeric && colorScaleCols.has(col.cleanName);
                        const bounds = hasScale ? boundsMap.get(col.cleanName) : undefined;
                        const bgColor =
                          hasScale && bounds
                            ? getColorScaleBg(val as number, bounds.min, bounds.max, isDark)
                            : undefined;

                        return (
                          <td
                            key={col.cleanName}
                            style={bgColor ? { backgroundColor: bgColor } : undefined}
                            className={`py-2 px-3.5 whitespace-nowrap ${
                              col.role === 'numeric'
                                ? 'text-right font-mono tabular-nums text-slate-900 dark:text-neutral-100'
                                : 'text-slate-700 dark:text-neutral-300'
                            }`}
                          >
                            {val === null || val === undefined
                              ? '—'
                              : isNumeric && col.numberFormat
                                ? formatMetricValue(val as number, col.numberFormat)
                                : String(val)}
                          </td>
                        );
                      })}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <div className="px-4 py-3 border-t border-slate-200 dark:border-neutral-800 bg-slate-50 dark:bg-neutral-950 flex items-center justify-between">
            <span className="text-xs text-slate-600 dark:text-neutral-400 font-mono tabular-nums">
              Page {safePage + 1} of {totalPages}
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={safePage === 0}
                onClick={() => setPage((p) => Math.max(0, p - 1))}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 dark:text-neutral-200 bg-white dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded hover:bg-slate-100 dark:hover:bg-neutral-800 disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
              >
                <ChevronLeft className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Previous</span>
              </button>
              <button
                type="button"
                disabled={safePage >= totalPages - 1}
                onClick={() => setPage((p) => Math.min(totalPages - 1, p + 1))}
                className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 dark:text-neutral-200 bg-white dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded hover:bg-slate-100 dark:hover:bg-neutral-800 disabled:opacity-40 cursor-pointer disabled:cursor-not-allowed"
              >
                <span>Next</span>
                <ChevronRight className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
