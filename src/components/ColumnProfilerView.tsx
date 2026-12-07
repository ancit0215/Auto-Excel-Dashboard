import React from 'react';
import { RotateCcw } from 'lucide-react';
import { formatMetricValue } from '../engine/analyzer';
import type { AnalyzedDataset, ColumnRole } from '../engine/types';

interface ColumnProfilerViewProps {
  dataset: AnalyzedDataset;
  roleOverrides: Record<string, ColumnRole>;
  onOverrideRole: (cleanName: string, nextRole: ColumnRole) => void;
  onResetOverrides: () => void;
}

const ROLE_OPTIONS: Array<{ value: ColumnRole; label: string }> = [
  { value: 'numeric', label: 'Numeric (Metric)' },
  { value: 'categorical', label: 'Categorical (Dimension)' },
  { value: 'datetime', label: 'Datetime (Time-Series)' },
  { value: 'identifier', label: 'Identifier (Excluded)' },
];

export const ColumnProfilerView: React.FC<ColumnProfilerViewProps> = ({
  dataset,
  roleOverrides,
  onOverrideRole,
  onResetOverrides,
}) => {
  const overrideCount = Object.keys(roleOverrides).length;
  const counts = {
    numeric: dataset.columns.filter((c) => c.role === 'numeric').length,
    categorical: dataset.columns.filter((c) => c.role === 'categorical').length,
    datetime: dataset.columns.filter((c) => c.role === 'datetime').length,
    identifier: dataset.columns.filter((c) => c.role === 'identifier').length,
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="text-lg font-semibold text-slate-900 dark:text-neutral-100">Column Profiler & Schema Classification</h1>
          <p className="text-xs text-slate-500 dark:text-neutral-400 mt-0.5">
            {counts.numeric} metric{counts.numeric === 1 ? '' : 's'} · {counts.categorical} dimension
            {counts.categorical === 1 ? '' : 's'} · {counts.datetime} time-series · {counts.identifier}{' '}
            identifier{counts.identifier === 1 ? '' : 's'} excluded from charts
          </p>
        </div>

        {overrideCount > 0 && (
          <button
            type="button"
            onClick={onResetOverrides}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-neutral-200 bg-white dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded-md hover:bg-slate-50 dark:hover:bg-neutral-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Reset {overrideCount} Override{overrideCount === 1 ? '' : 's'}</span>
          </button>
        )}
      </div>

      <div className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="bg-slate-50 dark:bg-neutral-950 border-b border-slate-200 dark:border-neutral-800 text-xs font-semibold text-slate-600 dark:text-neutral-400">
                <th className="py-3 px-4">Clean Column</th>
                <th className="py-3 px-4">Original Header</th>
                <th className="py-3 px-4">Classification Role</th>
                <th className="py-3 px-4">Format</th>
                <th className="py-3 px-4 text-right">Unique</th>
                <th className="py-3 px-4 text-right">Missing</th>
                <th className="py-3 px-4">Distribution / Range</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 dark:divide-neutral-800 text-sm">
              {dataset.columns.map((col) => {
                const isOverridden = roleOverrides[col.cleanName] !== undefined;
                let summaryText = '';
                if (col.role === 'numeric' && col.min !== undefined && col.max !== undefined) {
                  const fmt = col.numberFormat ?? 'decimal';
                  summaryText = `${formatMetricValue(col.min, fmt, true)} to ${formatMetricValue(col.max, fmt, true)} (avg ${formatMetricValue(col.mean ?? 0, fmt, true)})`;
                } else if (col.role === 'datetime' && col.minDate && col.maxDate) {
                  summaryText = `${col.minDate} to ${col.maxDate}`;
                } else if (col.topValues.length > 0) {
                  summaryText = col.topValues
                    .slice(0, 3)
                    .map((v) => v.label)
                    .join(' · ');
                } else {
                  summaryText = '—';
                }

                return (
                  <tr key={col.cleanName} className="hover:bg-slate-50/80 dark:hover:bg-neutral-900/60 transition-colors">
                    <td className="py-2.5 px-4 font-medium text-slate-900 dark:text-neutral-100 whitespace-nowrap">
                      {col.cleanName}
                      {isOverridden && (
                        <span className="ml-2 text-[11px] font-normal text-[#1D4ED8] dark:text-emerald-400">Modified</span>
                      )}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-xs text-slate-500 dark:text-neutral-400 whitespace-nowrap">
                      {col.originalName}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      <select
                        aria-label={`Classification role for ${col.cleanName}`}
                        value={col.role}
                        onChange={(e) => onOverrideRole(col.cleanName, e.target.value as ColumnRole)}
                        className="text-xs font-medium text-slate-800 dark:text-neutral-100 bg-white dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded px-2 py-1 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-[#1D4ED8] dark:focus-visible:outline-emerald-400"
                      >
                        {ROLE_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value} className="bg-white dark:bg-neutral-900 text-slate-900 dark:text-neutral-100">
                            {opt.label}
                          </option>
                        ))}
                      </select>
                    </td>
                    <td className="py-2.5 px-4 text-xs text-slate-600 dark:text-neutral-300 capitalize whitespace-nowrap">
                      {col.numberFormat ?? (col.role === 'datetime' ? 'YYYY-MM-DD' : 'Text')}
                    </td>
                    <td className="py-2.5 px-4 text-right font-mono text-xs tabular-nums text-slate-700 dark:text-neutral-200 whitespace-nowrap">
                      {col.uniqueCount.toLocaleString()}
                      {col.role === 'categorical' && col.uniqueCount > 10 && (
                        <span className="text-slate-400 dark:text-neutral-500 ml-1">(Top 10+)</span>
                      )}
                    </td>
                    <td className="py-2.5 px-4 text-right font-mono text-xs tabular-nums whitespace-nowrap">
                      <span className={col.missingCount > 0 ? 'text-amber-700 dark:text-amber-400 font-medium' : 'text-slate-500 dark:text-neutral-400'}>
                        {col.missingCount} ({col.missingPct}%)
                      </span>
                    </td>
                    <td className="py-2.5 px-4 text-xs text-slate-600 dark:text-neutral-300 font-mono tabular-nums max-w-xs truncate" title={summaryText}>
                      {summaryText}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
