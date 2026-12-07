import React, { useState } from 'react';
import { Upload, FileSpreadsheet } from 'lucide-react';
import { EXCEL_THEMES, type ExcelThemeId } from '../engine/types';

interface EmptyDatasetStateProps {
  section: 'dashboard' | 'profiler' | 'sheets';
  themeId: ExcelThemeId;
  isProcessing: boolean;
  onTriggerUpload: () => void;
  onFileDropped: (file: File) => void;
}

const SECTION_COPY: Record<
  EmptyDatasetStateProps['section'],
  { title: string; subtitle: string; emptyHint: string }
> = {
  dashboard: {
    title: 'Executive Dashboard',
    subtitle: '0 records · 0 columns · 0 KPIs · 0 native charts',
    emptyHint:
      'Drop an .xlsx, .xls, or .csv spreadsheet here to profile columns, infer charts, and generate your native 3-sheet Excel Dashboard.',
  },
  profiler: {
    title: 'Column Profiler & Schema Classification',
    subtitle: '0 metrics · 0 dimensions · 0 time-series · 0 identifiers',
    emptyHint:
      'Upload a spreadsheet to inspect cleaned headers, detected column roles, missing value counts, and override classifications.',
  },
  sheets: {
    title: 'Workbook Sheets Preview',
    subtitle: '0 summary tables · 0 cleaned rows',
    emptyHint:
      'Upload a spreadsheet to preview Sheet 2 (Aggregated_Summary) pivot tables and Sheet 3 (Cleaned_Data) with conditional color scales.',
  },
};

export const EmptyDatasetState: React.FC<EmptyDatasetStateProps> = ({
  section,
  themeId,
  isProcessing,
  onTriggerUpload,
  onFileDropped,
}) => {
  const [isDragging, setIsDragging] = useState(false);
  const theme = EXCEL_THEMES[themeId] ?? EXCEL_THEMES['executive-navy'];
  const copy = SECTION_COPY[section];

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileDropped(file);
    }
  };

  return (
    <div className="space-y-6" data-testid="empty-dataset-state">
      {/* Zero-state KPI counter strip on Executive Dashboard */}
      {section === 'dashboard' && (
        <section aria-label="Zero-state workbook counters">
          <div className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 divide-x divide-slate-200 dark:divide-neutral-800 overflow-hidden">
            <div className="px-4 py-3.5">
              <span className="text-xs font-medium text-slate-500 dark:text-neutral-400">Records Loaded</span>
              <p className="mt-1.5 text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-neutral-100">0</p>
              <span className="text-[11px] text-slate-400 dark:text-neutral-500">Awaiting upload</span>
            </div>
            <div className="px-4 py-3.5">
              <span className="text-xs font-medium text-slate-500 dark:text-neutral-400">Profiled Columns</span>
              <p className="mt-1.5 text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-neutral-100">0</p>
              <span className="text-[11px] text-slate-400 dark:text-neutral-500">No schema detected</span>
            </div>
            <div className="px-4 py-3.5">
              <span className="text-xs font-medium text-slate-500 dark:text-neutral-400">Inferred Charts</span>
              <p className="mt-1.5 text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-neutral-100">0</p>
              <span className="text-[11px] text-slate-400 dark:text-neutral-500">2×2 native OOXML grid</span>
            </div>
            <div className="px-4 py-3.5">
              <span className="text-xs font-medium text-slate-500 dark:text-neutral-400">Completeness</span>
              <p className="mt-1.5 text-xl font-bold font-mono tabular-nums text-slate-900 dark:text-neutral-100">0%</p>
              <span className="text-[11px] text-slate-400 dark:text-neutral-500">No cells parsed</span>
            </div>
          </div>
        </section>
      )}

      {/* Primary Empty Upload Dropzone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`bg-white dark:bg-[#0A0A0A] border-2 border-dashed rounded-lg px-6 py-16 text-center transition-colors ${
          isDragging
            ? 'border-[#1D4ED8] bg-[#EFF6FF]/60 dark:border-emerald-500 dark:bg-emerald-950/30'
            : 'border-slate-300 dark:border-neutral-700'
        }`}
      >
        <div className="mx-auto max-w-md flex flex-col items-center">
          <div className="w-12 h-12 rounded-lg bg-slate-100 dark:bg-neutral-900 border border-slate-200 dark:border-neutral-800 flex items-center justify-center mb-4">
            <FileSpreadsheet className="w-6 h-6 text-slate-600 dark:text-neutral-300" aria-hidden="true" />
          </div>

          <h1 className="text-lg font-semibold text-slate-900 dark:text-neutral-100">{copy.title}</h1>
          <p className="text-xs font-mono text-slate-500 dark:text-neutral-400 mt-1 tabular-nums">{copy.subtitle}</p>
          <p className="text-sm text-slate-600 dark:text-neutral-400 mt-3 leading-relaxed">{copy.emptyHint}</p>

          <button
            type="button"
            onClick={onTriggerUpload}
            disabled={isProcessing}
            style={{ backgroundColor: `#${theme.accentPrimary}` }}
            className={`mt-6 inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold rounded-md hover:opacity-90 transition-opacity whitespace-nowrap cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 dark:focus-visible:outline-emerald-400 ${
              theme.isDark ? 'text-black' : 'text-white'
            }`}
          >
            <Upload className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span>{isProcessing ? 'Analyzing file...' : 'Choose .xlsx or .csv File'}</span>
          </button>

          <p className="mt-4 text-xs text-slate-400 dark:text-neutral-500">
            Supports .xlsx, .xls, and .csv · Processed locally in your browser
          </p>
        </div>
      </div>
    </div>
  );
};
