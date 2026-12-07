import React, { useState } from 'react';
import { Upload, FileSpreadsheet, Trash2, AlertCircle, X } from 'lucide-react';
import { EXCEL_THEMES, type ExcelThemeId } from '../engine/types';

interface UploadSourceBarProps {
  fileInputRef: React.RefObject<HTMLInputElement | null>;
  activeFileName: string | null;
  rowCount: number;
  columnCount: number;
  completenessPct: number;
  themeId: ExcelThemeId;
  uploadError: string | null;
  isProcessing: boolean;
  onFileSelected: (file: File) => void;
  onChangeTheme: (themeId: ExcelThemeId) => void;
  onClearData: () => void;
  onDismissError: () => void;
}

export const UploadSourceBar: React.FC<UploadSourceBarProps> = ({
  fileInputRef,
  activeFileName,
  rowCount,
  columnCount,
  completenessPct,
  themeId,
  uploadError,
  isProcessing,
  onFileSelected,
  onChangeTheme,
  onClearData,
  onDismissError,
}) => {
  const [isDragging, setIsDragging] = useState(false);

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onFileSelected(file);
    }
    e.target.value = '';
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileSelected(file);
    }
  };

  const hasData = activeFileName !== null;

  return (
    <section aria-label="Data source and workbook theme controls" className="space-y-3">
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`bg-white dark:bg-[#0A0A0A] border rounded-lg p-4 transition-colors ${
          isDragging
            ? 'border-[#1D4ED8] bg-[#EFF6FF]/60 dark:border-emerald-500 dark:bg-emerald-950/30'
            : 'border-slate-200 dark:border-neutral-800'
        }`}
      >
        <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          {/* Left: Upload Trigger + Active File / Zero State */}
          <div className="flex flex-wrap sm:flex-nowrap items-center gap-3.5 min-w-0">
            <input
              ref={fileInputRef}
              id="spreadsheet-upload-input"
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleInputChange}
              className="sr-only"
              aria-label="Upload Excel or CSV file"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={isProcessing}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-semibold text-slate-900 dark:text-neutral-100 bg-slate-100 dark:bg-neutral-900 hover:bg-slate-200 dark:hover:bg-neutral-800 border border-slate-300 dark:border-neutral-700 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#1D4ED8] dark:focus-visible:outline-emerald-400"
            >
              <Upload className="w-3.5 h-3.5 text-slate-700 dark:text-neutral-300" aria-hidden="true" />
              <span>{isProcessing ? 'Analyzing...' : 'Upload .xlsx / .csv'}</span>
            </button>

            <div className="min-w-0">
              <div className="flex items-center gap-1.5 text-sm font-semibold text-slate-900 dark:text-neutral-100 truncate">
                <FileSpreadsheet className="w-4 h-4 text-slate-500 dark:text-neutral-400 shrink-0" aria-hidden="true" />
                <span className="truncate">{activeFileName ?? 'No file loaded'}</span>
              </div>
              <div className="flex flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[11px] text-slate-500 dark:text-neutral-400 font-mono tabular-nums">
                <span>{rowCount.toLocaleString()} rows</span>
                <span aria-hidden="true">·</span>
                <span>{columnCount} cols</span>
                <span aria-hidden="true">·</span>
                <span>{completenessPct}% complete</span>
              </div>
            </div>
          </div>

          {/* Right: Workbook Theme & Clear Data */}
          <div className="flex flex-wrap items-center gap-3 shrink-0">
            <div className="flex items-center gap-1.5 shrink-0">
              <label htmlFor="excel-theme-select" className="text-xs font-medium text-slate-600 dark:text-neutral-400 whitespace-nowrap">
                Excel Theme
              </label>
              <select
                id="excel-theme-select"
                value={themeId}
                onChange={(e) => onChangeTheme(e.target.value as ExcelThemeId)}
                className="text-xs font-medium text-slate-800 dark:text-neutral-100 bg-white dark:bg-neutral-900 border border-slate-300 dark:border-neutral-700 rounded-md px-2.5 py-1.5 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-[#1D4ED8] dark:focus-visible:outline-emerald-400"
              >
                {Object.values(EXCEL_THEMES).map((theme) => (
                  <option key={theme.id} value={theme.id} className="bg-white dark:bg-neutral-900 text-slate-900 dark:text-neutral-100">
                    {theme.label}
                  </option>
                ))}
              </select>
            </div>

            {hasData && (
              <button
                type="button"
                onClick={onClearData}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-600 dark:text-neutral-300 hover:text-red-700 dark:hover:text-red-400 bg-white dark:bg-neutral-900 hover:bg-red-50 dark:hover:bg-red-950/40 border border-slate-200 dark:border-neutral-700 hover:border-red-200 dark:hover:border-red-800 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Clear</span>
              </button>
            )}
          </div>
        </div>
      </div>

      {uploadError && (
        <div
          role="alert"
          className="flex items-start justify-between gap-3 bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-900 text-red-900 dark:text-red-200 rounded-lg px-4 py-3 text-sm"
        >
          <div className="flex items-start gap-2.5">
            <AlertCircle className="w-4 h-4 text-red-600 dark:text-red-400 mt-0.5 shrink-0" aria-hidden="true" />
            <div>
              <p className="font-medium">Unable to process uploaded file</p>
              <p className="text-xs text-red-700 dark:text-red-300 mt-0.5">{uploadError}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={onDismissError}
            aria-label="Dismiss upload error"
            className="text-red-700 dark:text-red-300 hover:text-red-950 dark:hover:text-red-100 p-1 rounded cursor-pointer"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>
      )}
    </section>
  );
};
