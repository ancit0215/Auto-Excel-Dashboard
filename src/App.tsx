import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  LayoutDashboard,
  SlidersHorizontal,
  Table2,
  FolderGit2,
  Download,
  Menu,
  X,
  FileSpreadsheet,
} from 'lucide-react';
import { parseSpreadsheetBuffer } from './engine/analyzer';
import { buildNativeExcelDashboard } from './engine/excelBuilder';
import { runAnalysisPipeline } from './engine/inference';
import {
  EXCEL_THEMES,
  type ColumnRole,
  type ExcelThemeId,
  type RawTableInput,
} from './engine/types';
import { ColumnProfilerView } from './components/ColumnProfilerView';
import { EmptyDatasetState } from './components/EmptyDatasetState';
import { ExecutiveDashboardView } from './components/ExecutiveDashboardView';
import { GitHubRepoView } from './components/GitHubRepoView';
import { UploadSourceBar } from './components/UploadSourceBar';
import { WorkbookSheetsView } from './components/WorkbookSheetsView';

type ActiveSection = 'dashboard' | 'profiler' | 'sheets' | 'repository';

const NAV_ITEMS: Array<{
  id: ActiveSection;
  label: string;
  breadcrumb: string;
  icon: React.ComponentType<{ className?: string }>;
}> = [
  { id: 'dashboard', label: 'Executive Dashboard', breadcrumb: 'Executive Dashboard', icon: LayoutDashboard },
  { id: 'profiler', label: 'Column Profiler', breadcrumb: 'Column Profiler', icon: SlidersHorizontal },
  { id: 'sheets', label: 'Workbook Sheets', breadcrumb: 'Workbook Sheets', icon: Table2 },
  { id: 'repository', label: 'GitHub Repository', breadcrumb: 'GitHub Repository', icon: FolderGit2 },
];

export default function App() {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [activeSection, setActiveSection] = useState<ActiveSection>('dashboard');
  const [rawInput, setRawInput] = useState<RawTableInput | null>(null);
  const [roleOverrides, setRoleOverrides] = useState<Record<string, ColumnRole>>({});
  const [themeId, setThemeId] = useState<ExcelThemeId>('executive-navy');
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [isProcessingFile, setIsProcessingFile] = useState(false);
  const [isExportingXlsx, setIsExportingXlsx] = useState(false);
  const [mobileNavOpen, setMobileNavOpen] = useState(false);

  const analyzed = useMemo(
    () => (rawInput ? runAnalysisPipeline(rawInput, roleOverrides) : null),
    [rawInput, roleOverrides]
  );

  const activeTheme = EXCEL_THEMES[themeId] ?? EXCEL_THEMES['executive-navy'];
  const currentNav = NAV_ITEMS.find((item) => item.id === activeSection) ?? NAV_ITEMS[0];

  useEffect(() => {
    const root = document.documentElement;
    root.classList.toggle('dark', activeTheme.isDark);
    return () => {
      root.classList.remove('dark');
    };
  }, [activeTheme.isDark]);

  const handleClearData = () => {
    setRawInput(null);
    setRoleOverrides({});
    setUploadError(null);
  };

  const handleFileSelected = async (file: File) => {
    setUploadError(null);
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    if (!['xlsx', 'xls', 'csv'].includes(ext)) {
      setUploadError(`Unsupported file extension ".${ext}". Please upload an .xlsx, .xls, or .csv file.`);
      return;
    }
    if (file.size === 0) {
      setUploadError('The selected file is empty (0 bytes). Please choose a spreadsheet containing data rows.');
      return;
    }

    setIsProcessingFile(true);
    try {
      const arrayBuf = await file.arrayBuffer();
      const parsed = parseSpreadsheetBuffer(arrayBuf, file.name);
      setRoleOverrides({});
      setRawInput(parsed);
      setActiveSection('dashboard');
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Failed to parse spreadsheet file.');
    } finally {
      setIsProcessingFile(false);
    }
  };

  const handleOverrideRole = (cleanName: string, nextRole: ColumnRole) => {
    setRoleOverrides((prev) => ({
      ...prev,
      [cleanName]: nextRole,
    }));
  };

  const handleDownloadDashboard = async () => {
    if (!analyzed) return;
    setIsExportingXlsx(true);
    try {
      const bytes = await buildNativeExcelDashboard(analyzed, themeId);
      const blob = new Blob([bytes.slice().buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const baseName = analyzed.fileName.replace(/\.(xlsx|xls|csv)$/i, '');
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = `${baseName}_executive_dashboard.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    } finally {
      setIsExportingXlsx(false);
    }
  };

  const handleTriggerUpload = () => {
    fileInputRef.current?.click();
  };

  const renderSidebarContent = () => (
    <div className="flex flex-col h-full">
      <div className="h-16 px-5 border-b border-slate-200 dark:border-neutral-800 flex items-center justify-between">
        <a
          href="#top"
          onClick={(e) => {
            e.preventDefault();
            setActiveSection('dashboard');
            setMobileNavOpen(false);
          }}
          className="text-base font-bold tracking-tight text-slate-900 dark:text-neutral-100 whitespace-nowrap shrink-0 flex items-center gap-2"
        >
          <FileSpreadsheet className="w-5 h-5" style={{ color: `#${activeTheme.accentPrimary}` }} aria-hidden="true" />
          <span>SheetForge</span>
        </a>
        <button
          type="button"
          onClick={() => setMobileNavOpen(false)}
          aria-label="Close navigation menu"
          className="lg:hidden p-1.5 text-slate-500 dark:text-neutral-400 hover:text-slate-900 dark:hover:text-neutral-100 rounded cursor-pointer"
        >
          <X className="w-5 h-5" aria-hidden="true" />
        </button>
      </div>

      <nav aria-label="Workspace sections" className="p-3 space-y-1 flex-1">
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const isActive = activeSection === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => {
                setActiveSection(item.id);
                setMobileNavOpen(false);
              }}
              aria-current={isActive ? 'page' : undefined}
              className={`w-full flex items-center gap-2.5 px-3 py-2.5 rounded-md text-sm font-medium transition-colors whitespace-nowrap cursor-pointer ${
                isActive
                  ? 'bg-slate-900 text-white dark:bg-neutral-900 dark:text-neutral-50 dark:border dark:border-neutral-700'
                  : 'text-slate-600 dark:text-neutral-400 hover:text-slate-900 dark:hover:text-neutral-100 hover:bg-slate-100 dark:hover:bg-neutral-900/70'
              }`}
            >
              <Icon className="w-4 h-4 shrink-0" aria-hidden="true" />
              <span>{item.label}</span>
            </button>
          );
        })}
      </nav>

      {/* Quiet Workbook Output Specification Summary */}
      <div className="p-4 border-t border-slate-200 dark:border-neutral-800 text-xs text-slate-500 dark:text-neutral-400 space-y-1.5">
        <p className="font-semibold text-slate-700 dark:text-neutral-200">Native .xlsx Output</p>
        <p>Sheet 1 · Executive_Dashboard</p>
        <p>Sheet 2 · Aggregated_Summary</p>
        <p>Sheet 3 · Cleaned_Data Table</p>
      </div>
    </div>
  );

  return (
    <div id="top" className="min-h-screen flex bg-[#F8FAFC] dark:bg-black text-[#0F172A] dark:text-neutral-100 transition-colors">
      {/* Desktop Fixed Sidebar (240px) */}
      <aside className="hidden lg:block w-60 shrink-0 bg-white dark:bg-[#0A0A0A] border-r border-slate-200 dark:border-neutral-800 sticky top-0 h-screen">
        {renderSidebarContent()}
      </aside>

      {/* Mobile Drawer Overlay */}
      {mobileNavOpen && (
        <div className="fixed inset-0 z-40 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40 dark:bg-black/80"
            onClick={() => setMobileNavOpen(false)}
            aria-hidden="true"
          />
          <aside className="relative z-50 w-64 max-w-[80vw] bg-white dark:bg-[#0A0A0A] h-full border-r border-slate-200 dark:border-neutral-800">
            {renderSidebarContent()}
          </aside>
        </div>
      )}

      {/* Right Main Column */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Top Bar Contract: Breadcrumb on left + Single Primary Download CTA on right */}
        <header className="h-16 bg-white dark:bg-[#0A0A0A] border-b border-slate-200 dark:border-neutral-800 px-4 sm:px-6 flex items-center justify-between gap-4 sticky top-0 z-30">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileNavOpen(true)}
              aria-label="Open navigation menu"
              className="lg:hidden p-2 -ml-2 text-slate-600 dark:text-neutral-400 hover:text-slate-900 dark:hover:text-neutral-100 rounded-md cursor-pointer"
            >
              <Menu className="w-5 h-5" aria-hidden="true" />
            </button>
            <nav aria-label="Breadcrumb" className="flex items-center gap-2 text-sm min-w-0">
              <span className="font-semibold text-slate-900 dark:text-neutral-100 whitespace-nowrap hidden sm:inline">
                SheetForge
              </span>
              <span className="text-slate-400 dark:text-neutral-600 hidden sm:inline" aria-hidden="true">
                /
              </span>
              <span className="font-medium text-slate-600 dark:text-neutral-400 truncate">{currentNav.breadcrumb}</span>
            </nav>
          </div>

          <button
            type="button"
            onClick={handleDownloadDashboard}
            disabled={!analyzed || isExportingXlsx}
            style={analyzed ? { backgroundColor: `#${activeTheme.accentPrimary}` } : undefined}
            className={`inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-semibold rounded-md transition-opacity whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 dark:focus-visible:outline-emerald-400 ${
              analyzed
                ? activeTheme.isDark
                  ? 'text-black hover:opacity-90 cursor-pointer'
                  : 'text-white hover:opacity-90 cursor-pointer'
                : 'bg-slate-200 dark:bg-neutral-900 text-slate-500 dark:text-neutral-500 dark:border dark:border-neutral-800 cursor-not-allowed'
            }`}
          >
            <Download className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span>{isExportingXlsx ? 'Building .xlsx...' : 'Download Excel Dashboard'}</span>
          </button>
        </header>

        {/* Main Workspace Canvas */}
        <main className="flex-1 p-4 sm:p-6 max-w-[1360px] w-full mx-auto space-y-6">
          {activeSection !== 'repository' && (
            <UploadSourceBar
              fileInputRef={fileInputRef}
              activeFileName={analyzed?.fileName ?? null}
              rowCount={analyzed?.rowCount ?? 0}
              columnCount={analyzed?.columnCount ?? 0}
              completenessPct={analyzed?.completenessPct ?? 0}
              themeId={themeId}
              uploadError={uploadError}
              isProcessing={isProcessingFile}
              onFileSelected={handleFileSelected}
              onChangeTheme={setThemeId}
              onClearData={handleClearData}
              onDismissError={() => setUploadError(null)}
            />
          )}

          {activeSection === 'dashboard' &&
            (analyzed ? (
              <ExecutiveDashboardView dataset={analyzed} themeId={themeId} />
            ) : (
              <EmptyDatasetState
                section="dashboard"
                themeId={themeId}
                isProcessing={isProcessingFile}
                onTriggerUpload={handleTriggerUpload}
                onFileDropped={handleFileSelected}
              />
            ))}

          {activeSection === 'profiler' &&
            (analyzed ? (
              <ColumnProfilerView
                dataset={analyzed}
                roleOverrides={roleOverrides}
                onOverrideRole={handleOverrideRole}
                onResetOverrides={() => setRoleOverrides({})}
              />
            ) : (
              <EmptyDatasetState
                section="profiler"
                themeId={themeId}
                isProcessing={isProcessingFile}
                onTriggerUpload={handleTriggerUpload}
                onFileDropped={handleFileSelected}
              />
            ))}

          {activeSection === 'sheets' &&
            (analyzed ? (
              <WorkbookSheetsView dataset={analyzed} themeId={themeId} />
            ) : (
              <EmptyDatasetState
                section="sheets"
                themeId={themeId}
                isProcessing={isProcessingFile}
                onTriggerUpload={handleTriggerUpload}
                onFileDropped={handleFileSelected}
              />
            ))}

          {activeSection === 'repository' && <GitHubRepoView />}
        </main>
      </div>
    </div>
  );
}
