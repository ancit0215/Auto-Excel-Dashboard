import React, { useState } from 'react';
import { Copy, Check, Download, FileCode, Folder } from 'lucide-react';
import { buildGitHubRepoZip, GITHUB_REPO_FILES } from '../engine/repoExport';

export const GitHubRepoView: React.FC = () => {
  const [selectedPath, setSelectedPath] = useState<string>(GITHUB_REPO_FILES[0].path);
  const [copiedPath, setCopiedPath] = useState<string | null>(null);
  const [isExportingZip, setIsExportingZip] = useState(false);

  const activeFile =
    GITHUB_REPO_FILES.find((f) => f.path === selectedPath) ?? GITHUB_REPO_FILES[0];

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(activeFile.content);
      setCopiedPath(activeFile.path);
      setTimeout(() => setCopiedPath(null), 1800);
    } catch {
      // Clipboard API may be restricted inside some sandboxed iframes
    }
  };

  const handleDownloadRepoZip = async () => {
    setIsExportingZip(true);
    try {
      const zipBytes = await buildGitHubRepoZip();
      const blob = new Blob([zipBytes.slice().buffer], { type: 'application/zip' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'auto-excel-dashboard.zip';
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } finally {
      setIsExportingZip(false);
    }
  };

  const lines = activeFile.content.split('\n');

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h1 className="text-lg font-semibold text-slate-900 dark:text-neutral-100">
            GitHub Repository — auto-excel-dashboard
          </h1>
          <p className="text-xs text-slate-500 dark:text-neutral-400 mt-0.5">
            Complete open-source Python repository (Streamlit, Pandas, XlsxWriter, OpenPyXL, Pytest, GitHub Actions CI) ready to push
          </p>
        </div>

        <button
          type="button"
          onClick={handleDownloadRepoZip}
          disabled={isExportingZip}
          className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white dark:text-black bg-[#0F172A] dark:bg-emerald-500 hover:bg-slate-800 dark:hover:bg-emerald-400 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer self-start sm:self-auto"
        >
          <Download className="w-3.5 h-3.5" aria-hidden="true" />
          <span>{isExportingZip ? 'Packaging ZIP...' : 'Download Repository (.zip)'}</span>
        </button>
      </div>

      <div className="bg-white dark:bg-[#0A0A0A] border border-slate-200 dark:border-neutral-800 rounded-lg overflow-hidden grid grid-cols-1 lg:grid-cols-12 min-h-[540px]">
        {/* Left: File Tree */}
        <aside
          aria-label="Repository file tree"
          className="lg:col-span-4 xl:col-span-3 border-b lg:border-b-0 lg:border-r border-slate-200 dark:border-neutral-800 bg-slate-50/70 dark:bg-neutral-950"
        >
          <div className="px-4 py-3 border-b border-slate-200 dark:border-neutral-800 flex items-center gap-2 text-xs font-semibold text-slate-700 dark:text-neutral-200">
            <Folder className="w-4 h-4 text-slate-500 dark:text-neutral-400" aria-hidden="true" />
            <span>auto-excel-dashboard/</span>
          </div>
          <nav className="p-2 space-y-0.5 max-h-[480px] overflow-y-auto">
            {GITHUB_REPO_FILES.map((file) => {
              const isSelected = file.path === activeFile.path;
              return (
                <button
                  key={file.path}
                  type="button"
                  onClick={() => setSelectedPath(file.path)}
                  className={`w-full text-left px-3 py-2 rounded-md text-xs font-mono flex items-center gap-2 transition-colors cursor-pointer ${
                    isSelected
                      ? 'bg-[#0F172A] dark:bg-neutral-900 text-white dark:text-neutral-50 dark:border dark:border-neutral-700 font-medium'
                      : 'text-slate-700 dark:text-neutral-400 hover:bg-slate-200/70 dark:hover:bg-neutral-900/70 dark:hover:text-neutral-100'
                  }`}
                >
                  <FileCode
                    className={`w-3.5 h-3.5 shrink-0 ${isSelected ? 'text-slate-300 dark:text-emerald-400' : 'text-slate-400 dark:text-neutral-500'}`}
                    aria-hidden="true"
                  />
                  <span className="truncate">{file.path}</span>
                </button>
              );
            })}
            <div className="px-3 py-2 text-[11px] font-mono text-slate-500 dark:text-neutral-500 border-t border-slate-200 dark:border-neutral-800 mt-2 pt-2.5">
              + assets/sample_sales_data.xlsx (bundled binary in .zip)
            </div>
          </nav>
        </aside>

        {/* Right: Code Viewer */}
        <div className="lg:col-span-8 xl:col-span-9 flex flex-col min-w-0">
          <div className="px-4 py-3 border-b border-slate-200 dark:border-neutral-800 flex items-center justify-between gap-3 bg-white dark:bg-[#0A0A0A]">
            <div className="min-w-0">
              <p className="text-xs font-mono font-semibold text-slate-900 dark:text-neutral-100 truncate">
                auto-excel-dashboard/{activeFile.path}
              </p>
              <p className="text-xs text-slate-500 dark:text-neutral-400 truncate mt-0.5">{activeFile.description}</p>
            </div>
            <button
              type="button"
              onClick={handleCopy}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 dark:text-neutral-200 bg-slate-100 dark:bg-neutral-900 hover:bg-slate-200 dark:hover:bg-neutral-800 border border-slate-300 dark:border-neutral-700 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              {copiedPath === activeFile.path ? (
                <>
                  <Check className="w-3.5 h-3.5 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
                  <span>Copied</span>
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Copy File</span>
                </>
              )}
            </button>
          </div>

          <div className="flex-1 overflow-auto bg-[#0F172A] dark:bg-black text-slate-100 p-4 font-mono text-xs leading-relaxed max-h-[560px]">
            <pre className="m-0">
              <code>
                {lines.map((line, i) => (
                  <div key={i} className="flex">
                    <span className="select-none text-slate-500 dark:text-neutral-600 text-right w-9 pr-4 shrink-0 tabular-nums">
                      {i + 1}
                    </span>
                    <span
                      className={
                        activeFile.language === 'markdown'
                          ? 'whitespace-pre-wrap break-words'
                          : 'whitespace-pre'
                      }
                    >
                      {line || ' '}
                    </span>
                  </div>
                ))}
              </code>
            </pre>
          </div>
        </div>
      </div>
    </div>
  );
};
