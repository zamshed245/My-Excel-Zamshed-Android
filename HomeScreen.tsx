import React, { useMemo, useRef, useState } from 'react';
import {
  FileSpreadsheet,
  FolderOpen,
  Info,
  Moon,
  Plus,
  Search,
  Sun,
  Trash2,
  Copy,
  Clock,
  RotateCcw,
} from 'lucide-react';
import type { WorkbookData } from '../spreadsheet/types';
import { TEMPLATES } from '../spreadsheet/templates';

interface HomeScreenProps {
  workbooks: WorkbookData[];
  theme: 'light' | 'dark';
  recovery: { wb: WorkbookData; savedAt: number } | null;
  onToggleTheme: () => void;
  onOpenWorkbook: (id: string) => void;
  onCreateFromTemplate: (templateId: string) => void;
  onImportFile: (file: File) => void;
  onDeleteWorkbook: (id: string) => void;
  onDuplicateWorkbook: (id: string) => void;
  onRestoreRecovery: () => void;
  onDismissRecovery: () => void;
  onOpenCompatModal: () => void;
}

function formatRelative(ts: number): string {
  const diff = Date.now() - ts;
  const mins = Math.floor(diff / 60000);
  if (mins < 1) return 'Just now';
  if (mins < 60) return `${mins}m ago`;
  const hrs = Math.floor(mins / 60);
  if (hrs < 24) return `${hrs}h ago`;
  const days = Math.floor(hrs / 24);
  if (days < 7) return `${days}d ago`;
  return new Date(ts).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
}

export const HomeScreen: React.FC<HomeScreenProps> = ({
  workbooks,
  theme,
  recovery,
  onToggleTheme,
  onOpenWorkbook,
  onCreateFromTemplate,
  onImportFile,
  onDeleteWorkbook,
  onDuplicateWorkbook,
  onRestoreRecovery,
  onDismissRecovery,
  onOpenCompatModal,
}) => {
  const [query, setQuery] = useState('');
  const fileRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const sorted = [...workbooks].sort((a, b) => b.updatedAt - a.updatedAt);
    if (!q) return sorted;
    return sorted.filter(
      (w) =>
        w.name.toLowerCase().includes(q) ||
        w.sheets.some((s) => s.name.toLowerCase().includes(q))
    );
  }, [workbooks, query]);

  return (
    <div className="min-h-screen bg-slate-50 dark:bg-slate-950 text-slate-900 dark:text-slate-100 flex flex-col">
      {/* Top Bar */}
      <header className="border-b border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900">
        <div className="max-w-7xl mx-auto px-6 h-16 flex items-center justify-between gap-8">
          <div className="flex items-center gap-2.5 shrink-0">
            <div className="w-8 h-8 rounded-md bg-excel-700 text-white flex items-center justify-center">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <span
              className="text-lg font-bold tracking-tight whitespace-nowrap shrink-0"
              style={{ fontFamily: 'var(--font-display)' }}
            >
              My Excel Zamshed
            </span>
          </div>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600 dark:text-slate-400">
            <a href="#templates" className="hover:text-slate-900 dark:hover:text-slate-100 whitespace-nowrap shrink-0">
              Templates
            </a>
            <a href="#recent" className="hover:text-slate-900 dark:hover:text-slate-100 whitespace-nowrap shrink-0">
              Recent Files
            </a>
            <button
              onClick={onOpenCompatModal}
              className="hover:text-slate-900 dark:hover:text-slate-100 whitespace-nowrap shrink-0 inline-flex items-center gap-1.5"
            >
              <Info className="w-3.5 h-3.5" />
              Compatibility
            </button>
          </nav>

          <div className="flex items-center gap-2.5 shrink-0">
            <button
              onClick={onToggleTheme}
              title={theme === 'dark' ? 'Switch to light mode' : 'Switch to dark mode'}
              className="p-2 rounded-md text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
            >
              {theme === 'dark' ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </button>
            <button
              onClick={() => onCreateFromTemplate('blank')}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-sm font-medium bg-excel-700 hover:bg-excel-800 text-white rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="w-4 h-4" />
              New Workbook
            </button>
          </div>
        </div>
      </header>

      <main className="flex-1 max-w-7xl w-full mx-auto px-6 py-10 space-y-12">
        {/* Crash recovery banner */}
        {recovery && (
          <div className="border border-amber-300 dark:border-amber-700 bg-amber-50 dark:bg-amber-950/40 rounded-lg px-5 py-4 flex flex-wrap items-center justify-between gap-4">
            <div className="flex items-center gap-3">
              <RotateCcw className="w-5 h-5 text-amber-700 dark:text-amber-400 shrink-0" />
              <div className="text-sm">
                <p className="font-semibold text-amber-950 dark:text-amber-200">
                  Unsaved recovery snapshot available
                </p>
                <p className="text-amber-800 dark:text-amber-300/80">
                  {recovery.wb.name} · captured {formatRelative(recovery.savedAt)}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button
                onClick={onDismissRecovery}
                className="px-3 py-1.5 text-sm font-medium text-amber-900 dark:text-amber-200 hover:bg-amber-100 dark:hover:bg-amber-900/40 rounded-md"
              >
                Discard
              </button>
              <button
                onClick={onRestoreRecovery}
                className="px-3.5 py-1.5 text-sm font-medium bg-amber-700 hover:bg-amber-800 text-white rounded-md"
              >
                Restore Workbook
              </button>
            </div>
          </div>
        )}

        {/* Templates section */}
        <section id="templates" className="space-y-5">
          <div className="flex flex-wrap items-end justify-between gap-4">
            <div>
              <h1
                className="text-2xl font-bold tracking-tight"
                style={{ fontFamily: 'var(--font-display)' }}
              >
                Start a workbook
              </h1>
              <p className="text-sm text-slate-600 dark:text-slate-400 mt-1">
                Create from a formula-ready template or open an existing XLSX, XLS, or CSV file.
              </p>
            </div>
            <div>
              <input
                ref={fileRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (file) onImportFile(file);
                  e.target.value = '';
                }}
              />
              <button
                onClick={() => fileRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-900 hover:bg-slate-50 dark:hover:bg-slate-800 rounded-md transition-colors whitespace-nowrap"
              >
                <FolderOpen className="w-4 h-4 text-excel-700 dark:text-emerald-400" />
                Open XLSX / CSV
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            {TEMPLATES.map((tpl) => (
              <button
                key={tpl.id}
                onClick={() => onCreateFromTemplate(tpl.id)}
                className="group text-left bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden hover:border-excel-700 dark:hover:border-emerald-500 transition-colors focus-visible:outline-2 focus-visible:outline-excel-700"
              >
                {/* Mini stylized sheet preview */}
                <div className="h-28 p-3 bg-slate-50 dark:bg-slate-950/70 border-b border-slate-200 dark:border-slate-800 flex flex-col justify-between">
                  <div className="flex items-center gap-1.5">
                    <span
                      className="block w-full h-3.5 rounded-sm"
                      style={{ backgroundColor: tpl.accent }}
                    />
                  </div>
                  <div className="grid grid-cols-4 gap-1 flex-1 mt-2">
                    {Array.from({ length: 12 }).map((_, i) => (
                      <div
                        key={i}
                        className={`rounded-[2px] ${
                          tpl.id === 'blank'
                            ? 'bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800'
                            : i < 4
                              ? 'bg-slate-300/70 dark:bg-slate-700/70'
                              : i % 4 === 3
                                ? 'bg-emerald-200/70 dark:bg-emerald-900/50'
                                : 'bg-white dark:bg-slate-900 border border-slate-200/70 dark:border-slate-800'
                        }`}
                      />
                    ))}
                  </div>
                </div>
                <div className="p-3.5">
                  <p className="text-sm font-semibold text-slate-900 dark:text-slate-100 group-hover:text-excel-700 dark:group-hover:text-emerald-400">
                    {tpl.title}
                  </p>
                  <p className="text-xs text-slate-500 dark:text-slate-400 mt-0.5 line-clamp-1">
                    {tpl.subtitle}
                  </p>
                </div>
              </button>
            ))}
          </div>
        </section>

        {/* Recent workbooks section */}
        <section id="recent" className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <h2
              className="text-lg font-semibold tracking-tight"
              style={{ fontFamily: 'var(--font-display)' }}
            >
              Recent workbooks
            </h2>
            <div className="relative w-full sm:w-72">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="Filter workbooks or sheets..."
                className="w-full pl-9 pr-3 py-2 text-sm bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-md focus:outline-none focus:border-excel-700 dark:focus:border-emerald-500"
              />
            </div>
          </div>

          <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
            {filtered.length === 0 ? (
              <div className="py-12 px-6 text-center">
                <p className="text-sm text-slate-500 dark:text-slate-400">
                  No workbooks match your search.
                </p>
                {query && (
                  <button
                    onClick={() => setQuery('')}
                    className="mt-3 text-sm font-medium text-excel-700 dark:text-emerald-400 hover:underline"
                  >
                    Clear search
                  </button>
                )}
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-sm">
                  <thead>
                    <tr className="border-b border-slate-200 dark:border-slate-800 bg-slate-50 dark:bg-slate-950/60 text-left text-xs font-medium text-slate-500 dark:text-slate-400">
                      <th className="py-2.5 px-4">Workbook</th>
                      <th className="py-2.5 px-4 hidden sm:table-cell">Sheets</th>
                      <th className="py-2.5 px-4 hidden md:table-cell tabular-nums">Populated Cells</th>
                      <th className="py-2.5 px-4 text-right">Last Modified</th>
                      <th className="py-2.5 px-4 text-right w-28">Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 dark:divide-slate-800/80">
                    {filtered.map((wb) => {
                      const totalCells = wb.sheets.reduce(
                        (s, sh) => s + Object.keys(sh.cells).length,
                        0
                      );
                      return (
                        <tr
                          key={wb.id}
                          onClick={() => onOpenWorkbook(wb.id)}
                          className="hover:bg-slate-50 dark:hover:bg-slate-800/60 cursor-pointer transition-colors"
                        >
                          <td className="py-3 px-4 font-medium text-slate-900 dark:text-slate-100">
                            <div className="flex items-center gap-2.5">
                              <FileSpreadsheet className="w-4 h-4 text-excel-700 dark:text-emerald-400 shrink-0" />
                              <span className="truncate">{wb.name}</span>
                            </div>
                          </td>
                          <td className="py-3 px-4 text-slate-600 dark:text-slate-400 hidden sm:table-cell tabular-nums">
                            {wb.sheets.length} {wb.sheets.length === 1 ? 'sheet' : 'sheets'}
                          </td>
                          <td className="py-3 px-4 text-slate-600 dark:text-slate-400 hidden md:table-cell tabular-nums">
                            {totalCells.toLocaleString()}
                          </td>
                          <td className="py-3 px-4 text-right text-slate-500 dark:text-slate-400 tabular-nums whitespace-nowrap">
                            <span className="inline-flex items-center gap-1">
                              <Clock className="w-3.5 h-3.5" />
                              {formatRelative(wb.updatedAt)}
                            </span>
                          </td>
                          <td
                            className="py-3 px-4 text-right"
                            onClick={(e) => e.stopPropagation()}
                          >
                            <div className="inline-flex items-center gap-1">
                              <button
                                onClick={() => onDuplicateWorkbook(wb.id)}
                                title="Duplicate workbook"
                                className="p-1.5 rounded text-slate-500 hover:text-slate-900 dark:hover:text-slate-100 hover:bg-slate-200/70 dark:hover:bg-slate-700"
                              >
                                <Copy className="w-3.5 h-3.5" />
                              </button>
                              <button
                                onClick={() => onDeleteWorkbook(wb.id)}
                                title="Delete workbook"
                                className="p-1.5 rounded text-slate-500 hover:text-red-600 dark:hover:text-red-400 hover:bg-red-50 dark:hover:bg-red-950/40"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </section>
      </main>

      <footer className="border-t border-slate-200 dark:border-slate-800 bg-white dark:bg-slate-900 py-4 px-6">
        <div className="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500 dark:text-slate-400">
          <span>My Excel Zamshed · Saved locally in your browser for offline use</span>
          <button onClick={onOpenCompatModal} className="hover:underline">
            View supported functions &amp; XLSX compatibility notes
          </button>
        </div>
      </footer>
    </div>
  );
};
