import React, { useState } from 'react';
import { Plus, Copy, Trash2, Palette, ChevronLeft, ChevronRight, Minus } from 'lucide-react';
import type { SheetData } from '../spreadsheet/types';

interface SheetTabsProps {
  sheets: SheetData[];
  activeSheetId: string;
  stats: { count: number; numCount: number; sum: number; avg: number; min: number; max: number };
  zoom: number;
  onSelectSheet: (id: string) => void;
  onAddSheet: () => void;
  onRenameSheet: (id: string, name: string) => void;
  onDuplicateSheet: (id: string) => void;
  onDeleteSheet: (id: string) => void;
  onMoveSheet: (id: string, dir: -1 | 1) => void;
  onSetTabColor: (id: string, color: string | undefined) => void;
  onZoomChange: (zoom: number) => void;
}

const TAB_COLORS = [undefined, '#107c41', '#1d4ed8', '#7c3aed', '#d97706', '#dc2626', '#0891b2', '#334155'];

export const SheetTabs: React.FC<SheetTabsProps> = ({
  sheets,
  activeSheetId,
  stats,
  zoom,
  onSelectSheet,
  onAddSheet,
  onRenameSheet,
  onDuplicateSheet,
  onDeleteSheet,
  onMoveSheet,
  onSetTabColor,
  onZoomChange,
}) => {
  const [editingId, setEditingId] = useState<string | null>(null);
  const [draftName, setDraftName] = useState('');
  const [menuState, setMenuState] = useState<{ id: string; x: number; y: number } | null>(null);

  const commitRename = () => {
    if (editingId && draftName.trim()) {
      onRenameSheet(editingId, draftName.trim());
    }
    setEditingId(null);
  };

  const fmt = (n: number) =>
    Number.isInteger(n) ? n.toLocaleString('en-US') : n.toLocaleString('en-US', { maximumFractionDigits: 2 });

  return (
    <div className="shrink-0 bg-slate-100 dark:bg-slate-900 border-t border-slate-200 dark:border-slate-800 no-print select-none">
      <div className="flex items-center justify-between h-9 px-2 gap-2">
        {/* Left: Add + Sheet tabs */}
        <div className="flex items-center gap-1 overflow-x-auto no-scrollbar h-full min-w-0">
          <button
            onClick={onAddSheet}
            title="Add new worksheet"
            className="w-7 h-7 rounded flex items-center justify-center text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-800 shrink-0"
          >
            <Plus className="w-4 h-4" />
          </button>

          <div className="flex items-end h-full gap-0.5">
            {sheets.map((sh) => {
              const active = sh.id === activeSheetId;
              return (
                <div
                  key={sh.id}
                  onClick={() => onSelectSheet(sh.id)}
                  onDoubleClick={() => {
                    setEditingId(sh.id);
                    setDraftName(sh.name);
                  }}
                  onContextMenu={(e) => {
                    e.preventDefault();
                    setMenuState({ id: sh.id, x: e.clientX, y: e.clientY });
                  }}
                  className={`relative h-8 px-3 flex items-center gap-1.5 text-xs cursor-pointer whitespace-nowrap shrink-0 border-t-2 transition-colors rounded-t ${
                    active
                      ? 'bg-white dark:bg-slate-950 font-semibold text-excel-700 dark:text-emerald-400 border-x border-x-slate-200 dark:border-x-slate-800'
                      : 'text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                  }`}
                  style={{
                    borderTopColor: sh.tabColor || (active ? '#107c41' : 'transparent'),
                  }}
                >
                  {editingId === sh.id ? (
                    <input
                      autoFocus
                      value={draftName}
                      onChange={(e) => setDraftName(e.target.value)}
                      onBlur={commitRename}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') commitRename();
                        if (e.key === 'Escape') setEditingId(null);
                      }}
                      className="w-24 px-1 text-xs bg-transparent border border-excel-700 rounded outline-none"
                    />
                  ) : (
                    <span>{sh.name}</span>
                  )}
                  {sh.protected && <span className="text-[10px] opacity-60">🔒</span>}
                </div>
              );
            })}
          </div>
        </div>

        {/* Right: Quick aggregation stats + Zoom */}
        <div className="flex items-center gap-4 text-[11px] text-slate-600 dark:text-slate-400 shrink-0">
          {stats.count > 1 && (
            <div className="hidden md:flex items-center gap-3 tabular-nums">
              <span>Count: <strong className="text-slate-800 dark:text-slate-200">{stats.count}</strong></span>
              {stats.numCount > 0 && (
                <>
                  <span>Avg: <strong className="text-slate-800 dark:text-slate-200">{fmt(stats.avg)}</strong></span>
                  <span>Min: <strong className="text-slate-800 dark:text-slate-200">{fmt(stats.min)}</strong></span>
                  <span>Max: <strong className="text-slate-800 dark:text-slate-200">{fmt(stats.max)}</strong></span>
                  <span>Sum: <strong className="text-slate-800 dark:text-slate-200">{fmt(stats.sum)}</strong></span>
                </>
              )}
            </div>
          )}

          <div className="hidden sm:flex items-center gap-1.5 border-l border-slate-300 dark:border-slate-700 pl-3">
            <button
              onClick={() => onZoomChange(Math.max(60, zoom - 10))}
              className="p-0.5 hover:bg-slate-200 dark:hover:bg-slate-800 rounded"
              title="Zoom out"
            >
              <Minus className="w-3 h-3" />
            </button>
            <input
              type="range"
              min={60}
              max={150}
              step={5}
              value={zoom}
              onChange={(e) => onZoomChange(Number(e.target.value))}
              aria-label="Zoom level"
              className="w-16 accent-excel-700"
            />
            <button
              onClick={() => onZoomChange(Math.min(150, zoom + 10))}
              className="p-0.5 hover:bg-slate-200 dark:hover:bg-slate-800 rounded"
              title="Zoom in"
            >
              <Plus className="w-3 h-3" />
            </button>
            <span className="w-9 text-right tabular-nums">{zoom}%</span>
          </div>
        </div>
      </div>

      {/* Sheet Tab Context Menu */}
      {menuState && (
        <>
          <div className="fixed inset-0 z-50" onClick={() => setMenuState(null)} />
          <div
            className="fixed z-50 w-48 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-lg py-1 text-xs"
            style={{
              left: Math.min(menuState.x, window.innerWidth - 200),
              top: Math.max(8, menuState.y - 210),
            }}
          >
            <button
              onClick={() => {
                const sh = sheets.find((s) => s.id === menuState.id);
                if (sh) {
                  setEditingId(sh.id);
                  setDraftName(sh.name);
                }
                setMenuState(null);
              }}
              className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
            >
              Rename Sheet
            </button>
            <button
              onClick={() => {
                onDuplicateSheet(menuState.id);
                setMenuState(null);
              }}
              className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
            >
              <Copy className="w-3.5 h-3.5" /> Duplicate Sheet
            </button>
            <button
              onClick={() => {
                onMoveSheet(menuState.id, -1);
                setMenuState(null);
              }}
              className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
            >
              <ChevronLeft className="w-3.5 h-3.5" /> Move Left
            </button>
            <button
              onClick={() => {
                onMoveSheet(menuState.id, 1);
                setMenuState(null);
              }}
              className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800 flex items-center gap-2"
            >
              <ChevronRight className="w-3.5 h-3.5" /> Move Right
            </button>
            <div className="px-3 py-1.5 border-y border-slate-100 dark:border-slate-800 my-1">
              <div className="flex items-center gap-1.5 text-[11px] text-slate-500 mb-1.5">
                <Palette className="w-3 h-3" /> Tab Color
              </div>
              <div className="flex items-center gap-1">
                {TAB_COLORS.map((col, idx) => (
                  <button
                    key={idx}
                    onClick={() => {
                      onSetTabColor(menuState.id, col);
                      setMenuState(null);
                    }}
                    title={col || 'Default'}
                    className="w-4 h-4 rounded-sm border border-slate-300 dark:border-slate-600"
                    style={{ backgroundColor: col || 'transparent' }}
                  />
                ))}
              </div>
            </div>
            <button
              disabled={sheets.length <= 1}
              onClick={() => {
                onDeleteSheet(menuState.id);
                setMenuState(null);
              }}
              className="w-full text-left px-3 py-1.5 hover:bg-red-50 dark:hover:bg-red-950/40 text-red-600 dark:text-red-400 disabled:opacity-40 flex items-center gap-2"
            >
              <Trash2 className="w-3.5 h-3.5" /> Delete Sheet
            </button>
          </div>
        </>
      )}
    </div>
  );
};
