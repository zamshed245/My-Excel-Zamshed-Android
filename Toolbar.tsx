import React, { useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpZA,
  Bold,
  ChevronDown,
  Clipboard,
  Copy,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  FunctionSquare,
  Grid3x3,
  Home,
  Italic,
  Link2,
  Lock,
  Merge,
  MessageSquare,
  Moon,
  PaintBucket,
  Palette,
  PieChart,
  BarChart3,
  Printer,
  Redo2,
  Scissors,
  Search,
  ShieldCheck,
  Snowflake,
  Sparkles,
  SplitSquareVertical,
  Strikethrough,
  Sun,
  Table2,
  Trash2,
  Type,
  Underline,
  Undo2,
  WrapText,
  Columns3,
  Group,
  Calculator,
  BookOpen,
  Keyboard,
  Info,
  FileDown,
  Save,
  SaveAll,
} from 'lucide-react';
import type { ActiveModal, CellStyle, NumFormatType, RibbonTab, SheetData } from '../spreadsheet/types';

interface ToolbarProps {
  workbookName: string;
  activeTab: RibbonTab;
  theme: 'light' | 'dark';
  activeStyle: CellStyle;
  sheet: SheetData;
  canUndo: boolean;
  canRedo: boolean;
  hasSelection: boolean;
  isMerged: boolean;
  onGoHome: () => void;
  onRenameWorkbook: (name: string) => void;
  onTabChange: (tab: RibbonTab) => void;
  onToggleTheme: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onStyleChange: (patch: Partial<CellStyle>) => void;
  onApplyBorders: (preset: 'all' | 'outer' | 'bottom' | 'thickBottom' | 'none') => void;
  onToggleMerge: () => void;
  onInsertQuickFormula: (fn: string) => void;
  onQuickSort: (dir: 'asc' | 'desc') => void;
  onToggleFilter: () => void;
  onHideSelection: (target: 'row' | 'col') => void;
  onUnhideAll: () => void;
  onToggleGridlines: () => void;
  onToggleHeadings: () => void;
  onClearCells: (mode: 'contents' | 'formats' | 'all') => void;
  onSave: () => void;
  onSaveAs: () => void;
  onExportXLSX: () => void;
  onExportCSV: () => void;
  onImportFile: (file: File) => void;
  onOpenModal: (modal: ActiveModal) => void;
  onInsertRowCol: (kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol') => void;
  onAutoFitCol: () => void;
}

const FONT_FAMILIES = ['DM Sans', 'Plus Jakarta Sans', 'Arial', 'Georgia', 'JetBrains Mono', 'Times New Roman'];
const FONT_SIZES = [9, 10, 11, 12, 13, 14, 16, 18, 20, 24];
const SWATCHES = [
  '#0f172a', '#475569', '#dc2626', '#ea580c', '#ca8a04', '#107c41', '#0284c7', '#1d4ed8', '#7c3aed', '#ffffff',
  '#fee2e2', '#ffedd5', '#fef9c3', '#dcfce7', '#e0f2fe', '#dbeafe', '#f3e8ff', '#f1f5f9', '#cbd5e1', 'transparent',
];

const NUM_FORMATS: { value: NumFormatType; label: string }[] = [
  { value: 'general', label: 'General' },
  { value: 'number', label: 'Number (1,234.56)' },
  { value: 'currency', label: 'Currency ($1,234.56)' },
  { value: 'accounting', label: 'Accounting' },
  { value: 'percent', label: 'Percentage (12.5%)' },
  { value: 'date', label: 'Date (Jan 1, 2026)' },
  { value: 'time', label: 'Time (14:30:00)' },
  { value: 'scientific', label: 'Scientific (1.2E+3)' },
  { value: 'text', label: 'Plain Text' },
];

export const Toolbar: React.FC<ToolbarProps> = ({
  workbookName,
  activeTab,
  theme,
  activeStyle,
  sheet,
  canUndo,
  canRedo,
  isMerged,
  onGoHome,
  onRenameWorkbook,
  onTabChange,
  onToggleTheme,
  onUndo,
  onRedo,
  onCut,
  onCopy,
  onPaste,
  onStyleChange,
  onApplyBorders,
  onToggleMerge,
  onInsertQuickFormula,
  onQuickSort,
  onToggleFilter,
  onHideSelection,
  onUnhideAll,
  onToggleGridlines,
  onToggleHeadings,
  onClearCells,
  onSave,
  onSaveAs,
  onExportXLSX,
  onExportCSV,
  onImportFile,
  onOpenModal,
  onInsertRowCol,
  onAutoFitCol,
}) => {
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState(workbookName);
  const [openMenu, setOpenMenu] = useState<string | null>(null);
  const fileRef = useRef<HTMLInputElement>(null);

  const btn = (active = false) =>
    `h-7 px-2 rounded text-xs inline-flex items-center gap-1 whitespace-nowrap shrink-0 transition-colors disabled:opacity-35 ${
      active
        ? 'bg-emerald-100 dark:bg-emerald-900/50 text-excel-800 dark:text-emerald-300 font-semibold'
        : 'text-slate-700 dark:text-slate-200 hover:bg-slate-200/70 dark:hover:bg-slate-800'
    }`;

  const iconBtn = (active = false) =>
    `w-7 h-7 rounded inline-flex items-center justify-center shrink-0 transition-colors disabled:opacity-35 ${
      active
        ? 'bg-emerald-100 dark:bg-emerald-900/50 text-excel-800 dark:text-emerald-300'
        : 'text-slate-700 dark:text-slate-200 hover:bg-slate-200/70 dark:hover:bg-slate-800'
    }`;

  const sep = <div className="w-px h-5 bg-slate-200 dark:bg-slate-700 mx-1 shrink-0" />;

  const tabs: { id: RibbonTab; label: string }[] = [
    { id: 'file', label: 'File' },
    { id: 'home', label: 'Home' },
    { id: 'insert', label: 'Insert' },
    { id: 'formulas', label: 'Formulas' },
    { id: 'data', label: 'Data' },
    { id: 'review', label: 'Review' },
    { id: 'view', label: 'View' },
  ];

  return (
    <div className="shrink-0 select-none no-print">
      {/* Top green Excel title bar */}
      <div className="h-11 bg-excel-700 dark:bg-emerald-950 text-white px-3 flex items-center justify-between gap-4">
        <div className="flex items-center gap-2 min-w-0">
          <button
            onClick={onGoHome}
            title="Back to Home"
            className="w-7 h-7 rounded flex items-center justify-center hover:bg-white/15 shrink-0"
          >
            <Home className="w-4 h-4" />
          </button>
          <div className="w-px h-5 bg-white/20 shrink-0" />
          <div className="flex items-center gap-0.5 shrink-0">
            <button
              onClick={onSave}
              title="Save (Ctrl+S)"
              aria-label="Save"
              className="inline-flex items-center gap-1 px-2 py-1 rounded hover:bg-white/15 text-xs font-medium transition-colors whitespace-nowrap"
            >
              <Save className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Save</span>
            </button>
            <button
              onClick={onSaveAs}
              title="Save As (Ctrl+Shift+S / F12)"
              aria-label="Save As"
              className="inline-flex items-center gap-1 px-2 py-1 rounded hover:bg-white/15 text-xs font-medium transition-colors whitespace-nowrap"
            >
              <SaveAll className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Save As</span>
            </button>
          </div>
          <div className="w-px h-5 bg-white/20 shrink-0" />
          <div className="flex items-center gap-1 shrink-0">
            <button onClick={onUndo} disabled={!canUndo} title="Undo (Ctrl+Z)" className="p-1.5 rounded hover:bg-white/15 disabled:opacity-35">
              <Undo2 className="w-3.5 h-3.5" />
            </button>
            <button onClick={onRedo} disabled={!canRedo} title="Redo (Ctrl+Y)" className="p-1.5 rounded hover:bg-white/15 disabled:opacity-35">
              <Redo2 className="w-3.5 h-3.5" />
            </button>
          </div>
          <div className="w-px h-5 bg-white/20 shrink-0 hidden sm:block" />
          {editingTitle ? (
            <input
              autoFocus
              value={titleDraft}
              onChange={(e) => setTitleDraft(e.target.value)}
              onBlur={() => {
                if (titleDraft.trim()) onRenameWorkbook(titleDraft.trim());
                setEditingTitle(false);
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  if (titleDraft.trim()) onRenameWorkbook(titleDraft.trim());
                  setEditingTitle(false);
                }
                if (e.key === 'Escape') setEditingTitle(false);
              }}
              className="px-2 py-0.5 text-sm font-medium bg-white/15 rounded border border-white/40 text-white outline-none max-w-xs"
            />
          ) : (
            <button
              onClick={() => {
                setTitleDraft(workbookName);
                setEditingTitle(true);
              }}
              title="Click to rename workbook"
              className="text-sm font-semibold truncate max-w-[200px] sm:max-w-sm hover:bg-white/10 px-2 py-0.5 rounded"
              style={{ fontFamily: 'var(--font-display)' }}
            >
              {workbookName}
            </button>
          )}
        </div>

        <div className="flex items-center gap-1.5 shrink-0">
          <button
            onClick={onExportXLSX}
            className="hidden sm:inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-medium bg-white/15 hover:bg-white/25 rounded transition-colors whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" />
            Export XLSX
          </button>
          <button
            onClick={onToggleTheme}
            title={theme === 'dark' ? 'Light mode' : 'Dark mode'}
            className="p-1.5 rounded hover:bg-white/15"
          >
            {theme === 'dark' ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
          </button>
          <button
            onClick={() => onOpenModal('shortcuts')}
            title="Keyboard shortcuts"
            className="p-1.5 rounded hover:bg-white/15 hidden sm:inline-flex"
          >
            <Keyboard className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Ribbon Tab strip */}
      <div className="h-8 bg-slate-100 dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 px-2 flex items-end gap-0.5 overflow-x-auto no-scrollbar">
        {tabs.map((t) => {
          const active = t.id === activeTab;
          return (
            <button
              key={t.id}
              onClick={() => {
                onTabChange(t.id);
                setOpenMenu(null);
              }}
              className={`h-7 px-3 text-xs rounded-t transition-colors whitespace-nowrap shrink-0 ${
                active
                  ? 'bg-white dark:bg-slate-950 font-semibold text-excel-700 dark:text-emerald-400 border-x border-t border-slate-200 dark:border-slate-800 -mb-px pb-px'
                  : 'text-slate-600 dark:text-slate-400 hover:text-slate-900 dark:hover:text-slate-100 hover:bg-slate-200/60 dark:hover:bg-slate-800'
              }`}
            >
              {t.label}
            </button>
          );
        })}
      </div>

      {/* Active Ribbon Controls Strip */}
      <div className="relative min-h-[42px] bg-white dark:bg-slate-950 border-b border-slate-200 dark:border-slate-800 px-2 py-1.5 flex items-center gap-0.5 overflow-x-auto no-scrollbar">
        <input
          ref={fileRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) onImportFile(f);
            e.target.value = '';
          }}
        />

        {activeTab === 'home' && (
          <>
            <button onClick={onCut} title="Cut (Ctrl+X)" className={iconBtn()}><Scissors className="w-3.5 h-3.5" /></button>
            <button onClick={onCopy} title="Copy (Ctrl+C)" className={iconBtn()}><Copy className="w-3.5 h-3.5" /></button>
            <button onClick={onPaste} title="Paste (Ctrl+V)" className={iconBtn()}><Clipboard className="w-3.5 h-3.5" /></button>
            {sep}

            {/* Font Family */}
            <select
              value={activeStyle.fontFamily || 'DM Sans'}
              onChange={(e) => onStyleChange({ fontFamily: e.target.value })}
              aria-label="Font family"
              className="h-7 px-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded text-slate-800 dark:text-slate-100 shrink-0"
            >
              {FONT_FAMILIES.map((f) => <option key={f} value={f}>{f}</option>)}
            </select>

            {/* Font Size */}
            <select
              value={activeStyle.fontSize || 12}
              onChange={(e) => onStyleChange({ fontSize: Number(e.target.value) })}
              aria-label="Font size"
              className="h-7 w-14 px-1 text-xs bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded text-slate-800 dark:text-slate-100 shrink-0"
            >
              {FONT_SIZES.map((sz) => <option key={sz} value={sz}>{sz}</option>)}
            </select>

            <button onClick={() => onStyleChange({ bold: !activeStyle.bold })} title="Bold (Ctrl+B)" className={iconBtn(activeStyle.bold)}>
              <Bold className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ italic: !activeStyle.italic })} title="Italic (Ctrl+I)" className={iconBtn(activeStyle.italic)}>
              <Italic className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ underline: !activeStyle.underline })} title="Underline (Ctrl+U)" className={iconBtn(activeStyle.underline)}>
              <Underline className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ strikethrough: !activeStyle.strikethrough })} title="Strikethrough" className={iconBtn(activeStyle.strikethrough)}>
              <Strikethrough className="w-3.5 h-3.5" />
            </button>

            {/* Text Color Picker */}
            <div className="relative shrink-0">
              <button
                onClick={() => setOpenMenu(openMenu === 'fg' ? null : 'fg')}
                title="Font color"
                className={iconBtn()}
              >
                <div className="flex flex-col items-center">
                  <Type className="w-3.5 h-3.5" />
                  <span className="w-3.5 h-0.5 rounded-full" style={{ backgroundColor: activeStyle.color || '#0f172a' }} />
                </div>
              </button>
              {openMenu === 'fg' && (
                <ColorPopover
                  label="Text Color"
                  onPick={(c) => {
                    onStyleChange({ color: c === 'transparent' ? undefined : c });
                    setOpenMenu(null);
                  }}
                  onClose={() => setOpenMenu(null)}
                />
              )}
            </div>

            {/* Fill Color Picker */}
            <div className="relative shrink-0">
              <button
                onClick={() => setOpenMenu(openMenu === 'bg' ? null : 'bg')}
                title="Fill color"
                className={iconBtn()}
              >
                <div className="flex flex-col items-center">
                  <PaintBucket className="w-3.5 h-3.5" />
                  <span className="w-3.5 h-0.5 rounded-full" style={{ backgroundColor: activeStyle.bgColor || '#fde047' }} />
                </div>
              </button>
              {openMenu === 'bg' && (
                <ColorPopover
                  label="Fill Color"
                  onPick={(c) => {
                    onStyleChange({ bgColor: c === 'transparent' ? undefined : c });
                    setOpenMenu(null);
                  }}
                  onClose={() => setOpenMenu(null)}
                />
              )}
            </div>

            {/* Borders Dropdown */}
            <div className="relative shrink-0">
              <button
                onClick={() => setOpenMenu(openMenu === 'borders' ? null : 'borders')}
                title="Borders"
                className={btn()}
              >
                <Grid3x3 className="w-3.5 h-3.5" />
                <ChevronDown className="w-3 h-3" />
              </button>
              {openMenu === 'borders' && (
                <div className="fixed z-50 mt-1 w-40 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-lg py-1 text-xs">
                  {([
                    ['all', 'All Borders'],
                    ['outer', 'Outside Borders'],
                    ['bottom', 'Bottom Border'],
                    ['thickBottom', 'Thick Bottom'],
                    ['none', 'Clear Borders'],
                  ] as const).map(([preset, lbl]) => (
                    <button
                      key={preset}
                      onClick={() => {
                        onApplyBorders(preset);
                        setOpenMenu(null);
                      }}
                      className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
              )}
            </div>

            {sep}

            {/* Alignment */}
            <button onClick={() => onStyleChange({ alignH: 'left' })} title="Align Left" className={iconBtn(activeStyle.alignH === 'left')}>
              <AlignLeft className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ alignH: 'center' })} title="Align Center" className={iconBtn(activeStyle.alignH === 'center')}>
              <AlignCenter className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ alignH: 'right' })} title="Align Right" className={iconBtn(activeStyle.alignH === 'right')}>
              <AlignRight className="w-3.5 h-3.5" />
            </button>
            <button onClick={() => onStyleChange({ wrap: !activeStyle.wrap })} title="Wrap Text" className={iconBtn(activeStyle.wrap)}>
              <WrapText className="w-3.5 h-3.5" />
            </button>
            <button onClick={onToggleMerge} title="Merge / Unmerge Cells" className={btn(isMerged)}>
              <Merge className="w-3.5 h-3.5" />
              <span className="hidden lg:inline">{isMerged ? 'Unmerge' : 'Merge'}</span>
            </button>

            {sep}

            {/* Number format */}
            <select
              value={activeStyle.numFormat || 'general'}
              onChange={(e) => onStyleChange({ numFormat: e.target.value as NumFormatType })}
              aria-label="Number format"
              className="h-7 px-1.5 text-xs bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded text-slate-800 dark:text-slate-100 shrink-0"
            >
              {NUM_FORMATS.map((nf) => <option key={nf.value} value={nf.value}>{nf.label}</option>)}
            </select>
            <button
              onClick={() => onStyleChange({ numFormat: 'currency', decimals: 2 })}
              title="Currency format"
              className={iconBtn(activeStyle.numFormat === 'currency')}
            >
              $
            </button>
            <button
              onClick={() => onStyleChange({ numFormat: 'percent', decimals: 1 })}
              title="Percent format"
              className={iconBtn(activeStyle.numFormat === 'percent')}
            >
              %
            </button>
            <button
              onClick={() => onStyleChange({ decimals: Math.max(0, (activeStyle.decimals ?? 2) - 1) })}
              title="Decrease decimals"
              className={iconBtn()}
            >
              <span className="text-[10px] font-mono">.0-</span>
            </button>
            <button
              onClick={() => onStyleChange({ decimals: Math.min(8, (activeStyle.decimals ?? 2) + 1) })}
              title="Increase decimals"
              className={iconBtn()}
            >
              <span className="text-[10px] font-mono">.0+</span>
            </button>
            <button onClick={() => onOpenModal('customFormat')} title="Custom Number Format" className={btn()}>
              <Palette className="w-3.5 h-3.5" />
              <span className="hidden xl:inline">Custom</span>
            </button>

            {sep}

            <button onClick={() => onOpenModal('conditionalFormatting')} className={btn()}>
              <Sparkles className="w-3.5 h-3.5 text-amber-600" />
              Conditional
            </button>
            <button onClick={() => onOpenModal('formatTable')} className={btn()}>
              <Table2 className="w-3.5 h-3.5 text-excel-700" />
              Table
            </button>
            <button onClick={() => onInsertQuickFormula('SUM')} title="AutoSum" className={btn()}>
              <Calculator className="w-3.5 h-3.5" />
              AutoSum
            </button>
            <button onClick={() => onOpenModal('findReplace')} title="Find & Replace (Ctrl+F)" className={btn()}>
              <Search className="w-3.5 h-3.5" />
              Find
            </button>
            <button onClick={() => onClearCells('contents')} title="Clear cell contents" className={iconBtn()}>
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </>
        )}

        {activeTab === 'insert' && (
          <>
            <button onClick={() => onOpenModal('insertChart')} className={btn()}>
              <BarChart3 className="w-3.5 h-3.5 text-excel-700" /> Insert Chart
            </button>
            <button onClick={() => onOpenModal('pivotTable')} className={btn()}>
              <PieChart className="w-3.5 h-3.5 text-blue-600" /> Pivot Table
            </button>
            <button onClick={() => onOpenModal('formatTable')} className={btn()}>
              <Table2 className="w-3.5 h-3.5 text-emerald-700" /> Format as Table
            </button>
            {sep}
            <button onClick={() => onInsertRowCol('rowAbove')} className={btn()}>Row Above</button>
            <button onClick={() => onInsertRowCol('rowBelow')} className={btn()}>Row Below</button>
            <button onClick={() => onInsertRowCol('colLeft')} className={btn()}>Column Left</button>
            <button onClick={() => onInsertRowCol('colRight')} className={btn()}>Column Right</button>
            <button onClick={() => onInsertRowCol('delRow')} className={btn()}>Delete Row</button>
            <button onClick={() => onInsertRowCol('delCol')} className={btn()}>Delete Col</button>
            {sep}
            <button onClick={() => onOpenModal('hyperlink')} className={btn()}>
              <Link2 className="w-3.5 h-3.5" /> Hyperlink
            </button>
            <button onClick={() => onOpenModal('comment')} className={btn()}>
              <MessageSquare className="w-3.5 h-3.5" /> Comment / Note
            </button>
            <button onClick={() => onOpenModal('functionPicker')} className={btn()}>
              <FunctionSquare className="w-3.5 h-3.5" /> Function
            </button>
          </>
        )}

        {activeTab === 'formulas' && (
          <>
            <button onClick={() => onOpenModal('functionPicker')} className={btn(true)}>
              <FunctionSquare className="w-3.5 h-3.5" /> Insert Function (115+)
            </button>
            {sep}
            {['SUM', 'AVERAGE', 'COUNT', 'MIN', 'MAX', 'IF', 'SUMIF', 'COUNTIF', 'VLOOKUP', 'XLOOKUP'].map((fn) => (
              <button key={fn} onClick={() => onInsertQuickFormula(fn)} className={btn()}>
                <span className="font-mono">{fn}</span>
              </button>
            ))}
            {sep}
            <button onClick={() => onOpenModal('namedRanges')} className={btn()}>
              <BookOpen className="w-3.5 h-3.5" /> Name Manager
            </button>
          </>
        )}

        {activeTab === 'data' && (
          <>
            <button onClick={() => onQuickSort('asc')} className={btn()}>
              <ArrowDownAZ className="w-3.5 h-3.5" /> Sort A–Z
            </button>
            <button onClick={() => onQuickSort('desc')} className={btn()}>
              <ArrowUpZA className="w-3.5 h-3.5" /> Sort Z–A
            </button>
            <button onClick={() => onOpenModal('sort')} className={btn()}>
              Custom Sort
            </button>
            <button onClick={onToggleFilter} className={btn(Boolean(sheet.filter))}>
              <Filter className="w-3.5 h-3.5" /> {sheet.filter ? 'Clear Filter' : 'Filter'}
            </button>
            {sep}
            <button onClick={() => onOpenModal('removeDuplicates')} className={btn()}>
              <SplitSquareVertical className="w-3.5 h-3.5" /> Remove Duplicates
            </button>
            <button onClick={() => onOpenModal('textToColumns')} className={btn()}>
              <Columns3 className="w-3.5 h-3.5" /> Text to Columns
            </button>
            <button onClick={() => onOpenModal('dataValidation')} className={btn()}>
              <ShieldCheck className="w-3.5 h-3.5" /> Data Validation
            </button>
            <button onClick={() => onOpenModal('subtotals')} className={btn()}>
              <Calculator className="w-3.5 h-3.5" /> Subtotals
            </button>
            <button onClick={() => onOpenModal('groupOutline')} className={btn()}>
              <Group className="w-3.5 h-3.5" /> Group &amp; Outline
            </button>
          </>
        )}

        {activeTab === 'review' && (
          <>
            <button onClick={() => onOpenModal('comment')} className={btn()}>
              <MessageSquare className="w-3.5 h-3.5" /> Add / Edit Comment
            </button>
            <button onClick={() => onOpenModal('findReplace')} className={btn()}>
              <Search className="w-3.5 h-3.5" /> Find &amp; Replace
            </button>
            {sep}
            <button onClick={() => onOpenModal('protectSheet')} className={btn(sheet.protected)}>
              <Lock className="w-3.5 h-3.5" /> {sheet.protected ? 'Sheet Protected' : 'Protect Sheet'}
            </button>
            <button onClick={() => onOpenModal('protectWorkbook')} className={btn()}>
              <ShieldCheck className="w-3.5 h-3.5" /> Protect Workbook
            </button>
            {sep}
            <button onClick={() => onOpenModal('aboutCompat')} className={btn()}>
              <Info className="w-3.5 h-3.5" /> Compatibility Notes
            </button>
          </>
        )}

        {activeTab === 'view' && (
          <>
            <button onClick={() => onOpenModal('freezePanes')} className={btn(sheet.frozenRows > 0 || sheet.frozenCols > 0)}>
              <Snowflake className="w-3.5 h-3.5" /> Freeze Panes
            </button>
            <button onClick={onToggleGridlines} className={btn(sheet.showGridlines)}>
              <Grid3x3 className="w-3.5 h-3.5" /> Gridlines
            </button>
            <button onClick={onToggleHeadings} className={btn(sheet.showHeadings)}>
              Headings
            </button>
            {sep}
            <button onClick={() => onHideSelection('row')} className={btn()}>
              <EyeOff className="w-3.5 h-3.5" /> Hide Row
            </button>
            <button onClick={() => onHideSelection('col')} className={btn()}>
              <EyeOff className="w-3.5 h-3.5" /> Hide Column
            </button>
            <button onClick={onUnhideAll} className={btn()}>
              <Eye className="w-3.5 h-3.5" /> Unhide All
            </button>
            <button onClick={onAutoFitCol} className={btn()}>
              AutoFit Column
            </button>
            {sep}
            <button onClick={() => onOpenModal('printPreview')} className={btn()}>
              <Printer className="w-3.5 h-3.5" /> Print Preview
            </button>
            <button onClick={onToggleTheme} className={btn()}>
              {theme === 'dark' ? <Sun className="w-3.5 h-3.5" /> : <Moon className="w-3.5 h-3.5" />}
              {theme === 'dark' ? 'Light Mode' : 'Dark Mode'}
            </button>
          </>
        )}

        {activeTab === 'file' && (
          <>
            <button onClick={onSave} title="Save workbook (Ctrl+S)" className={btn(true)}>
              <Save className="w-3.5 h-3.5" /> Save (Ctrl+S)
            </button>
            <button onClick={onSaveAs} title="Save workbook as copy or file (Ctrl+Shift+S)" className={btn()}>
              <SaveAll className="w-3.5 h-3.5 text-excel-700" /> Save As...
            </button>
            {sep}
            <button onClick={onGoHome} className={btn()}>
              <FileSpreadsheet className="w-3.5 h-3.5" /> Home / Workbooks
            </button>
            <button onClick={() => fileRef.current?.click()} className={btn()}>
              <FolderOpen className="w-3.5 h-3.5 text-excel-700" /> Import XLSX / XLS / CSV
            </button>
            {sep}
            <button onClick={onExportXLSX} className={btn()}>
              <Download className="w-3.5 h-3.5" /> Export XLSX (with formulas)
            </button>
            <button onClick={onExportCSV} className={btn()}>
              <FileDown className="w-3.5 h-3.5" /> Export CSV
            </button>
            <button onClick={() => onOpenModal('printPreview')} className={btn()}>
              <Printer className="w-3.5 h-3.5" /> Print / Save PDF
            </button>
            {sep}
            <button onClick={() => onClearCells('formats')} className={btn()}>
              Clear Formatting
            </button>
            <button onClick={() => onOpenModal('aboutCompat')} className={btn()}>
              <Info className="w-3.5 h-3.5" /> Feature Support
            </button>
          </>
        )}
      </div>
    </div>
  );
};

function ColorPopover({
  label,
  onPick,
  onClose,
}: {
  label: string;
  onPick: (c: string) => void;
  onClose: () => void;
}) {
  return (
    <>
      <div className="fixed inset-0 z-40" onClick={onClose} />
      <div className="fixed z-50 mt-1 p-2.5 w-48 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-lg">
        <p className="text-[11px] font-medium text-slate-500 mb-2">{label}</p>
        <div className="grid grid-cols-5 gap-1.5">
          {SWATCHES.map((c) => (
            <button
              key={c}
              onClick={() => onPick(c)}
              title={c === 'transparent' ? 'No Fill' : c}
              className="w-6 h-6 rounded border border-slate-300 dark:border-slate-600 hover:scale-110 transition-transform"
              style={{
                background:
                  c === 'transparent'
                    ? 'linear-gradient(135deg, #fff 45%, #ef4444 45%, #ef4444 55%, #fff 55%)'
                    : c,
              }}
            />
          ))}
        </div>
      </div>
    </>
  );
}
