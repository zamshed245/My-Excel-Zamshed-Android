import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type {
  ActiveModal,
  CellData,
  CellStyle,
  ChartConfig,
  ConditionalRule,
  PageSetup,
  RibbonTab,
  SelectionState,
  SheetData,
  TableTheme,
  ValidationRule,
  WorkbookData,
} from './spreadsheet/types';
import { getSelectionStats, WorkbookEvaluator } from './spreadsheet/formulaEngine';
import {
  addrToRC,
  cellKey,
  colToLetter,
  createEmptySheet,
  formatRange,
  generateId,
  parseRange,
  parseUserInput,
  setCellValueImmutable,
  shiftFormula,
} from './spreadsheet/utils';
import {
  clearRecoverySnapshot,
  loadRecoverySnapshot,
  loadTheme,
  loadWorkbooks,
  saveRecoverySnapshot,
  saveTheme,
  saveWorkbooks,
} from './spreadsheet/storage';
import { createBlankWorkbook, TEMPLATES } from './spreadsheet/templates';
import { exportSheetCSV, exportWorkbookJSON, exportWorkbookXLSX, importSpreadsheetFile } from './spreadsheet/fileIO';
import { HomeScreen } from './components/HomeScreen';
import { Toolbar } from './components/Toolbar';
import { FormulaBar } from './components/FormulaBar';
import { Grid } from './components/Grid';
import { SheetTabs } from './components/SheetTabs';
import { ToolModals } from './components/ToolModals';

interface ClipboardData {
  cells: { dr: number; dc: number; cell: CellData }[];
  rows: number;
  cols: number;
  cut: boolean;
  srcR1: number;
  srcC1: number;
  srcSheetId: string;
}

export default function App() {
  const [workbooks, setWorkbooks] = useState<WorkbookData[]>(() => loadWorkbooks());
  const [openWorkbookId, setOpenWorkbookId] = useState<string | null>(() => {
    const initial = loadWorkbooks();
    return initial[0]?.id ?? null;
  });
  const [theme, setTheme] = useState<'light' | 'dark'>(() => loadTheme());
  const [activeTab, setActiveTab] = useState<RibbonTab>('home');
  const [zoom, setZoom] = useState(100);
  const [activeModal, setActiveModal] = useState<ActiveModal>(null);
  const [editingChartId, setEditingChartId] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [recovery, setRecovery] = useState<{ wb: WorkbookData; savedAt: number } | null>(() => loadRecoverySnapshot());

  // Undo/Redo stacks per session
  const [undoStack, setUndoStack] = useState<WorkbookData[]>([]);
  const [redoStack, setRedoStack] = useState<WorkbookData[]>([]);

  const [selection, setSelection] = useState<SelectionState>({
    active: { r: 0, c: 0 },
    anchor: { r: 0, c: 0 },
    range: { r1: 0, c1: 0, r2: 0, c2: 0 },
  });
  const [editing, setEditing] = useState<{ r: number; c: number; value: string } | null>(null);
  const [clipboard, setClipboard] = useState<ClipboardData | null>(null);
  const toastTimer = useRef<number | null>(null);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    if (toastTimer.current) window.clearTimeout(toastTimer.current);
    toastTimer.current = window.setTimeout(() => setToast(null), 2600);
  }, []);

  // Sync dark mode class on <html>
  useEffect(() => {
    document.documentElement.classList.toggle('dark', theme === 'dark');
    saveTheme(theme);
  }, [theme]);

  // Persist workbooks offline automatically
  useEffect(() => {
    saveWorkbooks(workbooks);
  }, [workbooks]);

  const activeWorkbook = useMemo(
    () => workbooks.find((w) => w.id === openWorkbookId) || null,
    [workbooks, openWorkbookId]
  );

  const activeSheet = useMemo(() => {
    if (!activeWorkbook) return null;
    return (
      activeWorkbook.sheets.find((s) => s.id === activeWorkbook.activeSheetId) ||
      activeWorkbook.sheets[0]
    );
  }, [activeWorkbook]);

  // Crash recovery snapshot every change (debounced)
  useEffect(() => {
    if (!activeWorkbook) return;
    const t = window.setTimeout(() => {
      saveRecoverySnapshot(activeWorkbook);
    }, 1500);
    return () => window.clearTimeout(t);
  }, [activeWorkbook]);

  const evaluator = useMemo(
    () => new WorkbookEvaluator(activeWorkbook || createBlankWorkbook()),
    [activeWorkbook]
  );

  const commitWorkbook = useCallback(
    (updater: (wb: WorkbookData) => WorkbookData, recordUndo = true) => {
      setWorkbooks((prev) =>
        prev.map((w) => {
          if (w.id !== openWorkbookId) return w;
          if (recordUndo) {
            setUndoStack((u) => [...u.slice(-39), w]);
            setRedoStack([]);
          }
          const next = updater(w);
          return { ...next, updatedAt: Date.now() };
        })
      );
    },
    [openWorkbookId]
  );

  const updateActiveSheet = useCallback(
    (updater: (sh: SheetData) => SheetData, recordUndo = true) => {
      commitWorkbook(
        (wb) => ({
          ...wb,
          sheets: wb.sheets.map((s) => (s.id === wb.activeSheetId ? updater(s) : s)),
        }),
        recordUndo
      );
    },
    [commitWorkbook]
  );

  const handleUndo = useCallback(() => {
    if (!undoStack.length || !activeWorkbook) return;
    const prev = undoStack[undoStack.length - 1];
    setUndoStack((u) => u.slice(0, -1));
    setRedoStack((r) => [...r, activeWorkbook]);
    setWorkbooks((list) => list.map((w) => (w.id === activeWorkbook.id ? prev : w)));
    setEditing(null);
  }, [undoStack, activeWorkbook]);

  const handleRedo = useCallback(() => {
    if (!redoStack.length || !activeWorkbook) return;
    const next = redoStack[redoStack.length - 1];
    setRedoStack((r) => r.slice(0, -1));
    setUndoStack((u) => [...u, activeWorkbook]);
    setWorkbooks((list) => list.map((w) => (w.id === activeWorkbook.id ? next : w)));
    setEditing(null);
  }, [redoStack, activeWorkbook]);

  const startEdit = useCallback(
    (r: number, c: number, initialValue?: string) => {
      if (!activeSheet) return;
      if (activeSheet.protected) {
        showToast('This sheet is protected. Unlock it from the Review tab.');
        return;
      }
      const existing = activeSheet.cells[cellKey(r, c)]?.raw;
      setEditing({
        r,
        c,
        value: initialValue !== undefined ? initialValue : existing !== null && existing !== undefined ? String(existing) : '',
      });
    },
    [activeSheet, showToast]
  );

  const commitEdit = useCallback(
    (moveDir: 'down' | 'right' | 'none' = 'down') => {
      if (!editing || !activeSheet) return;
      const { r, c, value } = editing;
      const parsed = parseUserInput(value);

      // Data validation check
      const rule = activeSheet.cells[cellKey(r, c)]?.validation;
      if (rule && parsed !== null && !(typeof parsed === 'string' && parsed.startsWith('='))) {
        if (rule.type === 'list') {
          const opts = rule.value1.split(',').map((s) => s.trim()).filter(Boolean);
          if (opts.length && !opts.includes(String(parsed))) {
            showToast(rule.errorMessage || `Value must be one of: ${opts.join(', ')}`);
            setEditing(null);
            return;
          }
        } else if (rule.type === 'number') {
          const num = Number(parsed);
          const v1 = Number(rule.value1);
          const v2 = Number(rule.value2);
          let ok = !Number.isNaN(num);
          if (ok && rule.operator === 'between') ok = num >= v1 && num <= v2;
          if (ok && rule.operator === 'gt') ok = num > v1;
          if (ok && rule.operator === 'gte') ok = num >= v1;
          if (ok && rule.operator === 'lt') ok = num < v1;
          if (ok && rule.operator === 'lte') ok = num <= v1;
          if (ok && rule.operator === 'eq') ok = num === v1;
          if (!ok) {
            showToast(rule.errorMessage || `Invalid number for validation rule.`);
            setEditing(null);
            return;
          }
        } else if (rule.type === 'textLength') {
          const len = String(parsed).length;
          const v1 = Number(rule.value1);
          const v2 = Number(rule.value2);
          let ok = true;
          if (rule.operator === 'between') ok = len >= v1 && len <= v2;
          if (rule.operator === 'gt') ok = len > v1;
          if (rule.operator === 'lt') ok = len < v1;
          if (!ok) {
            showToast(`Text length does not meet validation rule.`);
            setEditing(null);
            return;
          }
        }
      }

      updateActiveSheet((sh) => setCellValueImmutable(sh, r, c, parsed));
      setEditing(null);

      if (moveDir === 'down') {
        const nr = Math.min(activeSheet.rowCount - 1, r + 1);
        setSelection({ active: { r: nr, c }, anchor: { r: nr, c }, range: { r1: nr, c1: c, r2: nr, c2: c } });
      } else if (moveDir === 'right') {
        const nc = Math.min(activeSheet.colCount - 1, c + 1);
        setSelection({ active: { r, c: nc }, anchor: { r, c: nc }, range: { r1: r, c1: nc, r2: r, c2: nc } });
      }
    },
    [editing, activeSheet, updateActiveSheet, showToast]
  );

  const handleStyleChange = useCallback(
    (patch: Partial<CellStyle>) => {
      if (!activeSheet || activeSheet.protected) return;
      const { r1, c1, r2, c2 } = selection.range;
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const k = cellKey(r, c);
            const cur = nextCells[k] || { raw: null };
            nextCells[k] = { ...cur, style: { ...cur.style, ...patch } };
          }
        }
        return { ...sh, cells: nextCells };
      });
    },
    [activeSheet, selection.range, updateActiveSheet]
  );

  const handleApplyBorders = useCallback(
    (preset: 'all' | 'outer' | 'bottom' | 'thickBottom' | 'none') => {
      if (!activeSheet || activeSheet.protected) return;
      const { r1, c1, r2, c2 } = selection.range;
      const thin = { style: 'thin' as const, color: '#475569' };
      const thick = { style: 'medium' as const, color: '#0f172a' };
      const none = { style: 'none' as const, color: 'transparent' };
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const k = cellKey(r, c);
            const cur = nextCells[k] || { raw: null };
            const s: CellStyle = { ...cur.style };
            if (preset === 'none') {
              s.borderTop = none; s.borderRight = none; s.borderBottom = none; s.borderLeft = none;
            } else if (preset === 'all') {
              s.borderTop = thin; s.borderRight = thin; s.borderBottom = thin; s.borderLeft = thin;
            } else if (preset === 'outer') {
              if (r === r1) s.borderTop = thin;
              if (r === r2) s.borderBottom = thin;
              if (c === c1) s.borderLeft = thin;
              if (c === c2) s.borderRight = thin;
            } else if (preset === 'bottom') {
              if (r === r2) s.borderBottom = thin;
            } else if (preset === 'thickBottom') {
              if (r === r2) s.borderBottom = thick;
            }
            nextCells[k] = { ...cur, style: s };
          }
        }
        return { ...sh, cells: nextCells };
      });
    },
    [activeSheet, selection.range, updateActiveSheet]
  );

  const handleToggleMerge = useCallback(() => {
    if (!activeSheet || activeSheet.protected) return;
    const { r1, c1, r2, c2 } = selection.range;
    updateActiveSheet((sh) => {
      const overlap = sh.merges.findIndex(
        (m) => !(m.r2 < r1 || m.r1 > r2 || m.c2 < c1 || m.c1 > c2)
      );
      if (overlap >= 0) {
        return { ...sh, merges: sh.merges.filter((_, i) => i !== overlap) };
      }
      if (r1 === r2 && c1 === c2) return sh;
      return { ...sh, merges: [...sh.merges, { r1, c1, r2, c2 }] };
    });
  }, [activeSheet, selection.range, updateActiveSheet]);

  const handleCopy = useCallback(
    (cut = false) => {
      if (!activeSheet) return;
      const { r1, c1, r2, c2 } = selection.range;
      const cells: ClipboardData['cells'] = [];
      const tsvLines: string[] = [];
      for (let r = r1; r <= r2; r++) {
        const line: string[] = [];
        for (let c = c1; c <= c2; c++) {
          const cd = activeSheet.cells[cellKey(r, c)];
          if (cd) cells.push({ dr: r - r1, dc: c - c1, cell: structuredClone(cd) });
          const val = evaluator.getCellValue(activeSheet.id, r, c);
          line.push(val === null ? '' : String(val));
        }
        tsvLines.push(line.join('\t'));
      }
      setClipboard({ cells, rows: r2 - r1 + 1, cols: c2 - c1 + 1, cut, srcR1: r1, srcC1: c1, srcSheetId: activeSheet.id });
      navigator.clipboard?.writeText(tsvLines.join('\n')).catch(() => {});
      showToast(cut ? 'Cut to clipboard' : 'Copied selection');
    },
    [activeSheet, selection.range, evaluator, showToast]
  );

  const handlePaste = useCallback(() => {
    if (!activeSheet || activeSheet.protected || !clipboard) return;
    const dstR = selection.active.r;
    const dstC = selection.active.c;
    const shiftR = dstR - clipboard.srcR1;
    const shiftC = dstC - clipboard.srcC1;
    updateActiveSheet((sh) => {
      const nextCells = { ...sh.cells };
      if (clipboard.cut && clipboard.srcSheetId === sh.id) {
        for (let r = clipboard.srcR1; r < clipboard.srcR1 + clipboard.rows; r++) {
          for (let c = clipboard.srcC1; c < clipboard.srcC1 + clipboard.cols; c++) {
            delete nextCells[cellKey(r, c)];
          }
        }
      }
      for (const item of clipboard.cells) {
        const tr = dstR + item.dr;
        const tc = dstC + item.dc;
        const cloned = structuredClone(item.cell);
        if (typeof cloned.raw === 'string' && cloned.raw.startsWith('=')) {
          cloned.raw = shiftFormula(cloned.raw, shiftR, shiftC);
        }
        nextCells[cellKey(tr, tc)] = cloned;
      }
      return { ...sh, cells: nextCells };
    });
    if (clipboard.cut) setClipboard(null);
  }, [activeSheet, clipboard, selection.active, updateActiveSheet]);

  const handleClearCells = useCallback(
    (mode: 'contents' | 'formats' | 'all') => {
      if (!activeSheet || activeSheet.protected) return;
      const { r1, c1, r2, c2 } = selection.range;
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const k = cellKey(r, c);
            const cur = nextCells[k];
            if (!cur) continue;
            if (mode === 'all') delete nextCells[k];
            else if (mode === 'contents') nextCells[k] = { ...cur, raw: null };
            else if (mode === 'formats') nextCells[k] = { ...cur, style: undefined };
          }
        }
        return { ...sh, cells: nextCells };
      });
    },
    [activeSheet, selection.range, updateActiveSheet]
  );

  // Fill handle auto-fill (with linear numeric sequence detection & relative formula shifting)
  const handleFillRange = useCallback(
    (sr1: number, sc1: number, sr2: number, sc2: number, dr1: number, dc1: number, dr2: number, dc2: number) => {
      if (!activeSheet || activeSheet.protected) return;
      if (sr2 === dr2 && sc2 === dc2) return;
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        const sRows = sr2 - sr1 + 1;
        const sCols = sc2 - sc1 + 1;

        for (let r = dr1; r <= dr2; r++) {
          for (let c = dc1; c <= dc2; c++) {
            if (r >= sr1 && r <= sr2 && c >= sc1 && c <= sc2) continue;
            const srcR = sr1 + ((r - sr1) % sRows);
            const srcC = sc1 + ((c - sc1) % sCols);
            const src = sh.cells[cellKey(srcR, srcC)];
            if (!src) continue;
            const cloned = structuredClone(src);
            if (typeof src.raw === 'string' && src.raw.startsWith('=')) {
              cloned.raw = shiftFormula(src.raw, r - srcR, c - srcC);
            } else if (typeof src.raw === 'number' && sRows >= 2 && r > sr2 && c >= sc1 && c <= sc2) {
              const a = sh.cells[cellKey(sr1, c)]?.raw;
              const b = sh.cells[cellKey(sr1 + 1, c)]?.raw;
              if (typeof a === 'number' && typeof b === 'number') {
                cloned.raw = a + (b - a) * (r - sr1);
              }
            }
            nextCells[cellKey(r, c)] = cloned;
          }
        }
        return { ...sh, cells: nextCells };
      });
    },
    [activeSheet, updateActiveSheet]
  );

  const handleSave = useCallback(() => {
    if (!activeWorkbook) return;
    if (editing && activeSheet && !activeSheet.protected) {
      const { r, c, value } = editing;
      const parsed = parseUserInput(value);
      const nextWb: WorkbookData = {
        ...activeWorkbook,
        updatedAt: Date.now(),
        sheets: activeWorkbook.sheets.map((s) =>
          s.id === activeSheet.id ? setCellValueImmutable(s, r, c, parsed) : s
        ),
      };
      const nextList = workbooks.map((w) => (w.id === activeWorkbook.id ? nextWb : w));
      setWorkbooks(nextList);
      const ok = saveWorkbooks(nextList);
      saveRecoverySnapshot(nextWb);
      setEditing(null);
      showToast(ok ? `Saved "${nextWb.name}"` : 'Could not save to local storage (storage full)');
      return;
    }
    const nextWb: WorkbookData = { ...activeWorkbook, updatedAt: Date.now() };
    const nextList = workbooks.map((w) => (w.id === activeWorkbook.id ? nextWb : w));
    setWorkbooks(nextList);
    const ok = saveWorkbooks(nextList);
    saveRecoverySnapshot(nextWb);
    const timeStr = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    showToast(ok ? `Saved "${nextWb.name}" at ${timeStr}` : 'Could not save to local storage (storage full)');
  }, [activeWorkbook, activeSheet, editing, workbooks, showToast]);

  const handleSaveAs = useCallback(
    (name: string, format: 'local' | 'xlsx' | 'csv' | 'json') => {
      if (!activeWorkbook || !activeSheet) return;
      const cleanName = name.trim() || activeWorkbook.name;
      if (format === 'local') {
        const copy: WorkbookData = {
          ...structuredClone(activeWorkbook),
          id: generateId('wb'),
          name: cleanName,
          createdAt: Date.now(),
          updatedAt: Date.now(),
        };
        const nextList = [copy, ...workbooks];
        setWorkbooks(nextList);
        saveWorkbooks(nextList);
        setOpenWorkbookId(copy.id);
        setUndoStack([]);
        setRedoStack([]);
        showToast(`Saved copy as "${cleanName}"`);
      } else if (format === 'xlsx') {
        exportWorkbookXLSX(activeWorkbook, cleanName);
        showToast(`Saved "${cleanName}.xlsx"`);
      } else if (format === 'csv') {
        exportSheetCSV(activeWorkbook, activeSheet.id, cleanName);
        showToast(`Saved "${cleanName}.csv"`);
      } else if (format === 'json') {
        exportWorkbookJSON(activeWorkbook, cleanName);
        showToast(`Saved backup "${cleanName}.json"`);
      }
    },
    [activeWorkbook, activeSheet, workbooks, showToast]
  );

  // Global keyboard shortcuts when editor workspace is open
  useEffect(() => {
    if (!activeSheet || activeModal) return;
    const onKeyDown = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement;
      if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.tagName === 'SELECT')) {
        return;
      }
      if (editing) return;

      const meta = e.ctrlKey || e.metaKey;
      if (meta && e.key.toLowerCase() === 'z') { e.preventDefault(); handleUndo(); return; }
      if (meta && e.key.toLowerCase() === 'y') { e.preventDefault(); handleRedo(); return; }
      if (meta && e.key.toLowerCase() === 'c') { e.preventDefault(); handleCopy(false); return; }
      if (meta && e.key.toLowerCase() === 'x') { e.preventDefault(); handleCopy(true); return; }
      if (meta && e.key.toLowerCase() === 'v') { e.preventDefault(); handlePaste(); return; }
      if (meta && e.key.toLowerCase() === 'b') {
        e.preventDefault();
        const cur = activeSheet.cells[cellKey(selection.active.r, selection.active.c)]?.style?.bold;
        handleStyleChange({ bold: !cur });
        return;
      }
      if (meta && e.key.toLowerCase() === 'i') {
        e.preventDefault();
        const cur = activeSheet.cells[cellKey(selection.active.r, selection.active.c)]?.style?.italic;
        handleStyleChange({ italic: !cur });
        return;
      }
      if (meta && e.key.toLowerCase() === 'u') {
        e.preventDefault();
        const cur = activeSheet.cells[cellKey(selection.active.r, selection.active.c)]?.style?.underline;
        handleStyleChange({ underline: !cur });
        return;
      }
      if (meta && e.key.toLowerCase() === 'f') { e.preventDefault(); setActiveModal('findReplace'); return; }
      if (meta && e.shiftKey && e.key.toLowerCase() === 's') { e.preventDefault(); setActiveModal('saveAs'); return; }
      if (meta && e.key.toLowerCase() === 's') { e.preventDefault(); handleSave(); return; }
      if (e.key === 'F12') { e.preventDefault(); setActiveModal('saveAs'); return; }

      const { r, c } = selection.active;
      const move = (nr: number, nc: number) => {
        const cr = Math.max(0, Math.min(activeSheet.rowCount - 1, nr));
        const cc = Math.max(0, Math.min(activeSheet.colCount - 1, nc));
        if (e.shiftKey) {
          setSelection({
            active: selection.active,
            anchor: selection.anchor,
            range: {
              r1: Math.min(selection.anchor.r, cr),
              c1: Math.min(selection.anchor.c, cc),
              r2: Math.max(selection.anchor.r, cr),
              c2: Math.max(selection.anchor.c, cc),
            },
          });
        } else {
          setSelection({ active: { r: cr, c: cc }, anchor: { r: cr, c: cc }, range: { r1: cr, c1: cc, r2: cr, c2: cc } });
        }
      };

      if (e.key === 'ArrowDown') { e.preventDefault(); move(r + 1, c); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); move(r - 1, c); }
      else if (e.key === 'ArrowRight' || e.key === 'Tab') { e.preventDefault(); move(r, c + 1); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); move(r, c - 1); }
      else if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); startEdit(r, c); }
      else if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); handleClearCells('contents'); }
      else if (e.key.length === 1 && !meta && !e.altKey) {
        e.preventDefault();
        startEdit(r, c, e.key);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [activeSheet, activeModal, editing, selection, handleUndo, handleRedo, handleCopy, handlePaste, handleStyleChange, handleClearCells, startEdit, handleSave]);

  // Row / Column Insert & Delete
  const handleInsertRowCol = useCallback(
    (kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol') => {
      if (!activeSheet || activeSheet.protected) return;
      const { r, c } = selection.active;
      updateActiveSheet((sh) => {
        const nextCells: Record<string, CellData> = {};
        for (const [k, cell] of Object.entries(sh.cells)) {
          const [rr, cc] = k.split(',').map(Number);
          if (kind === 'rowAbove') nextCells[cellKey(rr >= r ? rr + 1 : rr, cc)] = cell;
          else if (kind === 'rowBelow') nextCells[cellKey(rr > r ? rr + 1 : rr, cc)] = cell;
          else if (kind === 'colLeft') nextCells[cellKey(rr, cc >= c ? cc + 1 : cc)] = cell;
          else if (kind === 'colRight') nextCells[cellKey(rr, cc > c ? cc + 1 : cc)] = cell;
          else if (kind === 'delRow') {
            if (rr === r) continue;
            nextCells[cellKey(rr > r ? rr - 1 : rr, cc)] = cell;
          } else if (kind === 'delCol') {
            if (cc === c) continue;
            nextCells[cellKey(rr, cc > c ? cc - 1 : cc)] = cell;
          }
        }
        return { ...sh, cells: nextCells };
      });
    },
    [activeSheet, selection.active, updateActiveSheet]
  );

  // Quick formula insertion (AutoSum / Formulas ribbon)
  const handleInsertQuickFormula = useCallback(
    (fn: string) => {
      if (!activeSheet) return;
      const { r1, c1, r2, c2 } = selection.range;
      if (r1 !== r2 || c1 !== c2) {
        const rng = formatRange(r1, c1, r2, c2);
        const formula = `=${fn}(${rng})`;
        const targetR = r2 + 1;
        updateActiveSheet((sh) => setCellValueImmutable(sh, targetR, c1, formula));
        setSelection({ active: { r: targetR, c: c1 }, anchor: { r: targetR, c: c1 }, range: { r1: targetR, c1, r2: targetR, c2: c1 } });
      } else {
        // Auto-detect contiguous numeric block above for SUM/AVG/etc.
        if (['SUM', 'AVERAGE', 'COUNT', 'MIN', 'MAX'].includes(fn) && selection.active.r > 0) {
          let top = selection.active.r - 1;
          while (top >= 0 && typeof evaluator.getCellValue(activeSheet.id, top, selection.active.c) === 'number') {
            top--;
          }
          if (top < selection.active.r - 1) {
            const rng = formatRange(top + 1, selection.active.c, selection.active.r - 1, selection.active.c);
            startEdit(selection.active.r, selection.active.c, `=${fn}(${rng})`);
            return;
          }
        }
        startEdit(selection.active.r, selection.active.c, `=${fn}(`);
      }
    },
    [activeSheet, selection, evaluator, updateActiveSheet, startEdit]
  );

  // Sort handler
  const handleSortCustom = useCallback(
    (col: number, dir: 'asc' | 'desc', hasHeader: boolean) => {
      if (!activeSheet || activeSheet.protected) return;
      const { r1, c1, r2, c2 } = selection.range;
      const dataStart = hasHeader ? r1 + 1 : r1;
      if (dataStart >= r2) return;
      const rowData: { origR: number; key: unknown; cells: (CellData | undefined)[] }[] = [];
      for (let r = dataStart; r <= r2; r++) {
        const cells: (CellData | undefined)[] = [];
        for (let c = c1; c <= c2; c++) cells.push(activeSheet.cells[cellKey(r, c)]);
        rowData.push({ origR: r, key: evaluator.getCellValue(activeSheet.id, r, col), cells });
      }
      rowData.sort((a, b) => {
        const av = a.key; const bv = b.key;
        if (typeof av === 'number' && typeof bv === 'number') return dir === 'asc' ? av - bv : bv - av;
        const sa = String(av ?? '').toLowerCase();
        const sb = String(bv ?? '').toLowerCase();
        return dir === 'asc' ? sa.localeCompare(sb) : sb.localeCompare(sa);
      });
      updateActiveSheet((sh) => {
        const nextCells = { ...sh.cells };
        rowData.forEach((row, idx) => {
          const targetR = dataStart + idx;
          for (let ci = 0; ci < row.cells.length; ci++) {
            const c = c1 + ci;
            const cd = row.cells[ci];
            if (cd) nextCells[cellKey(targetR, c)] = cd;
            else delete nextCells[cellKey(targetR, c)];
          }
        });
        return { ...sh, cells: nextCells };
      });
      showToast(`Sorted column ${colToLetter(col)} (${dir === 'asc' ? 'A–Z' : 'Z–A'})`);
    },
    [activeSheet, selection.range, evaluator, updateActiveSheet, showToast]
  );

  const handleImportFile = useCallback(
    async (file: File) => {
      try {
        const wb = await importSpreadsheetFile(file);
        setWorkbooks((prev) => [wb, ...prev]);
        setOpenWorkbookId(wb.id);
        setUndoStack([]);
        setRedoStack([]);
        setSelection({ active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 }, range: { r1: 0, c1: 0, r2: 0, c2: 0 } });
        showToast(`Imported "${file.name}" (${wb.sheets.length} sheet${wb.sheets.length > 1 ? 's' : ''})`);
      } catch {
        showToast('Failed to read spreadsheet file. Check format (.xlsx, .xls, .csv).');
      }
    },
    [showToast]
  );

  const handleCreateFromTemplate = useCallback((templateId: string) => {
    const tpl = TEMPLATES.find((t) => t.id === templateId) || TEMPLATES[0];
    const wb = tpl.build();
    setWorkbooks((prev) => [wb, ...prev]);
    setOpenWorkbookId(wb.id);
    setUndoStack([]);
    setRedoStack([]);
    setSelection({ active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 }, range: { r1: 0, c1: 0, r2: 0, c2: 0 } });
  }, []);

  // Show Home Screen when no workbook is open
  if (!activeWorkbook || !activeSheet) {
    return (
      <>
        <HomeScreen
          workbooks={workbooks}
          theme={theme}
          recovery={recovery}
          onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
          onOpenWorkbook={(id) => {
            setOpenWorkbookId(id);
            setUndoStack([]);
            setRedoStack([]);
          }}
          onCreateFromTemplate={handleCreateFromTemplate}
          onImportFile={handleImportFile}
          onDeleteWorkbook={(id) => {
            setWorkbooks((prev) => prev.filter((w) => w.id !== id));
            showToast('Workbook deleted');
          }}
          onDuplicateWorkbook={(id) => {
            const orig = workbooks.find((w) => w.id === id);
            if (!orig) return;
            const copy: WorkbookData = {
              ...structuredClone(orig),
              id: generateId('wb'),
              name: `${orig.name} (Copy)`,
              updatedAt: Date.now(),
            };
            setWorkbooks((prev) => [copy, ...prev]);
            showToast('Workbook duplicated');
          }}
          onRestoreRecovery={() => {
            if (!recovery) return;
            const rwb = { ...recovery.wb, id: generateId('wb'), name: `${recovery.wb.name} (Recovered)`, updatedAt: Date.now() };
            setWorkbooks((prev) => [rwb, ...prev]);
            setOpenWorkbookId(rwb.id);
            clearRecoverySnapshot();
            setRecovery(null);
            showToast('Recovered workbook restored');
          }}
          onDismissRecovery={() => {
            clearRecoverySnapshot();
            setRecovery(null);
          }}
          onOpenCompatModal={() => setActiveModal('aboutCompat')}
        />
        {activeModal === 'aboutCompat' && (
          <ToolModals
            modal="aboutCompat"
            workbook={workbooks[0] || createBlankWorkbook()}
            sheet={(workbooks[0] || createBlankWorkbook()).sheets[0]}
            selection={selection}
            evaluator={evaluator}
            editingChartId={null}
            onClose={() => setActiveModal(null)}
            onFindReplace={() => 0}
            onSortCustom={() => {}}
            onRemoveDuplicates={() => 0}
            onTextToColumns={() => {}}
            onSetValidation={() => {}}
            onAddConditionalRule={() => {}}
            onRemoveConditionalRule={() => {}}
            onCreatePivotTable={() => {}}
            onAddNamedRange={() => {}}
            onDeleteNamedRange={() => {}}
            onSaveChart={() => {}}
            onInsertFunction={() => {}}
            onFormatTable={() => {}}
            onSaveComment={() => {}}
            onSaveHyperlink={() => {}}
            onApplySubtotals={() => {}}
            onSetProtectSheet={() => true}
            onSetProtectWorkbook={() => true}
            onUpdatePageSetup={() => {}}
            onApplyCustomFormat={() => {}}
            onGroupRange={() => {}}
            onSetFreeze={() => {}}
            onSaveAs={() => {}}
          />
        )}
      </>
    );
  }

  const activeCellRaw = activeSheet.cells[cellKey(selection.active.r, selection.active.c)]?.raw;
  const activeStyle = activeSheet.cells[cellKey(selection.active.r, selection.active.c)]?.style || {};
  const isMerged = activeSheet.merges.some(
    (m) => !(m.r2 < selection.range.r1 || m.r1 > selection.range.r2 || m.c2 < selection.range.c1 || m.c1 > selection.range.c2)
  );
  const nameBoxValue =
    selection.range.r1 === selection.range.r2 && selection.range.c1 === selection.range.c2
      ? `${colToLetter(selection.active.c)}${selection.active.r + 1}`
      : formatRange(selection.range.r1, selection.range.c1, selection.range.r2, selection.range.c2);
  const stats = getSelectionStats(
    evaluator,
    activeSheet.id,
    selection.range.r1,
    selection.range.c1,
    selection.range.r2,
    selection.range.c2
  );

  return (
    <div className="h-screen w-screen flex flex-col overflow-hidden bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100">
      <Toolbar
        workbookName={activeWorkbook.name}
        activeTab={activeTab}
        theme={theme}
        activeStyle={activeStyle}
        sheet={activeSheet}
        canUndo={undoStack.length > 0}
        canRedo={redoStack.length > 0}
        hasSelection={true}
        isMerged={isMerged}
        onGoHome={() => {
          setEditing(null);
          setOpenWorkbookId(null);
        }}
        onRenameWorkbook={(name) => commitWorkbook((wb) => ({ ...wb, name }), false)}
        onTabChange={setActiveTab}
        onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
        onUndo={handleUndo}
        onRedo={handleRedo}
        onCut={() => handleCopy(true)}
        onCopy={() => handleCopy(false)}
        onPaste={handlePaste}
        onStyleChange={handleStyleChange}
        onApplyBorders={handleApplyBorders}
        onToggleMerge={handleToggleMerge}
        onInsertQuickFormula={handleInsertQuickFormula}
        onQuickSort={(dir) => handleSortCustom(selection.active.c, dir, true)}
        onToggleFilter={() =>
          updateActiveSheet((sh) => ({
            ...sh,
            filter: sh.filter ? null : { range: formatRange(selection.range.r1, selection.range.c1, selection.range.r2, selection.range.c2), criteria: {} },
          }))
        }
        onHideSelection={(target) =>
          updateActiveSheet((sh) => {
            if (target === 'row') {
              const s = new Set(sh.hiddenRows);
              for (let r = selection.range.r1; r <= selection.range.r2; r++) s.add(r);
              return { ...sh, hiddenRows: Array.from(s) };
            }
            const s = new Set(sh.hiddenCols);
            for (let c = selection.range.c1; c <= selection.range.c2; c++) s.add(c);
            return { ...sh, hiddenCols: Array.from(s) };
          })
        }
        onUnhideAll={() => updateActiveSheet((sh) => ({ ...sh, hiddenCols: [], hiddenRows: [] }))}
        onToggleGridlines={() => updateActiveSheet((sh) => ({ ...sh, showGridlines: !sh.showGridlines }), false)}
        onToggleHeadings={() => updateActiveSheet((sh) => ({ ...sh, showHeadings: !sh.showHeadings }), false)}
        onClearCells={handleClearCells}
        onSave={handleSave}
        onSaveAs={() => setActiveModal('saveAs')}
        onExportXLSX={() => {
          exportWorkbookXLSX(activeWorkbook);
          showToast('Exported XLSX file');
        }}
        onExportCSV={() => {
          exportSheetCSV(activeWorkbook, activeSheet.id);
          showToast('Exported CSV file');
        }}
        onImportFile={handleImportFile}
        onOpenModal={(m) => {
          setEditingChartId(null);
          setActiveModal(m);
        }}
        onInsertRowCol={handleInsertRowCol}
        onAutoFitCol={() => {
          const c = selection.active.c;
          let maxLen = 8;
          for (let r = 0; r < activeSheet.rowCount; r++) {
            const val = evaluator.getCellValue(activeSheet.id, r, c);
            if (val !== null && val !== undefined) {
              maxLen = Math.max(maxLen, String(val).length);
            }
          }
          updateActiveSheet((sh) => ({
            ...sh,
            colWidths: { ...sh.colWidths, [c]: Math.max(60, Math.min(360, maxLen * 8 + 20)) },
          }));
        }}
      />

      <FormulaBar
        nameBoxValue={nameBoxValue}
        formulaValue={editing ? editing.value : activeCellRaw !== null && activeCellRaw !== undefined ? String(activeCellRaw) : ''}
        isEditing={Boolean(editing)}
        namedRanges={activeWorkbook.namedRanges}
        readOnly={activeSheet.protected}
        onNameBoxSubmit={(val) => {
          const named = activeWorkbook.namedRanges.find((nr) => nr.name.toLowerCase() === val.trim().toLowerCase());
          if (named) {
            const pr = parseRange(named.range);
            if (pr) {
              commitWorkbook((wb) => ({ ...wb, activeSheetId: named.sheetId }), false);
              setSelection({ active: { r: pr.r1, c: pr.c1 }, anchor: { r: pr.r1, c: pr.c1 }, range: pr });
            }
            return;
          }
          const pr = parseRange(val);
          if (pr) {
            setSelection({ active: { r: pr.r1, c: pr.c1 }, anchor: { r: pr.r1, c: pr.c1 }, range: pr });
            return;
          }
          const rc = addrToRC(val);
          if (rc) {
            setSelection({ active: { r: rc.r, c: rc.c }, anchor: { r: rc.r, c: rc.c }, range: { r1: rc.r, c1: rc.c, r2: rc.r, c2: rc.c } });
          }
        }}
        onFormulaChange={(val) => {
          if (!editing) setEditing({ r: selection.active.r, c: selection.active.c, value: val });
          else setEditing({ ...editing, value: val });
        }}
        onFormulaCommit={() => commitEdit('down')}
        onFormulaCancel={() => setEditing(null)}
        onFocusFormula={() => {
          if (!editing) startEdit(selection.active.r, selection.active.c);
        }}
        onOpenFunctionPicker={() => setActiveModal('functionPicker')}
      />

      <Grid
        sheet={activeSheet}
        evaluator={evaluator}
        selection={selection}
        editing={editing}
        zoom={zoom}
        onSelect={setSelection}
        onStartEdit={startEdit}
        onEditChange={(val) => editing && setEditing({ ...editing, value: val })}
        onCommitEdit={commitEdit}
        onCancelEdit={() => setEditing(null)}
        onFillRange={handleFillRange}
        onResizeCol={(c, width) =>
          updateActiveSheet((sh) => ({ ...sh, colWidths: { ...sh.colWidths, [c]: width } }), false)
        }
        onResizeRow={(r, height) =>
          updateActiveSheet((sh) => ({ ...sh, rowHeights: { ...sh.rowHeights, [r]: height } }), false)
        }
        onSetCellDirect={(r, c, val) => updateActiveSheet((sh) => setCellValueImmutable(sh, r, c, parseUserInput(val)))}
        onUpdateChart={(id, patch) =>
          updateActiveSheet((sh) => ({
            ...sh,
            charts: sh.charts.map((ch) => (ch.id === id ? { ...ch, ...patch } : ch)),
          }), false)
        }
        onEditChart={(id) => {
          setEditingChartId(id);
          setActiveModal('editChart');
        }}
        onDeleteChart={(id) =>
          updateActiveSheet((sh) => ({ ...sh, charts: sh.charts.filter((ch) => ch.id !== id) }))
        }
        onToggleFilterColumn={(col, allowed) =>
          updateActiveSheet((sh) => {
            if (!sh.filter) return sh;
            const nextCrit = { ...sh.filter.criteria };
            if (allowed === null) delete nextCrit[col];
            else nextCrit[col] = allowed;
            return { ...sh, filter: { ...sh.filter, criteria: nextCrit } };
          }, false)
        }
        onContextAction={(act, r, c) => {
          if (act === 'cut') handleCopy(true);
          else if (act === 'copy') handleCopy(false);
          else if (act === 'paste') handlePaste();
          else if (act === 'rowAbove') handleInsertRowCol('rowAbove');
          else if (act === 'colLeft') handleInsertRowCol('colLeft');
          else if (act === 'delRow') handleInsertRowCol('delRow');
          else if (act === 'delCol') handleInsertRowCol('delCol');
          else if (act === 'merge') handleToggleMerge();
          else if (act === 'comment') {
            setSelection({ active: { r, c }, anchor: { r, c }, range: { r1: r, c1: c, r2: r, c2: c } });
            setActiveModal('comment');
          } else if (act === 'hyperlink') {
            setSelection({ active: { r, c }, anchor: { r, c }, range: { r1: r, c1: c, r2: r, c2: c } });
            setActiveModal('hyperlink');
          } else if (act === 'clear') handleClearCells('contents');
        }}
        onToggleGroup={(kind, idx) =>
          updateActiveSheet((sh) => {
            if (kind === 'row') {
              return {
                ...sh,
                groupedRows: sh.groupedRows.map((g) => (g.start === idx ? { ...g, collapsed: !g.collapsed } : g)),
              };
            }
            return {
              ...sh,
              groupedCols: sh.groupedCols.map((g) => (g.start === idx ? { ...g, collapsed: !g.collapsed } : g)),
            };
          }, false)
        }
      />

      <SheetTabs
        sheets={activeWorkbook.sheets}
        activeSheetId={activeSheet.id}
        stats={stats}
        zoom={zoom}
        onSelectSheet={(id) => {
          setEditing(null);
          commitWorkbook((wb) => ({ ...wb, activeSheetId: id }), false);
          setSelection({ active: { r: 0, c: 0 }, anchor: { r: 0, c: 0 }, range: { r1: 0, c1: 0, r2: 0, c2: 0 } });
        }}
        onAddSheet={() => {
          const ns = createEmptySheet(`Sheet${activeWorkbook.sheets.length + 1}`);
          commitWorkbook((wb) => ({ ...wb, sheets: [...wb.sheets, ns], activeSheetId: ns.id }));
        }}
        onRenameSheet={(id, name) =>
          commitWorkbook((wb) => ({ ...wb, sheets: wb.sheets.map((s) => (s.id === id ? { ...s, name } : s)) }))
        }
        onDuplicateSheet={(id) => {
          const orig = activeWorkbook.sheets.find((s) => s.id === id);
          if (!orig) return;
          const dup: SheetData = { ...structuredClone(orig), id: generateId('sh'), name: `${orig.name} (2)` };
          commitWorkbook((wb) => ({ ...wb, sheets: [...wb.sheets, dup], activeSheetId: dup.id }));
        }}
        onDeleteSheet={(id) => {
          if (activeWorkbook.sheets.length <= 1) return;
          commitWorkbook((wb) => {
            const rest = wb.sheets.filter((s) => s.id !== id);
            return {
              ...wb,
              sheets: rest,
              activeSheetId: wb.activeSheetId === id ? rest[0].id : wb.activeSheetId,
            };
          });
        }}
        onMoveSheet={(id, dir) =>
          commitWorkbook((wb) => {
            const idx = wb.sheets.findIndex((s) => s.id === id);
            const target = idx + dir;
            if (idx < 0 || target < 0 || target >= wb.sheets.length) return wb;
            const arr = [...wb.sheets];
            const [item] = arr.splice(idx, 1);
            arr.splice(target, 0, item);
            return { ...wb, sheets: arr };
          })
        }
        onSetTabColor={(id, color) =>
          commitWorkbook((wb) => ({ ...wb, sheets: wb.sheets.map((s) => (s.id === id ? { ...s, tabColor: color } : s)) }), false)
        }
        onZoomChange={setZoom}
      />

      <ToolModals
        modal={activeModal}
        workbook={activeWorkbook}
        sheet={activeSheet}
        selection={selection}
        evaluator={evaluator}
        editingChartId={editingChartId}
        onClose={() => setActiveModal(null)}
        onFindReplace={(find, replace, replaceAll, matchCase) => {
          if (!find) return 0;
          let count = 0;
          updateActiveSheet((sh) => {
            const nextCells = { ...sh.cells };
            for (const [k, cell] of Object.entries(nextCells)) {
              if (cell.raw === null || cell.raw === undefined) continue;
              const s = String(cell.raw);
              const flags = replaceAll ? (matchCase ? 'g' : 'gi') : (matchCase ? '' : 'i');
              const esc = find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
              const re = new RegExp(esc, flags);
              if (re.test(s)) {
                const updated = s.replace(re, replace);
                nextCells[k] = { ...cell, raw: parseUserInput(updated) };
                count++;
                if (!replaceAll) break;
              }
            }
            return { ...sh, cells: nextCells };
          });
          return count;
        }}
        onSortCustom={handleSortCustom}
        onRemoveDuplicates={(hasHeader) => {
          const { r1, c1, r2, c2 } = selection.range;
          const startR = hasHeader ? r1 + 1 : r1;
          const seen = new Set<string>();
          const keepRows: (CellData | undefined)[][] = [];
          let removed = 0;
          for (let r = startR; r <= r2; r++) {
            const sig = Array.from({ length: c2 - c1 + 1 }, (_, i) => String(evaluator.getCellValue(activeSheet.id, r, c1 + i) ?? '')).join('\u0000');
            if (seen.has(sig)) {
              removed++;
              continue;
            }
            seen.add(sig);
            keepRows.push(Array.from({ length: c2 - c1 + 1 }, (_, i) => activeSheet.cells[cellKey(r, c1 + i)]));
          }
          if (removed > 0) {
            updateActiveSheet((sh) => {
              const nextCells = { ...sh.cells };
              for (let r = startR; r <= r2; r++) {
                const row = keepRows[r - startR];
                for (let c = c1; c <= c2; c++) {
                  const cd = row?.[c - c1];
                  if (cd) nextCells[cellKey(r, c)] = cd;
                  else delete nextCells[cellKey(r, c)];
                }
              }
              return { ...sh, cells: nextCells };
            });
          }
          return removed;
        }}
        onTextToColumns={(delimiter) => {
          const { r1, c1, r2 } = selection.range;
          updateActiveSheet((sh) => {
            const nextCells = { ...sh.cells };
            for (let r = r1; r <= r2; r++) {
              const raw = sh.cells[cellKey(r, c1)]?.raw;
              if (raw === null || raw === undefined) continue;
              const parts = String(raw).split(delimiter);
              parts.forEach((p, idx) => {
                nextCells[cellKey(r, c1 + idx)] = {
                  ...nextCells[cellKey(r, c1 + idx)],
                  raw: parseUserInput(p.trim()),
                };
              });
            }
            return { ...sh, cells: nextCells };
          });
          showToast('Split text into columns');
        }}
        onSetValidation={(rule: ValidationRule | undefined) => {
          const { r1, c1, r2, c2 } = selection.range;
          updateActiveSheet((sh) => {
            const nextCells = { ...sh.cells };
            for (let r = r1; r <= r2; r++) {
              for (let c = c1; c <= c2; c++) {
                const k = cellKey(r, c);
                const cur = nextCells[k] || { raw: null };
                nextCells[k] = { ...cur, validation: rule };
              }
            }
            return { ...sh, cells: nextCells };
          });
          showToast(rule ? 'Validation rule applied' : 'Validation cleared');
        }}
        onAddConditionalRule={(rule: Omit<ConditionalRule, 'id'>) =>
          updateActiveSheet((sh) => ({
            ...sh,
            conditionalRules: [...sh.conditionalRules, { ...rule, id: generateId('cf') }],
          }))
        }
        onRemoveConditionalRule={(id) =>
          updateActiveSheet((sh) => ({
            ...sh,
            conditionalRules: sh.conditionalRules.filter((r) => r.id !== id),
          }))
        }
        onCreatePivotTable={(rangeStr, rowOffset, valOffset, agg) => {
          const pr = parseRange(rangeStr);
          if (!pr) return;
          const groups = new Map<string, number[]>();
          const rowHdr = String(evaluator.getCellValue(activeSheet.id, pr.r1, pr.c1 + rowOffset) ?? 'Category');
          const valHdr = String(evaluator.getCellValue(activeSheet.id, pr.r1, pr.c1 + valOffset) ?? 'Value');
          for (let r = pr.r1 + 1; r <= pr.r2; r++) {
            const gKey = String(evaluator.getCellValue(activeSheet.id, r, pr.c1 + rowOffset) ?? '(Blanks)');
            const val = evaluator.getCellValue(activeSheet.id, r, pr.c1 + valOffset);
            const arr = groups.get(gKey) || [];
            if (typeof val === 'number') arr.push(val);
            else if (agg === 'count') arr.push(1);
            groups.set(gKey, arr);
          }
          const ps = createEmptySheet(`Pivot_${activeSheet.name}`.slice(0, 28));
          ps.tabColor = '#7c3aed';
          ps.colWidths = { 0: 190, 1: 140 };
          ps.cells[cellKey(0, 0)] = { raw: `Pivot Table — ${agg.toUpperCase()} of ${valHdr}`, style: { bold: true, fontSize: 13 } };
          ps.cells[cellKey(2, 0)] = { raw: rowHdr, style: { bold: true, bgColor: '#1e293b', color: '#ffffff' } };
          ps.cells[cellKey(2, 1)] = { raw: `${agg.toUpperCase()}(${valHdr})`, style: { bold: true, bgColor: '#1e293b', color: '#ffffff', alignH: 'right' } };
          let rr = 3;
          groups.forEach((nums, gName) => {
            let res = 0;
            if (agg === 'sum') res = nums.reduce((a, b) => a + b, 0);
            else if (agg === 'avg') res = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
            else if (agg === 'count') res = nums.length;
            else if (agg === 'min') res = nums.length ? Math.min(...nums) : 0;
            else if (agg === 'max') res = nums.length ? Math.max(...nums) : 0;
            ps.cells[cellKey(rr, 0)] = { raw: gName };
            ps.cells[cellKey(rr, 1)] = { raw: res, style: { alignH: 'right', numFormat: agg === 'count' ? 'number' : 'currency', decimals: agg === 'count' ? 0 : 2 } };
            rr++;
          });
          ps.cells[cellKey(rr, 0)] = { raw: 'Grand Total', style: { bold: true, bgColor: '#f1f5f9', borderTop: { style: 'medium', color: '#334155' } } };
          ps.cells[cellKey(rr, 1)] = {
            raw: agg === 'avg' ? `=AVERAGE(B4:B${rr})` : `=SUM(B4:B${rr})`,
            style: { bold: true, bgColor: '#f1f5f9', alignH: 'right', numFormat: 'currency', borderTop: { style: 'medium', color: '#334155' } },
          };
          commitWorkbook((wb) => ({ ...wb, sheets: [...wb.sheets, ps], activeSheetId: ps.id }));
          showToast('Created Pivot Table sheet');
        }}
        onAddNamedRange={(name, range) =>
          commitWorkbook((wb) => ({
            ...wb,
            namedRanges: [...wb.namedRanges, { id: generateId('nr'), name: name.replace(/\s+/g, '_'), sheetId: activeSheet.id, range }],
          }))
        }
        onDeleteNamedRange={(id) =>
          commitWorkbook((wb) => ({ ...wb, namedRanges: wb.namedRanges.filter((n) => n.id !== id) }))
        }
        onSaveChart={(cfg: Omit<ChartConfig, 'id' | 'x' | 'y' | 'width' | 'height'>, editId) => {
          updateActiveSheet((sh) => {
            if (editId) {
              return { ...sh, charts: sh.charts.map((c) => (c.id === editId ? { ...c, ...cfg } : c)) };
            }
            return {
              ...sh,
              charts: [...sh.charts, { ...cfg, id: generateId('ch'), x: 40, y: 260, width: 520, height: 280 }],
            };
          });
          showToast(editId ? 'Chart updated' : 'Chart inserted');
        }}
        onInsertFunction={(sig) => startEdit(selection.active.r, selection.active.c, sig)}
        onFormatTable={(range, name, theme: TableTheme) =>
          updateActiveSheet((sh) => ({
            ...sh,
            tables: [...(sh.tables || []), { id: generateId('tbl'), name, range, theme, hasFilter: true }],
            filter: { range, criteria: {} },
          }))
        }
        onSaveComment={(text) =>
          updateActiveSheet((sh) => {
            const k = cellKey(selection.active.r, selection.active.c);
            const cur = sh.cells[k] || { raw: null };
            return { ...sh, cells: { ...sh.cells, [k]: { ...cur, comment: text.trim() || undefined } } };
          })
        }
        onSaveHyperlink={(url, label) =>
          updateActiveSheet((sh) => {
            const k = cellKey(selection.active.r, selection.active.c);
            const cur = sh.cells[k] || { raw: null };
            return {
              ...sh,
              cells: {
                ...sh.cells,
                [k]: { ...cur, hyperlink: url.trim() ? { url: url.trim(), label: label.trim() || undefined } : undefined },
              },
            };
          })
        }
        onApplySubtotals={(groupCol, sumCol) => {
          const { r1, c1, r2, c2 } = selection.range;
          const outRows: { isSub?: boolean; label?: string; startR?: number; endR?: number; cells: (CellData | undefined)[] }[] = [];
          let curVal: string | null = null;
          let groupStart = 0;
          for (let r = r1 + 1; r <= r2; r++) {
            const gVal = String(evaluator.getCellValue(activeSheet.id, r, groupCol) ?? '');
            if (curVal !== null && gVal !== curVal) {
              outRows.push({ isSub: true, label: `${curVal} Subtotal`, startR: groupStart, endR: outRows.length - 1, cells: [] });
              groupStart = outRows.length;
            }
            curVal = gVal;
            outRows.push({ cells: Array.from({ length: c2 - c1 + 1 }, (_, i) => activeSheet.cells[cellKey(r, c1 + i)]) });
          }
          if (curVal !== null) {
            outRows.push({ isSub: true, label: `${curVal} Subtotal`, startR: groupStart, endR: outRows.length - 1, cells: [] });
          }
          updateActiveSheet((sh) => {
            const nextCells = { ...sh.cells };
            outRows.forEach((row, idx) => {
              const targetR = r1 + 1 + idx;
              if (row.isSub && row.startR !== undefined && row.endR !== undefined) {
                for (let c = c1; c <= c2; c++) {
                  if (c === groupCol) {
                    nextCells[cellKey(targetR, c)] = { raw: row.label || 'Subtotal', style: { bold: true, bgColor: '#f1f5f9' } };
                  } else if (c === sumCol) {
                    const colL = colToLetter(c);
                    nextCells[cellKey(targetR, c)] = {
                      raw: `=SUM(${colL}${r1 + 2 + row.startR}:${colL}${r1 + 2 + row.endR})`,
                      style: { bold: true, bgColor: '#f1f5f9', numFormat: 'currency', alignH: 'right' },
                    };
                  } else {
                    nextCells[cellKey(targetR, c)] = { raw: null, style: { bgColor: '#f1f5f9' } };
                  }
                }
              } else {
                for (let c = c1; c <= c2; c++) {
                  const cd = row.cells[c - c1];
                  if (cd) nextCells[cellKey(targetR, c)] = cd;
                  else delete nextCells[cellKey(targetR, c)];
                }
              }
            });
            return { ...sh, cells: nextCells };
          });
          showToast('Inserted subtotal rows');
        }}
        onSetProtectSheet={(locked, password) => {
          if (!locked && activeSheet.password && activeSheet.password !== password) return false;
          updateActiveSheet((sh) => ({ ...sh, protected: locked, password: locked ? password : undefined }));
          showToast(locked ? 'Sheet protected' : 'Sheet unlocked');
          return true;
        }}
        onSetProtectWorkbook={(locked, password) => {
          if (!locked && activeWorkbook.password && activeWorkbook.password !== password) return false;
          commitWorkbook((wb) => ({ ...wb, protected: locked, password: locked ? password : undefined }));
          showToast(locked ? 'Workbook protected' : 'Workbook unlocked');
          return true;
        }}
        onUpdatePageSetup={(patch: Partial<PageSetup>) =>
          commitWorkbook((wb) => ({ ...wb, pageSetup: { ...wb.pageSetup, ...patch } }), false)
        }
        onApplyCustomFormat={(pattern) => handleStyleChange({ numFormat: 'custom', customFormat: pattern })}
        onGroupRange={(kind, action) =>
          updateActiveSheet((sh) => {
            if (kind === 'row') {
              const s = selection.range.r1;
              const e = selection.range.r2;
              return {
                ...sh,
                groupedRows:
                  action === 'group'
                    ? [...sh.groupedRows, { start: s, end: e, collapsed: false }]
                    : sh.groupedRows.filter((g) => !(g.start === s && g.end === e)),
              };
            }
            const s = selection.range.c1;
            const e = selection.range.c2;
            return {
              ...sh,
              groupedCols:
                action === 'group'
                  ? [...sh.groupedCols, { start: s, end: e, collapsed: false }]
                  : sh.groupedCols.filter((g) => !(g.start === s && g.end === e)),
            };
          })
        }
        onSetFreeze={(rows, cols) => {
          updateActiveSheet((sh) => ({ ...sh, frozenRows: rows, frozenCols: cols }));
          showToast(rows || cols ? `Frozen ${rows} row(s), ${cols} col(s)` : 'Unfroze all panes');
        }}
        onSaveAs={handleSaveAs}
      />

      {/* Quiet bottom-right toast feedback */}
      {toast && (
        <div className="fixed bottom-12 right-4 z-50 px-3.5 py-2 rounded-md text-xs font-medium bg-slate-900 dark:bg-slate-100 text-white dark:text-slate-900 shadow-lg no-print">
          {toast}
        </div>
      )}
    </div>
  );
}
