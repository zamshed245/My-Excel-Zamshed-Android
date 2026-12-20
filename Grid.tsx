import React, { useMemo, useRef, useState } from 'react';
import { ChevronDown, ExternalLink, MessageSquare } from 'lucide-react';
import type { ChartConfig, SelectionState, SheetData } from '../spreadsheet/types';
import { WorkbookEvaluator } from '../spreadsheet/formulaEngine';
import {
  cellKey,
  colToLetter,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  extractFormulaReferences,
  formatCellValue,
  getTableThemeColors,
  isExcelError,
  parseRange,
} from '../spreadsheet/utils';
import { ChartOverlay } from './ChartOverlay';

interface GridProps {
  sheet: SheetData;
  evaluator: WorkbookEvaluator;
  selection: SelectionState;
  editing: { r: number; c: number; value: string } | null;
  zoom: number;
  onSelect: (sel: SelectionState) => void;
  onStartEdit: (r: number, c: number, initialValue?: string) => void;
  onEditChange: (val: string) => void;
  onCommitEdit: (moveDir?: 'down' | 'right' | 'none') => void;
  onCancelEdit: () => void;
  onFillRange: (srcR1: number, srcC1: number, srcR2: number, srcC2: number, dstR1: number, dstC1: number, dstR2: number, dstC2: number) => void;
  onResizeCol: (c: number, width: number) => void;
  onResizeRow: (r: number, height: number) => void;
  onSetCellDirect: (r: number, c: number, val: string) => void;
  onUpdateChart: (id: string, patch: Partial<ChartConfig>) => void;
  onEditChart: (id: string) => void;
  onDeleteChart: (id: string) => void;
  onToggleFilterColumn: (col: number, allowed: string[] | null) => void;
  onContextAction: (action: string, r: number, c: number) => void;
  onToggleGroup: (kind: 'row' | 'col', idx: number) => void;
}

const ROW_HEADER_W = 48;
const COL_HEADER_H = 26;

export const Grid: React.FC<GridProps> = ({
  sheet,
  evaluator,
  selection,
  editing,
  zoom,
  onSelect,
  onStartEdit,
  onEditChange,
  onCommitEdit,
  onCancelEdit,
  onFillRange,
  onResizeCol,
  onResizeRow,
  onSetCellDirect,
  onUpdateChart,
  onEditChart,
  onDeleteChart,
  onToggleFilterColumn,
  onContextAction,
  onToggleGroup,
}) => {
  const [draggingSel, setDraggingSel] = useState(false);
  const [fillTarget, setFillTarget] = useState<{ r2: number; c2: number } | null>(null);
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; r: number; c: number } | null>(null);
  const [filterDropdown, setFilterDropdown] = useState<{ col: number; x: number; y: number } | null>(null);
  const [hoveredComment, setHoveredComment] = useState<{ r: number; c: number; text: string; x: number; y: number } | null>(null);

  const resizeColRef = useRef<{ col: number; startX: number; origW: number } | null>(null);
  const resizeRowRef = useRef<{ row: number; startY: number; origH: number } | null>(null);

  const scale = zoom / 100;

  // Build hidden set including collapsed groups
  const hiddenRowSet = useMemo(() => {
    const s = new Set(sheet.hiddenRows);
    for (const g of sheet.groupedRows || []) {
      if (g.collapsed) {
        for (let r = g.start; r <= g.end; r++) s.add(r);
      }
    }
    return s;
  }, [sheet.hiddenRows, sheet.groupedRows]);

  const hiddenColSet = useMemo(() => {
    const s = new Set(sheet.hiddenCols);
    for (const g of sheet.groupedCols || []) {
      if (g.collapsed) {
        for (let c = g.start; c <= g.end; c++) s.add(c);
      }
    }
    return s;
  }, [sheet.hiddenCols, sheet.groupedCols]);

  // AutoFilter hidden rows
  const filteredOutRows = useMemo(() => {
    const out = new Set<number>();
    if (!sheet.filter) return out;
    const pr = parseRange(sheet.filter.range);
    if (!pr) return out;
    const entries = Object.entries(sheet.filter.criteria || {});
    if (entries.length === 0) return out;
    for (let r = pr.r1 + 1; r <= pr.r2; r++) {
      for (const [colStr, allowed] of entries) {
        const c = Number(colStr);
        const val = evaluator.getCellValue(sheet.id, r, c);
        const disp = val === null || val === undefined ? '' : String(val);
        if (!allowed.includes(disp)) {
          out.add(r);
          break;
        }
      }
    }
    return out;
  }, [sheet.filter, sheet.id, evaluator]);

  // Merge lookup map
  const mergeInfo = useMemo(() => {
    const map = new Map<string, { isAnchor: boolean; rSpan: number; cSpan: number }>();
    for (const m of sheet.merges) {
      for (let r = m.r1; r <= m.r2; r++) {
        for (let c = m.c1; c <= m.c2; c++) {
          const isAnchor = r === m.r1 && c === m.c1;
          map.set(cellKey(r, c), {
            isAnchor,
            rSpan: isAnchor ? m.r2 - m.r1 + 1 : 0,
            cSpan: isAnchor ? m.c2 - m.c1 + 1 : 0,
          });
        }
      }
    }
    return map;
  }, [sheet.merges]);

  // Active formula reference highlights
  const refHighlights = useMemo(() => {
    if (!editing || !editing.value.startsWith('=')) return [];
    return extractFormulaReferences(editing.value)
      .map((item) => {
        const pr = parseRange(item.ref);
        return pr ? { ...pr, color: item.color } : null;
      })
      .filter(Boolean) as { r1: number; c1: number; r2: number; c2: number; color: string }[];
  }, [editing]);

  // Precompute conditional formatting duplicate map & databar max
  const cfData = useMemo(() => {
    const parsedRules = sheet.conditionalRules.map((rule) => {
      const pr = parseRange(rule.range);
      let dupSet = new Set<string>();
      let maxNum = 1;
      if (pr && (rule.type === 'duplicate' || rule.type === 'databar')) {
        const counts = new Map<string, number>();
        for (let r = pr.r1; r <= pr.r2; r++) {
          for (let c = pr.c1; c <= pr.c2; c++) {
            const v = evaluator.getCellValue(sheet.id, r, c);
            if (rule.type === 'duplicate' && v !== null && v !== '') {
              const s = String(v);
              counts.set(s, (counts.get(s) || 0) + 1);
            }
            if (rule.type === 'databar' && typeof v === 'number' && Math.abs(v) > maxNum) {
              maxNum = Math.abs(v);
            }
          }
        }
        if (rule.type === 'duplicate') {
          counts.forEach((cnt, s) => { if (cnt > 1) dupSet.add(s); });
        }
      }
      return { rule, pr, dupSet, maxNum };
    });
    return parsedRules;
  }, [sheet.conditionalRules, sheet.id, evaluator]);

  // Table lookup
  const tableRanges = useMemo(() => {
    return (sheet.tables || []).map((t) => ({
      table: t,
      pr: parseRange(t.range),
      colors: getTableThemeColors(t.theme),
    }));
  }, [sheet.tables]);

  const filterRange = useMemo(() => (sheet.filter ? parseRange(sheet.filter.range) : null), [sheet.filter]);

  // Visible rows & columns arrays + cumulative offsets for sticky freeze panes
  const visibleCols = useMemo(() => {
    const cols: { c: number; w: number; left: number }[] = [];
    let left = sheet.showHeadings ? ROW_HEADER_W : 0;
    for (let c = 0; c < sheet.colCount; c++) {
      if (hiddenColSet.has(c)) continue;
      const w = sheet.colWidths[c] || DEFAULT_COL_WIDTH;
      cols.push({ c, w, left });
      left += w;
    }
    return cols;
  }, [sheet.colCount, sheet.colWidths, sheet.showHeadings, hiddenColSet]);

  const visibleRows = useMemo(() => {
    const rows: { r: number; h: number; top: number }[] = [];
    let top = sheet.showHeadings ? COL_HEADER_H : 0;
    for (let r = 0; r < sheet.rowCount; r++) {
      if (hiddenRowSet.has(r) || filteredOutRows.has(r)) continue;
      const h = sheet.rowHeights[r] || DEFAULT_ROW_HEIGHT;
      rows.push({ r, h, top });
      top += h;
    }
    return rows;
  }, [sheet.rowCount, sheet.rowHeights, sheet.showHeadings, hiddenRowSet, filteredOutRows]);

  const colMap = useMemo(() => {
    const m = new Map<number, { w: number; left: number }>();
    visibleCols.forEach((v) => m.set(v.c, { w: v.w, left: v.left }));
    return m;
  }, [visibleCols]);

  const rowMap = useMemo(() => {
    const m = new Map<number, { h: number; top: number }>();
    visibleRows.forEach((v) => m.set(v.r, { h: v.h, top: v.top }));
    return m;
  }, [visibleRows]);

  const handleColResizeStart = (e: React.PointerEvent, col: number) => {
    e.stopPropagation();
    e.preventDefault();
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    resizeColRef.current = {
      col,
      startX: e.clientX,
      origW: sheet.colWidths[col] || DEFAULT_COL_WIDTH,
    };
  };
  const handleColResizeMove = (e: React.PointerEvent) => {
    if (!resizeColRef.current) return;
    const delta = (e.clientX - resizeColRef.current.startX) / scale;
    onResizeCol(resizeColRef.current.col, Math.max(40, Math.min(520, Math.round(resizeColRef.current.origW + delta))));
  };
  const handleColResizeEnd = () => { resizeColRef.current = null; };

  const handleRowResizeStart = (e: React.PointerEvent, row: number) => {
    e.stopPropagation();
    e.preventDefault();
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    resizeRowRef.current = {
      row,
      startY: e.clientY,
      origH: sheet.rowHeights[row] || DEFAULT_ROW_HEIGHT,
    };
  };
  const handleRowResizeMove = (e: React.PointerEvent) => {
    if (!resizeRowRef.current) return;
    const delta = (e.clientY - resizeRowRef.current.startY) / scale;
    onResizeRow(resizeRowRef.current.row, Math.max(20, Math.min(260, Math.round(resizeRowRef.current.origH + delta))));
  };
  const handleRowResizeEnd = () => { resizeRowRef.current = null; };

  const borderCss = (spec?: { style: string; color: string }) => {
    if (!spec || spec.style === 'none') return undefined;
    const w = spec.style === 'medium' ? '2px' : '1px';
    const st = spec.style === 'dashed' ? 'dashed' : 'solid';
    return `${w} ${st} ${spec.color}`;
  };

  // Compute unique filter options for dropdown
  const filterOptions = useMemo(() => {
    if (!filterDropdown || !filterRange) return [];
    const set = new Set<string>();
    for (let r = filterRange.r1 + 1; r <= filterRange.r2; r++) {
      const v = evaluator.getCellValue(sheet.id, r, filterDropdown.col);
      set.add(v === null || v === undefined ? '' : String(v));
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [filterDropdown, filterRange, evaluator, sheet.id]);

  const sel = selection.range;

  return (
    <div
      className="relative flex-1 overflow-auto sheet-scroll bg-white dark:bg-slate-950 select-none"
      onMouseUp={() => {
        if (draggingSel) setDraggingSel(false);
        if (fillTarget) {
          onFillRange(sel.r1, sel.c1, sel.r2, sel.c2, sel.r1, sel.c1, Math.max(sel.r2, fillTarget.r2), Math.max(sel.c2, fillTarget.c2));
          setFillTarget(null);
        }
      }}
    >
      <div
        className="relative"
        style={{
          transform: scale !== 1 ? `scale(${scale})` : undefined,
          transformOrigin: 'top left',
        }}
      >
        <table className="border-collapse table-fixed bg-white dark:bg-slate-950" style={{ width: 'max-content' }}>
          {/* Column headers */}
          {sheet.showHeadings && (
            <thead>
              <tr>
                {/* Corner select-all button */}
                <th
                  onClick={() =>
                    onSelect({
                      active: { r: 0, c: 0 },
                      anchor: { r: 0, c: 0 },
                      range: { r1: 0, c1: 0, r2: sheet.rowCount - 1, c2: sheet.colCount - 1 },
                    })
                  }
                  title="Select all cells"
                  className="sticky top-0 left-0 z-30 bg-slate-100 dark:bg-slate-900 border-b border-r border-slate-300 dark:border-slate-700 cursor-pointer hover:bg-slate-200 dark:hover:bg-slate-800"
                  style={{ width: ROW_HEADER_W, minWidth: ROW_HEADER_W, height: COL_HEADER_H }}
                />
                {visibleCols.map(({ c, w, left }) => {
                  const inSel = c >= sel.c1 && c <= sel.c2;
                  const isFrozen = c < sheet.frozenCols;
                  const group = (sheet.groupedCols || []).find((g) => g.start === c);
                  return (
                    <th
                      key={c}
                      onClick={(e) => {
                        if (e.shiftKey) {
                          onSelect({
                            active: { r: 0, c: selection.anchor.c },
                            anchor: selection.anchor,
                            range: {
                              r1: 0,
                              c1: Math.min(selection.anchor.c, c),
                              r2: sheet.rowCount - 1,
                              c2: Math.max(selection.anchor.c, c),
                            },
                          });
                        } else {
                          onSelect({
                            active: { r: 0, c },
                            anchor: { r: 0, c },
                            range: { r1: 0, c1: c, r2: sheet.rowCount - 1, c2: c },
                          });
                        }
                      }}
                      className={`sticky top-0 border-b border-r border-slate-300 dark:border-slate-700 text-[11px] font-medium cursor-pointer relative ${
                        inSel
                          ? 'bg-emerald-100 dark:bg-emerald-900/50 text-excel-800 dark:text-emerald-300 font-semibold'
                          : 'bg-slate-100 dark:bg-slate-900 text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                      } ${isFrozen ? 'z-30' : 'z-20'}`}
                      style={{
                        width: w,
                        minWidth: w,
                        height: COL_HEADER_H,
                        left: isFrozen ? left : undefined,
                        borderRight: c === sheet.frozenCols - 1 ? '2px solid #107c41' : undefined,
                      }}
                    >
                      <div className="flex items-center justify-center gap-1 h-full">
                        {group && (
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              onToggleGroup('col', c);
                            }}
                            className="w-3.5 h-3.5 text-[9px] leading-none border border-slate-400 rounded-sm bg-white dark:bg-slate-800"
                          >
                            {group.collapsed ? '+' : '-'}
                          </button>
                        )}
                        <span>{colToLetter(c)}</span>
                      </div>
                      {/* Column resize handle */}
                      <div
                        onPointerDown={(e) => handleColResizeStart(e, c)}
                        onPointerMove={handleColResizeMove}
                        onPointerUp={handleColResizeEnd}
                        onClick={(e) => e.stopPropagation()}
                        title="Drag to resize column"
                        className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-excel-600/60"
                      />
                    </th>
                  );
                })}
              </tr>
            </thead>
          )}

          <tbody>
            {visibleRows.map(({ r, h, top }) => {
              const rowInSel = r >= sel.r1 && r <= sel.r2;
              const isRowFrozen = r < sheet.frozenRows;
              const rGroup = (sheet.groupedRows || []).find((g) => g.start === r);

              return (
                <tr key={r} style={{ height: h }}>
                  {/* Row header */}
                  {sheet.showHeadings && (
                    <th
                      onClick={(e) => {
                        if (e.shiftKey) {
                          onSelect({
                            active: { r: selection.anchor.r, c: 0 },
                            anchor: selection.anchor,
                            range: {
                              r1: Math.min(selection.anchor.r, r),
                              c1: 0,
                              r2: Math.max(selection.anchor.r, r),
                              c2: sheet.colCount - 1,
                            },
                          });
                        } else {
                          onSelect({
                            active: { r, c: 0 },
                            anchor: { r, c: 0 },
                            range: { r1: r, c1: 0, r2: r, c2: sheet.colCount - 1 },
                          });
                        }
                      }}
                      className={`sticky left-0 border-b border-r border-slate-300 dark:border-slate-700 text-[11px] font-medium tabular-nums cursor-pointer relative ${
                        rowInSel
                          ? 'bg-emerald-100 dark:bg-emerald-900/50 text-excel-800 dark:text-emerald-300 font-semibold'
                          : 'bg-slate-100 dark:bg-slate-900 text-slate-600 dark:text-slate-400 hover:bg-slate-200/70 dark:hover:bg-slate-800'
                      } ${isRowFrozen ? 'z-30' : 'z-10'}`}
                      style={{
                        width: ROW_HEADER_W,
                        minWidth: ROW_HEADER_W,
                        top: isRowFrozen ? top : undefined,
                        borderBottom: r === sheet.frozenRows - 1 ? '2px solid #107c41' : undefined,
                      }}
                    >
                      <div className="flex items-center justify-center gap-0.5 h-full">
                        {rGroup && (
                          <button
                            onClick={(e) => {
                              e.stopPropagation();
                              onToggleGroup('row', r);
                            }}
                            className="w-3.5 h-3.5 text-[9px] leading-none border border-slate-400 rounded-sm bg-white dark:bg-slate-800"
                          >
                            {rGroup.collapsed ? '+' : '-'}
                          </button>
                        )}
                        <span>{r + 1}</span>
                      </div>
                      {/* Row resize handle */}
                      <div
                        onPointerDown={(e) => handleRowResizeStart(e, r)}
                        onPointerMove={handleRowResizeMove}
                        onPointerUp={handleRowResizeEnd}
                        onClick={(e) => e.stopPropagation()}
                        title="Drag to resize row"
                        className="absolute left-0 right-0 bottom-0 h-1.5 cursor-row-resize hover:bg-excel-600/60"
                      />
                    </th>
                  )}

                  {visibleCols.map(({ c, w, left }) => {
                    const key = cellKey(r, c);
                    const merge = mergeInfo.get(key);
                    if (merge && !merge.isAnchor) return null;

                    const cell = sheet.cells[key];
                    const style = cell?.style;
                    const evaluated = evaluator.getCellValue(sheet.id, r, c);
                    const displayText = formatCellValue(evaluated, style);
                    const isErr = isExcelError(evaluated);

                    const isActive = selection.active.r === r && selection.active.c === c;
                    const inSel = r >= sel.r1 && r <= sel.r2 && c >= sel.c1 && c <= sel.c2;
                    const isEditingThis = editing && editing.r === r && editing.c === c;
                    const isColFrozen = c < sheet.frozenCols;

                    // Table theme fallback styling
                    let bg = style?.bgColor;
                    let fg = style?.color;
                    let bold = style?.bold;
                    for (const tr of tableRanges) {
                      if (tr.pr && r >= tr.pr.r1 && r <= tr.pr.r2 && c >= tr.pr.c1 && c <= tr.pr.c2) {
                        if (r === tr.pr.r1) {
                          bg = bg || tr.colors.headerBg;
                          fg = fg || tr.colors.headerText;
                          bold = bold ?? true;
                        } else if ((r - tr.pr.r1) % 2 === 0) {
                          bg = bg || tr.colors.stripeBg;
                        }
                      }
                    }

                    // Conditional formatting evaluation
                    let dataBarPct = 0;
                    let dataBarColor = '';
                    for (const { rule, pr, dupSet, maxNum } of cfData) {
                      if (!pr || r < pr.r1 || r > pr.r2 || c < pr.c1 || c > pr.c2) continue;
                      const numVal = typeof evaluated === 'number' ? evaluated : Number(evaluated);
                      const v1 = Number(rule.value1);
                      const v2 = Number(rule.value2);
                      if (rule.type === 'databar' && typeof evaluated === 'number' && maxNum > 0) {
                        dataBarPct = Math.min(100, (Math.abs(evaluated) / maxNum) * 100);
                        dataBarColor = rule.bgColor;
                      } else if (rule.type === 'gt' && !Number.isNaN(numVal) && numVal > v1) {
                        bg = rule.bgColor; fg = rule.color;
                      } else if (rule.type === 'lt' && !Number.isNaN(numVal) && numVal < v1) {
                        bg = rule.bgColor; fg = rule.color;
                      } else if (rule.type === 'between' && !Number.isNaN(numVal) && numVal >= v1 && numVal <= v2) {
                        bg = rule.bgColor; fg = rule.color;
                      } else if (rule.type === 'eq' && String(evaluated ?? '').toLowerCase() === String(rule.value1 ?? '').toLowerCase()) {
                        bg = rule.bgColor; fg = rule.color;
                      } else if (rule.type === 'contains' && rule.value1 && String(evaluated ?? '').toLowerCase().includes(rule.value1.toLowerCase())) {
                        bg = rule.bgColor; fg = rule.color;
                      } else if (rule.type === 'duplicate' && evaluated !== null && dupSet.has(String(evaluated))) {
                        bg = rule.bgColor; fg = rule.color;
                      }
                    }

                    // Formula ref highlight color
                    const refMatch = refHighlights.find((rh) => r >= rh.r1 && r <= rh.r2 && c >= rh.c1 && c <= rh.c2);

                    const alignH =
                      style?.alignH ||
                      (typeof evaluated === 'number' ? 'right' : typeof evaluated === 'boolean' ? 'center' : 'left');

                    // Is this the bottom-right corner of the selection (for fill handle)?
                    const isFillCorner = !editing && r === sel.r2 && c === sel.c2;
                    const inFillPreview =
                      fillTarget &&
                      r >= sel.r1 &&
                      r <= Math.max(sel.r2, fillTarget.r2) &&
                      c >= sel.c1 &&
                      c <= Math.max(sel.c2, fillTarget.c2) &&
                      !inSel;

                    // Filter dropdown button on header row
                    const hasFilterBtn =
                      filterRange && r === filterRange.r1 && c >= filterRange.c1 && c <= filterRange.c2;

                    const listOptions =
                      cell?.validation?.type === 'list'
                        ? cell.validation.value1.split(',').map((s) => s.trim()).filter(Boolean)
                        : null;

                    const spanW = merge?.isAnchor
                      ? Array.from({ length: merge.cSpan }, (_, i) => colMap.get(c + i)?.w || 0).reduce((a, b) => a + b, 0)
                      : w;
                    const spanH = merge?.isAnchor
                      ? Array.from({ length: merge.rSpan }, (_, i) => rowMap.get(r + i)?.h || 0).reduce((a, b) => a + b, 0)
                      : h;

                    return (
                      <td
                        key={c}
                        rowSpan={merge?.isAnchor ? merge.rSpan : undefined}
                        colSpan={merge?.isAnchor ? merge.cSpan : undefined}
                        onMouseDown={(e) => {
                          if (e.button !== 0) return;
                          if (isEditingThis) return;
                          if (editing) onCommitEdit('none');
                          if (e.shiftKey) {
                            onSelect({
                              active: selection.active,
                              anchor: selection.anchor,
                              range: {
                                r1: Math.min(selection.anchor.r, r),
                                c1: Math.min(selection.anchor.c, c),
                                r2: Math.max(selection.anchor.r, r),
                                c2: Math.max(selection.anchor.c, c),
                              },
                            });
                          } else {
                            onSelect({
                              active: { r, c },
                              anchor: { r, c },
                              range: { r1: r, c1: c, r2: r, c2: c },
                            });
                            setDraggingSel(true);
                          }
                        }}
                        onMouseEnter={() => {
                          if (fillTarget) {
                            setFillTarget({ r2: r, c2: c });
                          } else if (draggingSel) {
                            onSelect({
                              active: selection.active,
                              anchor: selection.anchor,
                              range: {
                                r1: Math.min(selection.anchor.r, r),
                                c1: Math.min(selection.anchor.c, c),
                                r2: Math.max(selection.anchor.r, r),
                                c2: Math.max(selection.anchor.c, c),
                              },
                            });
                          }
                        }}
                        onDoubleClick={() => onStartEdit(r, c)}
                        onContextMenu={(e) => {
                          e.preventDefault();
                          if (!inSel) {
                            onSelect({ active: { r, c }, anchor: { r, c }, range: { r1: r, c1: c, r2: r, c2: c } });
                          }
                          setCtxMenu({ x: e.clientX, y: e.clientY, r, c });
                        }}
                        onMouseMove={(e) => {
                          if (cell?.comment) {
                            setHoveredComment({ r, c, text: cell.comment, x: e.clientX, y: e.clientY });
                          }
                        }}
                        onMouseLeave={() => {
                          if (hoveredComment?.r === r && hoveredComment?.c === c) setHoveredComment(null);
                        }}
                        className={`relative px-1.5 text-slate-900 dark:text-slate-100 tabular-nums ${
                          sheet.showGridlines
                            ? 'border-b border-r border-slate-200 dark:border-slate-800'
                            : 'border-b border-r border-transparent'
                        } ${style?.wrap ? 'whitespace-pre-wrap break-words' : 'whitespace-nowrap overflow-hidden text-ellipsis'} ${
                          isRowFrozen || isColFrozen ? 'sticky z-[15]' : ''
                        } ${!bg && (isRowFrozen || isColFrozen) ? 'bg-white dark:bg-slate-950' : ''} ${
                          inFillPreview ? 'bg-emerald-50/60 dark:bg-emerald-950/30 outline outline-1 outline-dashed outline-excel-700' : ''
                        }`}
                        style={{
                          width: spanW,
                          minWidth: spanW,
                          maxWidth: spanW,
                          height: spanH,
                          top: isRowFrozen ? top : undefined,
                          left: isColFrozen ? left : undefined,
                          backgroundColor: bg || undefined,
                          color: isErr ? '#dc2626' : fg || undefined,
                          fontFamily: style?.fontFamily || undefined,
                          fontSize: `${style?.fontSize || 12}px`,
                          fontWeight: bold ? 700 : 400,
                          fontStyle: style?.italic ? 'italic' : undefined,
                          textDecoration:
                            [style?.underline ? 'underline' : '', style?.strikethrough ? 'line-through' : '']
                              .filter(Boolean)
                              .join(' ') || undefined,
                          textAlign: alignH,
                          verticalAlign: style?.alignV || 'middle',
                          borderTop: borderCss(style?.borderTop),
                          borderRight:
                            c === sheet.frozenCols - 1
                              ? '2px solid #107c41'
                              : borderCss(style?.borderRight),
                          borderBottom:
                            r === sheet.frozenRows - 1
                              ? '2px solid #107c41'
                              : borderCss(style?.borderBottom),
                          borderLeft: borderCss(style?.borderLeft),
                          boxShadow: isActive
                            ? 'inset 0 0 0 2px #107c41'
                            : refMatch
                              ? `inset 0 0 0 1.5px ${refMatch.color}`
                              : inSel
                                ? 'inset 0 0 0 1px rgba(16,124,65,0.22)'
                                : undefined,
                        }}
                      >
                        {/* Conditional Data Bar */}
                        {dataBarPct > 0 && (
                          <div
                            className="absolute inset-y-1 left-1 rounded-[2px] pointer-events-none"
                            style={{ width: `calc(${dataBarPct}% - 8px)`, backgroundColor: dataBarColor, opacity: 0.7 }}
                          />
                        )}

                        {/* Selection subtle tint */}
                        {inSel && !isActive && (
                          <div className="absolute inset-0 bg-excel-700/10 dark:bg-emerald-500/15 pointer-events-none" />
                        )}

                        {/* Inline Editor vs Display */}
                        {isEditingThis ? (
                          <input
                            autoFocus
                            value={editing.value}
                            onChange={(e) => onEditChange(e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                e.preventDefault();
                                onCommitEdit('down');
                              } else if (e.key === 'Tab') {
                                e.preventDefault();
                                onCommitEdit('right');
                              } else if (e.key === 'Escape') {
                                e.preventDefault();
                                onCancelEdit();
                              }
                            }}
                            className="cell-editing-input relative z-10 font-mono"
                          />
                        ) : (
                          <div className="relative z-[1] flex items-center gap-1 w-full h-full overflow-hidden">
                            {cell?.hyperlink ? (
                              <a
                                href={cell.hyperlink.url}
                                target="_blank"
                                rel="noopener noreferrer"
                                onClick={(e) => e.stopPropagation()}
                                className="text-blue-600 dark:text-blue-400 underline inline-flex items-center gap-1 truncate"
                              >
                                <span className="truncate">{cell.hyperlink.label || displayText || cell.hyperlink.url}</span>
                                <ExternalLink className="w-2.5 h-2.5 shrink-0" />
                              </a>
                            ) : (
                              <span className="flex-1 truncate">{displayText}</span>
                            )}

                            {/* Data Validation Dropdown Picker */}
                            {isActive && listOptions && !sheet.protected && (
                              <select
                                value={String(evaluated ?? '')}
                                onChange={(e) => onSetCellDirect(r, c, e.target.value)}
                                onMouseDown={(e) => e.stopPropagation()}
                                aria-label="Choose valid option"
                                className="w-5 h-5 text-xs bg-slate-100 dark:bg-slate-800 border border-slate-300 dark:border-slate-600 rounded shrink-0 cursor-pointer"
                              >
                                <option value=""> </option>
                                {listOptions.map((opt) => (
                                  <option key={opt} value={opt}>{opt}</option>
                                ))}
                              </select>
                            )}

                            {/* Filter dropdown trigger */}
                            {hasFilterBtn && (
                              <button
                                onMouseDown={(e) => e.stopPropagation()}
                                onClick={(e) => {
                                  e.stopPropagation();
                                  const rect = (e.currentTarget as HTMLElement).getBoundingClientRect();
                                  setFilterDropdown({ col: c, x: rect.left, y: rect.bottom + 2 });
                                }}
                                title="Filter column"
                                className={`w-4 h-4 rounded-sm flex items-center justify-center shrink-0 ${
                                  sheet.filter?.criteria?.[c]
                                    ? 'bg-excel-700 text-white'
                                    : 'bg-white/80 dark:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-300 dark:border-slate-600'
                                }`}
                              >
                                <ChevronDown className="w-3 h-3" />
                              </button>
                            )}
                          </div>
                        )}

                        {/* Comment indicator triangle */}
                        {cell?.comment && (
                          <span
                            className="absolute top-0 right-0 w-0 h-0 pointer-events-none"
                            style={{
                              borderStyle: 'solid',
                              borderWidth: '0 6px 6px 0',
                              borderColor: 'transparent #d97706 transparent transparent',
                            }}
                          />
                        )}

                        {/* Fill handle */}
                        {isFillCorner && !sheet.protected && (
                          <div
                            onMouseDown={(e) => {
                              e.stopPropagation();
                              e.preventDefault();
                              setFillTarget({ r2: sel.r2, c2: sel.c2 });
                            }}
                            title="Drag to auto-fill"
                            className="absolute -right-[3px] -bottom-[3px] w-[7px] h-[7px] bg-excel-700 border border-white cursor-crosshair z-20"
                          />
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
          </tbody>
        </table>

        {/* Embedded Interactive Charts */}
        {sheet.charts.map((chart) => (
          <ChartOverlay
            key={chart.id}
            chart={chart}
            sheetId={sheet.id}
            evaluator={evaluator}
            onUpdate={(patch) => onUpdateChart(chart.id, patch)}
            onEdit={() => onEditChart(chart.id)}
            onDelete={() => onDeleteChart(chart.id)}
          />
        ))}
      </div>

      {/* Hovered Comment Popover */}
      {hoveredComment && (
        <div
          className="fixed z-50 max-w-xs px-3 py-2 text-xs bg-amber-50 dark:bg-amber-950 border border-amber-300 dark:border-amber-700 rounded shadow-lg pointer-events-none"
          style={{ left: hoveredComment.x + 12, top: hoveredComment.y + 12 }}
        >
          <div className="flex items-center gap-1 font-semibold text-amber-900 dark:text-amber-200 mb-0.5">
            <MessageSquare className="w-3 h-3" /> Note
          </div>
          <p className="text-amber-950 dark:text-amber-100 whitespace-pre-wrap">{hoveredComment.text}</p>
        </div>
      )}

      {/* AutoFilter Dropdown */}
      {filterDropdown && (
        <>
          <div className="fixed inset-0 z-40" onClick={() => setFilterDropdown(null)} />
          <div
            className="fixed z-50 w-52 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-xl p-2 text-xs"
            style={{ left: Math.min(filterDropdown.x, window.innerWidth - 220), top: filterDropdown.y }}
          >
            <div className="font-semibold mb-1.5 text-slate-700 dark:text-slate-200">
              Filter Column {colToLetter(filterDropdown.col)}
            </div>
            <div className="max-h-48 overflow-y-auto space-y-1 mb-2">
              {filterOptions.map((opt) => {
                const activeCrit = sheet.filter?.criteria?.[filterDropdown.col];
                const checked = !activeCrit || activeCrit.includes(opt);
                return (
                  <label key={opt} className="flex items-center gap-2 px-1 py-0.5 hover:bg-slate-100 dark:hover:bg-slate-800 rounded cursor-pointer">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => {
                        const base = activeCrit ? new Set(activeCrit) : new Set(filterOptions);
                        if (base.has(opt)) base.delete(opt);
                        else base.add(opt);
                        onToggleFilterColumn(
                          filterDropdown.col,
                          base.size === filterOptions.length ? null : Array.from(base)
                        );
                      }}
                    />
                    <span className="truncate">{opt === '' ? '(Blanks)' : opt}</span>
                  </label>
                );
              })}
            </div>
            <button
              onClick={() => {
                onToggleFilterColumn(filterDropdown.col, null);
                setFilterDropdown(null);
              }}
              className="w-full py-1 text-center text-excel-700 dark:text-emerald-400 hover:bg-slate-100 dark:hover:bg-slate-800 rounded font-medium"
            >
              Show All Values
            </button>
          </div>
        </>
      )}

      {/* Right-click Cell Context Menu */}
      {ctxMenu && (
        <>
          <div className="fixed inset-0 z-40" onClick={() => setCtxMenu(null)} />
          <div
            className="fixed z-50 w-48 bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-xl py-1 text-xs"
            style={{
              left: Math.min(ctxMenu.x, window.innerWidth - 200),
              top: Math.min(ctxMenu.y, window.innerHeight - 280),
            }}
          >
            {[
              ['cut', 'Cut'],
              ['copy', 'Copy'],
              ['paste', 'Paste'],
              ['sep1', ''],
              ['rowAbove', 'Insert Row Above'],
              ['colLeft', 'Insert Column Left'],
              ['delRow', 'Delete Row'],
              ['delCol', 'Delete Column'],
              ['sep2', ''],
              ['merge', 'Merge / Unmerge'],
              ['comment', 'Add / Edit Comment'],
              ['hyperlink', 'Insert Hyperlink'],
              ['clear', 'Clear Contents'],
            ].map(([act, lbl]) =>
              act.startsWith('sep') ? (
                <div key={act} className="my-1 border-t border-slate-100 dark:border-slate-800" />
              ) : (
                <button
                  key={act}
                  onClick={() => {
                    onContextAction(act, ctxMenu.r, ctxMenu.c);
                    setCtxMenu(null);
                  }}
                  className="w-full text-left px-3 py-1.5 hover:bg-slate-100 dark:hover:bg-slate-800"
                >
                  {lbl}
                </button>
              )
            )}
          </div>
        </>
      )}
    </div>
  );
};
