import React, { useEffect, useMemo, useState } from 'react';
import { X, Search, Printer, Plus, Trash2 } from 'lucide-react';
import type {
  ActiveModal,
  ChartConfig,
  ChartType,
  ConditionalRule,
  NamedRange,
  PageSetup,
  SelectionState,
  SheetData,
  TableTheme,
  ValidationRule,
  WorkbookData,
} from '../spreadsheet/types';
import { FORMULA_CATALOG, WorkbookEvaluator } from '../spreadsheet/formulaEngine';
import { cellKey, colToLetter, formatCellValue, formatRange, getUsedBounds, parseRange } from '../spreadsheet/utils';

interface ToolModalsProps {
  modal: ActiveModal;
  workbook: WorkbookData;
  sheet: SheetData;
  selection: SelectionState;
  evaluator: WorkbookEvaluator;
  editingChartId: string | null;
  onClose: () => void;
  onFindReplace: (find: string, replace: string, replaceAll: boolean, matchCase: boolean) => number;
  onSortCustom: (col: number, direction: 'asc' | 'desc', hasHeader: boolean) => void;
  onRemoveDuplicates: (hasHeader: boolean) => number;
  onTextToColumns: (delimiter: string) => void;
  onSetValidation: (rule: ValidationRule | undefined) => void;
  onAddConditionalRule: (rule: Omit<ConditionalRule, 'id'>) => void;
  onRemoveConditionalRule: (id: string) => void;
  onCreatePivotTable: (range: string, rowCol: number, valCol: number, agg: 'sum' | 'avg' | 'count' | 'min' | 'max') => void;
  onAddNamedRange: (name: string, range: string) => void;
  onDeleteNamedRange: (id: string) => void;
  onSaveChart: (cfg: Omit<ChartConfig, 'id' | 'x' | 'y' | 'width' | 'height'>, editId?: string | null) => void;
  onInsertFunction: (signature: string) => void;
  onFormatTable: (range: string, name: string, theme: TableTheme) => void;
  onSaveComment: (text: string) => void;
  onSaveHyperlink: (url: string, label: string) => void;
  onApplySubtotals: (groupCol: number, sumCol: number) => void;
  onSetProtectSheet: (locked: boolean, password?: string) => boolean;
  onSetProtectWorkbook: (locked: boolean, password?: string) => boolean;
  onUpdatePageSetup: (patch: Partial<PageSetup>) => void;
  onApplyCustomFormat: (pattern: string) => void;
  onGroupRange: (kind: 'row' | 'col', action: 'group' | 'ungroup') => void;
  onSetFreeze: (rows: number, cols: number) => void;
  onSaveAs: (name: string, format: 'local' | 'xlsx' | 'csv' | 'json') => void;
}

const Shell: React.FC<{ title: string; wide?: boolean; onClose: () => void; children: React.ReactNode }> = ({
  title,
  wide,
  onClose,
  children,
}) => (
  <div className="fixed inset-0 z-50 bg-slate-950/50 flex items-center justify-center p-4 no-print" onClick={onClose}>
    <div
      className={`bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-lg shadow-2xl w-full ${
        wide ? 'max-w-3xl' : 'max-w-md'
      } max-h-[88vh] flex flex-col overflow-hidden text-slate-900 dark:text-slate-100`}
      onClick={(e) => e.stopPropagation()}
    >
      <div className="flex items-center justify-between px-4 py-3 border-b border-slate-200 dark:border-slate-800 shrink-0">
        <h3 className="text-sm font-semibold" style={{ fontFamily: 'var(--font-display)' }}>
          {title}
        </h3>
        <button onClick={onClose} className="p-1 rounded hover:bg-slate-100 dark:hover:bg-slate-800 text-slate-500">
          <X className="w-4 h-4" />
        </button>
      </div>
      <div className="p-4 overflow-y-auto space-y-4 text-xs">{children}</div>
    </div>
  </div>
);

const inp =
  'w-full px-2.5 py-1.5 text-xs rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-950 text-slate-900 dark:text-slate-100 focus:outline-none focus:border-excel-700';
const btnP =
  'px-3.5 py-1.5 rounded text-xs font-medium bg-excel-700 hover:bg-excel-800 text-white transition-colors';
const btnS =
  'px-3 py-1.5 rounded text-xs font-medium border border-slate-300 dark:border-slate-700 hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors';

export const ToolModals: React.FC<ToolModalsProps> = (props) => {
  const { modal, sheet, workbook, selection, evaluator, editingChartId, onClose } = props;
  const selRangeStr = formatRange(selection.range.r1, selection.range.c1, selection.range.r2, selection.range.c2);
  const activeCell = sheet.cells[cellKey(selection.active.r, selection.active.c)];

  // Local state for dialogs
  const [findTxt, setFindTxt] = useState('');
  const [repTxt, setRepTxt] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');

  const [sortCol, setSortCol] = useState(selection.range.c1);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [hasHeader, setHasHeader] = useState(true);

  const [delim, setDelim] = useState(',');

  const [valType, setValType] = useState<'list' | 'number' | 'textLength'>(activeCell?.validation?.type || 'list');
  const [valOp, setValOp] = useState<'between' | 'gt' | 'gte' | 'lt' | 'lte' | 'eq'>(activeCell?.validation?.operator || 'between');
  const [val1, setVal1] = useState(activeCell?.validation?.value1 || 'Yes,No,Maybe');
  const [val2, setVal2] = useState(activeCell?.validation?.value2 || '');

  const [cfType, setCfType] = useState<ConditionalRule['type']>('gt');
  const [cfVal1, setCfVal1] = useState('100');
  const [cfVal2, setCfVal2] = useState('500');
  const [cfBg, setCfBg] = useState('#dcfce7');
  const [cfFg, setCfFg] = useState('#166534');
  const [cfRange, setCfRange] = useState(selRangeStr);

  const [pivotRange, setPivotRange] = useState(selRangeStr);
  const [pivotRowCol, setPivotRowCol] = useState(0);
  const [pivotValCol, setPivotValCol] = useState(1);
  const [pivotAgg, setPivotAgg] = useState<'sum' | 'avg' | 'count' | 'min' | 'max'>('sum');

  const [nrName, setNrName] = useState('');
  const [nrRange, setNrRange] = useState(selRangeStr);

  const existingChart = editingChartId ? sheet.charts.find((c) => c.id === editingChartId) : undefined;
  const [chType, setChType] = useState<ChartType>(existingChart?.type || 'column');
  const [chTitle, setChTitle] = useState(existingChart?.title || 'Chart Title');
  const [chRange, setChRange] = useState(existingChart?.range || selRangeStr);
  const [chLegend, setChLegend] = useState(existingChart?.showLegend ?? true);
  const [chLabels, setChLabels] = useState(existingChart?.showLabels ?? false);

  const [fnQuery, setFnQuery] = useState('');
  const [fnCat, setFnCat] = useState<string>('All');

  const [tblName, setTblName] = useState(`Table${(sheet.tables?.length || 0) + 1}`);
  const [tblRange, setTblRange] = useState(selRangeStr);
  const [tblTheme, setTblTheme] = useState<TableTheme>('green');

  const [commentTxt, setCommentTxt] = useState(activeCell?.comment || '');
  const [hlUrl, setHlUrl] = useState(activeCell?.hyperlink?.url || 'https://');
  const [hlLabel, setHlLabel] = useState(activeCell?.hyperlink?.label || '');

  const [subGroupCol, setSubGroupCol] = useState(selection.range.c1);
  const [subSumCol, setSubSumCol] = useState(Math.min(selection.range.c2, selection.range.c1 + 1));

  const [pwInput, setPwInput] = useState('');
  const [customFmt, setCustomFmt] = useState(activeCell?.style?.customFormat || '$#,##0.00');
  const [freezeR, setFreezeR] = useState(sheet.frozenRows || selection.active.r);
  const [freezeC, setFreezeC] = useState(sheet.frozenCols || selection.active.c);

  const [saveAsName, setSaveAsName] = useState(workbook.name);
  const [saveAsFormat, setSaveAsFormat] = useState<'local' | 'xlsx' | 'csv' | 'json'>('xlsx');

  useEffect(() => {
    if (modal === 'saveAs') {
      setSaveAsName(workbook.name);
      setSaveAsFormat('xlsx');
    }
  }, [modal, workbook.name]);

  const fnCategories = ['All', 'Math & Trig', 'Statistical', 'Logical', 'Lookup & Ref', 'Text', 'Date & Time', 'Financial', 'Information'];
  const filteredFns = useMemo(() => {
    const q = fnQuery.trim().toLowerCase();
    return FORMULA_CATALOG.filter((f) => {
      if (fnCat !== 'All' && f.category !== fnCat) return false;
      if (!q) return true;
      return f.name.toLowerCase().includes(q) || f.description.toLowerCase().includes(q);
    });
  }, [fnQuery, fnCat]);

  if (!modal) return null;

  if (modal === 'findReplace') {
    return (
      <Shell title="Find & Replace" onClose={onClose}>
        <div className="space-y-3">
          <div>
            <label className="block text-slate-600 dark:text-slate-400 mb-1">Find text</label>
            <input autoFocus value={findTxt} onChange={(e) => setFindTxt(e.target.value)} className={inp} placeholder="Search term..." />
          </div>
          <div>
            <label className="block text-slate-600 dark:text-slate-400 mb-1">Replace with</label>
            <input value={repTxt} onChange={(e) => setRepTxt(e.target.value)} className={inp} placeholder="Replacement text..." />
          </div>
          <label className="flex items-center gap-2">
            <input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} />
            Match case
          </label>
          {statusMsg && <p className="text-excel-700 dark:text-emerald-400 font-medium">{statusMsg}</p>}
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={() => setStatusMsg(`${props.onFindReplace(findTxt, repTxt, false, matchCase)} match(es) updated.`)}>
              Replace First
            </button>
            <button className={btnP} onClick={() => setStatusMsg(`Replaced ${props.onFindReplace(findTxt, repTxt, true, matchCase)} cell(s).`)}>
              Replace All
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'sort') {
    const cols: number[] = [];
    for (let c = selection.range.c1; c <= Math.max(selection.range.c2, selection.range.c1 + 5); c++) cols.push(c);
    return (
      <Shell title="Custom Sort" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-500">Range: <strong className="font-mono">{selRangeStr}</strong></p>
          <div>
            <label className="block mb-1">Sort by column</label>
            <select value={sortCol} onChange={(e) => setSortCol(Number(e.target.value))} className={inp}>
              {cols.map((c) => <option key={c} value={c}>Column {colToLetter(c)}</option>)}
            </select>
          </div>
          <div>
            <label className="block mb-1">Order</label>
            <select value={sortDir} onChange={(e) => setSortDir(e.target.value as 'asc' | 'desc')} className={inp}>
              <option value="asc">Ascending (A to Z, smallest first)</option>
              <option value="desc">Descending (Z to A, largest first)</option>
            </select>
          </div>
          <label className="flex items-center gap-2">
            <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
            Selection has header row
          </label>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onSortCustom(sortCol, sortDir, hasHeader); onClose(); }}>Apply Sort</button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'removeDuplicates') {
    return (
      <Shell title="Remove Duplicates" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            Removes rows with identical values across range <strong className="font-mono">{selRangeStr}</strong>.
          </p>
          <label className="flex items-center gap-2">
            <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
            My data has headers
          </label>
          {statusMsg && <p className="text-excel-700 font-medium">{statusMsg}</p>}
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Close</button>
            <button className={btnP} onClick={() => setStatusMsg(`Removed ${props.onRemoveDuplicates(hasHeader)} duplicate row(s).`)}>
              Remove Duplicates
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'textToColumns') {
    return (
      <Shell title="Text to Columns" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            Splits text in the selected column across adjacent columns to the right.
          </p>
          <div>
            <label className="block mb-1">Delimiter</label>
            <select value={delim} onChange={(e) => setDelim(e.target.value)} className={inp}>
              <option value=",">Comma (,)</option>
              <option value=";">Semicolon (;)</option>
              <option value="\t">Tab</option>
              <option value=" ">Space</option>
              <option value="|">Pipe (|)</option>
              <option value="-">Hyphen (-)</option>
            </select>
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onTextToColumns(delim === '\\t' ? '\t' : delim); onClose(); }}>
              Split Columns
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'dataValidation') {
    return (
      <Shell title="Data Validation" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-500">Applying to: <strong className="font-mono">{selRangeStr}</strong></p>
          <div>
            <label className="block mb-1">Rule Type</label>
            <select value={valType} onChange={(e) => setValType(e.target.value as ValidationRule['type'])} className={inp}>
              <option value="list">Dropdown List</option>
              <option value="number">Number Range</option>
              <option value="textLength">Text Length</option>
            </select>
          </div>
          {valType === 'list' ? (
            <div>
              <label className="block mb-1">Comma-separated options</label>
              <input value={val1} onChange={(e) => setVal1(e.target.value)} className={inp} placeholder="Approved,Pending,Rejected" />
            </div>
          ) : (
            <>
              <div>
                <label className="block mb-1">Condition</label>
                <select value={valOp} onChange={(e) => setValOp(e.target.value as 'between' | 'gt' | 'gte' | 'lt' | 'lte' | 'eq')} className={inp}>
                  <option value="between">Between</option>
                  <option value="gt">Greater than</option>
                  <option value="gte">Greater than or equal</option>
                  <option value="lt">Less than</option>
                  <option value="lte">Less than or equal</option>
                  <option value="eq">Equal to</option>
                </select>
              </div>
              <div className="grid grid-cols-2 gap-2">
                <input value={val1} onChange={(e) => setVal1(e.target.value)} className={inp} placeholder="Min / Value" />
                {valOp === 'between' && (
                  <input value={val2} onChange={(e) => setVal2(e.target.value)} className={inp} placeholder="Max value" />
                )}
              </div>
            </>
          )}
          <div className="flex justify-between pt-2">
            <button className={btnS} onClick={() => { props.onSetValidation(undefined); onClose(); }}>
              Clear Rule
            </button>
            <div className="flex gap-2">
              <button className={btnS} onClick={onClose}>Cancel</button>
              <button
                className={btnP}
                onClick={() => {
                  props.onSetValidation({ type: valType, operator: valOp, value1: val1, value2: val2, allowBlank: true });
                  onClose();
                }}
              >
                Apply Rule
              </button>
            </div>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'conditionalFormatting') {
    return (
      <Shell title="Conditional Formatting" onClose={onClose}>
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block mb-1">Range</label>
              <input value={cfRange} onChange={(e) => setCfRange(e.target.value)} className={`${inp} font-mono`} />
            </div>
            <div>
              <label className="block mb-1">Rule</label>
              <select value={cfType} onChange={(e) => setCfType(e.target.value as ConditionalRule['type'])} className={inp}>
                <option value="gt">Greater than</option>
                <option value="lt">Less than</option>
                <option value="eq">Equal to</option>
                <option value="between">Between</option>
                <option value="contains">Text contains</option>
                <option value="duplicate">Duplicate values</option>
                <option value="databar">Data Bar (visual scale)</option>
              </select>
            </div>
          </div>
          {!['duplicate', 'databar'].includes(cfType) && (
            <div className="grid grid-cols-2 gap-2">
              <input value={cfVal1} onChange={(e) => setCfVal1(e.target.value)} className={inp} placeholder="Value 1" />
              {cfType === 'between' && (
                <input value={cfVal2} onChange={(e) => setCfVal2(e.target.value)} className={inp} placeholder="Value 2" />
              )}
            </div>
          )}
          <div className="grid grid-cols-2 gap-2">
            <label className="flex items-center gap-2">
              Fill: <input type="color" value={cfBg} onChange={(e) => setCfBg(e.target.value)} className="w-8 h-6" />
            </label>
            <label className="flex items-center gap-2">
              Text: <input type="color" value={cfFg} onChange={(e) => setCfFg(e.target.value)} className="w-8 h-6" />
            </label>
          </div>
          <div className="flex justify-end">
            <button
              className={btnP}
              onClick={() => props.onAddConditionalRule({ range: cfRange, type: cfType, value1: cfVal1, value2: cfVal2, bgColor: cfBg, color: cfFg })}
            >
              Add Rule
            </button>
          </div>
          {sheet.conditionalRules.length > 0 && (
            <div className="border-t border-slate-200 dark:border-slate-800 pt-3 space-y-1.5">
              <p className="font-semibold text-slate-600 dark:text-slate-400">Active Rules</p>
              {sheet.conditionalRules.map((r) => (
                <div key={r.id} className="flex items-center justify-between px-2.5 py-1.5 bg-slate-50 dark:bg-slate-800 rounded">
                  <span className="font-mono">{r.range} · {r.type} {r.value1 || ''}</span>
                  <button onClick={() => props.onRemoveConditionalRule(r.id)} className="text-red-600 hover:underline">Remove</button>
                </div>
              ))}
            </div>
          )}
        </div>
      </Shell>
    );
  }

  if (modal === 'pivotTable') {
    const pr = parseRange(pivotRange);
    const headers: { idx: number; label: string }[] = [];
    if (pr) {
      for (let c = pr.c1; c <= pr.c2; c++) {
        const hv = evaluator.getCellValue(sheet.id, pr.r1, c);
        headers.push({ idx: c - pr.c1, label: `${colToLetter(c)} — ${hv ?? 'Column'}` });
      }
    }
    return (
      <Shell title="Create Pivot Table" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            Generates a new aggregated summary worksheet from your selected table range.
          </p>
          <div>
            <label className="block mb-1">Source Range (including headers)</label>
            <input value={pivotRange} onChange={(e) => setPivotRange(e.target.value)} className={`${inp} font-mono`} />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block mb-1">Group By (Rows)</label>
              <select value={pivotRowCol} onChange={(e) => setPivotRowCol(Number(e.target.value))} className={inp}>
                {headers.map((h) => <option key={h.idx} value={h.idx}>{h.label}</option>)}
              </select>
            </div>
            <div>
              <label className="block mb-1">Value Column</label>
              <select value={pivotValCol} onChange={(e) => setPivotValCol(Number(e.target.value))} className={inp}>
                {headers.map((h) => <option key={h.idx} value={h.idx}>{h.label}</option>)}
              </select>
            </div>
          </div>
          <div>
            <label className="block mb-1">Aggregation</label>
            <select value={pivotAgg} onChange={(e) => setPivotAgg(e.target.value as 'sum' | 'avg' | 'count' | 'min' | 'max')} className={inp}>
              <option value="sum">Sum</option>
              <option value="avg">Average</option>
              <option value="count">Count</option>
              <option value="min">Minimum</option>
              <option value="max">Maximum</option>
            </select>
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onCreatePivotTable(pivotRange, pivotRowCol, pivotValCol, pivotAgg); onClose(); }}>
              Generate Pivot Sheet
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'namedRanges') {
    return (
      <Shell title="Name Manager" onClose={onClose}>
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-2">
            <input value={nrName} onChange={(e) => setNrName(e.target.value)} className={inp} placeholder="Range name (e.g. Q1Sales)" />
            <input value={nrRange} onChange={(e) => setNrRange(e.target.value)} className={`${inp} font-mono`} placeholder="A1:C10" />
          </div>
          <div className="flex justify-end">
            <button
              className={`${btnP} inline-flex items-center gap-1`}
              onClick={() => {
                if (nrName.trim()) {
                  props.onAddNamedRange(nrName.trim(), nrRange.trim());
                  setNrName('');
                }
              }}
            >
              <Plus className="w-3.5 h-3.5" /> Add Name
            </button>
          </div>
          <div className="border-t border-slate-200 dark:border-slate-800 pt-2 space-y-1.5">
            {workbook.namedRanges.length === 0 ? (
              <p className="text-slate-400">No named ranges defined yet.</p>
            ) : (
              workbook.namedRanges.map((nr: NamedRange) => {
                const sn = workbook.sheets.find((s) => s.id === nr.sheetId)?.name || 'Sheet';
                return (
                  <div key={nr.id} className="flex items-center justify-between px-2.5 py-1.5 bg-slate-50 dark:bg-slate-800 rounded">
                    <span className="font-mono"><strong>{nr.name}</strong> → {sn}!{nr.range}</span>
                    <button onClick={() => props.onDeleteNamedRange(nr.id)} className="text-red-600">
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                );
              })
            )}
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'insertChart' || modal === 'editChart') {
    return (
      <Shell title={modal === 'editChart' ? 'Edit Chart' : 'Insert Chart'} onClose={onClose}>
        <div className="space-y-3">
          <div>
            <label className="block mb-1">Chart Title</label>
            <input value={chTitle} onChange={(e) => setChTitle(e.target.value)} className={inp} />
          </div>
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block mb-1">Chart Type</label>
              <select value={chType} onChange={(e) => setChType(e.target.value as ChartType)} className={inp}>
                <option value="column">Column Chart</option>
                <option value="bar">Bar Chart (Horizontal)</option>
                <option value="line">Line Chart</option>
                <option value="area">Area Chart</option>
                <option value="pie">Pie Chart</option>
              </select>
            </div>
            <div>
              <label className="block mb-1">Data Range</label>
              <input value={chRange} onChange={(e) => setChRange(e.target.value)} className={`${inp} font-mono`} placeholder="A1:D6" />
            </div>
          </div>
          <div className="flex items-center gap-4">
            <label className="flex items-center gap-1.5">
              <input type="checkbox" checked={chLegend} onChange={(e) => setChLegend(e.target.checked)} />
              Show Legend
            </label>
            <label className="flex items-center gap-1.5">
              <input type="checkbox" checked={chLabels} onChange={(e) => setChLabels(e.target.checked)} />
              Show Data Labels
            </label>
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button
              className={btnP}
              onClick={() => {
                props.onSaveChart(
                  { type: chType, title: chTitle, range: chRange, showLegend: chLegend, showLabels: chLabels },
                  modal === 'editChart' ? editingChartId : null
                );
                onClose();
              }}
            >
              {modal === 'editChart' ? 'Update Chart' : 'Insert Chart'}
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'functionPicker') {
    return (
      <Shell title={`Insert Function (${FORMULA_CATALOG.length} Available)`} wide onClose={onClose}>
        <div className="space-y-3">
          <div className="flex flex-wrap gap-2">
            <div className="relative flex-1 min-w-[180px]">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
              <input
                autoFocus
                value={fnQuery}
                onChange={(e) => setFnQuery(e.target.value)}
                placeholder="Search functions (e.g. XLOOKUP, SUMIF, PMT)..."
                className={`${inp} pl-8`}
              />
            </div>
            <select value={fnCat} onChange={(e) => setFnCat(e.target.value)} className="px-2 py-1.5 text-xs border border-slate-300 dark:border-slate-700 rounded bg-white dark:bg-slate-950">
              {fnCategories.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          <div className="max-h-96 overflow-y-auto divide-y divide-slate-100 dark:divide-slate-800 border border-slate-200 dark:border-slate-800 rounded">
            {filteredFns.map((f) => (
              <button
                key={f.name}
                onClick={() => {
                  props.onInsertFunction(`=${f.name}(`);
                  onClose();
                }}
                className="w-full text-left px-3 py-2 hover:bg-excel-50 dark:hover:bg-emerald-950/40 flex flex-col"
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="font-mono font-semibold text-excel-700 dark:text-emerald-400">{f.signature}</span>
                  <span className="text-[10px] text-slate-400 shrink-0">{f.category}</span>
                </div>
                <span className="text-slate-600 dark:text-slate-400 mt-0.5">{f.description}</span>
              </button>
            ))}
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'formatTable') {
    return (
      <Shell title="Format as Table" onClose={onClose}>
        <div className="space-y-3">
          <input value={tblName} onChange={(e) => setTblName(e.target.value)} className={inp} placeholder="Table name" />
          <input value={tblRange} onChange={(e) => setTblRange(e.target.value)} className={`${inp} font-mono`} placeholder="A1:E10" />
          <div className="grid grid-cols-4 gap-2">
            {(['green', 'blue', 'slate', 'amber'] as TableTheme[]).map((t) => (
              <button
                key={t}
                onClick={() => setTblTheme(t)}
                className={`py-2 rounded border text-xs capitalize ${
                  tblTheme === t ? 'border-excel-700 ring-2 ring-excel-700/30 font-semibold' : 'border-slate-300 dark:border-slate-700'
                }`}
              >
                {t}
              </button>
            ))}
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onFormatTable(tblRange, tblName, tblTheme); onClose(); }}>
              Apply Table Style
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'comment') {
    return (
      <Shell title={`Comment / Note — ${colToLetter(selection.active.c)}${selection.active.r + 1}`} onClose={onClose}>
        <div className="space-y-3">
          <textarea autoFocus rows={4} value={commentTxt} onChange={(e) => setCommentTxt(e.target.value)} className={inp} placeholder="Enter note for this cell..." />
          <div className="flex justify-between">
            <button className={btnS} onClick={() => { props.onSaveComment(''); onClose(); }}>Delete Note</button>
            <div className="flex gap-2">
              <button className={btnS} onClick={onClose}>Cancel</button>
              <button className={btnP} onClick={() => { props.onSaveComment(commentTxt); onClose(); }}>Save Note</button>
            </div>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'hyperlink') {
    return (
      <Shell title="Insert Hyperlink" onClose={onClose}>
        <div className="space-y-3">
          <div>
            <label className="block mb-1">URL</label>
            <input autoFocus value={hlUrl} onChange={(e) => setHlUrl(e.target.value)} className={inp} placeholder="https://example.com" />
          </div>
          <div>
            <label className="block mb-1">Display Label (optional)</label>
            <input value={hlLabel} onChange={(e) => setHlLabel(e.target.value)} className={inp} placeholder="Visit site" />
          </div>
          <div className="flex justify-between">
            <button className={btnS} onClick={() => { props.onSaveHyperlink('', ''); onClose(); }}>Remove Link</button>
            <div className="flex gap-2">
              <button className={btnS} onClick={onClose}>Cancel</button>
              <button className={btnP} onClick={() => { props.onSaveHyperlink(hlUrl, hlLabel); onClose(); }}>Apply Link</button>
            </div>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'subtotals') {
    const cols: number[] = [];
    for (let c = selection.range.c1; c <= selection.range.c2; c++) cols.push(c);
    return (
      <Shell title="Insert Subtotals" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            Inserts automatic SUM subtotal rows whenever values change in the grouping column.
          </p>
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block mb-1">At each change in</label>
              <select value={subGroupCol} onChange={(e) => setSubGroupCol(Number(e.target.value))} className={inp}>
                {cols.map((c) => <option key={c} value={c}>Col {colToLetter(c)}</option>)}
              </select>
            </div>
            <div>
              <label className="block mb-1">Sum column</label>
              <select value={subSumCol} onChange={(e) => setSubSumCol(Number(e.target.value))} className={inp}>
                {cols.map((c) => <option key={c} value={c}>Col {colToLetter(c)}</option>)}
              </select>
            </div>
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onApplySubtotals(subGroupCol, subSumCol); onClose(); }}>Insert Subtotals</button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'groupOutline') {
    return (
      <Shell title="Group & Outline" onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            Group rows or columns in range <strong className="font-mono">{selRangeStr}</strong> so you can collapse and expand them from the header +/- button.
          </p>
          <div className="grid grid-cols-2 gap-2">
            <button className={btnP} onClick={() => { props.onGroupRange('row', 'group'); onClose(); }}>Group Rows</button>
            <button className={btnP} onClick={() => { props.onGroupRange('col', 'group'); onClose(); }}>Group Columns</button>
            <button className={btnS} onClick={() => { props.onGroupRange('row', 'ungroup'); onClose(); }}>Ungroup Rows</button>
            <button className={btnS} onClick={() => { props.onGroupRange('col', 'ungroup'); onClose(); }}>Ungroup Columns</button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'freezePanes') {
    return (
      <Shell title="Freeze Panes" onClose={onClose}>
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="block mb-1">Freeze Top Rows</label>
              <input type="number" min={0} max={20} value={freezeR} onChange={(e) => setFreezeR(Number(e.target.value))} className={inp} />
            </div>
            <div>
              <label className="block mb-1">Freeze Left Columns</label>
              <input type="number" min={0} max={10} value={freezeC} onChange={(e) => setFreezeC(Number(e.target.value))} className={inp} />
            </div>
          </div>
          <div className="flex flex-wrap gap-2">
            <button className={btnS} onClick={() => { props.onSetFreeze(1, 0); onClose(); }}>Top Row Only</button>
            <button className={btnS} onClick={() => { props.onSetFreeze(0, 1); onClose(); }}>First Column Only</button>
            <button className={btnS} onClick={() => { props.onSetFreeze(0, 0); onClose(); }}>Unfreeze All</button>
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onSetFreeze(freezeR, freezeC); onClose(); }}>Apply Freeze</button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'customFormat') {
    return (
      <Shell title="Custom Number Format" onClose={onClose}>
        <div className="space-y-3">
          <input value={customFmt} onChange={(e) => setCustomFmt(e.target.value)} className={`${inp} font-mono`} placeholder="$#,##0.00" />
          <div className="flex flex-wrap gap-1.5">
            {['$#,##0.00', '€#,##0.00', '0.00%', '#,##0', '0.00 kg', '#,##0 USD'].map((p) => (
              <button key={p} onClick={() => setCustomFmt(p)} className={`${btnS} font-mono`}>{p}</button>
            ))}
          </div>
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button className={btnP} onClick={() => { props.onApplyCustomFormat(customFmt); onClose(); }}>Apply Format</button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'protectSheet' || modal === 'protectWorkbook') {
    const isSheet = modal === 'protectSheet';
    const currentlyLocked = isSheet ? sheet.protected : workbook.protected;
    return (
      <Shell title={isSheet ? 'Protect Sheet' : 'Protect Workbook'} onClose={onClose}>
        <div className="space-y-3">
          <p className="text-slate-600 dark:text-slate-400">
            {currentlyLocked
              ? 'This item is currently protected. Enter its password (if one was set) to unlock.'
              : 'Optional password to prevent accidental edits.'}
          </p>
          <input
            type="password"
            value={pwInput}
            onChange={(e) => setPwInput(e.target.value)}
            className={inp}
            placeholder={currentlyLocked ? 'Enter password to unlock' : 'Optional password'}
          />
          {statusMsg && <p className="text-red-600">{statusMsg}</p>}
          <div className="flex justify-end gap-2 pt-2">
            <button className={btnS} onClick={onClose}>Cancel</button>
            <button
              className={btnP}
              onClick={() => {
                const ok = isSheet
                  ? props.onSetProtectSheet(!currentlyLocked, pwInput)
                  : props.onSetProtectWorkbook(!currentlyLocked, pwInput);
                if (ok) onClose();
                else setStatusMsg('Incorrect password.');
              }}
            >
              {currentlyLocked ? 'Unlock' : 'Enable Protection'}
            </button>
          </div>
        </div>
      </Shell>
    );
  }

  if (modal === 'printPreview') {
    const { maxR, maxC } = getUsedBounds(sheet);
    const ps = workbook.pageSetup;
    return (
      <Shell title="Print Preview & Page Setup" wide onClose={onClose}>
        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 pb-2 border-b border-slate-200 dark:border-slate-800">
          <select value={ps.orientation} onChange={(e) => props.onUpdatePageSetup({ orientation: e.target.value as 'portrait' | 'landscape' })} className={inp}>
            <option value="landscape">Landscape</option>
            <option value="portrait">Portrait</option>
          </select>
          <select value={ps.paperSize} onChange={(e) => props.onUpdatePageSetup({ paperSize: e.target.value as PageSetup['paperSize'] })} className={inp}>
            <option value="Letter">Letter</option>
            <option value="A4">A4</option>
            <option value="Legal">Legal</option>
          </select>
          <label className="flex items-center gap-1.5 px-2">
            <input type="checkbox" checked={ps.showGridlines} onChange={(e) => props.onUpdatePageSetup({ showGridlines: e.target.checked })} />
            Gridlines
          </label>
          <button onClick={() => window.print()} className={`${btnP} inline-flex items-center justify-center gap-1.5`}>
            <Printer className="w-3.5 h-3.5" /> Print / PDF
          </button>
        </div>
        <div className="overflow-auto border border-slate-300 dark:border-slate-700 bg-white text-slate-900 p-4 rounded max-h-96">
          <p className="text-sm font-bold mb-2">{workbook.name} — {sheet.name}</p>
          <table className="w-full border-collapse text-[11px]">
            <tbody>
              {Array.from({ length: Math.min(maxR + 1, 60) }, (_, r) => (
                <tr key={r}>
                  {Array.from({ length: Math.min(maxC + 1, 20) }, (_, c) => {
                    const cell = sheet.cells[cellKey(r, c)];
                    const val = evaluator.getCellValue(sheet.id, r, c);
                    return (
                      <td
                        key={c}
                        className={`px-2 py-1 ${ps.showGridlines ? 'border border-slate-300' : ''}`}
                        style={{
                          fontWeight: cell?.style?.bold ? 700 : 400,
                          backgroundColor: cell?.style?.bgColor,
                          color: cell?.style?.color,
                        }}
                      >
                        {formatCellValue(val, cell?.style)}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </Shell>
    );
  }

  if (modal === 'saveAs') {
    const extLabel: Record<'local' | 'xlsx' | 'csv' | 'json', string> = {
      local: 'Save as a new copy inside My Excel Zamshed (Recent Workbooks)',
      xlsx: 'Download Excel workbook (.xlsx) with formulas, merges & comments',
      csv: 'Download active worksheet values as CSV (.csv)',
      json: 'Download full lossless backup (.json) with charts, rules & styles',
    };
    const safeTrim = saveAsName.trim() || workbook.name;
    return (
      <Shell title="Save As" onClose={onClose}>
        <form
          className="space-y-4"
          onSubmit={(e) => {
            e.preventDefault();
            props.onSaveAs(safeTrim, saveAsFormat);
            onClose();
          }}
        >
          <div>
            <label className="block text-slate-600 dark:text-slate-400 mb-1">File / Workbook Name</label>
            <input
              autoFocus
              value={saveAsName}
              onChange={(e) => setSaveAsName(e.target.value)}
              placeholder="Enter workbook name"
              className={inp}
            />
          </div>

          <div className="space-y-2">
            <label className="block text-slate-600 dark:text-slate-400">Save Format</label>
            <div className="space-y-1.5">
              {([
                ['xlsx', 'Excel Workbook (.xlsx)'],
                ['local', 'Local Copy (My Excel Zamshed)'],
                ['csv', 'CSV Values (.csv)'],
                ['json', 'Full Backup (.json)'],
              ] as const).map(([fmt, label]) => (
                <label
                  key={fmt}
                  className={`flex items-start gap-2.5 p-2.5 rounded border cursor-pointer transition-colors ${
                    saveAsFormat === fmt
                      ? 'border-excel-700 bg-excel-50/60 dark:bg-emerald-950/30'
                      : 'border-slate-200 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-800/50'
                  }`}
                >
                  <input
                    type="radio"
                    name="saveAsFormat"
                    checked={saveAsFormat === fmt}
                    onChange={() => setSaveAsFormat(fmt)}
                    className="mt-0.5 accent-excel-700"
                  />
                  <div>
                    <div className="font-medium text-slate-900 dark:text-slate-100">{label}</div>
                    <div className="text-[11px] text-slate-500 dark:text-slate-400">{extLabel[fmt]}</div>
                  </div>
                </label>
              ))}
            </div>
          </div>

          <div className="flex justify-end gap-2 pt-2">
            <button type="button" className={btnS} onClick={onClose}>
              Cancel
            </button>
            <button type="submit" className={btnP}>
              {saveAsFormat === 'local' ? 'Save Copy' : `Save as .${saveAsFormat}`}
            </button>
          </div>
        </form>
      </Shell>
    );
  }

  if (modal === 'shortcuts') {
    const items = [
      ['Ctrl/Cmd + S', 'Save workbook locally'],
      ['Ctrl/Cmd + Shift + S / F12', 'Save As (copy or export file)'],
      ['Arrow Keys / Tab / Enter', 'Navigate active cell'],
      ['F2 or Double-click', 'Edit active cell'],
      ['Ctrl/Cmd + C / X / V', 'Copy, Cut, Paste (shifts formulas)'],
      ['Ctrl/Cmd + Z / Y', 'Undo / Redo'],
      ['Ctrl/Cmd + B / I / U', 'Bold, Italic, Underline'],
      ['Ctrl/Cmd + F', 'Find & Replace'],
      ['Delete / Backspace', 'Clear selected cell contents'],
      ['Shift + Arrow / Click', 'Extend range selection'],
    ];
    return (
      <Shell title="Keyboard Shortcuts" onClose={onClose}>
        <div className="divide-y divide-slate-100 dark:divide-slate-800">
          {items.map(([k, d]) => (
            <div key={k} className="py-2 flex items-center justify-between gap-4">
              <kbd className="px-2 py-0.5 font-mono bg-slate-100 dark:bg-slate-800 border border-slate-300 dark:border-slate-700 rounded text-[11px]">{k}</kbd>
              <span className="text-slate-600 dark:text-slate-400">{d}</span>
            </div>
          ))}
        </div>
      </Shell>
    );
  }

  // aboutCompat
  return (
    <Shell title="Compatibility & Supported Features" wide onClose={onClose}>
      <div className="space-y-3 text-slate-700 dark:text-slate-300">
        <p>
          <strong>My Excel Zamshed</strong> runs offline directly in your browser using local storage for workbooks, settings, and crash recovery.
        </p>
        <div className="grid sm:grid-cols-2 gap-3">
          <div className="p-3 bg-emerald-50 dark:bg-emerald-950/30 border border-emerald-200 dark:border-emerald-900 rounded">
            <p className="font-semibold text-emerald-900 dark:text-emerald-300 mb-1">Supported &amp; Working</p>
            <ul className="list-disc pl-4 space-y-1">
              <li>115+ formula functions including SUM, AVERAGE, IF, SUMIFS, COUNTIFS, VLOOKUP, XLOOKUP, INDEX/MATCH, PMT, IRR, DATE, TEXTJOIN.</li>
              <li>Relative/absolute ($A$1) and cross-sheet references.</li>
              <li>XLSX, XLS, and CSV import; XLSX (with formulas) and CSV export; PDF printing.</li>
              <li>Charts (column, bar, line, area, pie), Pivot Table generator, Subtotals, Sort, AutoFilter, Data Validation, Conditional Formatting, Freeze Panes, Merges, Comments, Hyperlinks, Sheet/Workbook Protection.</li>
            </ul>
          </div>
          <div className="p-3 bg-amber-50 dark:bg-amber-950/30 border border-amber-200 dark:border-amber-900 rounded">
            <p className="font-semibold text-amber-900 dark:text-amber-300 mb-1">Known Limitations</p>
            <ul className="list-disc pl-4 space-y-1">
              <li>Macros / VBA scripts and Power Query / Power Pivot are not supported.</li>
              <li>Native Excel XML chart/pivot/theme styling does not round-trip inside exported .xlsx files (data, formulas, merges, comments, and column widths do).</li>
              <li>Dynamic array spill ranges, volatile external web queries, and collaborative multi-user co-editing are not included.</li>
              <li>This runs as an interactive web app rather than a compiled native Android APK binary.</li>
            </ul>
          </div>
        </div>
      </div>
    </Shell>
  );
};
