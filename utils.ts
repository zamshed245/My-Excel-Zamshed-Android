import type { CellData, CellStyle, SheetData } from './types';

export const DEFAULT_COL_WIDTH = 104;
export const DEFAULT_ROW_HEIGHT = 28;
export const DEFAULT_ROWS = 120;
export const DEFAULT_COLS = 36; // A..AJ

export function generateId(prefix = 'id'): string {
  return `${prefix}_${Math.random().toString(36).slice(2, 9)}${Date.now().toString(36).slice(-4)}`;
}

export function cellKey(r: number, c: number): string {
  return `${r},${c}`;
}

export function parseKey(key: string): { r: number; c: number } {
  const [r, c] = key.split(',').map(Number);
  return { r, c };
}

export function colToLetter(col: number): string {
  let n = col;
  let result = '';
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function letterToCol(letters: string): number {
  const up = letters.toUpperCase();
  let col = 0;
  for (let i = 0; i < up.length; i++) {
    const code = up.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    col = col * 26 + (code - 64);
  }
  return col - 1;
}

export function rcToAddr(r: number, c: number, absR = false, absC = false): string {
  return `${absC ? '$' : ''}${colToLetter(c)}${absR ? '$' : ''}${r + 1}`;
}

export function addrToRC(addr: string): { r: number; c: number; absR: boolean; absC: boolean } | null {
  const m = addr.trim().match(/^(\$?)([A-Za-z]+)(\$?)(\d+)$/);
  if (!m) return null;
  const absC = m[1] === '$';
  const c = letterToCol(m[2]);
  const absR = m[3] === '$';
  const r = parseInt(m[4], 10) - 1;
  if (c < 0 || r < 0) return null;
  return { r, c, absR, absC };
}

export function normalizeRange(r1: number, c1: number, r2: number, c2: number) {
  return {
    r1: Math.min(r1, r2),
    c1: Math.min(c1, c2),
    r2: Math.max(r1, r2),
    c2: Math.max(c1, c2),
  };
}

export function formatRange(r1: number, c1: number, r2: number, c2: number): string {
  const n = normalizeRange(r1, c1, r2, c2);
  if (n.r1 === n.r2 && n.c1 === n.c2) return rcToAddr(n.r1, n.c1);
  return `${rcToAddr(n.r1, n.c1)}:${rcToAddr(n.r2, n.c2)}`;
}

export function parseRange(rangeStr: string): { r1: number; c1: number; r2: number; c2: number } | null {
  const cleaned = rangeStr.trim().replace(/^.*!/, '');
  if (!cleaned) return null;
  const parts = cleaned.split(':');
  if (parts.length === 1) {
    const a = addrToRC(parts[0]);
    if (!a) return null;
    return { r1: a.r, c1: a.c, r2: a.r, c2: a.c };
  }
  if (parts.length === 2) {
    const a = addrToRC(parts[0]);
    const b = addrToRC(parts[1]);
    if (!a || !b) return null;
    return normalizeRange(a.r, a.c, b.r, b.c);
  }
  return null;
}

/** Shifts relative cell references inside a formula string by (dr, dc). Preserves $A$1 absolute markers and string literals. */
export function shiftFormula(formula: string, dr: number, dc: number): string {
  if (!formula.startsWith('=')) return formula;
  let result = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    // Preserve double-quoted strings
    if (ch === '"') {
      let j = i + 1;
      while (j < formula.length) {
        if (formula[j] === '"' && formula[j + 1] === '"') {
          j += 2;
        } else if (formula[j] === '"') {
          j++;
          break;
        } else {
          j++;
        }
      }
      result += formula.slice(i, j);
      i = j;
      continue;
    }
    // Preserve single-quoted sheet names
    if (ch === "'") {
      let j = i + 1;
      while (j < formula.length && formula[j] !== "'") j++;
      if (j < formula.length) j++;
      result += formula.slice(i, j);
      i = j;
      continue;
    }
    // Match cell reference token not preceded by identifier char
    const prev = i > 0 ? formula[i - 1] : '';
    if (!/[A-Za-z0-9_.]/.test(prev)) {
      const slice = formula.slice(i);
      const m = slice.match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/);
      if (m) {
        const absC = m[1] === '$';
        const col = letterToCol(m[2]);
        const absR = m[3] === '$';
        const row = parseInt(m[4], 10) - 1;
        if (col >= 0 && row >= 0 && col < 16384 && row < 1048576) {
          const newC = absC ? col : col + dc;
          const newR = absR ? row : row + dr;
          if (newC < 0 || newR < 0) {
            result += '#REF!';
          } else {
            result += rcToAddr(newR, newC, absR, absC);
          }
          i += m[0].length;
          continue;
        }
      }
    }
    result += ch;
    i++;
  }
  return result;
}

export function isExcelError(val: unknown): val is string {
  return (
    typeof val === 'string' &&
    ['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#CIRCULAR!', '#ERROR!'].includes(val)
  );
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
export function jsToExcelDate(date: Date): number {
  return (date.getTime() - EXCEL_EPOCH) / 86400000;
}
export function excelDateToJS(serial: number): Date {
  return new Date(EXCEL_EPOCH + Math.round(serial * 86400000));
}

export function parseUserInput(input: string): string | number | boolean | null {
  if (input === '') return null;
  if (input.startsWith('=')) return input;
  if (input.startsWith("'")) return input; // literal text marker
  const trimmed = input.trim();
  if (trimmed.toUpperCase() === 'TRUE') return true;
  if (trimmed.toUpperCase() === 'FALSE') return false;
  // Percentage input like 12.5%
  if (/^-?\d+(\.\d+)?%$/.test(trimmed)) {
    const n = parseFloat(trimmed.slice(0, -1));
    if (!Number.isNaN(n)) return n / 100;
  }
  // Currency input like $1,234.56
  if (/^[-+]?\$?\s*-?[\d,]+(\.\d+)?$/.test(trimmed) && !/^0\d+/.test(trimmed)) {
    const cleaned = trimmed.replace(/[$,\s]/g, '');
    const n = Number(cleaned);
    if (!Number.isNaN(n) && Number.isFinite(n) && cleaned !== '') return n;
  }
  return input;
}

export function formatCellValue(value: unknown, style?: CellStyle): string {
  if (value === null || value === undefined || value === '') return '';
  if (isExcelError(value)) return value;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';

  const fmt = style?.numFormat || 'general';
  const dec = style?.decimals ?? 2;
  const sym = style?.currencySymbol ?? '$';

  if (fmt === 'text') return String(value);

  const num = typeof value === 'number' ? value : typeof value === 'string' && value.trim() !== '' && !Number.isNaN(Number(value)) ? Number(value) : null;

  if (fmt === 'date') {
    let d: Date | null = null;
    if (num !== null && num > 0 && num < 200000) {
      d = excelDateToJS(num);
    } else if (typeof value === 'string') {
      const parsed = new Date(value);
      if (!Number.isNaN(parsed.getTime())) d = parsed;
    }
    if (d) {
      return d.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric', timeZone: 'UTC' });
    }
    return String(value);
  }

  if (fmt === 'time') {
    if (num !== null) {
      const frac = ((num % 1) + 1) % 1;
      const totalSec = Math.round(frac * 86400);
      const hh = Math.floor(totalSec / 3600);
      const mm = Math.floor((totalSec % 3600) / 60);
      const ss = totalSec % 60;
      const pad = (x: number) => String(x).padStart(2, '0');
      return `${pad(hh)}:${pad(mm)}:${pad(ss)}`;
    }
    return String(value);
  }

  if (num === null) return String(value);

  switch (fmt) {
    case 'number':
      return num.toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
    case 'currency': {
      const abs = Math.abs(num).toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
      return num < 0 ? `-${sym}${abs}` : `${sym}${abs}`;
    }
    case 'accounting': {
      if (num === 0) return `${sym} —`;
      const abs = Math.abs(num).toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec });
      return num < 0 ? `(${sym}${abs})` : `${sym}${abs}`;
    }
    case 'percent':
      return `${(num * 100).toLocaleString('en-US', { minimumFractionDigits: dec, maximumFractionDigits: dec })}%`;
    case 'scientific':
      return num.toExponential(Math.max(0, dec));
    case 'custom': {
      const pat = style?.customFormat || '#,##0.00';
      if (pat.includes('%')) {
        const m = pat.match(/\.(0+)/);
        const pDec = m ? m[1].length : 0;
        return `${(num * 100).toFixed(pDec)}%`;
      }
      const prefix = pat.match(/^([^#0.,-]+)/)?.[1] || '';
      const suffix = pat.match(/([^#0.,%]+)$/)?.[1] || '';
      const m = pat.match(/\.(0+)/);
      const cDec = m ? m[1].length : 0;
      const useComma = pat.includes(',');
      const formatted = useComma
        ? num.toLocaleString('en-US', { minimumFractionDigits: cDec, maximumFractionDigits: cDec })
        : num.toFixed(cDec);
      return `${prefix}${formatted}${suffix}`;
    }
    case 'general':
    default: {
      if (Number.isInteger(num) && Math.abs(num) < 1e12) return String(num);
      if (Math.abs(num) >= 1e12 || (Math.abs(num) > 0 && Math.abs(num) < 1e-6)) {
        return num.toExponential(4);
      }
      return String(Math.round(num * 1e10) / 1e10);
    }
  }
}

export function createEmptySheet(name = 'Sheet1', id = generateId('sh')): SheetData {
  return {
    id,
    name,
    cells: {},
    colWidths: {},
    rowHeights: {},
    hiddenCols: [],
    hiddenRows: [],
    groupedCols: [],
    groupedRows: [],
    merges: [],
    frozenRows: 0,
    frozenCols: 0,
    conditionalRules: [],
    charts: [],
    tables: [],
    filter: null,
    protected: false,
    rowCount: DEFAULT_ROWS,
    colCount: DEFAULT_COLS,
    showGridlines: true,
    showHeadings: true,
  };
}

export function getCell(sheet: SheetData, r: number, c: number): CellData | undefined {
  return sheet.cells[cellKey(r, c)];
}

export function setCellValueImmutable(sheet: SheetData, r: number, c: number, raw: string | number | boolean | null): SheetData {
  const k = cellKey(r, c);
  const existing = sheet.cells[k];
  const nextCells = { ...sheet.cells };
  if ((raw === null || raw === '') && (!existing || (!existing.style && !existing.comment && !existing.hyperlink && !existing.validation))) {
    delete nextCells[k];
  } else {
    nextCells[k] = {
      ...existing,
      raw,
    };
  }
  return { ...sheet, cells: nextCells };
}

export function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function extractFormulaReferences(formula: string): { ref: string; color: string }[] {
  if (!formula.startsWith('=')) return [];
  const palette = ['#2563eb', '#dc2626', '#7c3aed', '#d97706', '#0891b2', '#be185d'];
  const matches: { ref: string; color: string }[] = [];
  const seen = new Set<string>();
  const cleaned = formula.replace(/"([^"]|"")*"/g, '""');
  const regex = /(?:'[^']+'!|[A-Za-z_][A-Za-z0-9_]*!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?/g;
  let m: RegExpExecArray | null;
  while ((m = regex.exec(cleaned)) !== null) {
    const ref = m[0];
    if (seen.has(ref)) continue;
    seen.add(ref);
    matches.push({ ref, color: palette[matches.length % palette.length] });
  }
  return matches;
}

export function getTableThemeColors(theme: 'green' | 'blue' | 'slate' | 'amber') {
  switch (theme) {
    case 'blue':
      return { headerBg: '#1d4ed8', headerText: '#ffffff', stripeBg: '#eff6ff', border: '#bfdbfe' };
    case 'slate':
      return { headerBg: '#334155', headerText: '#ffffff', stripeBg: '#f1f5f9', border: '#cbd5e1' };
    case 'amber':
      return { headerBg: '#b45309', headerText: '#ffffff', stripeBg: '#fffbeb', border: '#fde68a' };
    case 'green':
    default:
      return { headerBg: '#107c41', headerText: '#ffffff', stripeBg: '#ecfdf3', border: '#a6f4c5' };
  }
}

export function getUsedBounds(sheet: SheetData): { maxR: number; maxC: number } {
  let maxR = 0;
  let maxC = 0;
  for (const [k, cell] of Object.entries(sheet.cells)) {
    if (cell.raw !== null && cell.raw !== undefined && cell.raw !== '') {
      const { r, c } = parseKey(k);
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
  }
  return { maxR, maxC };
}
