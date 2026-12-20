import * as XLSX from 'xlsx';
import type { CellData, SheetData, WorkbookData } from './types';
import { WorkbookEvaluator } from './formulaEngine';
import {
  cellKey,
  createEmptySheet,
  DEFAULT_COLS,
  DEFAULT_ROWS,
  downloadBlob,
  generateId,
  getUsedBounds,
  rcToAddr,
} from './utils';

/** Export workbook to real .xlsx preserving formulas, merges, column widths, and sheet names. */
export function exportWorkbookXLSX(workbook: WorkbookData, customName?: string) {
  const wb = XLSX.utils.book_new();
  const evaluator = new WorkbookEvaluator(workbook);

  for (const sheet of workbook.sheets) {
    const { maxR, maxC } = getUsedBounds(sheet);
    const ws: XLSX.WorkSheet = {};
    ws['!ref'] = `A1:${rcToAddr(Math.max(maxR, 0), Math.max(maxC, 0))}`;

    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (cell.raw === null || cell.raw === undefined || cell.raw === '') continue;
      const [r, c] = k.split(',').map(Number);
      const addr = rcToAddr(r, c);

      if (typeof cell.raw === 'string' && cell.raw.startsWith('=')) {
        const evaluated = evaluator.getCellValue(sheet.id, r, c);
        const out: XLSX.CellObject = {
          t: typeof evaluated === 'number' ? 'n' : typeof evaluated === 'boolean' ? 'b' : 's',
          v: evaluated ?? '',
          f: cell.raw.slice(1),
        };
        if (cell.style?.numFormat === 'percent') out.z = '0.0%';
        else if (cell.style?.numFormat === 'currency') out.z = '$#,##0.00';
        else if (cell.style?.numFormat === 'date') out.z = 'yyyy-mm-dd';
        ws[addr] = out;
      } else if (typeof cell.raw === 'number') {
        const out: XLSX.CellObject = { t: 'n', v: cell.raw };
        if (cell.style?.numFormat === 'percent') out.z = '0.0%';
        else if (cell.style?.numFormat === 'currency') out.z = '$#,##0.00';
        else if (cell.style?.numFormat === 'date') out.z = 'yyyy-mm-dd';
        ws[addr] = out;
      } else if (typeof cell.raw === 'boolean') {
        ws[addr] = { t: 'b', v: cell.raw };
      } else {
        ws[addr] = { t: 's', v: String(cell.raw) };
      }
      if (cell.comment) {
        ws[addr].c = [{ a: 'User', t: cell.comment }];
      }
    }

    if (sheet.merges.length > 0) {
      ws['!merges'] = sheet.merges.map((m) => ({
        s: { r: m.r1, c: m.c1 },
        e: { r: m.r2, c: m.c2 },
      }));
    }

    const colKeys = Object.keys(sheet.colWidths).map(Number);
    if (colKeys.length > 0) {
      const mCol = Math.max(...colKeys, maxC);
      ws['!cols'] = Array.from({ length: mCol + 1 }, (_, i) => ({
        wpx: sheet.colWidths[i] || 104,
      }));
    }

    const safeName = sheet.name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Sheet';
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const base = (customName || workbook.name).replace(/\.xlsx$/i, '').replace(/[^\w\s.-]/g, '').trim() || 'workbook';
  downloadBlob(blob, `${base}.xlsx`);
}

/** Export active sheet as CSV with evaluated values. */
export function exportSheetCSV(workbook: WorkbookData, sheetId: string, customName?: string) {
  const sheet = workbook.sheets.find((s) => s.id === sheetId);
  if (!sheet) return;
  const evaluator = new WorkbookEvaluator(workbook);
  const { maxR, maxC } = getUsedBounds(sheet);
  const lines: string[] = [];

  for (let r = 0; r <= maxR; r++) {
    const cols: string[] = [];
    for (let c = 0; c <= maxC; c++) {
      const v = evaluator.getCellValue(sheet.id, r, c);
      const s = v === null || v === undefined ? '' : String(v);
      if (s.includes(',') || s.includes('"') || s.includes('\n')) {
        cols.push(`"${s.replace(/"/g, '""')}"`);
      } else {
        cols.push(s);
      }
    }
    lines.push(cols.join(','));
  }

  const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const rawName = customName ? customName.replace(/\.csv$/i, '') : `${workbook.name}_${sheet.name}`;
  downloadBlob(blob, `${rawName}.csv`.replace(/[^\w\s.-]/g, '_'));
}

/** Export complete workbook as lossless JSON backup. */
export function exportWorkbookJSON(workbook: WorkbookData, customName?: string) {
  const payload = customName ? { ...workbook, name: customName.replace(/\.json$/i, '').trim() || workbook.name } : workbook;
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8;' });
  const base = (customName || workbook.name).replace(/\.json$/i, '').replace(/[^\w\s.-]/g, '').trim() || 'workbook';
  downloadBlob(blob, `${base}.json`);
}

/** Import real .xlsx, .xls, or .csv file into a new WorkbookData. */
export async function importSpreadsheetFile(file: File): Promise<WorkbookData> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellNF: true, cellStyles: true });
  const sheets: SheetData[] = [];

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const sheet = createEmptySheet(name);
    const ref = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    sheet.rowCount = Math.max(DEFAULT_ROWS, ref.e.r + 30);
    sheet.colCount = Math.max(DEFAULT_COLS, ref.e.c + 12);

    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const cell = ws[addr] as XLSX.CellObject;
      if (!cell) continue;
      const pos = XLSX.utils.decode_cell(addr);
      const raw: string | number | boolean | null = cell.f
        ? `=${cell.f}`
        : cell.v !== undefined && cell.v !== null
          ? (cell.v as string | number | boolean)
          : null;
      const cd: CellData = { raw };
      if (cell.z && typeof cell.z === 'string') {
        if (cell.z.includes('%')) cd.style = { numFormat: 'percent', decimals: 1 };
        else if (cell.z.includes('$')) cd.style = { numFormat: 'currency', decimals: 2 };
        else if (cell.z.toLowerCase().includes('yy') || cell.z.toLowerCase().includes('dd')) {
          cd.style = { numFormat: 'date' };
        }
      }
      if (cell.c && Array.isArray(cell.c) && cell.c[0]?.t) {
        cd.comment = cell.c[0].t;
      }
      sheet.cells[cellKey(pos.r, pos.c)] = cd;
    }

    if (ws['!merges']) {
      sheet.merges = ws['!merges'].map((m) => ({
        r1: m.s.r,
        c1: m.s.c,
        r2: m.e.r,
        c2: m.e.c,
      }));
    }

    if (ws['!cols']) {
      ws['!cols'].forEach((col, idx) => {
        if (col?.wpx) sheet.colWidths[idx] = Math.max(40, Math.min(480, Math.round(col.wpx)));
        else if (col?.wch) sheet.colWidths[idx] = Math.max(40, Math.min(480, Math.round(col.wch * 8)));
      });
    }

    sheets.push(sheet);
  }

  if (sheets.length === 0) sheets.push(createEmptySheet('Sheet1'));

  const baseName = file.name.replace(/\.(xlsx|xls|csv)$/i, '') || 'Imported Workbook';
  return {
    id: generateId('wb'),
    name: baseName,
    createdAt: Date.now(),
    updatedAt: Date.now(),
    sheets,
    activeSheetId: sheets[0].id,
    namedRanges: [],
    protected: false,
    pageSetup: {
      orientation: 'landscape',
      paperSize: 'Letter',
      margins: 'normal',
      fitToPage: true,
      showGridlines: true,
      showHeadings: false,
      headerText: baseName,
      footerText: 'My Excel Zamshed',
    },
  };
}
