import type { CellData, SheetData, WorkbookData } from './types';
import { cellKey, createEmptySheet, generateId } from './utils';

export interface TemplateDef {
  id: string;
  title: string;
  subtitle: string;
  category: string;
  accent: string;
  build: () => WorkbookData;
}

function defaultPageSetup() {
  return {
    orientation: 'landscape' as const,
    paperSize: 'Letter' as const,
    margins: 'normal' as const,
    fitToPage: true,
    showGridlines: true,
    showHeadings: false,
    headerText: 'My Excel Zamshed',
    footerText: 'Generated offline',
  };
}

function put(sheet: SheetData, r: number, c: number, cell: CellData) {
  sheet.cells[cellKey(r, c)] = cell;
}

export function createBlankWorkbook(name = 'Untitled Workbook'): WorkbookData {
  const s1 = createEmptySheet('Sheet1');
  return {
    id: generateId('wb'),
    name,
    createdAt: Date.now(),
    updatedAt: Date.now(),
    sheets: [s1],
    activeSheetId: s1.id,
    namedRanges: [],
    protected: false,
    pageSetup: defaultPageSetup(),
  };
}

function buildSalesWorkbook(): WorkbookData {
  const sh = createEmptySheet('Quarterly Sales');
  sh.tabColor = '#107c41';
  sh.frozenRows = 3;
  sh.colWidths = { 0: 170, 1: 112, 2: 112, 3: 112, 4: 112, 5: 120, 6: 112, 7: 124 };
  sh.rowHeights = { 0: 38, 1: 24, 2: 32 };
  sh.merges = [{ r1: 0, c1: 0, r2: 0, c2: 7 }];

  put(sh, 0, 0, {
    raw: 'Sales Performance & Forecast',
    style: { fontSize: 16, bold: true, color: '#ffffff', bgColor: '#107c41', alignV: 'middle', alignH: 'left' },
  });
  put(sh, 1, 0, { raw: 'FY 2026 Regional Breakdown', style: { italic: true, color: '#475569', fontSize: 11 } });

  const headers = ['Region / Channel', 'Q1', 'Q2', 'Q3', 'Q4', 'Total', 'YoY Growth', 'Status'];
  headers.forEach((h, c) =>
    put(sh, 2, c, {
      raw: h,
      style: {
        bold: true,
        bgColor: '#0c5e31',
        color: '#ffffff',
        alignH: c === 0 || c === 7 ? 'left' : 'right',
        alignV: 'middle',
      },
    })
  );

  const rows: [string, number, number, number, number, number][] = [
    ['North America Retail', 142500, 158200, 171900, 198400, 0.142],
    ['EMEA Enterprise', 118000, 129400, 141000, 162300, 0.118],
    ['Asia Pacific Direct', 94800, 108600, 124500, 149200, 0.214],
    ['Online Storefront', 86400, 99100, 112800, 136900, 0.186],
    ['Partner Network', 62300, 68700, 74200, 88400, 0.084],
    ['Public Sector', 48900, 51200, 54800, 61500, 0.052],
  ];

  rows.forEach((row, idx) => {
    const r = 3 + idx;
    const stripe = idx % 2 === 1 ? '#f0fdf4' : undefined;
    put(sh, r, 0, { raw: row[0], style: { bgColor: stripe, alignV: 'middle' } });
    for (let c = 1; c <= 4; c++) {
      put(sh, r, c, {
        raw: row[c],
        style: { bgColor: stripe, numFormat: 'currency', decimals: 0, alignH: 'right' },
      });
    }
    put(sh, r, 5, {
      raw: `=SUM(B${r + 1}:E${r + 1})`,
      style: { bgColor: stripe, bold: true, numFormat: 'currency', decimals: 0, alignH: 'right' },
    });
    put(sh, r, 6, {
      raw: row[5],
      style: { bgColor: stripe, numFormat: 'percent', decimals: 1, alignH: 'right' },
    });
    put(sh, r, 7, {
      raw: `=IF(G${r + 1}>=0.15,"Exceeding",IF(G${r + 1}>=0.1,"On Track","Watch"))`,
      style: { bgColor: stripe, alignH: 'left' },
    });
  });

  // Totals row
  put(sh, 9, 0, {
    raw: 'Total Revenue',
    style: { bold: true, bgColor: '#dcfce7', borderTop: { style: 'medium', color: '#107c41' }, borderBottom: { style: 'medium', color: '#107c41' } },
  });
  for (let c = 1; c <= 5; c++) {
    const col = String.fromCharCode(65 + c);
    put(sh, 9, c, {
      raw: `=SUM(${col}4:${col}9)`,
      style: { bold: true, bgColor: '#dcfce7', numFormat: 'currency', decimals: 0, alignH: 'right', borderTop: { style: 'medium', color: '#107c41' }, borderBottom: { style: 'medium', color: '#107c41' } },
    });
  }
  put(sh, 9, 6, {
    raw: '=AVERAGE(G4:G9)',
    style: { bold: true, bgColor: '#dcfce7', numFormat: 'percent', decimals: 1, alignH: 'right', borderTop: { style: 'medium', color: '#107c41' }, borderBottom: { style: 'medium', color: '#107c41' } },
  });
  put(sh, 9, 7, {
    raw: '=COUNTIF(H4:H9,"Exceeding")&" Exceeding"',
    style: { bold: true, bgColor: '#dcfce7', borderTop: { style: 'medium', color: '#107c41' }, borderBottom: { style: 'medium', color: '#107c41' } },
  });

  // Summary metrics block
  put(sh, 11, 0, { raw: 'Key Summary Metrics', style: { bold: true, fontSize: 12 } });
  const summary: [string, string, 'currency' | 'percent' | 'general'][] = [
    ['Highest Channel', '=INDEX(A4:A9,MATCH(MAX(F4:F9),F4:F9,0))', 'general'],
    ['Average Channel Revenue', '=AVERAGE(F4:F9)', 'currency'],
    ['Q4 vs Q1 Uplift', '=(E10-B10)/B10', 'percent'],
    ['Projected Next Year (+12%)', '=F10*1.12', 'currency'],
  ];
  summary.forEach(([label, formula, fmt], idx) => {
    put(sh, 12 + idx, 0, { raw: label, style: { color: '#475569' } });
    put(sh, 12 + idx, 1, {
      raw: formula,
      style: { bold: true, numFormat: fmt, decimals: fmt === 'percent' ? 1 : 0, alignH: 'right' },
    });
  });

  sh.conditionalRules = [
    {
      id: generateId('cf'),
      range: 'F4:F9',
      type: 'databar',
      bgColor: '#bbf7d0',
      color: '#14532d',
    },
  ];
  sh.charts = [
    {
      id: generateId('ch'),
      type: 'column',
      title: 'Quarterly Revenue by Channel',
      range: 'A3:E9',
      showLegend: true,
      showLabels: false,
      x: 20,
      y: 470,
      width: 580,
      height: 290,
    },
  ];

  // Second sheet for cross-sheet demo
  const notes = createEmptySheet('Assumptions');
  notes.tabColor = '#0284c7';
  notes.colWidths = { 0: 210, 1: 140, 2: 260 };
  put(notes, 0, 0, { raw: 'Parameter', style: { bold: true, bgColor: '#1e293b', color: '#ffffff' } });
  put(notes, 0, 1, { raw: 'Value', style: { bold: true, bgColor: '#1e293b', color: '#ffffff', alignH: 'right' } });
  put(notes, 0, 2, { raw: 'Notes', style: { bold: true, bgColor: '#1e293b', color: '#ffffff' } });
  put(notes, 1, 0, { raw: 'Annual Total (linked)' });
  put(notes, 1, 1, { raw: "='Quarterly Sales'!F10", style: { bold: true, numFormat: 'currency', decimals: 0, alignH: 'right' } });
  put(notes, 1, 2, { raw: 'Cross-sheet formula linking to Quarterly Sales!F10' });
  put(notes, 2, 0, { raw: 'Target Growth Rate' });
  put(notes, 2, 1, { raw: 0.12, style: { numFormat: 'percent', decimals: 1, alignH: 'right' } });
  put(notes, 2, 2, { raw: 'Baseline FY27 expansion assumption' });
  put(notes, 3, 0, { raw: 'Tax Reserve Rate' });
  put(notes, 3, 1, { raw: 0.21, style: { numFormat: 'percent', decimals: 1, alignH: 'right' } });
  put(notes, 3, 2, { raw: 'Estimated corporate effective rate' });

  return {
    id: generateId('wb'),
    name: 'FY 2026 Sales Forecast',
    createdAt: Date.now() - 86400000,
    updatedAt: Date.now() - 1200000,
    templateId: 'sales',
    sheets: [sh, notes],
    activeSheetId: sh.id,
    namedRanges: [
      { id: generateId('nr'), name: 'AnnualRevenue', sheetId: sh.id, range: 'F4:F9' },
    ],
    protected: false,
    pageSetup: defaultPageSetup(),
  };
}

function buildBudgetWorkbook(): WorkbookData {
  const sh = createEmptySheet('Monthly Budget');
  sh.tabColor = '#2563eb';
  sh.colWidths = { 0: 190, 1: 120, 2: 120, 3: 120, 4: 110 };
  sh.merges = [{ r1: 0, c1: 0, r2: 0, c2: 4 }];
  put(sh, 0, 0, {
    raw: 'Monthly Personal Budget',
    style: { fontSize: 15, bold: true, color: '#ffffff', bgColor: '#1d4ed8', alignV: 'middle' },
  });
  sh.rowHeights = { 0: 36, 1: 30 };
  ['Category', 'Budgeted', 'Actual', 'Variance', 'Used %'].forEach((h, c) =>
    put(sh, 1, c, {
      raw: h,
      style: { bold: true, bgColor: '#dbeafe', color: '#1e3a8a', alignH: c === 0 ? 'left' : 'right' },
    })
  );
  const items: [string, number, number][] = [
    ['Housing & Rent', 1650, 1650],
    ['Groceries & Dining', 620, 585],
    ['Utilities & Internet', 240, 218],
    ['Transportation', 280, 312],
    ['Healthcare', 190, 145],
    ['Savings & Investments', 850, 900],
    ['Software & Subscriptions', 95, 92],
    ['Entertainment', 200, 168],
  ];
  items.forEach(([cat, b, a], idx) => {
    const r = 2 + idx;
    put(sh, r, 0, { raw: cat });
    put(sh, r, 1, { raw: b, style: { numFormat: 'currency', alignH: 'right' } });
    put(sh, r, 2, { raw: a, style: { numFormat: 'currency', alignH: 'right' } });
    put(sh, r, 3, { raw: `=B${r + 1}-C${r + 1}`, style: { numFormat: 'currency', alignH: 'right' } });
    put(sh, r, 4, { raw: `=IFERROR(C${r + 1}/B${r + 1},0)`, style: { numFormat: 'percent', decimals: 0, alignH: 'right' } });
  });
  put(sh, 10, 0, { raw: 'Total', style: { bold: true, bgColor: '#eff6ff', borderTop: { style: 'medium', color: '#1d4ed8' } } });
  put(sh, 10, 1, { raw: '=SUM(B3:B10)', style: { bold: true, bgColor: '#eff6ff', numFormat: 'currency', alignH: 'right', borderTop: { style: 'medium', color: '#1d4ed8' } } });
  put(sh, 10, 2, { raw: '=SUM(C3:C10)', style: { bold: true, bgColor: '#eff6ff', numFormat: 'currency', alignH: 'right', borderTop: { style: 'medium', color: '#1d4ed8' } } });
  put(sh, 10, 3, { raw: '=SUM(D3:D10)', style: { bold: true, bgColor: '#eff6ff', numFormat: 'currency', alignH: 'right', borderTop: { style: 'medium', color: '#1d4ed8' } } });
  put(sh, 10, 4, { raw: '=C11/B11', style: { bold: true, bgColor: '#eff6ff', numFormat: 'percent', decimals: 1, alignH: 'right', borderTop: { style: 'medium', color: '#1d4ed8' } } });

  sh.conditionalRules = [
    { id: generateId('cf'), range: 'D3:D10', type: 'lt', value1: '0', bgColor: '#fee2e2', color: '#991b1b' },
  ];
  sh.charts = [
    {
      id: generateId('ch'),
      type: 'pie',
      title: 'Actual Spending Share',
      range: 'A2:C10',
      showLegend: true,
      showLabels: false,
      x: 20,
      y: 350,
      width: 480,
      height: 270,
    },
  ];
  return {
    id: generateId('wb'),
    name: 'Monthly Budget Tracker',
    createdAt: Date.now() - 172800000,
    updatedAt: Date.now() - 7200000,
    templateId: 'budget',
    sheets: [sh],
    activeSheetId: sh.id,
    namedRanges: [],
    protected: false,
    pageSetup: defaultPageSetup(),
  };
}

function buildInvoiceWorkbook(): WorkbookData {
  const sh = createEmptySheet('Invoice');
  sh.showGridlines = false;
  sh.colWidths = { 0: 270, 1: 90, 2: 120, 3: 130 };
  sh.rowHeights = { 0: 42, 4: 30 };
  put(sh, 0, 0, { raw: 'INVOICE', style: { fontSize: 20, bold: true, color: '#107c41' } });
  put(sh, 0, 3, { raw: '#INV-2026-041', style: { bold: true, alignH: 'right', color: '#334155' } });
  put(sh, 1, 0, { raw: 'Bill To: Horizon Digital Ltd.', style: { bold: true } });
  put(sh, 2, 0, { raw: 'Issue Date:', style: { color: '#64748b' } });
  put(sh, 2, 1, { raw: '=TODAY()', style: { numFormat: 'date' } });
  put(sh, 4, 0, { raw: 'Description', style: { bold: true, bgColor: '#107c41', color: '#ffffff' } });
  put(sh, 4, 1, { raw: 'Qty', style: { bold: true, bgColor: '#107c41', color: '#ffffff', alignH: 'right' } });
  put(sh, 4, 2, { raw: 'Unit Price', style: { bold: true, bgColor: '#107c41', color: '#ffffff', alignH: 'right' } });
  put(sh, 4, 3, { raw: 'Line Total', style: { bold: true, bgColor: '#107c41', color: '#ffffff', alignH: 'right' } });
  const lines: [string, number, number][] = [
    ['Product Design Sprint', 1, 2400],
    ['Spreadsheet Engine Engineering', 28, 95],
    ['QA Verification & Handover', 8, 85],
    ['Documentation Package', 1, 450],
  ];
  lines.forEach(([d, q, u], i) => {
    const r = 5 + i;
    put(sh, r, 0, { raw: d, style: { borderBottom: { style: 'thin', color: '#e2e8f0' } } });
    put(sh, r, 1, { raw: q, style: { alignH: 'right', borderBottom: { style: 'thin', color: '#e2e8f0' } } });
    put(sh, r, 2, { raw: u, style: { numFormat: 'currency', alignH: 'right', borderBottom: { style: 'thin', color: '#e2e8f0' } } });
    put(sh, r, 3, { raw: `=B${r + 1}*C${r + 1}`, style: { numFormat: 'currency', alignH: 'right', borderBottom: { style: 'thin', color: '#e2e8f0' } } });
  });
  put(sh, 10, 2, { raw: 'Subtotal', style: { bold: true, alignH: 'right' } });
  put(sh, 10, 3, { raw: '=SUM(D6:D9)', style: { numFormat: 'currency', alignH: 'right' } });
  put(sh, 11, 2, { raw: 'Tax (8%)', style: { alignH: 'right' } });
  put(sh, 11, 3, { raw: '=D11*0.08', style: { numFormat: 'currency', alignH: 'right' } });
  put(sh, 12, 2, { raw: 'Total Due', style: { bold: true, bgColor: '#ecfdf3', alignH: 'right', borderTop: { style: 'medium', color: '#107c41' } } });
  put(sh, 12, 3, { raw: '=D11+D12', style: { bold: true, bgColor: '#ecfdf3', numFormat: 'currency', alignH: 'right', borderTop: { style: 'medium', color: '#107c41' } } });

  return {
    id: generateId('wb'),
    name: 'Invoice #INV-2026-041',
    createdAt: Date.now() - 259200000,
    updatedAt: Date.now() - 18000000,
    templateId: 'invoice',
    sheets: [sh],
    activeSheetId: sh.id,
    namedRanges: [],
    protected: false,
    pageSetup: defaultPageSetup(),
  };
}

function buildAttendanceWorkbook(): WorkbookData {
  const sh = createEmptySheet('Attendance');
  sh.colWidths = { 0: 155, 1: 58, 2: 58, 3: 58, 4: 58, 5: 58, 6: 82, 7: 82, 8: 98 };
  ['Team Member', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Present', 'Absent', 'Rate'].forEach((h, c) =>
    put(sh, 0, c, { raw: h, style: { bold: true, bgColor: '#334155', color: '#ffffff', alignH: c === 0 ? 'left' : 'center' } })
  );
  const staff = [
    ['Tariq Rahman', 'P', 'P', 'P', 'P', 'P'],
    ['Nadia Karim', 'P', 'P', 'L', 'P', 'P'],
    ['David Chen', 'P', 'A', 'P', 'P', 'P'],
    ['Amina Yusuf', 'P', 'P', 'P', 'P', 'A'],
    ['Omar Farooq', 'P', 'P', 'P', 'L', 'P'],
    ['Sara Malik', 'P', 'P', 'P', 'P', 'P'],
  ];
  staff.forEach((row, i) => {
    const r = i + 1;
    put(sh, r, 0, { raw: row[0], validation: undefined });
    for (let c = 1; c <= 5; c++) {
      put(sh, r, c, {
        raw: row[c],
        style: { alignH: 'center', bold: true },
        validation: { type: 'list', value1: 'P,A,L', allowBlank: true, errorMessage: 'Use P (Present), A (Absent), or L (Late)' },
      });
    }
    put(sh, r, 6, { raw: `=COUNTIF(B${r + 1}:F${r + 1},"P")`, style: { alignH: 'center', bold: true } });
    put(sh, r, 7, { raw: `=COUNTIF(B${r + 1}:F${r + 1},"A")`, style: { alignH: 'center' } });
    put(sh, r, 8, { raw: `=(COUNTIF(B${r + 1}:F${r + 1},"P")+COUNTIF(B${r + 1}:F${r + 1},"L")*0.5)/5`, style: { numFormat: 'percent', decimals: 0, alignH: 'right' } });
  });
  sh.conditionalRules = [
    { id: generateId('cf'), range: 'B2:F7', type: 'eq', value1: 'A', bgColor: '#fee2e2', color: '#991b1b' },
    { id: generateId('cf'), range: 'B2:F7', type: 'eq', value1: 'L', bgColor: '#fef3c7', color: '#92400e' },
    { id: generateId('cf'), range: 'B2:F7', type: 'eq', value1: 'P', bgColor: '#dcfce7', color: '#166534' },
  ];
  return {
    id: generateId('wb'),
    name: 'Weekly Attendance Tracker',
    createdAt: Date.now() - 345600000,
    updatedAt: Date.now() - 28000000,
    templateId: 'attendance',
    sheets: [sh],
    activeSheetId: sh.id,
    namedRanges: [],
    protected: false,
    pageSetup: defaultPageSetup(),
  };
}

export const TEMPLATES: TemplateDef[] = [
  {
    id: 'blank',
    title: 'Blank Workbook',
    subtitle: 'Start with a clean spreadsheet grid',
    category: 'General',
    accent: '#107c41',
    build: () => createBlankWorkbook('Untitled Workbook'),
  },
  {
    id: 'sales',
    title: 'Sales Forecast',
    subtitle: 'Regional table, linked sheet & chart',
    category: 'Finance',
    accent: '#0c5e31',
    build: buildSalesWorkbook,
  },
  {
    id: 'budget',
    title: 'Monthly Budget',
    subtitle: 'Variance tracking & spending pie chart',
    category: 'Personal',
    accent: '#1d4ed8',
    build: buildBudgetWorkbook,
  },
  {
    id: 'invoice',
    title: 'Business Invoice',
    subtitle: 'Auto subtotal, tax & total formulas',
    category: 'Billing',
    accent: '#0f766e',
    build: buildInvoiceWorkbook,
  },
  {
    id: 'attendance',
    title: 'Attendance Log',
    subtitle: 'Dropdown validation & COUNTIF rates',
    category: 'Operations',
    accent: '#334155',
    build: buildAttendanceWorkbook,
  },
];

export function createSeedWorkbooks(): WorkbookData[] {
  return [buildSalesWorkbook(), buildBudgetWorkbook(), buildInvoiceWorkbook()];
}
