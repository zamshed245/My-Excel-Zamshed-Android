export type NumFormatType =
  | 'general'
  | 'number'
  | 'currency'
  | 'accounting'
  | 'date'
  | 'time'
  | 'percent'
  | 'scientific'
  | 'text'
  | 'custom';

export type BorderStyleType = 'none' | 'thin' | 'medium' | 'dashed';

export interface BorderSpec {
  style: BorderStyleType;
  color: string;
}

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  color?: string;
  bgColor?: string;
  alignH?: 'left' | 'center' | 'right';
  alignV?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  borderTop?: BorderSpec;
  borderRight?: BorderSpec;
  borderBottom?: BorderSpec;
  borderLeft?: BorderSpec;
  numFormat?: NumFormatType;
  decimals?: number;
  currencySymbol?: string;
  customFormat?: string;
}

export interface ValidationRule {
  type: 'list' | 'number' | 'textLength';
  operator?: 'between' | 'gt' | 'gte' | 'lt' | 'lte' | 'eq';
  value1: string;
  value2?: string;
  allowBlank?: boolean;
  errorMessage?: string;
}

export interface CellData {
  raw: string | number | boolean | null;
  style?: CellStyle;
  comment?: string;
  hyperlink?: {
    url: string;
    label?: string;
  };
  validation?: ValidationRule;
}

export interface MergedRange {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface ConditionalRule {
  id: string;
  range: string; // e.g. "B2:B20"
  type: 'gt' | 'lt' | 'eq' | 'between' | 'contains' | 'duplicate' | 'databar';
  value1?: string;
  value2?: string;
  bgColor: string;
  color: string;
}

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie';

export interface ChartConfig {
  id: string;
  type: ChartType;
  title: string;
  range: string; // e.g. "A1:C6"
  showLegend: boolean;
  showLabels: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
}

export type TableTheme = 'green' | 'blue' | 'slate' | 'amber';

export interface TableConfig {
  id: string;
  name: string;
  range: string;
  theme: TableTheme;
  hasFilter: boolean;
}

export interface FilterState {
  range: string;
  // column index -> array of allowed displayed string values
  criteria: Record<number, string[]>;
}

export interface SortSpec {
  col: number;
  direction: 'asc' | 'desc';
}

export interface SheetData {
  id: string;
  name: string;
  tabColor?: string;
  cells: Record<string, CellData>; // key: "r,c"
  colWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  hiddenCols: number[];
  hiddenRows: number[];
  groupedCols: { start: number; end: number; collapsed: boolean }[];
  groupedRows: { start: number; end: number; collapsed: boolean }[];
  merges: MergedRange[];
  frozenRows: number;
  frozenCols: number;
  conditionalRules: ConditionalRule[];
  charts: ChartConfig[];
  tables: TableConfig[];
  filter?: FilterState | null;
  protected: boolean;
  password?: string;
  rowCount: number;
  colCount: number;
  showGridlines: boolean;
  showHeadings: boolean;
}

export interface NamedRange {
  id: string;
  name: string;
  sheetId: string;
  range: string;
}

export interface PageSetup {
  orientation: 'portrait' | 'landscape';
  paperSize: 'Letter' | 'A4' | 'Legal';
  margins: 'normal' | 'narrow' | 'wide';
  fitToPage: boolean;
  showGridlines: boolean;
  showHeadings: boolean;
  headerText: string;
  footerText: string;
}

export interface WorkbookData {
  id: string;
  name: string;
  createdAt: number;
  updatedAt: number;
  templateId?: string;
  sheets: SheetData[];
  activeSheetId: string;
  namedRanges: NamedRange[];
  protected: boolean;
  password?: string;
  pageSetup: PageSetup;
}

export interface SelectionState {
  active: { r: number; c: number };
  anchor: { r: number; c: number };
  range: { r1: number; c1: number; r2: number; c2: number };
}

export type RibbonTab = 'home' | 'insert' | 'formulas' | 'data' | 'review' | 'view' | 'file';

export type ActiveModal =
  | null
  | 'findReplace'
  | 'sort'
  | 'removeDuplicates'
  | 'textToColumns'
  | 'dataValidation'
  | 'conditionalFormatting'
  | 'pivotTable'
  | 'namedRanges'
  | 'insertChart'
  | 'editChart'
  | 'functionPicker'
  | 'formatTable'
  | 'comment'
  | 'hyperlink'
  | 'subtotals'
  | 'protectSheet'
  | 'protectWorkbook'
  | 'printPreview'
  | 'customFormat'
  | 'groupOutline'
  | 'freezePanes'
  | 'saveAs'
  | 'aboutCompat'
  | 'shortcuts';
