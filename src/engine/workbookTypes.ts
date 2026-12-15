export type CellValueType =
  | 'empty'
  | 'string'
  | 'number'
  | 'boolean'
  | 'date'
  | 'formula'
  | 'error'
  | 'richtext';

export interface CellBorderSide {
  style?: 'thin' | 'medium' | 'thick' | 'dotted' | 'dashed' | 'double';
  color?: string;
}

export interface CellStyle {
  fontFamily?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontColor?: string;
  bgColor?: string;
  horizontalAlign?: 'left' | 'center' | 'right' | 'justify';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  wrapText?: boolean;
  numFmt?: string;
  borderTop?: CellBorderSide;
  borderRight?: CellBorderSide;
  borderBottom?: CellBorderSide;
  borderLeft?: CellBorderSide;
}

export interface ParsedCell {
  /** 0-based row index */
  r: number;
  /** 0-based column index */
  c: number;
  /** Raw primitive or date timestamp (ms) for sorting/filtering */
  rawValue: string | number | boolean | null;
  /** Formatted display string */
  displayValue: string;
  /** Cell data type */
  type: CellValueType;
  /** Formula string without leading '=' if cell is a formula */
  formula?: string;
  /** Cached result of the formula */
  formulaResult?: string | number | boolean | null;
  /** Hyperlink URL if present */
  hyperlink?: string;
  /** Cell comment/note text if present */
  note?: string;
  /** Extracted style */
  style?: CellStyle;
}

export interface MergedRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

export interface ParsedWorksheet {
  id: number;
  name: string;
  state: SheetVisibility;
  rowCount: number;
  colCount: number;
  /** Column widths in pixels (0-based index -> px) */
  colWidths: Record<number, number>;
  /** Default column width in pixels */
  defaultColWidth: number;
  /** Row heights in pixels (0-based index -> px) */
  rowHeights: Record<number, number>;
  /** Default row height in pixels */
  defaultRowHeight: number;
  /** 0-based indices of rows hidden in the source workbook */
  hiddenRows: number[];
  /** 0-based indices of columns hidden in the source workbook */
  hiddenCols: number[];
  /** Sparse map: row index -> col index -> ParsedCell */
  rows: Record<number, Record<number, ParsedCell>>;
  /** Merged cell ranges (0-based) */
  merges: MergedRange[];
  /** Lookup map for merged cells: "r:c" -> MergedRange */
  mergeMap: Record<string, MergedRange>;
  /** Frozen rows count from worksheet views */
  frozenRows: number;
  /** Frozen columns count from worksheet views */
  frozenCols: number;
  /** Whether gridlines are shown by default in worksheet views */
  showGridLines: boolean;
}

export interface WorkbookMetadata {
  fileName: string;
  fileSize: number;
  fileType: 'xlsx' | 'csv';
  sheetCount: number;
  totalRows: number;
  totalCols: number;
  creator?: string;
  lastModifiedBy?: string;
  created?: string;
  modified?: string;
  parseTimeMs: number;
}

export interface ParsedWorkbook {
  metadata: WorkbookMetadata;
  sheets: ParsedWorksheet[];
}

export interface SelectionRange {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

export interface SearchMatch {
  sheetIndex: number;
  sheetName: string;
  row: number;
  col: number;
  address: string;
  value: string;
}

export type SortDirection = 'asc' | 'desc';

export interface ColumnFilter {
  col: number;
  selectedValues: Set<string>;
}
