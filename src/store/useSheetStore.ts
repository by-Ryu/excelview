import { create } from 'zustand';
import type ExcelJS from 'exceljs';
import type {
  MergedRange,
  ParsedCell,
  ParsedWorkbook,
  ParsedWorksheet,
  SearchMatch,
  SelectionRange,
  SortDirection,
} from '../engine/workbookTypes';
import { formatNumberValue } from '../engine/numberFormatter';
import { formatCellAddress } from '../utils/cellAddress';
import {
  addRecentFile,
  clearRecentFiles,
  loadRecentFiles,
  type RecentFileEntry,
} from '../utils/recentFiles';
import type { WorkerRequest, WorkerResponse } from '../workers/workbook.worker';

export interface SheetSortState {
  col: number;
  direction: SortDirection;
}

interface SheetState {
  workbook: ParsedWorkbook | null;
  activeSheetIndex: number;

  // Per-sheet preserved view state
  colWidthsOverride: Record<number, Record<number, number>>;
  rowHeightsOverride: Record<number, Record<number, number>>;
  gridDimensionsOverride: Record<number, { rows: number; cols: number }>;
  frozenPanesOverride: Record<number, { rows: number; cols: number }>;
  sortState: Record<number, SheetSortState | null>;
  filters: Record<number, Record<number, string[]>>;
  scrollPositions: Record<number, { top: number; left: number }>;

  // Selection (visual row index, col index) & inline editing
  activeCell: { row: number; col: number };
  selection: SelectionRange;
  editingCell: { row: number; col: number; initialValue?: string } | null;

  // Display settings
  theme: 'light' | 'dark';
  zoom: number;
  showGridLines: boolean;
  showHeaders: boolean;
  showFormulaIndicators: boolean;
  showHiddenSheets: boolean;

  // Loading / Error
  isLoading: boolean;
  loadingProgress: number;
  loadingMessage: string;
  error: string | null;

  // Search
  searchOpen: boolean;
  searchQuery: string;
  searchCaseSensitive: boolean;
  searchScope: 'current' | 'all';
  searchResults: SearchMatch[];
  activeSearchIndex: number;

  // Dialogs & Toast
  settingsOpen: boolean;
  infoDialogOpen: boolean;
  shortcutsOpen: boolean;
  toastMessage: string | null;
  recentFiles: RecentFileEntry[];

  // Actions
  openFile: (file: File) => void;
  getXlsxBuffer: () => Promise<ArrayBuffer>;
  closeWorkbook: () => void;
  setActiveSheet: (index: number) => void;
  setSelection: (activeCell: { row: number; col: number }, selection?: SelectionRange) => void;
  setEditingCell: (editing: { row: number; col: number; initialValue?: string } | null) => void;
  setColumnWidth: (sheetIdx: number, colIdx: number, width: number) => void;
  setRowHeight: (sheetIdx: number, rowIdx: number, height: number) => void;
  expandGrid: (sheetIdx: number, axis: 'rows' | 'cols') => void;
  updateCellValue: (sheetIdx: number, visualRow: number, col: number, rawInput: string) => void;
  clearSelectionCells: (sheetIdx: number) => void;
  pasteCells: (sheetIdx: number, startVisualRow: number, startCol: number, tsvText: string) => void;
  deleteColumn: (sheetIdx: number, colIdx: number) => void;
  clearColumn: (sheetIdx: number, colIdx: number) => void;
  setFrozenPanes: (sheetIdx: number, rows: number, cols: number) => void;
  setScrollPosition: (sheetIdx: number, top: number, left: number) => void;
  setSort: (sheetIdx: number, sort: SheetSortState | null) => void;
  setColumnFilter: (sheetIdx: number, colIdx: number, allowedValues: string[] | null) => void;
  clearAllFiltersAndSort: (sheetIdx: number) => void;

  setTheme: (theme: 'light' | 'dark') => void;
  toggleTheme: () => void;
  setZoom: (zoom: number) => void;
  toggleGridLines: () => void;
  toggleHeaders: () => void;
  toggleFormulaIndicators: () => void;
  toggleHiddenSheets: () => void;

  setSearchOpen: (open: boolean) => void;
  setSearchQuery: (query: string) => void;
  setSearchCaseSensitive: (caseSensitive: boolean) => void;
  setSearchScope: (scope: 'current' | 'all') => void;
  runSearch: () => void;
  navigateSearch: (delta: 1 | -1) => void;

  setSettingsOpen: (open: boolean) => void;
  setInfoDialogOpen: (open: boolean) => void;
  setShortcutsOpen: (open: boolean) => void;
  showToast: (msg: string) => void;
  clearError: () => void;
  clearRecent: () => void;
}

let activeWorker: Worker | null = null;
let nextSaveRequestId = 1;
const pendingSaves = new Map<
  number,
  { resolve: (buffer: ArrayBuffer) => void; reject: (error: Error) => void }
>();
let toastTimer: ReturnType<typeof setTimeout> | null = null;

function stopActiveWorker(): void {
  activeWorker?.terminate();
  activeWorker = null;
  for (const pending of pendingSaves.values()) {
    pending.reject(new Error('Workbook worker was stopped before saving completed.'));
  }
  pendingSaves.clear();
}

function sendWorkerCommand(request: Exclude<WorkerRequest, { type: 'PARSE_WORKBOOK' | 'SAVE_XLSX' }>): void {
  activeWorker?.postMessage(request);
}

function getInitialTheme(): 'light' | 'dark' {
  if (typeof window !== 'undefined') {
    const saved = localStorage.getItem('sheetview:theme');
    if (saved === 'dark' || saved === 'light') return saved;
    if (window.matchMedia?.('(prefers-color-scheme: dark)').matches) return 'dark';
  }
  return 'light';
}

function buildParsedCellFromInput(
  input: string,
  r: number,
  c: number,
  existingCell?: ParsedCell,
): ParsedCell | null {
  const existingStyle = existingCell?.style;
  if (input === '') {
    return existingStyle
      ? { r, c, rawValue: null, displayValue: '', type: 'empty', style: existingStyle }
      : null;
  }

  if (input.startsWith('=')) {
    return {
      r,
      c,
      rawValue: input,
      displayValue: input,
      type: 'formula',
      formula: input.slice(1),
      formulaResult: undefined,
      style: existingStyle,
    };
  }

  if (existingCell?.type === 'string' || existingCell?.type === 'richtext') {
    return { r, c, rawValue: input, displayValue: input, type: 'string', style: existingStyle };
  }

  const trimmed = input.trim();
  if (trimmed.toUpperCase() === 'TRUE') {
    return { r, c, rawValue: true, displayValue: 'TRUE', type: 'boolean', style: existingStyle };
  }
  if (trimmed.toUpperCase() === 'FALSE') {
    return { r, c, rawValue: false, displayValue: 'FALSE', type: 'boolean', style: existingStyle };
  }

  if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return {
        r,
        c,
        rawValue: num,
        displayValue: formatNumberValue(num, existingStyle?.numFmt),
        type: 'number',
        style: existingStyle,
      };
    }
  }

  return { r, c, rawValue: input, displayValue: input, type: 'string', style: existingStyle };
}

function valueForCell(cell: ParsedCell | null): ExcelJS.CellValue {
  if (!cell) return null;
  if (cell.type === 'formula' && cell.formula) {
    return { formula: cell.formula, result: cell.formulaResult ?? undefined };
  }
  if (cell.type === 'date' && typeof cell.rawValue === 'number') {
    return new Date(cell.rawValue);
  }
  if (cell.hyperlink) {
    return { text: cell.displayValue, hyperlink: cell.hyperlink };
  }
  return cell.rawValue;
}

export const MIN_GRID_ROWS = 2_000;
export const MIN_GRID_COLS = 2_000;
export const GRID_EXPANSION_STEP = 2_000;

export function getGridRowCount(sheet: ParsedWorksheet, expandedRows = 0): number {
  return Math.max(sheet.rowCount, MIN_GRID_ROWS, expandedRows);
}

export function getGridColCount(sheet: ParsedWorksheet, expandedCols = 0): number {
  return Math.max(sheet.colCount, MIN_GRID_COLS, expandedCols);
}

export function computeVisibleRowIndices(
  sheet: ParsedWorksheet,
  sort: SheetSortState | null | undefined,
  sheetFilters: Record<number, string[]> | undefined,
  expandedRows = 0,
): number[] {
  const gridRowCount = getGridRowCount(sheet, expandedRows);
  const hiddenRows = new Set(sheet.hiddenRows);
  const hasFilters = sheetFilters && Object.keys(sheetFilters).length > 0;
  const hasSort = Boolean(sort);

  if (!hasFilters && !hasSort) {
    const indices: number[] = [];
    for (let i = 0; i < gridRowCount; i++) {
      if (!hiddenRows.has(i)) indices.push(i);
    }
    return indices;
  }

  // Keep row 0 as header row when sorting/filtering
  const dataRows: number[] = [];
  for (let r = 1; r < sheet.rowCount; r++) {
    if (hiddenRows.has(r)) continue;
    if (hasFilters && sheetFilters) {
      let matchesAll = true;
      for (const [colStr, allowed] of Object.entries(sheetFilters)) {
        const colIdx = Number(colStr);
        const val = sheet.rows[r]?.[colIdx]?.displayValue ?? '';
        if (!allowed.includes(val)) {
          matchesAll = false;
          break;
        }
      }
      if (!matchesAll) continue;
    }
    dataRows.push(r);
  }

  if (sort) {
    const { col, direction } = sort;
    const mult = direction === 'asc' ? 1 : -1;
    dataRows.sort((a, b) => {
      const cellA = sheet.rows[a]?.[col];
      const cellB = sheet.rows[b]?.[col];
      const valA = cellA?.rawValue ?? null;
      const valB = cellB?.rawValue ?? null;

      if (valA === null && valB === null) return 0;
      if (valA === null) return 1; // Blanks always last
      if (valB === null) return -1;

      if (typeof valA === 'number' && typeof valB === 'number') {
        return (valA - valB) * mult;
      }

      const strA = cellA?.displayValue ?? String(valA);
      const strB = cellB?.displayValue ?? String(valB);
      return strA.localeCompare(strB, undefined, { numeric: true, sensitivity: 'base' }) * mult;
    });
  }

  const blankRows = Array.from(
    {
      length: Math.max(
        0,
        gridRowCount - dataRows.length - (sheet.rowCount > 0 ? 1 : 0),
      ),
    },
    (_, idx) => sheet.rowCount + idx,
  ).filter((row) => !hiddenRows.has(row));
  return [
    ...(sheet.rowCount > 0 && !hiddenRows.has(0) ? [0] : []),
    ...dataRows,
    ...blankRows,
  ];
}

export const useSheetStore = create<SheetState>((set, get) => ({
  workbook: null,
  activeSheetIndex: 0,

  colWidthsOverride: {},
  rowHeightsOverride: {},
  gridDimensionsOverride: {},
  frozenPanesOverride: {},
  sortState: {},
  filters: {},
  scrollPositions: {},

  activeCell: { row: 0, col: 0 },
  selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
  editingCell: null,

  theme: getInitialTheme(),
  zoom: 100,
  showGridLines: true,
  showHeaders: true,
  showFormulaIndicators: true,
  showHiddenSheets: true,

  isLoading: false,
  loadingProgress: 0,
  loadingMessage: '',
  error: null,

  searchOpen: false,
  searchQuery: '',
  searchCaseSensitive: false,
  searchScope: 'current',
  searchResults: [],
  activeSearchIndex: -1,

  settingsOpen: false,
  infoDialogOpen: false,
  shortcutsOpen: false,
  toastMessage: null,
  recentFiles: loadRecentFiles(),

  openFile: async (file: File) => {
    stopActiveWorker();

    set({
      isLoading: true,
      loadingProgress: 5,
      loadingMessage: `Reading ${file.name}...`,
      error: null,
    });

    try {
      const buffer = await file.arrayBuffer();
      const worker = new Worker(new URL('../workers/workbook.worker.ts', import.meta.url), {
        type: 'module',
      });
      activeWorker = worker;

      worker.onmessage = (e: MessageEvent<WorkerResponse>) => {
        const msg = e.data;
        if (msg.type === 'PROGRESS') {
          set({ loadingProgress: msg.progress, loadingMessage: msg.message });
        } else if (msg.type === 'SAVED_XLSX') {
          const pending = pendingSaves.get(msg.requestId);
          if (pending) {
            pending.resolve(msg.buffer);
            pendingSaves.delete(msg.requestId);
          }
        } else if (msg.type === 'COMMAND_ERROR') {
          set({ error: `Workbook update failed: ${msg.error}` });
        } else if (msg.type === 'SUCCESS') {
          const wb = msg.workbook;
          const firstVisibleIdx = Math.max(
            0,
            wb.sheets.findIndex((s) => s.state === 'visible'),
          );
          const recent = addRecentFile({
            fileName: wb.metadata.fileName,
            fileSize: wb.metadata.fileSize,
            fileType: wb.metadata.fileType,
          });

          set({
            workbook: wb,
            activeSheetIndex: firstVisibleIdx,
            colWidthsOverride: {},
            rowHeightsOverride: {},
            gridDimensionsOverride: {},
            frozenPanesOverride: {},
            sortState: {},
            filters: {},
            scrollPositions: {},
            activeCell: { row: 0, col: 0 },
            selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
            editingCell: null,
            isLoading: false,
            loadingProgress: 100,
            loadingMessage: '',
            error: null,
            searchResults: [],
            activeSearchIndex: -1,
            recentFiles: recent,
          });
        } else if (msg.type === 'ERROR') {
          if (msg.requestId !== undefined) {
            const pending = pendingSaves.get(msg.requestId);
            if (pending) {
              pending.reject(new Error(msg.error));
              pendingSaves.delete(msg.requestId);
            }
            return;
          }
          set({
            isLoading: false,
            loadingProgress: 0,
            loadingMessage: '',
            error: msg.error,
          });
          if (activeWorker === worker) stopActiveWorker();
        }
      };

      worker.onerror = (err) => {
        set({
          isLoading: false,
          loadingProgress: 0,
          loadingMessage: '',
          error: err.message || 'Worker failed to process workbook.',
        });
        if (activeWorker === worker) stopActiveWorker();
      };

      const request: WorkerRequest = {
        type: 'PARSE_WORKBOOK',
        buffer,
        fileName: file.name,
        fileSize: file.size,
      };
      // Transfer buffer zero-copy to worker
      worker.postMessage(request, [buffer]);
    } catch (err) {
      set({
        isLoading: false,
        loadingProgress: 0,
        loadingMessage: '',
        error: err instanceof Error ? err.message : 'Failed to read file.',
      });
    }
  },

  getXlsxBuffer: () => {
    if (!activeWorker) return Promise.reject(new Error('No workbook is loaded.'));
    const requestId = nextSaveRequestId++;
    return new Promise<ArrayBuffer>((resolve, reject) => {
      pendingSaves.set(requestId, { resolve, reject });
      try {
        activeWorker?.postMessage({ type: 'SAVE_XLSX', requestId } satisfies WorkerRequest);
      } catch (err) {
        pendingSaves.delete(requestId);
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  },

  closeWorkbook: () => {
    stopActiveWorker();
    set({
      workbook: null,
      activeSheetIndex: 0,
      colWidthsOverride: {},
      rowHeightsOverride: {},
      gridDimensionsOverride: {},
      frozenPanesOverride: {},
      sortState: {},
      filters: {},
      scrollPositions: {},
      activeCell: { row: 0, col: 0 },
      selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      editingCell: null,
      searchOpen: false,
      searchQuery: '',
      searchResults: [],
      activeSearchIndex: -1,
      error: null,
    });
  },

  setActiveSheet: (index: number) => {
    const { workbook } = get();
    if (!workbook || index < 0 || index >= workbook.sheets.length) return;
    set({
      activeSheetIndex: index,
      activeCell: { row: 0, col: 0 },
      selection: { startRow: 0, startCol: 0, endRow: 0, endCol: 0 },
      editingCell: null,
    });
  },

  setSelection: (activeCell, selection) => {
    set({
      activeCell,
      selection: selection ?? {
        startRow: activeCell.row,
        startCol: activeCell.col,
        endRow: activeCell.row,
        endCol: activeCell.col,
      },
    });
  },

  setEditingCell: (editingCell) => set({ editingCell }),

  setColumnWidth: (sheetIdx, colIdx, width) => {
    const clamped = Math.max(36, Math.min(600, Math.round(width)));
    sendWorkerCommand({
      type: 'SET_COLUMN_WIDTH',
      sheetIndex: sheetIdx,
      col: colIdx,
      width: clamped,
    });
    set((state) => ({
      colWidthsOverride: {
        ...state.colWidthsOverride,
        [sheetIdx]: {
          ...(state.colWidthsOverride[sheetIdx] ?? {}),
          [colIdx]: clamped,
        },
      },
    }));
  },

  setRowHeight: (sheetIdx, rowIdx, height) => {
    const clamped = Math.max(16, Math.min(400, Math.round(height)));
    sendWorkerCommand({
      type: 'SET_ROW_HEIGHT',
      sheetIndex: sheetIdx,
      row: rowIdx,
      height: clamped,
    });
    set((state) => ({
      rowHeightsOverride: {
        ...state.rowHeightsOverride,
        [sheetIdx]: {
          ...(state.rowHeightsOverride[sheetIdx] ?? {}),
          [rowIdx]: clamped,
        },
      },
    }));
  },

  expandGrid: (sheetIdx, axis) => {
    const sheet = get().workbook?.sheets[sheetIdx];
    if (!sheet) return;

    set((state) => {
      const current = state.gridDimensionsOverride[sheetIdx];
      const expandedRows = getGridRowCount(sheet, current?.rows);
      const expandedCols = getGridColCount(sheet, current?.cols);
      return {
        gridDimensionsOverride: {
          ...state.gridDimensionsOverride,
          [sheetIdx]: {
            rows: axis === 'rows' ? expandedRows + GRID_EXPANSION_STEP : expandedRows,
            cols: axis === 'cols' ? expandedCols + GRID_EXPANSION_STEP : expandedCols,
          },
        },
      };
    });
  },

  updateCellValue: (sheetIdx, visualRow, col, rawInput) => {
    const { workbook, sortState, filters, gridDimensionsOverride } = get();
    if (!workbook) return;
    const sheet = workbook.sheets[sheetIdx];
    if (!sheet) return;

    const visibleRows = computeVisibleRowIndices(
      sheet,
      sortState[sheetIdx],
      filters[sheetIdx],
      gridDimensionsOverride[sheetIdx]?.rows,
    );
    const actualRow = visibleRows[visualRow] ?? visualRow;
    const existingCell = sheet.rows[actualRow]?.[col];
    const nextCell = buildParsedCellFromInput(rawInput, actualRow, col, existingCell);
    sendWorkerCommand({
      type: 'SET_CELL_VALUE',
      sheetIndex: sheetIdx,
      row: actualRow,
      col,
      value: valueForCell(nextCell),
    });

    const nextRows = { ...sheet.rows };
    const nextRowMap = { ...(nextRows[actualRow] ?? {}) };
    if (nextCell) {
      nextRowMap[col] = nextCell;
      nextRows[actualRow] = nextRowMap;
    } else {
      delete nextRowMap[col];
      if (Object.keys(nextRowMap).length === 0) {
        delete nextRows[actualRow];
      } else {
        nextRows[actualRow] = nextRowMap;
      }
    }

    const nextSheets = workbook.sheets.slice();
    nextSheets[sheetIdx] = {
      ...sheet,
      rows: nextRows,
      rowCount: Math.max(sheet.rowCount, actualRow + 1),
      colCount: Math.max(sheet.colCount, col + 1),
    };

    set({
      workbook: { ...workbook, sheets: nextSheets },
      editingCell: null,
    });
  },

  clearSelectionCells: (sheetIdx) => {
    const { workbook, selection, sortState, filters, gridDimensionsOverride } = get();
    if (!workbook) return;
    const sheet = workbook.sheets[sheetIdx];
    if (!sheet) return;

    const visibleRows = computeVisibleRowIndices(
      sheet,
      sortState[sheetIdx],
      filters[sheetIdx],
      gridDimensionsOverride[sheetIdx]?.rows,
    );
    const minR = Math.min(selection.startRow, selection.endRow);
    const maxR = Math.max(selection.startRow, selection.endRow);
    const minC = Math.min(selection.startCol, selection.endCol);
    const maxC = Math.max(selection.startCol, selection.endCol);

    const nextRows = { ...sheet.rows };
    for (let vr = minR; vr <= maxR; vr++) {
      const actualRow = visibleRows[vr] ?? vr;
      const existingRow = nextRows[actualRow];
      if (!existingRow) continue;
      const rowCopy = { ...existingRow };
      for (let c = minC; c <= maxC; c++) {
        const prev = rowCopy[c];
        sendWorkerCommand({
          type: 'SET_CELL_VALUE',
          sheetIndex: sheetIdx,
          row: actualRow,
          col: c,
          value: null,
        });
        if (!prev) continue;
        if (prev.style) {
          rowCopy[c] = { r: actualRow, c, rawValue: null, displayValue: '', type: 'empty', style: prev.style };
        } else {
          delete rowCopy[c];
        }
      }
      if (Object.keys(rowCopy).length === 0) delete nextRows[actualRow];
      else nextRows[actualRow] = rowCopy;
    }

    const nextSheets = workbook.sheets.slice();
    nextSheets[sheetIdx] = { ...sheet, rows: nextRows };
    set({ workbook: { ...workbook, sheets: nextSheets } });
  },

  pasteCells: (sheetIdx, startVisualRow, startCol, tsvText) => {
    const { workbook, sortState, filters, gridDimensionsOverride } = get();
    if (!workbook || !tsvText) return;
    const sheet = workbook.sheets[sheetIdx];
    if (!sheet) return;

    const visibleRows = computeVisibleRowIndices(
      sheet,
      sortState[sheetIdx],
      filters[sheetIdx],
      gridDimensionsOverride[sheetIdx]?.rows,
    );
    const lines = tsvText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
    if (lines.length > 1 && lines[lines.length - 1] === '') {
      lines.pop();
    }

    const nextRows = { ...sheet.rows };
    let maxRowCount = sheet.rowCount;
    let maxColCount = sheet.colCount;

    lines.forEach((line, rOffset) => {
      const vr = startVisualRow + rOffset;
      const actualRow = visibleRows[vr] ?? (sheet.rowCount + (vr - visibleRows.length));
      maxRowCount = Math.max(maxRowCount, actualRow + 1);
      const cols = line.split('\t');
      const rowCopy = { ...(nextRows[actualRow] ?? {}) };

      cols.forEach((val, cOffset) => {
        const c = startCol + cOffset;
        maxColCount = Math.max(maxColCount, c + 1);
        const prev = rowCopy[c];
        const parsed = buildParsedCellFromInput(val, actualRow, c, prev);
        sendWorkerCommand({
          type: 'SET_CELL_VALUE',
          sheetIndex: sheetIdx,
          row: actualRow,
          col: c,
          value: valueForCell(parsed),
        });
        if (parsed) {
          rowCopy[c] = parsed;
        } else {
          delete rowCopy[c];
        }
      });

      if (Object.keys(rowCopy).length === 0) delete nextRows[actualRow];
      else nextRows[actualRow] = rowCopy;
    });

    const nextSheets = workbook.sheets.slice();
    nextSheets[sheetIdx] = {
      ...sheet,
      rows: nextRows,
      rowCount: maxRowCount,
      colCount: maxColCount,
    };
    set({ workbook: { ...workbook, sheets: nextSheets } });
  },

  deleteColumn: (sheetIdx, colIdx) => {
    const { workbook, colWidthsOverride, sortState, filters, activeCell } = get();
    if (!workbook) return;
    const sheet = workbook.sheets[sheetIdx];
    if (!sheet || sheet.colCount <= 1) return;
    sendWorkerCommand({ type: 'DELETE_COLUMN', sheetIndex: sheetIdx, col: colIdx });

    // Shift cells left for all columns > colIdx
    const nextRows: Record<number, Record<number, ParsedCell>> = {};
    for (const [rKey, rowMap] of Object.entries(sheet.rows)) {
      const r = Number(rKey);
      const newRowMap: Record<number, ParsedCell> = {};
      let hasCells = false;
      for (const [cKey, cell] of Object.entries(rowMap)) {
        const c = Number(cKey);
        if (c === colIdx) continue;
        const targetCol = c > colIdx ? c - 1 : c;
        newRowMap[targetCol] = { ...cell, c: targetCol };
        hasCells = true;
      }
      if (hasCells) nextRows[r] = newRowMap;
    }

    // Shift colWidths
    const nextColWidths: Record<number, number> = {};
    for (const [cKey, w] of Object.entries(sheet.colWidths)) {
      const c = Number(cKey);
      if (c === colIdx) continue;
      nextColWidths[c > colIdx ? c - 1 : c] = w;
    }
    const nextHiddenCols = sheet.hiddenCols
      .filter((col) => col !== colIdx)
      .map((col) => (col > colIdx ? col - 1 : col));

    // Shift colWidthsOverride
    const prevOverrides = colWidthsOverride[sheetIdx] ?? {};
    const nextOverrides: Record<number, number> = {};
    for (const [cKey, w] of Object.entries(prevOverrides)) {
      const c = Number(cKey);
      if (c === colIdx) continue;
      nextOverrides[c > colIdx ? c - 1 : c] = w;
    }

    // Shift merges
    const nextMerges: MergedRange[] = [];
    const nextMergeMap: Record<string, MergedRange> = {};
    for (const m of sheet.merges) {
      if (m.startCol === colIdx && m.endCol === colIdx) continue;
      const startCol = m.startCol > colIdx ? m.startCol - 1 : m.startCol;
      const endCol = m.endCol >= colIdx ? Math.max(startCol, m.endCol - 1) : m.endCol;
      const updated: MergedRange = { startRow: m.startRow, startCol, endRow: m.endRow, endCol };
      nextMerges.push(updated);
      for (let r = updated.startRow; r <= updated.endRow; r++) {
        for (let c = updated.startCol; c <= updated.endCol; c++) {
          nextMergeMap[`${r}:${c}`] = updated;
        }
      }
    }

    // Shift filters & sortState
    const prevFilters = filters[sheetIdx] ?? {};
    const nextSheetFilters: Record<number, string[]> = {};
    for (const [cKey, vals] of Object.entries(prevFilters)) {
      const c = Number(cKey);
      if (c === colIdx) continue;
      nextSheetFilters[c > colIdx ? c - 1 : c] = vals;
    }

    const prevSort = sortState[sheetIdx] ?? null;
    const nextSort =
      prevSort && prevSort.col === colIdx
        ? null
        : prevSort && prevSort.col > colIdx
          ? { ...prevSort, col: prevSort.col - 1 }
          : prevSort;

    const nextColCount = Math.max(1, sheet.colCount - 1);
    const nextActiveCol = Math.min(activeCell.col, nextColCount - 1);

    const nextSheets = workbook.sheets.slice();
    nextSheets[sheetIdx] = {
      ...sheet,
      colCount: nextColCount,
      colWidths: nextColWidths,
      hiddenCols: nextHiddenCols,
      rows: nextRows,
      merges: nextMerges,
      mergeMap: nextMergeMap,
    };

    set({
      workbook: { ...workbook, sheets: nextSheets },
      colWidthsOverride: { ...colWidthsOverride, [sheetIdx]: nextOverrides },
      filters: { ...filters, [sheetIdx]: nextSheetFilters },
      sortState: { ...sortState, [sheetIdx]: nextSort },
      activeCell: { row: activeCell.row, col: nextActiveCol },
      selection: {
        startRow: activeCell.row,
        startCol: nextActiveCol,
        endRow: activeCell.row,
        endCol: nextActiveCol,
      },
      editingCell: null,
    });
    get().showToast('Column deleted');
  },

  clearColumn: (sheetIdx, colIdx) => {
    const { workbook } = get();
    if (!workbook) return;
    const sheet = workbook.sheets[sheetIdx];
    if (!sheet) return;
    sendWorkerCommand({ type: 'CLEAR_COLUMN', sheetIndex: sheetIdx, col: colIdx });

    const nextRows: Record<number, Record<number, ParsedCell>> = {};
    for (const [rKey, rowMap] of Object.entries(sheet.rows)) {
      const r = Number(rKey);
      const rowCopy = { ...rowMap };
      if (rowCopy[colIdx]) {
        if (rowCopy[colIdx].style) {
          rowCopy[colIdx] = {
            r,
            c: colIdx,
            rawValue: null,
            displayValue: '',
            type: 'empty',
            style: rowCopy[colIdx].style,
          };
        } else {
          delete rowCopy[colIdx];
        }
      }
      if (Object.keys(rowCopy).length > 0) nextRows[r] = rowCopy;
    }

    const nextSheets = workbook.sheets.slice();
    nextSheets[sheetIdx] = { ...sheet, rows: nextRows };
    set({ workbook: { ...workbook, sheets: nextSheets } });
    get().showToast('Column cleared');
  },

  setFrozenPanes: (sheetIdx, rows, cols) => {
    const nextRows = Math.max(0, rows);
    const nextCols = Math.max(0, cols);
    sendWorkerCommand({
      type: 'SET_FROZEN_PANES',
      sheetIndex: sheetIdx,
      rows: nextRows,
      cols: nextCols,
    });
    set((state) => ({
      frozenPanesOverride: {
        ...state.frozenPanesOverride,
        [sheetIdx]: { rows: nextRows, cols: nextCols },
      },
    }));
  },

  setScrollPosition: (sheetIdx, top, left) => {
    set((state) => ({
      scrollPositions: {
        ...state.scrollPositions,
        [sheetIdx]: { top, left },
      },
    }));
  },

  setSort: (sheetIdx, sort) => {
    set((state) => ({
      sortState: {
        ...state.sortState,
        [sheetIdx]: sort,
      },
    }));
  },

  setColumnFilter: (sheetIdx, colIdx, allowedValues) => {
    set((state) => {
      const prevSheetFilters = { ...(state.filters[sheetIdx] ?? {}) };
      if (allowedValues === null) {
        delete prevSheetFilters[colIdx];
      } else {
        prevSheetFilters[colIdx] = allowedValues;
      }
      return {
        filters: {
          ...state.filters,
          [sheetIdx]: prevSheetFilters,
        },
      };
    });
  },

  clearAllFiltersAndSort: (sheetIdx) => {
    set((state) => {
      const nextSort = { ...state.sortState };
      delete nextSort[sheetIdx];
      const nextFilters = { ...state.filters };
      delete nextFilters[sheetIdx];
      return { sortState: nextSort, filters: nextFilters };
    });
  },

  setTheme: (theme) => {
    localStorage.setItem('sheetview:theme', theme);
    set({ theme });
  },

  toggleTheme: () => {
    const next = get().theme === 'dark' ? 'light' : 'dark';
    localStorage.setItem('sheetview:theme', next);
    set({ theme: next });
  },

  setZoom: (zoom) => {
    set({ zoom: Math.max(50, Math.min(200, zoom)) });
  },

  toggleGridLines: () => set((s) => ({ showGridLines: !s.showGridLines })),
  toggleHeaders: () => set((s) => ({ showHeaders: !s.showHeaders })),
  toggleFormulaIndicators: () => set((s) => ({ showFormulaIndicators: !s.showFormulaIndicators })),
  toggleHiddenSheets: () => set((s) => ({ showHiddenSheets: !s.showHiddenSheets })),

  setSearchOpen: (open) => set({ searchOpen: open }),
  setSearchQuery: (searchQuery) => {
    set({ searchQuery });
    get().runSearch();
  },
  setSearchCaseSensitive: (searchCaseSensitive) => {
    set({ searchCaseSensitive });
    get().runSearch();
  },
  setSearchScope: (searchScope) => {
    set({ searchScope });
    get().runSearch();
  },

  runSearch: () => {
    const { workbook, activeSheetIndex, searchQuery, searchCaseSensitive, searchScope } = get();
    if (!workbook || !searchQuery.trim()) {
      set({ searchResults: [], activeSearchIndex: -1 });
      return;
    }

    const query = searchCaseSensitive ? searchQuery : searchQuery.toLowerCase();
    const matches: SearchMatch[] = [];
    const maxMatches = 2000;

    const sheetIndices =
      searchScope === 'all'
        ? workbook.sheets.map((_, idx) => idx)
        : [activeSheetIndex];

    for (const sIdx of sheetIndices) {
      const sheet = workbook.sheets[sIdx];
      if (!sheet) continue;
      for (const rowKey of Object.keys(sheet.rows)) {
        const r = Number(rowKey);
        const rowMap = sheet.rows[r];
        for (const colKey of Object.keys(rowMap)) {
          const c = Number(colKey);
          const cell = rowMap[c];
          if (!cell) continue;
          const haystack = searchCaseSensitive
            ? cell.displayValue
            : cell.displayValue.toLowerCase();
          const formulaHaystack = cell.formula
            ? (searchCaseSensitive ? cell.formula : cell.formula.toLowerCase())
            : '';

          if (haystack.includes(query) || (formulaHaystack && formulaHaystack.includes(query))) {
            matches.push({
              sheetIndex: sIdx,
              sheetName: sheet.name,
              row: r,
              col: c,
              address: formatCellAddress(r, c),
              value: cell.displayValue,
            });
            if (matches.length >= maxMatches) break;
          }
        }
        if (matches.length >= maxMatches) break;
      }
      if (matches.length >= maxMatches) break;
    }

    set({
      searchResults: matches,
      activeSearchIndex: matches.length > 0 ? 0 : -1,
    });

    if (matches.length > 0) {
      const first = matches[0];
      if (first.sheetIndex !== activeSheetIndex) {
        set({ activeSheetIndex: first.sheetIndex });
      }
      set({
        activeCell: { row: first.row, col: first.col },
        selection: {
          startRow: first.row,
          startCol: first.col,
          endRow: first.row,
          endCol: first.col,
        },
      });
    }
  },

  navigateSearch: (delta) => {
    const { searchResults, activeSearchIndex, activeSheetIndex } = get();
    if (searchResults.length === 0) return;
    const nextIdx = (activeSearchIndex + delta + searchResults.length) % searchResults.length;
    const match = searchResults[nextIdx];
    if (match.sheetIndex !== activeSheetIndex) {
      set({ activeSheetIndex: match.sheetIndex });
    }
    set({
      activeSearchIndex: nextIdx,
      activeCell: { row: match.row, col: match.col },
      selection: {
        startRow: match.row,
        startCol: match.col,
        endRow: match.row,
        endCol: match.col,
      },
    });
  },

  setSettingsOpen: (settingsOpen) => set({ settingsOpen }),
  setInfoDialogOpen: (infoDialogOpen) => set({ infoDialogOpen }),
  setShortcutsOpen: (shortcutsOpen) => set({ shortcutsOpen }),

  showToast: (msg) => {
    if (toastTimer) clearTimeout(toastTimer);
    set({ toastMessage: msg });
    toastTimer = setTimeout(() => {
      set({ toastMessage: null });
    }, 2600);
  },

  clearError: () => set({ error: null }),
  clearRecent: () => {
    clearRecentFiles();
    set({ recentFiles: [] });
  },
}));
