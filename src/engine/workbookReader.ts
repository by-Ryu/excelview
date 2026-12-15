import ExcelJS from 'exceljs';
import { parseRangeAddress } from '../utils/cellAddress';
import { computeAutoFitColWidths } from './autoFitColumns';
import { parseExcelJSCell } from './cellParser';
import { parseCsvBuffer } from './csvParser';
import { getWorkbookThemeColors } from './styleParser';
import type {
  MergedRange,
  ParsedCell,
  ParsedWorkbook,
  ParsedWorksheet,
  SheetVisibility,
} from './workbookTypes';

const SUPPORTED_EXTENSIONS = ['xlsx', 'csv'] as const;
type SupportedExt = (typeof SUPPORTED_EXTENSIONS)[number];

export interface LoadedWorkbook {
  parsedWorkbook: ParsedWorkbook;
  excelWorkbook: ExcelJS.Workbook;
}

export function getFileExtension(fileName: string): string {
  const parts = fileName.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

export function validateWorkbookFile(fileName: string, fileSize: number): SupportedExt {
  const ext = getFileExtension(fileName);
  if (!SUPPORTED_EXTENSIONS.includes(ext as SupportedExt)) {
    throw new Error(
      `Unsupported file format ".${ext || 'unknown'}". Please open an .xlsx or .csv file.`,
    );
  }
  if (fileSize === 0) {
    throw new Error(`The file "${fileName}" is empty (0 bytes).`);
  }
  return ext as SupportedExt;
}

function mapSheetState(state?: ExcelJS.WorksheetState): SheetVisibility {
  if (state === 'hidden') return 'hidden';
  if (state === 'veryHidden') return 'veryHidden';
  return 'visible';
}

function pointsToPixels(points: number): number {
  return Math.max(1, Math.round(points * 4 / 3));
}

function columnWidthToPixels(width: number): number {
  return Math.max(1, Math.round(width * 7 + 5));
}

function valueForCell(cell: ParsedCell): ExcelJS.CellValue {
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

export function createExcelWorkbookFromParsed(parsed: ParsedWorkbook): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  for (const sheet of parsed.sheets) {
    const worksheet = workbook.addWorksheet(sheet.name, {
      state: sheet.state,
      views: [
        {
          state: sheet.frozenRows > 0 || sheet.frozenCols > 0 ? 'frozen' : 'normal',
          xSplit: sheet.frozenCols,
          ySplit: sheet.frozenRows,
          showGridLines: sheet.showGridLines,
        },
      ],
    });

    worksheet.properties.defaultRowHeight = sheet.defaultRowHeight * 0.75;
    for (let c = 0; c < sheet.colCount; c++) {
      const column = worksheet.getColumn(c + 1);
      column.width = ((sheet.colWidths[c] ?? sheet.defaultColWidth) - 5) / 7;
      column.hidden = sheet.hiddenCols.includes(c);
    }

    for (const [rowKey, rowMap] of Object.entries(sheet.rows)) {
      const rowIndex = Number(rowKey);
      const row = worksheet.getRow(rowIndex + 1);
      const rowHeight = sheet.rowHeights[rowIndex];
      if (rowHeight) row.height = rowHeight * 0.75;
      row.hidden = sheet.hiddenRows.includes(rowIndex);

      for (const [colKey, cell] of Object.entries(rowMap)) {
        row.getCell(Number(colKey) + 1).value = valueForCell(cell);
      }
    }

    for (const merge of sheet.merges) {
      worksheet.mergeCells(
        merge.startRow + 1,
        merge.startCol + 1,
        merge.endRow + 1,
        merge.endCol + 1,
      );
    }
  }
  return workbook;
}

function parseExcelWorkbook(
  workbook: ExcelJS.Workbook,
  fileName: string,
  fileSize: number,
  startTime: number,
): ParsedWorkbook {
  if (workbook.worksheets.length === 0) {
    throw new Error(`The workbook "${fileName}" does not contain any worksheets.`);
  }

  const sheets: ParsedWorksheet[] = [];
  const themeColors = getWorkbookThemeColors(workbook);
  let maxRows = 0;
  let maxCols = 0;

  for (const ws of workbook.worksheets) {
    const rowCount = Math.max(ws.rowCount, 1);
    const colCount = Math.max(ws.columnCount, 1);
    maxRows = Math.max(maxRows, rowCount);
    maxCols = Math.max(maxCols, colCount);

    const defaultColWidth = columnWidthToPixels(ws.properties.defaultColWidth ?? 8.43);
    const colWidths: Record<number, number> = {};
    const hiddenCols: number[] = [];
    for (let c = 0; c < colCount; c++) {
      const column = ws.getColumn(c + 1);
      const width =
        typeof column.width === 'number' && column.width > 0
          ? columnWidthToPixels(column.width)
          : defaultColWidth;
      colWidths[c] = width;
      if (column.hidden) hiddenCols.push(c);
    }

    const rowHeights: Record<number, number> = {};
    const hiddenRows: number[] = [];
    const rows: Record<number, Record<number, ParsedCell>> = {};
    for (let rowNumber = 1; rowNumber <= rowCount; rowNumber++) {
      const row = ws.getRow(rowNumber);
      const rowIndex = rowNumber - 1;
      if (typeof row.height === 'number' && row.height > 0) {
        rowHeights[rowIndex] = pointsToPixels(row.height);
      }
      if (row.hidden) hiddenRows.push(rowIndex);

      const rowMap: Record<number, ParsedCell> = {};
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const parsed = parseExcelJSCell(cell, rowIndex, colNumber - 1, themeColors);
        if (parsed) rowMap[colNumber - 1] = parsed;
      });
      if (Object.keys(rowMap).length > 0) rows[rowIndex] = rowMap;
    }

    const merges: MergedRange[] = [];
    const mergeMap: Record<string, MergedRange> = {};
    const mergeRanges = (ws.model as { merges?: string[] }).merges ?? [];
    for (const rangeStr of mergeRanges) {
      const parsed = parseRangeAddress(rangeStr);
      if (!parsed) continue;
      merges.push(parsed);
      for (let r = parsed.startRow; r <= parsed.endRow; r++) {
        for (let c = parsed.startCol; c <= parsed.endCol; c++) {
          mergeMap[`${r}:${c}`] = parsed;
        }
      }
    }

    let frozenRows = 0;
    let frozenCols = 0;
    let showGridLines = true;
    const view = ws.views[0] as
      | {
          state?: string;
          xSplit?: number;
          ySplit?: number;
          showGridLines?: boolean;
        }
      | undefined;
    if (view?.state === 'frozen') {
      frozenCols = view.xSplit ?? 0;
      frozenRows = view.ySplit ?? 0;
    }
    if (typeof view?.showGridLines === 'boolean') showGridLines = view.showGridLines;

    const worksheetColWidths = computeAutoFitColWidths(rows, colCount, colWidths, mergeMap);
    sheets.push({
      id: ws.id,
      name: ws.name,
      state: mapSheetState(ws.state),
      rowCount,
      colCount,
      colWidths: worksheetColWidths,
      defaultColWidth,
      rowHeights,
      defaultRowHeight: pointsToPixels(ws.properties.defaultRowHeight ?? 15),
      hiddenRows,
      hiddenCols,
      rows,
      merges,
      mergeMap,
      frozenRows,
      frozenCols,
      showGridLines,
    });
  }

  return {
    metadata: {
      fileName,
      fileSize,
      fileType: 'xlsx',
      sheetCount: sheets.length,
      totalRows: maxRows,
      totalCols: maxCols,
      creator: workbook.creator || undefined,
      lastModifiedBy: workbook.lastModifiedBy || undefined,
      created: workbook.created instanceof Date ? workbook.created.toISOString() : undefined,
      modified: workbook.modified instanceof Date ? workbook.modified.toISOString() : undefined,
      parseTimeMs: Math.round(performance.now() - startTime),
    },
    sheets,
  };
}

export async function loadWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
  onProgress?: (progress: number, message: string) => void,
): Promise<LoadedWorkbook> {
  const startTime = performance.now();
  const ext = validateWorkbookFile(fileName, fileSize);
  onProgress?.(10, `Reading ${fileName}...`);

  if (ext === 'csv') {
    onProgress?.(40, 'Parsing CSV records...');
    const parsedWorkbook = parseCsvBuffer(buffer, fileName, fileSize, startTime);
    const excelWorkbook = createExcelWorkbookFromParsed(parsedWorkbook);
    onProgress?.(100, 'Done');
    return { parsedWorkbook, excelWorkbook };
  }

  onProgress?.(25, 'Decompressing XLSX workbook...');
  const excelWorkbook = new ExcelJS.Workbook();
  try {
    await excelWorkbook.xlsx.load(buffer);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Unable to open "${fileName}". The file may be corrupted, password-protected, or not a valid .xlsx archive. (${message})`,
    );
  }

  onProgress?.(70, 'Reading worksheet values and formatting...');
  const parsedWorkbook = parseExcelWorkbook(excelWorkbook, fileName, fileSize, startTime);
  onProgress?.(100, 'Done');
  return { parsedWorkbook, excelWorkbook };
}
