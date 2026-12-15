import ExcelJS from 'exceljs';
import { parseRangeAddress } from '../utils/cellAddress';
import { computeAutoFitColWidths } from './autoFitColumns';
import { parseExcelJSCell } from './cellParser';
import { parseCsvBuffer } from './csvParser';
import type {
  MergedRange,
  ParsedCell,
  ParsedWorkbook,
  ParsedWorksheet,
  SheetVisibility,
} from './workbookTypes';
import { parseXlsBuffer } from './xlsReader';

const SUPPORTED_EXTENSIONS = ['xlsx', 'xls', 'csv'] as const;
type SupportedExt = (typeof SUPPORTED_EXTENSIONS)[number];

export function getFileExtension(fileName: string): string {
  const parts = fileName.toLowerCase().split('.');
  return parts.length > 1 ? parts[parts.length - 1] : '';
}

export function validateWorkbookFile(fileName: string, fileSize: number): SupportedExt {
  const ext = getFileExtension(fileName);
  if (!SUPPORTED_EXTENSIONS.includes(ext as SupportedExt)) {
    throw new Error(
      `Unsupported file format ".${ext || 'unknown'}". Please open an .xlsx, .xls, or .csv file.`,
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

export async function parseWorkbookBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
  onProgress?: (progress: number, message: string) => void,
): Promise<ParsedWorkbook> {
  const startTime = performance.now();
  const ext = validateWorkbookFile(fileName, fileSize);

  onProgress?.(10, `Reading ${fileName}...`);

  if (ext === 'csv') {
    onProgress?.(40, 'Parsing CSV records...');
    const result = parseCsvBuffer(buffer, fileName, fileSize, startTime);
    onProgress?.(100, 'Done');
    return result;
  }

  if (ext === 'xls') {
    onProgress?.(40, 'Parsing legacy .xls workbook...');
    try {
      const result = parseXlsBuffer(buffer, fileName, fileSize, startTime);
      onProgress?.(100, 'Done');
      return result;
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      throw new Error(`Failed to parse .xls file "${fileName}": ${msg}`);
    }
  }

  // Primary .xlsx parsing via ExcelJS
  onProgress?.(25, 'Decompressing XLSX workbook...');
  const workbook = new ExcelJS.Workbook();
  try {
    await workbook.xlsx.load(buffer);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    throw new Error(
      `Unable to open "${fileName}". The file may be corrupted, password-protected, or not a valid .xlsx archive. (${msg})`,
    );
  }

  if (!workbook.worksheets || workbook.worksheets.length === 0) {
    throw new Error(`The workbook "${fileName}" does not contain any worksheets.`);
  }

  const sheets: ParsedWorksheet[] = [];
  let maxRows = 0;
  let maxCols = 0;
  const totalSheets = workbook.worksheets.length;

  for (let sIdx = 0; sIdx < totalSheets; sIdx++) {
    const ws = workbook.worksheets[sIdx];
    const pct = 35 + Math.round(((sIdx + 1) / totalSheets) * 60);
    onProgress?.(pct, `Parsing worksheet "${ws.name}" (${sIdx + 1}/${totalSheets})...`);

    const rowCount = Math.max(ws.actualRowCount || ws.rowCount || 1, 1);
    const colCount = Math.max(ws.actualColumnCount || ws.columnCount || 1, 1);
    maxRows = Math.max(maxRows, rowCount);
    maxCols = Math.max(maxCols, colCount);

    // Column widths
    const colWidths: Record<number, number> = {};
    if (ws.columns) {
      ws.columns.forEach((col, idx) => {
        if (col && typeof col.width === 'number' && col.width > 0) {
          colWidths[idx] = Math.max(36, Math.min(500, Math.round(col.width * 7.5 + 10)));
        }
      });
    }

    // Row heights & sparse cell data
    const rowHeights: Record<number, number> = {};
    const rows: Record<number, Record<number, ParsedCell>> = {};

    ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      const rIdx = rowNumber - 1;
      if (typeof row.height === 'number' && row.height > 0) {
        rowHeights[rIdx] = Math.max(18, Math.min(400, Math.round(row.height * 1.333)));
      }

      const rowMap: Record<number, ParsedCell> = {};
      let hasCells = false;

      row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
        const cIdx = colNumber - 1;
        const parsed = parseExcelJSCell(cell, rIdx, cIdx);
        if (parsed) {
          rowMap[cIdx] = parsed;
          hasCells = true;
        }
      });

      if (hasCells) {
        rows[rIdx] = rowMap;
      }
    });

    // Merged cells
    const merges: MergedRange[] = [];
    const mergeMap: Record<string, MergedRange> = {};
    const mergeRanges = (ws.model as { merges?: string[] })?.merges ?? [];
    for (const rangeStr of mergeRanges) {
      const parsed = parseRangeAddress(rangeStr);
      if (parsed) {
        merges.push(parsed);
        for (let r = parsed.startRow; r <= parsed.endRow; r++) {
          for (let c = parsed.startCol; c <= parsed.endCol; c++) {
            mergeMap[`${r}:${c}`] = parsed;
          }
        }
      }
    }

    // Freeze panes & gridlines from worksheet views
    let frozenRows = 0;
    let frozenCols = 0;
    let showGridLines = true;
    if (Array.isArray(ws.views) && ws.views.length > 0) {
      const view = ws.views[0] as {
        state?: string;
        xSplit?: number;
        ySplit?: number;
        showGridLines?: boolean;
      };
      if (view.state === 'frozen') {
        frozenCols = typeof view.xSplit === 'number' ? view.xSplit : 0;
        frozenRows = typeof view.ySplit === 'number' ? view.ySplit : 0;
      }
      if (typeof view.showGridLines === 'boolean') {
        showGridLines = view.showGridLines;
      }
    }

    const fittedColWidths = computeAutoFitColWidths(rows, colCount, colWidths, mergeMap);

    sheets.push({
      id: ws.id,
      name: ws.name,
      state: mapSheetState(ws.state),
      rowCount,
      colCount,
      colWidths: fittedColWidths,
      rowHeights,
      rows,
      merges,
      mergeMap,
      frozenRows,
      frozenCols,
      showGridLines,
    });
  }

  onProgress?.(100, 'Done');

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
