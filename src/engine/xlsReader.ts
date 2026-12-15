import * as XLSX from 'xlsx';
import { computeAutoFitColWidths } from './autoFitColumns';
import type {
  CellValueType,
  MergedRange,
  ParsedCell,
  ParsedWorkbook,
  ParsedWorksheet,
  SheetVisibility,
} from './workbookTypes';

function mapXlsType(t?: string): CellValueType {
  switch (t) {
    case 'n':
      return 'number';
    case 'b':
      return 'boolean';
    case 'd':
      return 'date';
    case 'e':
      return 'error';
    case 's':
      return 'string';
    default:
      return 'string';
  }
}

export function parseXlsBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
  startTime: number,
): ParsedWorkbook {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: true, cellNF: true });
  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error('The .xls workbook contains no worksheets.');
  }

  const sheets: ParsedWorksheet[] = [];
  let maxTotalRows = 0;
  let maxTotalCols = 0;

  wb.SheetNames.forEach((name, idx) => {
    const ws = wb.Sheets[name];
    const ref = ws['!ref'];
    const range = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
    const rowCount = ref ? range.e.r + 1 : 1;
    const colCount = ref ? range.e.c + 1 : 1;

    maxTotalRows = Math.max(maxTotalRows, rowCount);
    maxTotalCols = Math.max(maxTotalCols, colCount);

    const rows: Record<number, Record<number, ParsedCell>> = {};
    for (let r = range.s.r; r <= range.e.r; r++) {
      const rowMap: Record<number, ParsedCell> = {};
      let hasCells = false;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;

        const hasFormula = Boolean(cell.f);
        let rawValue: string | number | boolean | null = null;
        if (cell.v instanceof Date) {
          rawValue = cell.v.getTime();
        } else if (typeof cell.v === 'string' || typeof cell.v === 'number' || typeof cell.v === 'boolean') {
          rawValue = cell.v;
        }

        const displayValue = cell.w ?? (rawValue !== null ? String(rawValue) : (cell.f ? `=${cell.f}` : ''));

        rowMap[c] = {
          r,
          c,
          rawValue,
          displayValue,
          type: hasFormula ? 'formula' : mapXlsType(cell.t),
          formula: cell.f,
          formulaResult: hasFormula ? rawValue : undefined,
        };
        hasCells = true;
      }
      if (hasCells) {
        rows[r] = rowMap;
      }
    }

    const merges: MergedRange[] = [];
    const mergeMap: Record<string, MergedRange> = {};
    if (Array.isArray(ws['!merges'])) {
      for (const m of ws['!merges']) {
        const mr: MergedRange = {
          startRow: m.s.r,
          startCol: m.s.c,
          endRow: m.e.r,
          endCol: m.e.c,
        };
        merges.push(mr);
        for (let r = mr.startRow; r <= mr.endRow; r++) {
          for (let c = mr.startCol; c <= mr.endCol; c++) {
            mergeMap[`${r}:${c}`] = mr;
          }
        }
      }
    }

    const colWidths: Record<number, number> = {};
    if (Array.isArray(ws['!cols'])) {
      ws['!cols'].forEach((colInfo, colIdx) => {
        if (colInfo && typeof colInfo.wpx === 'number') {
          colWidths[colIdx] = Math.max(36, Math.min(500, Math.round(colInfo.wpx)));
        } else if (colInfo && typeof colInfo.wch === 'number') {
          colWidths[colIdx] = Math.max(36, Math.min(500, Math.round(colInfo.wch * 7.5 + 10)));
        }
      });
    }

    const sheetMeta = wb.Workbook?.Sheets?.[idx];
    let state: SheetVisibility = 'visible';
    if (sheetMeta?.Hidden === 1) state = 'hidden';
    else if (sheetMeta?.Hidden === 2) state = 'veryHidden';

    sheets.push({
      id: idx + 1,
      name,
      state,
      rowCount,
      colCount,
      colWidths: computeAutoFitColWidths(rows, colCount, colWidths, mergeMap),
      rowHeights: {},
      rows,
      merges,
      mergeMap,
      frozenRows: 0,
      frozenCols: 0,
      showGridLines: true,
    });
  });

  return {
    metadata: {
      fileName,
      fileSize,
      fileType: 'xls',
      sheetCount: sheets.length,
      totalRows: maxTotalRows,
      totalCols: maxTotalCols,
      creator: wb.Props?.Author,
      lastModifiedBy: wb.Props?.LastAuthor,
      created: wb.Props?.CreatedDate ? wb.Props.CreatedDate.toISOString() : undefined,
      modified: wb.Props?.ModifiedDate ? wb.Props.ModifiedDate.toISOString() : undefined,
      parseTimeMs: Math.round(performance.now() - startTime),
    },
    sheets,
  };
}
