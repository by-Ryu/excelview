import { computeAutoFitColWidths } from './autoFitColumns';
import type { ParsedCell, ParsedWorkbook, ParsedWorksheet } from './workbookTypes';

/**
 * RFC 4180 compliant CSV parser with automatic delimiter detection (comma, semicolon, tab).
 */
function detectDelimiter(sample: string): string {
  const firstLine = sample.split(/\r?\n/)[0] ?? '';
  const candidates = [',', ';', '\t'];
  let best = ',';
  let bestCount = -1;
  for (const delim of candidates) {
    const count = firstLine.split(delim).length - 1;
    if (count > bestCount) {
      bestCount = count;
      best = delim;
    }
  }
  return best;
}

function parseCsvRows(text: string, delimiter: string): string[][] {
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentField = '';
  let inQuotes = false;

  // Strip UTF-8 BOM if present
  const input = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;

  for (let i = 0; i < input.length; i++) {
    const ch = input[i];

    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < input.length && input[i + 1] === '"') {
          currentField += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        currentField += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === delimiter) {
        currentRow.push(currentField);
        currentField = '';
      } else if (ch === '\r') {
        if (i + 1 < input.length && input[i + 1] === '\n') {
          i++;
        }
        currentRow.push(currentField);
        rows.push(currentRow);
        currentRow = [];
        currentField = '';
      } else if (ch === '\n') {
        currentRow.push(currentField);
        rows.push(currentRow);
        currentRow = [];
        currentField = '';
      } else {
        currentField += ch;
      }
    }
  }

  if (currentField.length > 0 || currentRow.length > 0) {
    currentRow.push(currentField);
    rows.push(currentRow);
  }

  return rows;
}

function inferCsvCell(raw: string, r: number, c: number): ParsedCell | null {
  if (raw === '') return null;
  const trimmed = raw.trim();

  if (trimmed === 'true' || trimmed === 'TRUE') {
    return { r, c, rawValue: true, displayValue: 'TRUE', type: 'boolean' };
  }
  if (trimmed === 'false' || trimmed === 'FALSE') {
    return { r, c, rawValue: false, displayValue: 'FALSE', type: 'boolean' };
  }

  // Check numeric
  if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      return { r, c, rawValue: num, displayValue: trimmed, type: 'number' };
    }
  }

  return { r, c, rawValue: raw, displayValue: raw, type: 'string' };
}

export function parseCsvBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number,
  startTime: number,
): ParsedWorkbook {
  const decoder = new TextDecoder('utf-8');
  const text = decoder.decode(buffer);
  const delimiter = detectDelimiter(text.slice(0, 4096));
  const rawRows = parseCsvRows(text, delimiter);

  const rows: Record<number, Record<number, ParsedCell>> = {};
  let maxCol = 0;

  for (let r = 0; r < rawRows.length; r++) {
    const rowArr = rawRows[r];
    if (rowArr.length > maxCol) maxCol = rowArr.length;
    const rowMap: Record<number, ParsedCell> = {};
    let hasCells = false;
    for (let c = 0; c < rowArr.length; c++) {
      const cell = inferCsvCell(rowArr[c], r, c);
      if (cell) {
        rowMap[c] = cell;
        hasCells = true;
      }
    }
    if (hasCells) {
      rows[r] = rowMap;
    }
  }

  const sheetName = fileName.replace(/\.[^.]+$/, '') || 'Sheet1';
  const rowCount = Math.max(rawRows.length, 1);
  const colCount = Math.max(maxCol, 1);
  const sheet: ParsedWorksheet = {
    id: 1,
    name: sheetName,
    state: 'visible',
    rowCount,
    colCount,
    colWidths: computeAutoFitColWidths(rows, colCount),
    defaultColWidth: 64,
    rowHeights: {},
    defaultRowHeight: 20,
    hiddenRows: [],
    hiddenCols: [],
    rows,
    merges: [],
    mergeMap: {},
    frozenRows: 0,
    frozenCols: 0,
    showGridLines: true,
  };

  return {
    metadata: {
      fileName,
      fileSize,
      fileType: 'csv',
      sheetCount: 1,
      totalRows: sheet.rowCount,
      totalCols: sheet.colCount,
      parseTimeMs: Math.round(performance.now() - startTime),
    },
    sheets: [sheet],
  };
}
