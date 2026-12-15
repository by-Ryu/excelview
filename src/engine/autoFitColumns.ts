import type { MergedRange, ParsedCell } from './workbookTypes';

const MIN_COL_WIDTH = 64;
const MAX_COL_WIDTH = 440;
const MAX_ROWS_TO_SCAN = 1500;

/**
 * Compute pixel widths for columns based on cell content length,
 * skipping multi-column merged cells so wide banners don't skew a single column.
 */
export function computeAutoFitColWidths(
  rows: Record<number, Record<number, ParsedCell>>,
  colCount: number,
  existingColWidths: Record<number, number> = {},
  mergeMap: Record<string, MergedRange> = {},
): Record<number, number> {
  const result: Record<number, number> = { ...existingColWidths };
  const maxContentPx: Record<number, number> = {};

  const rowKeys = Object.keys(rows);
  const limit = Math.min(rowKeys.length, MAX_ROWS_TO_SCAN);

  for (let i = 0; i < limit; i++) {
    const r = Number(rowKeys[i]);
    const rowMap = rows[r];
    if (!rowMap) continue;

    for (const colKey of Object.keys(rowMap)) {
      const c = Number(colKey);
      const cell = rowMap[c];
      if (!cell || !cell.displayValue) continue;

      const merge = mergeMap[`${r}:${c}`];
      if (merge && merge.endCol > merge.startCol) {
        continue;
      }

      // Use longest line if wrapped/multiline
      const text = cell.displayValue;
      const lines = text.includes('\n') ? text.split('\n') : [text];
      let longest = 0;
      for (const line of lines) {
        if (line.length > longest) longest = line.length;
      }

      const charWidth = cell.style?.bold ? 7.2 : 6.6;
      const estimatedPx = Math.ceil(longest * charWidth + 20);
      if (estimatedPx > (maxContentPx[c] ?? 0)) {
        maxContentPx[c] = estimatedPx;
      }
    }
  }

  for (let c = 0; c < colCount; c++) {
    const contentW = maxContentPx[c] ?? 0;
    const existingW = existingColWidths[c] ?? 0;
    const target = Math.max(existingW, contentW, MIN_COL_WIDTH);
    result[c] = Math.min(MAX_COL_WIDTH, target);
  }

  return result;
}
