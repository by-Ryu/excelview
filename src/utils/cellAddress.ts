/**
 * Convert a 0-based column index to an Excel column letter (e.g. 0 -> A, 25 -> Z, 26 -> AA).
 */
export function colIndexToLetter(colIndex: number): string {
  let n = colIndex + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/**
 * Convert an Excel column letter to a 0-based column index (e.g. A -> 0, AA -> 26).
 */
export function letterToColIndex(letters: string): number {
  const upper = letters.toUpperCase();
  let result = 0;
  for (let i = 0; i < upper.length; i++) {
    result = result * 26 + (upper.charCodeAt(i) - 64);
  }
  return result - 1;
}

/**
 * Format 0-based row and column indices as an Excel cell address (e.g. (0, 0) -> "A1").
 */
export function formatCellAddress(row: number, col: number): string {
  return `${colIndexToLetter(col)}${row + 1}`;
}

/**
 * Parse an Excel cell address like "B12" or "$B$12" into 0-based { row, col }.
 */
export function parseCellAddress(address: string): { row: number; col: number } | null {
  const match = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(address.trim());
  if (!match) return null;
  const col = letterToColIndex(match[1]);
  const row = parseInt(match[2], 10) - 1;
  if (row < 0 || col < 0) return null;
  return { row, col };
}

/**
 * Parse an Excel range string like "A1:C5" into 0-based bounds.
 */
export function parseRangeAddress(range: string): {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
} | null {
  const parts = range.split(':');
  if (parts.length !== 2) return null;
  const start = parseCellAddress(parts[0]);
  const end = parseCellAddress(parts[1]);
  if (!start || !end) return null;
  return {
    startRow: Math.min(start.row, end.row),
    startCol: Math.min(start.col, end.col),
    endRow: Math.max(start.row, end.row),
    endCol: Math.max(start.col, end.col),
  };
}

/**
 * Format a selection range as "A1" or "A1:C5".
 */
export function formatSelectionAddress(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): string {
  const minR = Math.min(startRow, endRow);
  const maxR = Math.max(startRow, endRow);
  const minC = Math.min(startCol, endCol);
  const maxC = Math.max(startCol, endCol);
  if (minR === maxR && minC === maxC) {
    return formatCellAddress(minR, minC);
  }
  return `${formatCellAddress(minR, minC)}:${formatCellAddress(maxR, maxC)}`;
}
