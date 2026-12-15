import type { ParsedWorksheet, SelectionRange } from '../engine/workbookTypes';

/**
 * Copy the selected range as tab-separated values (TSV) so it pastes cleanly into Excel/Sheets/editors.
 */
export async function copySelectionToClipboard(
  sheet: ParsedWorksheet,
  selection: SelectionRange,
  visibleRowIndices: number[],
): Promise<number> {
  const minR = Math.min(selection.startRow, selection.endRow);
  const maxR = Math.max(selection.startRow, selection.endRow);
  const minC = Math.min(selection.startCol, selection.endCol);
  const maxC = Math.max(selection.startCol, selection.endCol);

  const lines: string[] = [];
  let cellCount = 0;

  for (let vr = minR; vr <= maxR; vr++) {
    const actualRow = visibleRowIndices[vr] ?? vr;
    const rowMap = sheet.rows[actualRow];
    const cols: string[] = [];
    for (let c = minC; c <= maxC; c++) {
      const cell = rowMap?.[c];
      cols.push(cell?.displayValue ?? '');
      cellCount++;
    }
    lines.push(cols.join('\t'));
  }

  const text = lines.join('\n');
  await navigator.clipboard.writeText(text);
  return cellCount;
}
