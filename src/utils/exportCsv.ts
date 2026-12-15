import type { ParsedWorksheet } from '../engine/workbookTypes';

function escapeCsvField(value: string): string {
  if (value.includes('"') || value.includes(',') || value.includes('\n') || value.includes('\r')) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

export function exportWorksheetToCsv(
  sheet: ParsedWorksheet,
  visibleRowIndices: number[],
  fileNameBase: string,
): void {
  const lines: string[] = [];

  for (const r of visibleRowIndices) {
    const rowMap = sheet.rows[r];
    const fields: string[] = [];
    for (let c = 0; c < sheet.colCount; c++) {
      const cell = rowMap?.[c];
      fields.push(escapeCsvField(cell?.displayValue ?? ''));
    }
    lines.push(fields.join(','));
  }

  const csvContent = '\uFEFF' + lines.join('\r\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const safeSheet = sheet.name.replace(/[\\/:*?"<>|]/g, '_');
  link.href = url;
  link.download = `${fileNameBase}-${safeSheet}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
