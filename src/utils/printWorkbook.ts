import type { ParsedCell, ParsedWorksheet } from '../engine/workbookTypes';

const PRINTABLE_WIDTH_PX = (420 - 16) * 96 / 25.4;

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function defaultAlignment(cell?: ParsedCell): 'left' | 'center' | 'right' {
  if (cell?.type === 'number' || cell?.type === 'date') return 'right';
  if (cell?.type === 'boolean') return 'center';
  if (cell?.type === 'formula') {
    if (typeof cell.formulaResult === 'number') return 'right';
    if (typeof cell.formulaResult === 'boolean') return 'center';
  }
  return 'left';
}

function borderStyle(style?: ParsedCell['style'] extends infer S
  ? S extends { borderTop?: infer B }
    ? B
    : never
  : never): string | undefined {
  if (!style || !('style' in style) || !style.style) return undefined;
  const width: Record<string, string> = {
    thin: '1px',
    medium: '2px',
    thick: '3px',
    dotted: '1px',
    dashed: '1px',
    double: '3px',
  };
  const line: Record<string, string> = {
    dotted: 'dotted',
    dashed: 'dashed',
    double: 'double',
  };
  return `${width[style.style] ?? '1px'} ${line[style.style] ?? 'solid'} ${style.color ?? '#ccc'}`;
}

function cellCss(cell: ParsedCell | undefined, fontScale: number): string {
  const style = cell?.style;
  const align = style?.horizontalAlign ?? defaultAlignment(cell);
  const fontFamily = style?.fontFamily
    ? `${JSON.stringify(style.fontFamily)}, Calibri, Aptos, Arial, sans-serif`
    : 'Calibri, Aptos, Arial, sans-serif';
  const declarations = [
    `font-family:${fontFamily}`,
    `font-size:${((style?.fontSize ?? 11) * fontScale).toFixed(2)}pt`,
    `font-weight:${style?.bold ? 700 : 400}`,
    `font-style:${style?.italic ? 'italic' : 'normal'}`,
    `text-decoration:${[
      style?.underline ? 'underline' : '',
      style?.strike ? 'line-through' : '',
    ].filter(Boolean).join(' ') || 'none'}`,
    `color:${cell?.type === 'error' ? '#dc2626' : style?.fontColor ?? '#000000'}`,
    `background-color:${style?.bgColor ?? '#ffffff'}`,
    `text-align:${align}`,
    `vertical-align:${style?.verticalAlign ?? 'bottom'}`,
    `white-space:${style?.wrapText ? 'pre-wrap' : 'nowrap'}`,
  ];

  const borders = [
    ['top', style?.borderTop],
    ['right', style?.borderRight],
    ['bottom', style?.borderBottom],
    ['left', style?.borderLeft],
  ] as const;
  for (const [side, border] of borders) {
    const value = borderStyle(border);
    if (value) declarations.push(`border-${side}:${value}`);
  }
  return declarations.join(';');
}

export function createPrintDocument(
  sheet: ParsedWorksheet,
  workbookFileName: string,
): string {
  const columns = Array.from({ length: sheet.colCount }, (_, col) => col)
    .filter((col) => !sheet.hiddenCols.includes(col));
  const rows = Array.from({ length: sheet.rowCount }, (_, row) => row)
    .filter((row) => !sheet.hiddenRows.includes(row));
  const widths = columns.map(
    (col) => sheet.colWidths[col] ?? sheet.defaultColWidth ?? 64,
  );
  const totalWidth = widths.reduce((total, width) => total + width, 0) || 1;
  const fontScale = Math.min(1, PRINTABLE_WIDTH_PX / totalWidth);
  const columnMarkup = columns
    .map((_, index) => `<col style="width:${(widths[index] / totalWidth) * 100}%">`)
    .join('');
  const [headerRow, ...bodyRows] = rows;

  const renderRow = (rowIndex: number, header: boolean): string => {
    const rowData = sheet.rows[rowIndex];
    const rowHeight =
      sheet.rowHeights[rowIndex] ?? sheet.defaultRowHeight ?? 20;
    const cells = columns
      .map((col) => {
        const merge = sheet.mergeMap[`${rowIndex}:${col}`];
        if (merge && (merge.startRow !== rowIndex || merge.startCol !== col)) return '';

        const cell = rowData?.[col];
        const tag = header ? 'th' : 'td';
        const attributes = [`style="${cellCss(cell, fontScale)}"`];
        if (merge) {
          const colSpan = columns.filter(
            (index) => index >= merge.startCol && index <= merge.endCol,
          ).length;
          const rowSpan = rows.filter(
            (index) => index >= merge.startRow && index <= merge.endRow,
          ).length;
          if (colSpan > 1) attributes.push(`colspan="${colSpan}"`);
          if (rowSpan > 1) attributes.push(`rowspan="${rowSpan}"`);
        }
        return `<${tag} ${attributes.join(' ')}>${escapeHtml(cell?.displayValue ?? '')}</${tag}>`;
      })
      .join('');
    return `<tr style="height:${(rowHeight * 0.75).toFixed(2)}pt">${cells}</tr>`;
  };

  const headerMarkup = headerRow === undefined ? '' : renderRow(headerRow, true);
  const bodyMarkup = bodyRows.map((row) => renderRow(row, false)).join('');
  const title = `${workbookFileName} — ${sheet.name}`;

  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>${escapeHtml(title)}</title>
<style>
@page { size: A3 landscape; margin: 8mm; }
* { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
html, body { margin: 0; padding: 0; color: #000; background: #fff; font-family: Calibri, Aptos, Arial, sans-serif; }
h1 { margin: 0 0 8px; font-size: 10pt; font-weight: 600; }
table { width: 100%; table-layout: fixed; border-collapse: collapse; }
th, td { box-sizing: border-box; border: 1px solid #ccc; padding: 2px 3px; word-break: break-word; }
thead { display: table-header-group; }
tr { break-inside: avoid; }
</style>
</head>
<body>
<h1>${escapeHtml(title)}</h1>
<table>
<colgroup>${columnMarkup}</colgroup>
${headerMarkup ? `<thead>${headerMarkup}</thead>` : ''}
<tbody>${bodyMarkup}</tbody>
</table>
</body>
</html>`;
}

export function printWorksheet(
  sheet: ParsedWorksheet,
  workbookFileName: string,
): void {
  const printWindow = window.open('', '_blank');
  if (!printWindow) throw new Error('The browser blocked the print window.');

  printWindow.onload = () => {
    printWindow.focus();
    printWindow.print();
  };
  printWindow.document.open();
  printWindow.document.write(createPrintDocument(sheet, workbookFileName));
  printWindow.document.close();
}
