import ExcelJS from 'exceljs';
import type { CellBorderSide, ParsedWorkbook } from '../engine/workbookTypes';

function toArgb(hex?: string): string | undefined {
  if (!hex) return undefined;
  const clean = hex.replace('#', '').toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  if (clean.length === 8) return clean;
  return undefined;
}

function toExcelBorder(side?: CellBorderSide): Partial<ExcelJS.Border> | undefined {
  if (!side || !side.style) return undefined;
  return {
    style: side.style,
    color: side.color ? { argb: toArgb(side.color) } : undefined,
  };
}

export async function exportWorkbookToXlsx(workbook: ParsedWorkbook): Promise<void> {
  const out = new ExcelJS.Workbook();
  out.creator = workbook.metadata.creator ?? 'SheetView';

  for (const sheet of workbook.sheets) {
    const ws = out.addWorksheet(sheet.name, {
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

    // Column widths
    for (const [colStr, px] of Object.entries(sheet.colWidths)) {
      const colIdx = Number(colStr) + 1;
      ws.getColumn(colIdx).width = Math.max(4, Math.round((px - 10) / 7.5));
    }

    // Rows & cells
    for (const [rowStr, rowMap] of Object.entries(sheet.rows)) {
      const rIdx = Number(rowStr);
      const excelRow = ws.getRow(rIdx + 1);
      if (sheet.rowHeights[rIdx]) {
        excelRow.height = Math.round(sheet.rowHeights[rIdx] / 1.333);
      }

      for (const [colStr, cell] of Object.entries(rowMap)) {
        const cIdx = Number(colStr);
        const target = excelRow.getCell(cIdx + 1);

        if (cell.type === 'formula' && cell.formula) {
          target.value = {
            formula: cell.formula,
            result: cell.formulaResult ?? undefined,
          };
        } else if (cell.type === 'date' && typeof cell.rawValue === 'number') {
          target.value = new Date(cell.rawValue);
        } else if (cell.hyperlink) {
          target.value = { text: cell.displayValue, hyperlink: cell.hyperlink };
        } else {
          target.value = cell.rawValue ?? cell.displayValue;
        }

        if (cell.note) {
          target.note = cell.note;
        }

        if (cell.style) {
          const s = cell.style;
          if (
            s.fontFamily ||
            s.fontSize ||
            s.bold ||
            s.italic ||
            s.underline ||
            s.strike ||
            s.fontColor
          ) {
            target.font = {
              name: s.fontFamily ?? 'Aptos',
              size: s.fontSize,
              bold: s.bold,
              italic: s.italic,
              underline: s.underline,
              strike: s.strike,
              color: s.fontColor ? { argb: toArgb(s.fontColor) } : undefined,
            };
          }

          if (s.bgColor) {
            target.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: toArgb(s.bgColor) },
            };
          }

          if (s.horizontalAlign || s.verticalAlign || s.wrapText) {
            target.alignment = {
              horizontal: s.horizontalAlign,
              vertical: s.verticalAlign,
              wrapText: s.wrapText,
            };
          }

          if (s.numFmt) {
            target.numFmt = s.numFmt;
          }

          if (s.borderTop || s.borderRight || s.borderBottom || s.borderLeft) {
            target.border = {
              top: toExcelBorder(s.borderTop),
              right: toExcelBorder(s.borderRight),
              bottom: toExcelBorder(s.borderBottom),
              left: toExcelBorder(s.borderLeft),
            };
          }
        }
      }
    }

    // Merged cells
    for (const m of sheet.merges) {
      ws.mergeCells(m.startRow + 1, m.startCol + 1, m.endRow + 1, m.endCol + 1);
    }
  }

  const buffer = await out.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  const baseName = workbook.metadata.fileName.replace(/\.[^.]+$/, '') || 'workbook';
  link.href = url;
  link.download = `${baseName}.xlsx`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}
