import React from 'react';
import { computeVisibleRowIndices, useSheetStore } from '../../store/useSheetStore';

const MAX_PRINT_ROWS = 2000;
const MAX_PRINT_COLS = 50;

export const PrintView: React.FC = () => {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const sortState = useSheetStore((s) => s.sortState[activeSheetIndex] ?? null);
  const sheetFilters = useSheetStore((s) => s.filters[activeSheetIndex]);

  if (!workbook) return null;
  const sheet = workbook.sheets[activeSheetIndex];
  if (!sheet) return null;

  const visibleRows = computeVisibleRowIndices(sheet, sortState, sheetFilters)
    .filter((row) => row < sheet.rowCount)
    .slice(0, MAX_PRINT_ROWS);
  const colLimit = Math.min(sheet.colCount, MAX_PRINT_COLS);
  const [headerRow, ...bodyRows] = visibleRows;

  return (
    <div id="print-root" className="print-only text-black">
      <div className="mb-2 flex items-baseline justify-between border-b border-gray-300 pb-1 text-xs">
        <strong>
          {workbook.metadata.fileName} — {sheet.name}
        </strong>
        <span>
          {visibleRows.length} rows × {colLimit} cols
        </span>
      </div>
      <table>
        {headerRow !== undefined && (
          <thead>
            <tr>{renderCells(headerRow, 'th')}</tr>
          </thead>
        )}
        <tbody>
          {bodyRows.map((actualRow) => (
            <tr key={actualRow}>{renderCells(actualRow, 'td')}</tr>
          ))}
        </tbody>
      </table>
    </div>
  );

  function renderCells(actualRow: number, tag: 'th' | 'td') {
    const rowMap = sheet.rows[actualRow];
    const Cell = tag;

    return Array.from({ length: colLimit }, (_, c) => {
      const cell = rowMap?.[c];
      return (
        <Cell
          key={c}
          style={{
            fontWeight: cell?.style?.bold ? 700 : 400,
            fontStyle: cell?.style?.italic ? 'italic' : undefined,
            textDecoration:
              [cell?.style?.underline ? 'underline' : '', cell?.style?.strike ? 'line-through' : '']
                .filter(Boolean)
                .join(' ') || undefined,
            color: cell?.style?.fontColor,
            backgroundColor: cell?.style?.bgColor,
            textAlign:
              cell?.style?.horizontalAlign ??
              (cell?.type === 'number'
                ? 'right'
                : cell?.type === 'boolean' || cell?.type === 'error'
                  ? 'center'
                  : 'left'),
            verticalAlign: cell?.style?.verticalAlign,
          }}
        >
          {cell?.displayValue ?? ''}
        </Cell>
      );
    });
  }
};
