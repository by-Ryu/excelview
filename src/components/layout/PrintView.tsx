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

  const visibleRows = computeVisibleRowIndices(sheet, sortState, sheetFilters).slice(
    0,
    MAX_PRINT_ROWS,
  );
  const colLimit = Math.min(sheet.colCount, MAX_PRINT_COLS);

  return (
    <div className="print-only p-4 text-black">
      <div className="mb-2 flex items-baseline justify-between border-b border-gray-300 pb-1 text-xs">
        <strong>
          {workbook.metadata.fileName} — {sheet.name}
        </strong>
        <span>
          {visibleRows.length} rows × {colLimit} cols
        </span>
      </div>
      <table className="w-full border-collapse text-[10px]">
        <tbody>
          {visibleRows.map((actualRow) => {
            const rowMap = sheet.rows[actualRow];
            return (
              <tr key={actualRow}>
                {Array.from({ length: colLimit }, (_, c) => {
                  const cell = rowMap?.[c];
                  return (
                    <td
                      key={c}
                      style={{
                        fontWeight: cell?.style?.bold ? 700 : undefined,
                        fontStyle: cell?.style?.italic ? 'italic' : undefined,
                        textAlign:
                          cell?.style?.horizontalAlign ??
                          (cell?.type === 'number' ? 'right' : 'left'),
                      }}
                      className="border border-gray-300 px-1.5 py-0.5"
                    >
                      {cell?.displayValue ?? ''}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
};
