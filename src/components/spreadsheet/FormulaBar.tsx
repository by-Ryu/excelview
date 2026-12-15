import React, { useEffect, useState } from 'react';
import { FunctionSquare, Link2, MessageSquareText } from 'lucide-react';
import { computeVisibleRowIndices, useSheetStore } from '../../store/useSheetStore';
import { formatSelectionAddress } from '../../utils/cellAddress';

export const FormulaBar: React.FC = () => {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const sortState = useSheetStore((s) => s.sortState);
  const filters = useSheetStore((s) => s.filters);
  const gridDimensionsOverride = useSheetStore(
    (s) => s.gridDimensionsOverride[activeSheetIndex],
  );
  const updateCellValue = useSheetStore((s) => s.updateCellValue);

  const sheet = workbook?.sheets[activeSheetIndex];

  const visibleRows = sheet
    ? computeVisibleRowIndices(
        sheet,
        sortState[activeSheetIndex],
        filters[activeSheetIndex],
        gridDimensionsOverride?.rows,
      )
    : [];
  const actualRow = visibleRows[activeCell.row] ?? activeCell.row;
  const cell = sheet?.rows[actualRow]?.[activeCell.col];

  const isFormula = cell?.type === 'formula' && Boolean(cell.formula);
  const cellEditText = isFormula
    ? `=${cell?.formula ?? ''}`
    : cell?.rawValue !== null && cell?.rawValue !== undefined && cell?.type !== 'date'
      ? String(cell.rawValue)
      : cell?.displayValue ?? '';

  const [draft, setDraft] = useState(cellEditText);

  useEffect(() => {
    setDraft(cellEditText);
  }, [cellEditText, activeSheetIndex, activeCell.row, activeCell.col]);

  if (!workbook || !sheet) return null;

  const addressLabel = formatSelectionAddress(
    actualRow,
    activeCell.col,
    visibleRows[selection.endRow] ?? selection.endRow,
    selection.endCol,
  );

  return (
    <div className="no-print flex h-7 shrink-0 items-center border-b border-[var(--sv-border)] bg-[var(--sv-bg)] text-xs select-none">
      {/* Name Box */}
      <div
        title="Selected cell or range address"
        className="flex h-full w-24 shrink-0 items-center justify-center border-r border-[var(--sv-border)] bg-[var(--sv-surface)] px-2 font-mono text-[11px] font-semibold text-[var(--sv-text)]"
      >
        {addressLabel}
      </div>

      {/* fx icon & type badge */}
      <div className="flex h-full shrink-0 items-center gap-1.5 border-r border-[var(--sv-border-subtle)] px-2.5 text-[var(--sv-text-muted)]">
        <FunctionSquare
          className={`h-3.5 w-3.5 ${
            isFormula ? 'text-[#217346] dark:text-emerald-400' : 'opacity-60'
          }`}
        />
        {isFormula && (
          <span className="rounded bg-emerald-500/10 px-1 py-0.5 text-[10px] font-semibold text-[#217346] dark:text-emerald-400">
            fx
          </span>
        )}
      </div>

      {/* Editable Formula / Value Input */}
      <div className="flex min-w-0 flex-1 items-center gap-2 overflow-hidden px-2">
        <input
          type="text"
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              updateCellValue(activeSheetIndex, activeCell.row, activeCell.col, draft);
              e.currentTarget.blur();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              setDraft(cellEditText);
              e.currentTarget.blur();
            }
          }}
          onBlur={() => {
            if (draft !== cellEditText) {
              updateCellValue(activeSheetIndex, activeCell.row, activeCell.col, draft);
            }
          }}
          aria-label="Formula bar"
          className="h-full min-w-0 flex-1 bg-transparent font-sans text-xs text-[var(--sv-text)] outline-none"
        />

        {isFormula && cell?.displayValue !== '' && (
          <span className="shrink-0 rounded border border-[var(--sv-border-subtle)] bg-[var(--sv-surface)] px-1.5 py-0.5 text-[10px] text-[var(--sv-text-muted)]">
            Cached: <strong className="text-[var(--sv-text)]">{cell?.displayValue}</strong>
          </span>
        )}

        <div className="flex shrink-0 items-center gap-2">
          {cell?.hyperlink && (
            <a
              href={cell.hyperlink}
              target="_blank"
              rel="noopener noreferrer"
              title={cell.hyperlink}
              className="inline-flex items-center gap-1 rounded bg-blue-500/10 px-1.5 py-0.5 text-[10px] font-medium text-blue-600 hover:underline dark:text-blue-400"
            >
              <Link2 className="h-3 w-3" />
              Link
            </a>
          )}
          {cell?.note && (
            <span
              title={cell.note}
              className="inline-flex items-center gap-1 rounded bg-amber-500/10 px-1.5 py-0.5 text-[10px] font-medium text-amber-600 dark:text-amber-400"
            >
              <MessageSquareText className="h-3 w-3" />
              Note
            </span>
          )}
        </div>
      </div>
    </div>
  );
};
