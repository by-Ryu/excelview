import React, { useMemo } from 'react';
import { FilterX, ShieldCheck } from 'lucide-react';
import {
  computeVisibleRowIndices,
  getGridColCount,
  getGridRowCount,
  useSheetStore,
} from '../../store/useSheetStore';

export const StatusBar: React.FC = () => {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const gridDimensionsOverride = useSheetStore(
    (s) => s.gridDimensionsOverride[activeSheetIndex],
  );
  const selection = useSheetStore((s) => s.selection);
  const sortState = useSheetStore((s) => s.sortState);
  const filters = useSheetStore((s) => s.filters);
  const clearAllFiltersAndSort = useSheetStore((s) => s.clearAllFiltersAndSort);

  const sheet = workbook?.sheets[activeSheetIndex];
  const gridRowCount = sheet ? getGridRowCount(sheet, gridDimensionsOverride?.rows) : 0;
  const gridColCount = sheet ? getGridColCount(sheet, gridDimensionsOverride?.cols) : 0;
  const activeSort = sortState[activeSheetIndex] ?? null;
  const activeFilters = filters[activeSheetIndex];
  const filterCount = activeFilters ? Object.keys(activeFilters).length : 0;

  const visibleRowIndices = useMemo(() => {
    if (!sheet) return [];
    return computeVisibleRowIndices(
      sheet,
      activeSort,
      activeFilters,
      gridDimensionsOverride?.rows,
    );
  }, [sheet, activeSort, activeFilters, gridDimensionsOverride?.rows]);

  const stats = useMemo(() => {
    if (!sheet) return null;
    const minR = Math.min(selection.startRow, selection.endRow);
    const maxR = Math.max(selection.startRow, selection.endRow);
    const minC = Math.min(selection.startCol, selection.endCol);
    const maxC = Math.max(selection.startCol, selection.endCol);

    const cellTotal = (maxR - minR + 1) * (maxC - minC + 1);
    if (cellTotal <= 1) return null;

    // Cap aggregation for huge selections to keep UI snappy
    let nonEmpty = 0;
    let numCount = 0;
    let sum = 0;
    const maxScan = 5000;
    let scanned = 0;

    for (let vr = minR; vr <= maxR && scanned < maxScan; vr++) {
      const actualRow = visibleRowIndices[vr] ?? vr;
      const rowMap = sheet.rows[actualRow];
      for (let c = minC; c <= maxC && scanned < maxScan; c++) {
        scanned++;
        const cell = rowMap?.[c];
        if (!cell || cell.type === 'empty') continue;
        nonEmpty++;
        if (typeof cell.rawValue === 'number' && cell.type !== 'date') {
          numCount++;
          sum += cell.rawValue;
        }
      }
    }

    return {
      nonEmpty,
      numCount,
      sum,
      avg: numCount > 0 ? sum / numCount : 0,
      truncated: cellTotal > maxScan,
    };
  }, [sheet, selection, visibleRowIndices]);

  if (!workbook || !sheet) return null;

  return (
    <footer className="no-print flex h-6 shrink-0 items-center justify-between border-t border-[var(--sv-border)] bg-[var(--sv-surface)] px-3 text-[11px] text-[var(--sv-text-muted)] select-none">
      <div className="flex items-center gap-3">
        <span>
          {visibleRowIndices.length.toLocaleString()}
          {visibleRowIndices.length !== gridRowCount && ` / ${gridRowCount.toLocaleString()}`} rows
          {' × '}
          {gridColCount.toLocaleString()} cols
        </span>

        {(activeSort || filterCount > 0) && (
          <button
            type="button"
            onClick={() => clearAllFiltersAndSort(activeSheetIndex)}
            className="inline-flex items-center gap-1 rounded bg-emerald-500/10 px-1.5 py-0.5 text-[10px] font-medium text-emerald-600 hover:bg-emerald-500/20 dark:text-emerald-400"
          >
            <FilterX className="h-3 w-3" />
            Clear {activeSort ? 'sort' : ''}
            {activeSort && filterCount > 0 ? ' & ' : ''}
            {filterCount > 0 ? `${filterCount} filter${filterCount > 1 ? 's' : ''}` : ''}
          </button>
        )}
      </div>

      <div className="flex items-center gap-4">
        {stats && stats.nonEmpty > 0 && (
          <div className="hidden items-center gap-3 sm:flex">
            <span>Count: <strong className="text-[var(--sv-text)]">{stats.nonEmpty}</strong></span>
            {stats.numCount > 0 && (
              <>
                <span>
                  Sum: <strong className="text-[var(--sv-text)]">{stats.sum.toLocaleString(undefined, { maximumFractionDigits: 4 })}</strong>
                </span>
                <span>
                  Avg: <strong className="text-[var(--sv-text)]">{stats.avg.toLocaleString(undefined, { maximumFractionDigits: 4 })}</strong>
                </span>
              </>
            )}
          </div>
        )}

        <span className="inline-flex items-center gap-1 text-emerald-600 dark:text-emerald-400">
          <ShieldCheck className="h-3 w-3" />
          Local
        </span>
      </div>
    </footer>
  );
};
