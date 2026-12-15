import React, { useMemo, useState } from 'react';
import { ArrowDownAZ, ArrowUpZA, Check, FilterX, Search } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';
import { colIndexToLetter } from '../../utils/cellAddress';

interface FilterPopoverProps {
  sheetIndex: number;
  colIndex: number;
  anchorRect: { top: number; left: number };
  onClose: () => void;
}

export const FilterPopover: React.FC<FilterPopoverProps> = ({
  sheetIndex,
  colIndex,
  anchorRect,
  onClose,
}) => {
  const workbook = useSheetStore((s) => s.workbook);
  const sortState = useSheetStore((s) => s.sortState[sheetIndex] ?? null);
  const activeFilter = useSheetStore((s) => s.filters[sheetIndex]?.[colIndex]);
  const setSort = useSheetStore((s) => s.setSort);
  const setColumnFilter = useSheetStore((s) => s.setColumnFilter);

  const sheet = workbook?.sheets[sheetIndex];
  const [searchTerm, setSearchTerm] = useState('');

  const uniqueValues = useMemo(() => {
    if (!sheet) return [];
    const set = new Set<string>();
    const maxRowsToScan = Math.min(sheet.rowCount, 10000);
    for (let r = 1; r < maxRowsToScan; r++) {
      const val = sheet.rows[r]?.[colIndex]?.displayValue ?? '';
      set.add(val);
      if (set.size >= 500) break;
    }
    return Array.from(set).sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }),
    );
  }, [sheet, colIndex]);

  const [selected, setSelected] = useState<Set<string>>(() => {
    if (activeFilter) return new Set(activeFilter);
    return new Set(uniqueValues);
  });

  const filteredUnique = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    if (!q) return uniqueValues;
    return uniqueValues.filter((v) => v.toLowerCase().includes(q));
  }, [uniqueValues, searchTerm]);

  const toggleValue = (val: string) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next;
    });
  };

  const handleApply = () => {
    if (selected.size === uniqueValues.length) {
      setColumnFilter(sheetIndex, colIndex, null);
    } else {
      setColumnFilter(sheetIndex, colIndex, Array.from(selected));
    }
    onClose();
  };

  const handleClear = () => {
    setColumnFilter(sheetIndex, colIndex, null);
    onClose();
  };

  const headerLabel = sheet?.rows[0]?.[colIndex]?.displayValue || `Column ${colIndexToLetter(colIndex)}`;

  // Keep popover inside viewport
  const left = Math.min(anchorRect.left, window.innerWidth - 260);
  const top = Math.min(anchorRect.top, window.innerHeight - 360);

  return (
    <>
      <div className="fixed inset-0 z-40" onClick={onClose} />
      <div
        style={{ top, left }}
        className="fixed z-50 w-60 rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] p-2.5 shadow-xl"
      >
        <div className="mb-2 flex items-center justify-between border-b border-[var(--sv-border-subtle)] pb-1.5">
          <span className="truncate text-xs font-semibold text-[var(--sv-text)]">
            {headerLabel}
          </span>
          <span className="text-[10px] text-[var(--sv-text-muted)]">Row 1 = Header</span>
        </div>

        {/* Sort controls */}
        <div className="mb-2 flex flex-col gap-1 border-b border-[var(--sv-border-subtle)] pb-2">
          <button
            type="button"
            onClick={() => {
              setSort(
                sheetIndex,
                sortState?.col === colIndex && sortState.direction === 'asc'
                  ? null
                  : { col: colIndex, direction: 'asc' },
              );
              onClose();
            }}
            className={`flex items-center gap-2 rounded px-2 py-1 text-left text-xs transition-colors ${
              sortState?.col === colIndex && sortState.direction === 'asc'
                ? 'bg-emerald-500/15 font-medium text-emerald-600 dark:text-emerald-400'
                : 'text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]'
            }`}
          >
            <ArrowDownAZ className="h-3.5 w-3.5" />
            Sort A → Z (Ascending)
          </button>

          <button
            type="button"
            onClick={() => {
              setSort(
                sheetIndex,
                sortState?.col === colIndex && sortState.direction === 'desc'
                  ? null
                  : { col: colIndex, direction: 'desc' },
              );
              onClose();
            }}
            className={`flex items-center gap-2 rounded px-2 py-1 text-left text-xs transition-colors ${
              sortState?.col === colIndex && sortState.direction === 'desc'
                ? 'bg-emerald-500/15 font-medium text-emerald-600 dark:text-emerald-400'
                : 'text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]'
            }`}
          >
            <ArrowUpZA className="h-3.5 w-3.5" />
            Sort Z → A (Descending)
          </button>
        </div>

        {/* Filter search */}
        <div className="relative mb-2">
          <Search className="pointer-events-none absolute top-1/2 left-2 h-3 w-3 -translate-y-1/2 text-[var(--sv-text-muted)]" />
          <input
            type="text"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            placeholder="Filter values..."
            className="w-full rounded border border-[var(--sv-border)] bg-[var(--sv-bg)] py-1 pr-2 pl-6 text-xs text-[var(--sv-text)] outline-none focus:border-emerald-500"
          />
        </div>

        {/* Select All / None */}
        <div className="mb-1 flex items-center justify-between px-1 text-[11px]">
          <button
            type="button"
            onClick={() => setSelected(new Set(uniqueValues))}
            className="text-emerald-600 hover:underline dark:text-emerald-400"
          >
            Select All
          </button>
          <button
            type="button"
            onClick={() => setSelected(new Set())}
            className="text-[var(--sv-text-muted)] hover:underline"
          >
            Clear
          </button>
        </div>

        {/* Values list */}
        <div className="max-h-40 overflow-y-auto rounded border border-[var(--sv-border-subtle)] bg-[var(--sv-bg)] p-1">
          {filteredUnique.length === 0 ? (
            <div className="py-3 text-center text-[11px] text-[var(--sv-text-muted)]">
              No matching values
            </div>
          ) : (
            filteredUnique.map((val) => {
              const checked = selected.has(val);
              return (
                <button
                  key={val || '__blank__'}
                  type="button"
                  onClick={() => toggleValue(val)}
                  className="flex w-full items-center gap-2 rounded px-1.5 py-1 text-left text-xs text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
                >
                  <span
                    className={`flex h-3.5 w-3.5 shrink-0 items-center justify-center rounded border ${
                      checked
                        ? 'border-emerald-600 bg-emerald-600 text-white'
                        : 'border-[var(--sv-border)]'
                    }`}
                  >
                    {checked && <Check className="h-2.5 w-2.5" />}
                  </span>
                  <span className="truncate">
                    {val === '' ? <em className="text-[var(--sv-text-muted)]">(Blanks)</em> : val}
                  </span>
                </button>
              );
            })
          )}
        </div>

        {/* Actions */}
        <div className="mt-2.5 flex items-center justify-between gap-2">
          <button
            type="button"
            onClick={handleClear}
            className="inline-flex items-center gap-1 rounded px-2 py-1 text-[11px] text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          >
            <FilterX className="h-3 w-3" />
            Reset
          </button>
          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={onClose}
              className="rounded px-2 py-1 text-xs text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)]"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={handleApply}
              className="rounded bg-emerald-600 px-2.5 py-1 text-xs font-medium text-white hover:bg-emerald-700"
            >
              Apply
            </button>
          </div>
        </div>
      </div>
    </>
  );
};
