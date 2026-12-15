import React from 'react';
import { EyeOff } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';

export const SheetTabs: React.FC = () => {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const showHiddenSheets = useSheetStore((s) => s.showHiddenSheets);
  const setActiveSheet = useSheetStore((s) => s.setActiveSheet);

  if (!workbook) return null;

  const visibleSheets = workbook.sheets
    .map((sheet, idx) => ({ sheet, idx }))
    .filter(({ sheet }) => showHiddenSheets || sheet.state === 'visible');

  return (
    <div className="no-print flex h-8 shrink-0 items-center border-t border-[var(--sv-border)] bg-[var(--sv-surface)] px-2 select-none">
      <div className="flex flex-1 items-center gap-1 overflow-x-auto py-0.5">
        {visibleSheets.map(({ sheet, idx }) => {
          const isActive = idx === activeSheetIndex;
          const isHidden = sheet.state !== 'visible';

          return (
            <button
              key={`${sheet.id}-${idx}`}
              type="button"
              onClick={() => setActiveSheet(idx)}
              title={
                isHidden
                  ? `${sheet.name} (${sheet.state === 'veryHidden' ? 'Very Hidden' : 'Hidden'} worksheet)`
                  : sheet.name
              }
              className={`flex shrink-0 items-center gap-1.5 rounded-t border-b-2 px-3 py-1 text-xs transition-colors ${
                isActive
                  ? 'border-emerald-500 bg-[var(--sv-bg)] font-semibold text-emerald-600 dark:text-emerald-400'
                  : 'border-transparent text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]'
              } ${isHidden ? 'italic opacity-75' : ''}`}
            >
              {isHidden && <EyeOff className="h-3 w-3 shrink-0" />}
              <span className="max-w-[160px] truncate">{sheet.name}</span>
            </button>
          );
        })}
      </div>

      <div className="ml-2 shrink-0 text-[11px] text-[var(--sv-text-muted)]">
        {workbook.sheets.length} {workbook.sheets.length === 1 ? 'sheet' : 'sheets'}
      </div>
    </div>
  );
};
