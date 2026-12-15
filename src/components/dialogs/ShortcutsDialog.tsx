import React from 'react';
import { Keyboard, X } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';

const SHORTCUTS = [
  ['Arrow keys', 'Move active cell'],
  ['Shift + Arrows', 'Extend cell selection'],
  ['Tab / Shift + Tab', 'Move right / left'],
  ['Enter / Shift + Enter', 'Move down / up'],
  ['Ctrl / Cmd + Home', 'Jump to A1'],
  ['Ctrl / Cmd + End', 'Jump to last row & column'],
  ['F2 / Double-click', 'Edit active cell'],
  ['Delete / Backspace', 'Clear selected cells'],
  ['Ctrl / Cmd + C', 'Copy selected cells (TSV)'],
  ['Ctrl / Cmd + V', 'Paste from clipboard'],
  ['Ctrl / Cmd + A', 'Select entire worksheet'],
  ['Ctrl / Cmd + F', 'Open search bar'],
  ['Esc', 'Cancel edit / close search'],
];

export const ShortcutsDialog: React.FC = () => {
  const open = useSheetStore((s) => s.shortcutsOpen);
  const setOpen = useSheetStore((s) => s.setShortcutsOpen);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]">
      <div className="w-full max-w-sm rounded-xl border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[var(--sv-border)] px-4 py-3">
          <div className="flex items-center gap-2">
            <Keyboard className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
            <h2 className="text-sm font-semibold text-[var(--sv-text)]">Keyboard Shortcuts</h2>
          </div>
          <button
            type="button"
            onClick={() => setOpen(false)}
            className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="divide-y divide-[var(--sv-border-subtle)] p-4 text-xs">
          {SHORTCUTS.map(([keys, desc]) => (
            <div key={keys} className="flex items-center justify-between py-2">
              <span className="text-[var(--sv-text-muted)]">{desc}</span>
              <kbd className="rounded border border-[var(--sv-border)] bg-[var(--sv-surface)] px-1.5 py-0.5 font-mono text-[11px] text-[var(--sv-text)]">
                {keys}
              </kbd>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
