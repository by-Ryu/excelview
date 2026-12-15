import React from 'react';
import { ShieldCheck, Trash2, X } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';

export const SettingsDialog: React.FC = () => {
  const open = useSheetStore((s) => s.settingsOpen);
  const setOpen = useSheetStore((s) => s.setSettingsOpen);
  const theme = useSheetStore((s) => s.theme);
  const setTheme = useSheetStore((s) => s.setTheme);
  const showGridLines = useSheetStore((s) => s.showGridLines);
  const toggleGridLines = useSheetStore((s) => s.toggleGridLines);
  const showHeaders = useSheetStore((s) => s.showHeaders);
  const toggleHeaders = useSheetStore((s) => s.toggleHeaders);
  const showFormulaIndicators = useSheetStore((s) => s.showFormulaIndicators);
  const toggleFormulaIndicators = useSheetStore((s) => s.toggleFormulaIndicators);
  const showHiddenSheets = useSheetStore((s) => s.showHiddenSheets);
  const toggleHiddenSheets = useSheetStore((s) => s.toggleHiddenSheets);
  const clearRecent = useSheetStore((s) => s.clearRecent);

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]">
      <div className="w-full max-w-md rounded-xl border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[var(--sv-border)] px-4 py-3">
          <h2 className="text-sm font-semibold text-[var(--sv-text)]">Settings</h2>
          <button
            type="button"
            onClick={() => setOpen(false)}
            className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-4 p-4 text-xs">
          {/* Theme */}
          <div className="flex items-center justify-between">
            <div>
              <p className="font-medium text-[var(--sv-text)]">Appearance</p>
              <p className="text-[11px] text-[var(--sv-text-muted)]">
                Choose light or dark interface theme
              </p>
            </div>
            <div className="flex rounded-md border border-[var(--sv-border)] bg-[var(--sv-bg)] p-0.5">
              <button
                type="button"
                onClick={() => setTheme('light')}
                className={`rounded px-2.5 py-1 text-xs font-medium ${
                  theme === 'light'
                    ? 'bg-emerald-600 text-white'
                    : 'text-[var(--sv-text-muted)]'
                }`}
              >
                Light
              </button>
              <button
                type="button"
                onClick={() => setTheme('dark')}
                className={`rounded px-2.5 py-1 text-xs font-medium ${
                  theme === 'dark'
                    ? 'bg-emerald-600 text-white'
                    : 'text-[var(--sv-text-muted)]'
                }`}
              >
                Dark
              </button>
            </div>
          </div>

          {/* Toggles */}
          <label className="flex cursor-pointer items-center justify-between">
            <span className="text-[var(--sv-text)]">Show gridlines</span>
            <input
              type="checkbox"
              checked={showGridLines}
              onChange={toggleGridLines}
              className="h-4 w-4 accent-emerald-600"
            />
          </label>

          <label className="flex cursor-pointer items-center justify-between">
            <span className="text-[var(--sv-text)]">Show row & column headers</span>
            <input
              type="checkbox"
              checked={showHeaders}
              onChange={toggleHeaders}
              className="h-4 w-4 accent-emerald-600"
            />
          </label>

          <label className="flex cursor-pointer items-center justify-between">
            <span className="text-[var(--sv-text)]">Show formula corner indicators</span>
            <input
              type="checkbox"
              checked={showFormulaIndicators}
              onChange={toggleFormulaIndicators}
              className="h-4 w-4 accent-emerald-600"
            />
          </label>

          <label className="flex cursor-pointer items-center justify-between">
            <span className="text-[var(--sv-text)]">Show hidden worksheets in tab bar</span>
            <input
              type="checkbox"
              checked={showHiddenSheets}
              onChange={toggleHiddenSheets}
              className="h-4 w-4 accent-emerald-600"
            />
          </label>

          {/* Privacy & Data */}
          <div className="rounded-lg border border-[var(--sv-border-subtle)] bg-[var(--sv-surface)] p-3">
            <div className="flex items-center gap-1.5 font-medium text-emerald-600 dark:text-emerald-400">
              <ShieldCheck className="h-4 w-4" />
              <span>Local-Only Privacy</span>
            </div>
            <p className="mt-1 text-[11px] leading-relaxed text-[var(--sv-text-muted)]">
              Workbooks are parsed in a local Web Worker inside your browser. No file data is ever
              uploaded or persisted.
            </p>
            <button
              type="button"
              onClick={clearRecent}
              className="mt-2.5 inline-flex items-center gap-1.5 rounded border border-[var(--sv-border)] px-2.5 py-1 text-[11px] text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
            >
              <Trash2 className="h-3 w-3" />
              Clear Recent Filenames List
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
