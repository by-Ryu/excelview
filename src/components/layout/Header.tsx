import React, { useRef } from 'react';
import {
  FileSpreadsheet,
  FolderOpen,
  Info,
  Moon,
  Search,
  Settings,
  Sun,
  X,
} from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';

export const Header: React.FC = () => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const workbook = useSheetStore((s) => s.workbook);
  const theme = useSheetStore((s) => s.theme);
  const searchOpen = useSheetStore((s) => s.searchOpen);
  const openFile = useSheetStore((s) => s.openFile);
  const closeWorkbook = useSheetStore((s) => s.closeWorkbook);
  const toggleTheme = useSheetStore((s) => s.toggleTheme);
  const setSearchOpen = useSheetStore((s) => s.setSearchOpen);
  const setSettingsOpen = useSheetStore((s) => s.setSettingsOpen);
  const setInfoDialogOpen = useSheetStore((s) => s.setInfoDialogOpen);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      openFile(file);
    }
    e.target.value = '';
  };

  return (
    <header className="no-print flex h-11 shrink-0 items-center justify-between border-b border-[var(--sv-border)] bg-[var(--sv-surface)] px-3 select-none">
      {/* Left: Brand & Filename */}
      <div className="flex min-w-0 items-center gap-3">
        <div className="flex items-center gap-2">
          <div className="flex h-7 w-7 items-center justify-center rounded-md bg-emerald-600 text-white shadow-xs">
            <FileSpreadsheet className="h-4 w-4" />
          </div>
          <span className="text-sm font-semibold tracking-tight text-[var(--sv-text)]">
            SheetView
          </span>
        </div>

        {workbook && (
          <>
            <div className="h-4 w-px bg-[var(--sv-border)]" />
            <button
              type="button"
              onClick={() => setInfoDialogOpen(true)}
              title="View workbook metadata"
              className="group flex min-w-0 items-center gap-1.5 rounded px-2 py-1 text-xs font-medium text-[var(--sv-text)] transition-colors hover:bg-[var(--sv-border-subtle)]"
            >
              <span className="truncate max-w-[260px] sm:max-w-[380px]">
                {workbook.metadata.fileName}
              </span>
              <span className="rounded bg-[var(--sv-border-subtle)] px-1.5 py-0.5 text-[10px] font-semibold uppercase text-[var(--sv-text-muted)]">
                {workbook.metadata.fileType}
              </span>
              <Info className="h-3.5 w-3.5 shrink-0 text-[var(--sv-text-muted)] opacity-0 transition-opacity group-hover:opacity-100" />
            </button>
          </>
        )}
      </div>

      {/* Right: Actions */}
      <div className="flex items-center gap-1.5">
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          onChange={handleFileChange}
          className="hidden"
          aria-label="Open spreadsheet file"
        />

        <button
          type="button"
          onClick={() => fileInputRef.current?.click()}
          className="flex items-center gap-1.5 rounded-md bg-emerald-600 px-2.5 py-1.5 text-xs font-medium text-white shadow-xs transition-colors hover:bg-emerald-700 active:bg-emerald-800"
        >
          <FolderOpen className="h-3.5 w-3.5" />
          <span>Open File</span>
        </button>

        {workbook && (
          <>
            <button
              type="button"
              onClick={() => setSearchOpen(!searchOpen)}
              title="Search (Ctrl+F)"
              className={`flex items-center gap-1.5 rounded-md px-2.5 py-1.5 text-xs font-medium transition-colors ${
                searchOpen
                  ? 'bg-emerald-500/15 text-emerald-600 dark:text-emerald-400'
                  : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]'
              }`}
            >
              <Search className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Search</span>
            </button>

            <button
              type="button"
              onClick={closeWorkbook}
              title="Close workbook"
              className="flex items-center justify-center rounded-md p-1.5 text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
              aria-label="Close workbook"
            >
              <X className="h-4 w-4" />
            </button>
          </>
        )}

        <div className="mx-0.5 h-4 w-px bg-[var(--sv-border)]" />

        <button
          type="button"
          onClick={toggleTheme}
          title={`Switch to ${theme === 'dark' ? 'light' : 'dark'} theme`}
          className="flex items-center justify-center rounded-md p-1.5 text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          aria-label="Toggle theme"
        >
          {theme === 'dark' ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />}
        </button>

        <button
          type="button"
          onClick={() => setSettingsOpen(true)}
          title="Settings"
          className="flex items-center justify-center rounded-md p-1.5 text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          aria-label="Settings"
        >
          <Settings className="h-4 w-4" />
        </button>
      </div>
    </header>
  );
};
