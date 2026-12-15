import React, { useRef } from 'react';
import {
  FileSpreadsheet,
  FolderOpen,
  History,
  Lock,
  ShieldCheck,
  Trash2,
  Upload,
} from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';
import { formatFileSize } from '../../utils/recentFiles';

export const EmptyState: React.FC = () => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const openFile = useSheetStore((s) => s.openFile);
  const recentFiles = useSheetStore((s) => s.recentFiles);
  const clearRecent = useSheetStore((s) => s.clearRecent);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      openFile(file);
    }
    e.target.value = '';
  };

  return (
    <div className="flex flex-1 flex-col items-center justify-center bg-[var(--sv-bg)] p-6">
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleFileChange}
        className="hidden"
      />

      <div className="w-full max-w-lg rounded-xl border border-dashed border-[var(--sv-border)] bg-[var(--sv-surface)] p-8 text-center shadow-xs transition-colors hover:border-emerald-500/60">
        <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-emerald-500/10 text-emerald-600 dark:text-emerald-400">
          <FileSpreadsheet className="h-6 w-6" />
        </div>

        <h1 className="text-lg font-semibold text-[var(--sv-text)]">
          Open a Spreadsheet Locally
        </h1>
        <p className="mt-1.5 text-xs leading-relaxed text-[var(--sv-text-muted)]">
          Drag and drop an <code className="font-mono">.xlsx</code>,{' '}
          <code className="font-mono">.xls</code>, or <code className="font-mono">.csv</code>{' '}
          file anywhere on this window, or browse from your computer.
        </p>

        <div className="mt-6 flex items-center justify-center gap-3">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-2 text-xs font-medium text-white shadow-xs transition-colors hover:bg-emerald-700"
          >
            <FolderOpen className="h-4 w-4" />
            Choose File
          </button>
        </div>

        <div className="mt-6 flex flex-wrap items-center justify-center gap-4 border-t border-[var(--sv-border-subtle)] pt-4 text-[11px] text-[var(--sv-text-muted)]">
          <span className="inline-flex items-center gap-1">
            <ShieldCheck className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
            Zero server uploads
          </span>
          <span className="inline-flex items-center gap-1">
            <Lock className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
            Processed in browser memory
          </span>
          <span className="inline-flex items-center gap-1">
            <Upload className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
            Works offline
          </span>
        </div>
      </div>

      {recentFiles.length > 0 && (
        <div className="mt-6 w-full max-w-lg rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface)] p-4">
          <div className="mb-2.5 flex items-center justify-between">
            <div className="flex items-center gap-1.5 text-xs font-medium text-[var(--sv-text)]">
              <History className="h-3.5 w-3.5 text-[var(--sv-text-muted)]" />
              <span>Recently Opened Filenames</span>
            </div>
            <button
              type="button"
              onClick={clearRecent}
              className="inline-flex items-center gap-1 text-[11px] text-[var(--sv-text-muted)] hover:text-[var(--sv-text)]"
            >
              <Trash2 className="h-3 w-3" />
              Clear
            </button>
          </div>
          <p className="mb-2 text-[11px] text-[var(--sv-text-muted)]">
            Only filenames and sizes are listed; workbook contents are never stored.
          </p>
          <ul className="divide-y divide-[var(--sv-border-subtle)]">
            {recentFiles.map((entry) => (
              <li
                key={entry.fileName}
                className="flex items-center justify-between py-1.5 text-xs"
              >
                <span className="truncate font-medium text-[var(--sv-text)]">
                  {entry.fileName}
                </span>
                <span className="ml-3 shrink-0 text-[11px] text-[var(--sv-text-muted)]">
                  {formatFileSize(entry.fileSize)}
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
};
