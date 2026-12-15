import React from 'react';
import { FileSpreadsheet, X } from 'lucide-react';
import { useSheetStore } from '../../store/useSheetStore';
import { formatFileSize } from '../../utils/recentFiles';

export const WorkbookInfoDialog: React.FC = () => {
  const open = useSheetStore((s) => s.infoDialogOpen);
  const setOpen = useSheetStore((s) => s.setInfoDialogOpen);
  const workbook = useSheetStore((s) => s.workbook);

  if (!open || !workbook) return null;
  const { metadata, sheets } = workbook;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4 backdrop-blur-[1px]">
      <div className="w-full max-w-md rounded-xl border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] shadow-2xl">
        <div className="flex items-center justify-between border-b border-[var(--sv-border)] px-4 py-3">
          <div className="flex items-center gap-2">
            <FileSpreadsheet className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
            <h2 className="text-sm font-semibold text-[var(--sv-text)]">Workbook Metadata</h2>
          </div>
          <button
            type="button"
            onClick={() => setOpen(false)}
            className="rounded p-1 text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="space-y-3 p-4 text-xs">
          <dl className="grid grid-cols-2 gap-2.5 rounded-lg border border-[var(--sv-border-subtle)] bg-[var(--sv-surface)] p-3">
            <div>
              <dt className="text-[11px] text-[var(--sv-text-muted)]">Filename</dt>
              <dd className="truncate font-medium text-[var(--sv-text)]">{metadata.fileName}</dd>
            </div>
            <div>
              <dt className="text-[11px] text-[var(--sv-text-muted)]">File Size</dt>
              <dd className="font-medium text-[var(--sv-text)]">
                {formatFileSize(metadata.fileSize)}
              </dd>
            </div>
            <div>
              <dt className="text-[11px] text-[var(--sv-text-muted)]">Worksheets</dt>
              <dd className="font-medium text-[var(--sv-text)]">{metadata.sheetCount}</dd>
            </div>
            <div>
              <dt className="text-[11px] text-[var(--sv-text-muted)]">Max Dimensions</dt>
              <dd className="font-medium text-[var(--sv-text)]">
                {metadata.totalRows.toLocaleString()} × {metadata.totalCols.toLocaleString()}
              </dd>
            </div>
            <div>
              <dt className="text-[11px] text-[var(--sv-text-muted)]">Parse Time</dt>
              <dd className="font-medium text-[var(--sv-text)]">{metadata.parseTimeMs} ms</dd>
            </div>
            {metadata.creator && (
              <div>
                <dt className="text-[11px] text-[var(--sv-text-muted)]">Author</dt>
                <dd className="truncate font-medium text-[var(--sv-text)]">{metadata.creator}</dd>
              </div>
            )}
          </dl>

          <div>
            <h3 className="mb-1.5 text-[11px] font-semibold uppercase tracking-wider text-[var(--sv-text-muted)]">
              Worksheets ({sheets.length})
            </h3>
            <div className="max-h-44 overflow-y-auto rounded-lg border border-[var(--sv-border-subtle)]">
              <table className="w-full text-left text-xs">
                <thead className="bg-[var(--sv-surface)] text-[11px] text-[var(--sv-text-muted)]">
                  <tr>
                    <th className="px-2.5 py-1.5 font-medium">Name</th>
                    <th className="px-2.5 py-1.5 font-medium">Rows</th>
                    <th className="px-2.5 py-1.5 font-medium">Cols</th>
                    <th className="px-2.5 py-1.5 font-medium">State</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[var(--sv-border-subtle)]">
                  {sheets.map((s) => (
                    <tr key={s.id}>
                      <td className="px-2.5 py-1.5 font-medium text-[var(--sv-text)]">{s.name}</td>
                      <td className="px-2.5 py-1.5 text-[var(--sv-text-muted)]">
                        {s.rowCount.toLocaleString()}
                      </td>
                      <td className="px-2.5 py-1.5 text-[var(--sv-text-muted)]">
                        {s.colCount.toLocaleString()}
                      </td>
                      <td className="px-2.5 py-1.5 capitalize text-[var(--sv-text-muted)]">
                        {s.state}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
