import React from 'react';
import { UploadCloud } from 'lucide-react';

interface DropOverlayProps {
  visible: boolean;
}

export const DropOverlay: React.FC<DropOverlayProps> = ({ visible }) => {
  if (!visible) return null;

  return (
    <div className="pointer-events-none fixed inset-0 z-50 flex items-center justify-center bg-emerald-950/35 backdrop-blur-[2px]">
      <div className="flex flex-col items-center gap-2 rounded-2xl border-2 border-dashed border-emerald-400 bg-[var(--sv-surface-elevated)] px-10 py-8 shadow-xl">
        <UploadCloud className="h-10 w-10 text-emerald-500" />
        <p className="text-sm font-semibold text-[var(--sv-text)]">
          Drop spreadsheet to open locally
        </p>
        <p className="text-xs text-[var(--sv-text-muted)]">
          Supports .xlsx, .xls, and .csv
        </p>
      </div>
    </div>
  );
};
