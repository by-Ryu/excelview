import React, { useState } from 'react';
import {
  Copy,
  Download,
  FileSpreadsheet,
  FunctionSquare,
  Grid3X3,
  Keyboard,
  Lock,
  Printer,
  Rows3,
  Search,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { computeVisibleRowIndices, useSheetStore } from '../../store/useSheetStore';
import { copySelectionToClipboard } from '../../utils/clipboard';
import { exportWorksheetToCsv } from '../../utils/exportCsv';
import { exportWorkbookToXlsx } from '../../utils/exportXlsx';
import { printWorksheet } from '../../utils/printWorkbook';

const ZOOM_PRESETS = [50, 75, 90, 100, 125, 150, 200];

export const Toolbar: React.FC = () => {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const sortState = useSheetStore((s) => s.sortState[activeSheetIndex] ?? null);
  const sheetFilters = useSheetStore((s) => s.filters[activeSheetIndex]);
  const frozenOverride = useSheetStore((s) => s.frozenPanesOverride[activeSheetIndex]);
  const colWidthsOverride = useSheetStore((s) => s.colWidthsOverride[activeSheetIndex]);
  const rowHeightsOverride = useSheetStore((s) => s.rowHeightsOverride[activeSheetIndex]);

  const zoom = useSheetStore((s) => s.zoom);
  const showGridLines = useSheetStore((s) => s.showGridLines);
  const showHeaders = useSheetStore((s) => s.showHeaders);
  const showFormulaIndicators = useSheetStore((s) => s.showFormulaIndicators);
  const searchOpen = useSheetStore((s) => s.searchOpen);

  const setZoom = useSheetStore((s) => s.setZoom);
  const setFrozenPanes = useSheetStore((s) => s.setFrozenPanes);
  const toggleGridLines = useSheetStore((s) => s.toggleGridLines);
  const toggleHeaders = useSheetStore((s) => s.toggleHeaders);
  const toggleFormulaIndicators = useSheetStore((s) => s.toggleFormulaIndicators);
  const setSearchOpen = useSheetStore((s) => s.setSearchOpen);
  const setShortcutsOpen = useSheetStore((s) => s.setShortcutsOpen);
  const showToast = useSheetStore((s) => s.showToast);
  const getXlsxBuffer = useSheetStore((s) => s.getXlsxBuffer);

  const [freezeMenuOpen, setFreezeMenuOpen] = useState(false);

  if (!workbook) return null;
  const sheet = workbook.sheets[activeSheetIndex];
  if (!sheet) return null;

  const frozenRows = frozenOverride ? frozenOverride.rows : sheet.frozenRows;
  const frozenCols = frozenOverride ? frozenOverride.cols : sheet.frozenCols;
  const hasFreeze = frozenRows > 0 || frozenCols > 0;

  const handleCopy = async () => {
    const visibleRows = computeVisibleRowIndices(sheet, sortState, sheetFilters);
    try {
      const count = await copySelectionToClipboard(sheet, selection, visibleRows);
      showToast(`Copied ${count} ${count === 1 ? 'cell' : 'cells'}`);
    } catch {
      showToast('Clipboard access denied');
    }
  };

  const handleExportCsv = () => {
    const visibleRows = computeVisibleRowIndices(sheet, sortState, sheetFilters);
    const baseName = workbook.metadata.fileName.replace(/\.[^.]+$/, '');
    exportWorksheetToCsv(sheet, visibleRows, baseName);
    showToast(`Exported "${sheet.name}" to CSV`);
  };

  const handleSaveXlsx = async () => {
    try {
      await exportWorkbookToXlsx(getXlsxBuffer, workbook.metadata.fileName);
      showToast('Saved workbook as .xlsx');
    } catch (err) {
      showToast(err instanceof Error ? `Failed to save .xlsx: ${err.message}` : 'Failed to save .xlsx');
    }
  };

  const handlePrint = () => {
    try {
      printWorksheet(
        {
          ...sheet,
          colWidths: { ...sheet.colWidths, ...colWidthsOverride },
          rowHeights: { ...sheet.rowHeights, ...rowHeightsOverride },
        },
        workbook.metadata.fileName,
      );
    } catch (err) {
      showToast(err instanceof Error ? err.message : 'Failed to open print view.');
    }
  };

  return (
    <div className="no-print flex h-9 shrink-0 items-center justify-between gap-2 overflow-x-auto border-b border-[var(--sv-border)] bg-[var(--sv-surface)] px-3 text-xs select-none">
      {/* Left group: Zoom, Freeze, Display */}
      <div className="flex items-center gap-1">
        {/* Zoom controls */}
        <div className="flex items-center rounded border border-[var(--sv-border)] bg-[var(--sv-bg)]">
          <button
            type="button"
            onClick={() => setZoom(zoom - 10)}
            disabled={zoom <= 50}
            title="Zoom out"
            className="p-1 text-[var(--sv-text-muted)] hover:text-[var(--sv-text)] disabled:opacity-40"
          >
            <ZoomOut className="h-3.5 w-3.5" />
          </button>
          <select
            value={zoom}
            onChange={(e) => setZoom(Number(e.target.value))}
            aria-label="Zoom level"
            className="bg-transparent px-1 py-0.5 text-[11px] font-medium text-[var(--sv-text)] outline-none"
          >
            {!ZOOM_PRESETS.includes(zoom) && <option value={zoom}>{zoom}%</option>}
            {ZOOM_PRESETS.map((z) => (
              <option key={z} value={z} className="bg-[var(--sv-surface)]">
                {z}%
              </option>
            ))}
          </select>
          <button
            type="button"
            onClick={() => setZoom(zoom + 10)}
            disabled={zoom >= 200}
            title="Zoom in"
            className="p-1 text-[var(--sv-text-muted)] hover:text-[var(--sv-text)] disabled:opacity-40"
          >
            <ZoomIn className="h-3.5 w-3.5" />
          </button>
        </div>

        <div className="mx-1 h-4 w-px bg-[var(--sv-border)]" />

        {/* Freeze panes dropdown */}
        <div className="relative">
          <button
            type="button"
            onClick={() => setFreezeMenuOpen((o) => !o)}
            className={`flex items-center gap-1.5 rounded px-2 py-1 text-xs transition-colors ${
              hasFreeze
                ? 'bg-emerald-500/15 font-medium text-emerald-600 dark:text-emerald-400'
                : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]'
            }`}
          >
            <Lock className="h-3.5 w-3.5" />
            <span>
              Freeze{hasFreeze ? ` (${frozenRows}R, ${frozenCols}C)` : ''}
            </span>
          </button>

          {freezeMenuOpen && (
            <>
              <div
                className="fixed inset-0 z-40"
                onClick={() => setFreezeMenuOpen(false)}
              />
              <div className="fixed z-50 mt-1 w-52 rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] p-1 shadow-xl">
                <button
                  type="button"
                  onClick={() => {
                    setFrozenPanes(activeSheetIndex, 1, 0);
                    setFreezeMenuOpen(false);
                  }}
                  className="flex w-full items-center justify-between rounded px-2.5 py-1.5 text-left text-xs text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
                >
                  <span>Freeze Top Row</span>
                  <span className="text-[10px] text-[var(--sv-text-muted)]">Row 1</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setFrozenPanes(activeSheetIndex, 0, 1);
                    setFreezeMenuOpen(false);
                  }}
                  className="flex w-full items-center justify-between rounded px-2.5 py-1.5 text-left text-xs text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
                >
                  <span>Freeze First Column</span>
                  <span className="text-[10px] text-[var(--sv-text-muted)]">Col A</span>
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setFrozenPanes(activeSheetIndex, activeCell.row, activeCell.col);
                    setFreezeMenuOpen(false);
                  }}
                  className="flex w-full items-center justify-between rounded px-2.5 py-1.5 text-left text-xs text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
                >
                  <span>Freeze to Active Cell</span>
                  <span className="text-[10px] text-[var(--sv-text-muted)]">
                    {activeCell.row}R, {activeCell.col}C
                  </span>
                </button>
                <div className="my-1 h-px bg-[var(--sv-border-subtle)]" />
                <button
                  type="button"
                  onClick={() => {
                    setFrozenPanes(activeSheetIndex, 0, 0);
                    setFreezeMenuOpen(false);
                  }}
                  className="flex w-full items-center rounded px-2.5 py-1.5 text-left text-xs text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
                >
                  Unfreeze All Panes
                </button>
              </div>
            </>
          )}
        </div>

        <div className="mx-1 h-4 w-px bg-[var(--sv-border)]" />

        {/* Grid display options */}
        <button
          type="button"
          onClick={toggleGridLines}
          title="Toggle gridlines"
          className={`flex items-center gap-1 rounded px-2 py-1 text-xs transition-colors ${
            showGridLines
              ? 'bg-[var(--sv-border-subtle)] font-medium text-[var(--sv-text)]'
              : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)]'
          }`}
        >
          <Grid3X3 className="h-3.5 w-3.5" />
          <span className="hidden md:inline">Gridlines</span>
        </button>

        <button
          type="button"
          onClick={toggleHeaders}
          title="Toggle row & column headers"
          className={`flex items-center gap-1 rounded px-2 py-1 text-xs transition-colors ${
            showHeaders
              ? 'bg-[var(--sv-border-subtle)] font-medium text-[var(--sv-text)]'
              : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)]'
          }`}
        >
          <Rows3 className="h-3.5 w-3.5" />
          <span className="hidden md:inline">Headers</span>
        </button>

        <button
          type="button"
          onClick={toggleFormulaIndicators}
          title="Toggle formula cell indicators"
          className={`flex items-center gap-1 rounded px-2 py-1 text-xs transition-colors ${
            showFormulaIndicators
              ? 'bg-[var(--sv-border-subtle)] font-medium text-[var(--sv-text)]'
              : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)]'
          }`}
        >
          <FunctionSquare className="h-3.5 w-3.5" />
          <span className="hidden lg:inline">Formulas</span>
        </button>
      </div>

      {/* Right group: Find, Copy, Export, Print */}
      <div className="flex items-center gap-1">
        <button
          type="button"
          onClick={() => setSearchOpen(!searchOpen)}
          title="Find in workbook (Ctrl+F)"
          className={`flex items-center gap-1 rounded px-2 py-1 text-xs transition-colors ${
            searchOpen
              ? 'bg-emerald-500/15 font-medium text-emerald-600 dark:text-emerald-400'
              : 'text-[var(--sv-text-muted)] hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]'
          }`}
        >
          <Search className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Find</span>
        </button>

        <button
          type="button"
          onClick={handleCopy}
          title="Copy selected cells (Ctrl+C)"
          className="flex items-center gap-1 rounded px-2 py-1 text-xs text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
        >
          <Copy className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Copy</span>
        </button>

        <button
          type="button"
          onClick={handleExportCsv}
          title="Export current worksheet to CSV"
          className="flex items-center gap-1 rounded px-2 py-1 text-xs text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
        >
          <Download className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">CSV</span>
        </button>

        <button
          type="button"
          onClick={handleSaveXlsx}
          title="Save workbook as .xlsx"
          className="flex items-center gap-1 rounded px-2 py-1 text-xs text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
        >
          <FileSpreadsheet className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Save XLSX</span>
        </button>

        <button
          type="button"
          onClick={handlePrint}
          title="Print or Save as PDF"
          className="flex items-center gap-1 rounded px-2 py-1 text-xs text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
        >
          <Printer className="h-3.5 w-3.5" />
          <span className="hidden sm:inline">Print / PDF</span>
        </button>

        <button
          type="button"
          onClick={() => setShortcutsOpen(true)}
          title="Keyboard shortcuts"
          className="flex items-center justify-center rounded p-1 text-[var(--sv-text-muted)] transition-colors hover:bg-[var(--sv-border-subtle)] hover:text-[var(--sv-text)]"
          aria-label="Keyboard shortcuts"
        >
          <Keyboard className="h-3.5 w-3.5" />
        </button>
      </div>
    </div>
  );
};
