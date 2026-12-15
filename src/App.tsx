import { useEffect } from 'react';
import { AlertCircle, Loader2, X } from 'lucide-react';
import { DropOverlay } from './components/layout/DropOverlay';
import { EmptyState } from './components/layout/EmptyState';
import { Header } from './components/layout/Header';
import { PrintView } from './components/layout/PrintView';
import { SheetTabs } from './components/layout/SheetTabs';
import { StatusBar } from './components/layout/StatusBar';
import { FormulaBar } from './components/spreadsheet/FormulaBar';
import { SpreadsheetGrid } from './components/spreadsheet/SpreadsheetGrid';
import { SearchBar } from './components/toolbar/SearchBar';
import { Toolbar } from './components/toolbar/Toolbar';
import { SettingsDialog } from './components/dialogs/SettingsDialog';
import { ShortcutsDialog } from './components/dialogs/ShortcutsDialog';
import { WorkbookInfoDialog } from './components/dialogs/WorkbookInfoDialog';
import { useFileDrop } from './hooks/useFileDrop';
import { useSheetStore } from './store/useSheetStore';

export function App() {
  const workbook = useSheetStore((s) => s.workbook);
  const theme = useSheetStore((s) => s.theme);
  const isLoading = useSheetStore((s) => s.isLoading);
  const loadingProgress = useSheetStore((s) => s.loadingProgress);
  const loadingMessage = useSheetStore((s) => s.loadingMessage);
  const error = useSheetStore((s) => s.error);
  const toastMessage = useSheetStore((s) => s.toastMessage);
  const clearError = useSheetStore((s) => s.clearError);

  const isDragging = useFileDrop();

  useEffect(() => {
    const root = document.documentElement;
    if (theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
  }, [theme]);

  return (
    <div className="flex h-screen w-screen flex-col overflow-hidden bg-[var(--sv-bg)] text-[var(--sv-text)]">
      <Header />

      {/* Error banner */}
      {error && (
        <div className="no-print flex items-center justify-between gap-3 border-b border-red-500/30 bg-red-500/10 px-4 py-2 text-xs text-red-700 dark:text-red-300">
          <div className="flex items-center gap-2">
            <AlertCircle className="h-4 w-4 shrink-0" />
            <span>{error}</span>
          </div>
          <button
            type="button"
            onClick={clearError}
            className="rounded p-0.5 hover:bg-red-500/20"
            aria-label="Dismiss error"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
      )}

      {workbook ? (
        <div className="no-print flex min-h-0 flex-1 flex-col">
          <Toolbar />
          <FormulaBar />
          <SpreadsheetGrid />
          <SheetTabs />
          <StatusBar />
          <SearchBar />
        </div>
      ) : (
        <div className="no-print flex min-h-0 flex-1 flex-col">
          <EmptyState />
        </div>
      )}

      {/* Print-only table for crisp PDF/Print output */}
      <PrintView />

      {/* Loading overlay */}
      {isLoading && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 backdrop-blur-[1px]">
          <div className="w-80 rounded-xl border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] p-5 shadow-2xl">
            <div className="flex items-center gap-3">
              <Loader2 className="h-5 w-5 animate-spin text-emerald-500" />
              <div className="min-w-0 flex-1">
                <p className="text-xs font-semibold text-[var(--sv-text)]">
                  Opening Workbook
                </p>
                <p className="truncate text-[11px] text-[var(--sv-text-muted)]">
                  {loadingMessage || 'Processing...'}
                </p>
              </div>
            </div>
            <div className="mt-3 h-1.5 w-full overflow-hidden rounded-full bg-[var(--sv-border-subtle)]">
              <div
                className="h-full bg-emerald-500 transition-all duration-200"
                style={{ width: `${loadingProgress}%` }}
              />
            </div>
          </div>
        </div>
      )}

      {/* Toast */}
      {toastMessage && (
        <div className="no-print fixed bottom-10 left-1/2 z-50 -translate-x-1/2 rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] px-3.5 py-2 text-xs font-medium text-[var(--sv-text)] shadow-lg">
          {toastMessage}
        </div>
      )}

      <DropOverlay visible={isDragging} />
      <SettingsDialog />
      <WorkbookInfoDialog />
      <ShortcutsDialog />
    </div>
  );
}

export default App;
