import { useEffect } from 'react';
import {
  computeVisibleRowIndices,
  getGridColCount,
  useSheetStore,
} from '../store/useSheetStore';
import { copySelectionToClipboard } from '../utils/clipboard';

export function useKeyboardNavigation(gridRef: React.RefObject<HTMLDivElement | null>) {
  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const editingCell = useSheetStore((s) => s.editingCell);
  const sortState = useSheetStore((s) => s.sortState);
  const filters = useSheetStore((s) => s.filters);
  const gridDimensionsOverride = useSheetStore(
    (s) => s.gridDimensionsOverride[activeSheetIndex],
  );

  const setSelection = useSheetStore((s) => s.setSelection);
  const setEditingCell = useSheetStore((s) => s.setEditingCell);
  const expandGrid = useSheetStore((s) => s.expandGrid);
  const clearSelectionCells = useSheetStore((s) => s.clearSelectionCells);
  const pasteCells = useSheetStore((s) => s.pasteCells);
  const setSearchOpen = useSheetStore((s) => s.setSearchOpen);
  const showToast = useSheetStore((s) => s.showToast);

  useEffect(() => {
    const handleKeyDown = async (e: KeyboardEvent) => {
      // Ignore if editing a cell or typing inside an input/textarea/select
      const target = e.target as HTMLElement | null;
      if (
        editingCell ||
        (target &&
          (target.tagName === 'INPUT' ||
            target.tagName === 'TEXTAREA' ||
            target.tagName === 'SELECT' ||
            target.isContentEditable))
      ) {
        if (e.key === 'Escape' && target) {
          target.blur();
        }
        return;
      }

      const isMod = e.ctrlKey || e.metaKey;

      // Ctrl/Cmd + F -> Search
      if (isMod && e.key.toLowerCase() === 'f') {
        if (workbook) {
          e.preventDefault();
          setSearchOpen(true);
        }
        return;
      }

      if (!workbook) return;
      const sheet = workbook.sheets[activeSheetIndex];
      if (!sheet) return;

      const visibleRows = computeVisibleRowIndices(
        sheet,
        sortState[activeSheetIndex],
        filters[activeSheetIndex],
        gridDimensionsOverride?.rows,
      );
      const maxRow = Math.max(0, visibleRows.length - 1);
      const maxCol = getGridColCount(sheet, gridDimensionsOverride?.cols) - 1;

      // Ctrl/Cmd + C -> Copy selection
      if (isMod && e.key.toLowerCase() === 'c') {
        e.preventDefault();
        try {
          const count = await copySelectionToClipboard(sheet, selection, visibleRows);
          showToast(`Copied ${count} ${count === 1 ? 'cell' : 'cells'} to clipboard`);
        } catch {
          showToast('Unable to access clipboard');
        }
        return;
      }

      // Ctrl/Cmd + V -> Paste
      if (isMod && e.key.toLowerCase() === 'v') {
        e.preventDefault();
        try {
          const text = await navigator.clipboard.readText();
          if (text) {
            pasteCells(activeSheetIndex, activeCell.row, activeCell.col, text);
            showToast('Pasted from clipboard');
          }
        } catch {
          showToast('Unable to read clipboard');
        }
        return;
      }

      // Ctrl/Cmd + A -> Select all
      if (isMod && e.key.toLowerCase() === 'a') {
        e.preventDefault();
        setSelection({ row: 0, col: 0 }, { startRow: 0, startCol: 0, endRow: maxRow, endCol: maxCol });
        return;
      }

      // F2 -> Edit active cell
      if (e.key === 'F2') {
        e.preventDefault();
        setEditingCell({ row: activeCell.row, col: activeCell.col });
        return;
      }

      // Delete / Backspace -> Clear selected cells
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        clearSelectionCells(activeSheetIndex);
        return;
      }

      // Printable character -> start typing directly into active cell
      if (!isMod && !e.altKey && e.key.length === 1) {
        e.preventDefault();
        setEditingCell({ row: activeCell.row, col: activeCell.col, initialValue: e.key });
        return;
      }

      let nextRow = e.shiftKey ? selection.endRow : activeCell.row;
      let nextCol = e.shiftKey ? selection.endCol : activeCell.col;
      let handled = true;

      switch (e.key) {
        case 'ArrowUp':
          nextRow = Math.max(0, nextRow - 1);
          break;
        case 'ArrowDown':
          nextRow = Math.min(maxRow, nextRow + 1);
          break;
        case 'ArrowLeft':
          nextCol = Math.max(0, nextCol - 1);
          break;
        case 'ArrowRight':
          nextCol = Math.min(maxCol, nextCol + 1);
          break;
        case 'Tab':
          nextCol = e.shiftKey ? Math.max(0, nextCol - 1) : Math.min(maxCol, nextCol + 1);
          break;
        case 'Enter':
          nextRow = e.shiftKey ? Math.max(0, nextRow - 1) : Math.min(maxRow, nextRow + 1);
          break;
        case 'Home':
          if (isMod) {
            nextRow = 0;
            nextCol = 0;
          } else {
            nextCol = 0;
          }
          break;
        case 'End':
          if (isMod) {
            nextRow = maxRow;
            nextCol = maxCol;
          } else {
            nextCol = maxCol;
          }
          break;
        case 'PageUp':
          nextRow = Math.max(0, nextRow - 20);
          break;
        case 'PageDown':
          nextRow = Math.min(maxRow, nextRow + 20);
          break;
        default:
          handled = false;
      }

      if (handled) {
        e.preventDefault();
        const rowCursor = e.shiftKey ? selection.endRow : activeCell.row;
        const colCursor = e.shiftKey ? selection.endCol : activeCell.col;
        const expandRows =
          (e.key === 'ArrowDown' || (e.key === 'Enter' && !e.shiftKey)) &&
          rowCursor >= maxRow;
        const expandCols =
          (e.key === 'ArrowRight' || (e.key === 'Tab' && !e.shiftKey)) &&
          colCursor >= maxCol;

        if (expandRows) {
          expandGrid(activeSheetIndex, 'rows');
          nextRow = maxRow + 1;
        }
        if (expandCols) {
          expandGrid(activeSheetIndex, 'cols');
          nextCol = maxCol + 1;
        }

        if (e.shiftKey && e.key !== 'Tab' && e.key !== 'Enter') {
          setSelection(activeCell, {
            startRow: activeCell.row,
            startCol: activeCell.col,
            endRow: nextRow,
            endCol: nextCol,
          });
        } else {
          setSelection({ row: nextRow, col: nextCol });
        }
        gridRef.current?.focus({ preventScroll: true });
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [
    workbook,
    activeSheetIndex,
    activeCell,
    selection,
    editingCell,
    sortState,
    filters,
    gridDimensionsOverride,
    setSelection,
    setEditingCell,
    expandGrid,
    clearSelectionCells,
    pasteCells,
    setSearchOpen,
    showToast,
    gridRef,
  ]);
}
