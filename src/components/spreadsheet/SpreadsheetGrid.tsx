import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { useVirtualizer } from '@tanstack/react-virtual';
import { ArrowDown, ArrowUp, Eraser, Filter, Trash2 } from 'lucide-react';
import type { ParsedWorksheet } from '../../engine/workbookTypes';
import {
  computeVisibleRowIndices,
  getGridColCount,
  useSheetStore,
} from '../../store/useSheetStore';
import { colIndexToLetter } from '../../utils/cellAddress';
import { useKeyboardNavigation } from '../../hooks/useKeyboardNavigation';
import { FilterPopover } from '../toolbar/FilterPopover';
import { GridCell } from './GridCell';

const DEFAULT_COL_WIDTH = 144;
const DEFAULT_ROW_HEIGHT = 21;
const BASE_ROW_HEADER_WIDTH = 44;
const BASE_COL_HEADER_HEIGHT = 21;

function measureColumnWidth(
  sheet: ParsedWorksheet,
  colIdx: number,
  context: CanvasRenderingContext2D,
): number {
  context.font = "11px 'Calibri', 'Aptos', 'Segoe UI', sans-serif";
  let width = Math.max(44, context.measureText(colIndexToLetter(colIdx)).width + 42);

  for (const row of Object.values(sheet.rows)) {
    const cell = row[colIdx];
    if (!cell?.displayValue) continue;

    const style = cell.style;
    const fontFamily =
      style?.fontFamily ??
      "'Calibri', 'Aptos', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
    const fontStyle = style?.italic ? 'italic ' : '';
    const fontWeight = style?.bold ? '700' : '400';
    context.font = `${fontStyle}${fontWeight} ${style?.fontSize ?? 11}px ${fontFamily}`;
    width = Math.max(width, context.measureText(cell.displayValue).width + 16);
  }

  return Math.min(600, Math.round(width));
}

function measureAllColumnWidths(sheet: ParsedWorksheet): number[] {
  const context = document.createElement('canvas').getContext('2d');
  if (!context) return [];

  const widths = Array.from({ length: sheet.colCount }, (_, colIdx) => {
    context.font = "11px 'Calibri', 'Aptos', 'Segoe UI', sans-serif";
    return Math.max(44, context.measureText(colIndexToLetter(colIdx)).width + 42);
  });

  for (const row of Object.values(sheet.rows)) {
    for (const [colKey, cell] of Object.entries(row)) {
      if (!cell.displayValue) continue;
      const colIdx = Number(colKey);
      if (colIdx >= widths.length) continue;

      const style = cell.style;
      const fontFamily =
        style?.fontFamily ??
        "'Calibri', 'Aptos', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
      const fontStyle = style?.italic ? 'italic ' : '';
      const fontWeight = style?.bold ? '700' : '400';
      context.font = `${fontStyle}${fontWeight} ${style?.fontSize ?? 11}px ${fontFamily}`;
      widths[colIdx] = Math.max(widths[colIdx], context.measureText(cell.displayValue).width + 16);
    }
  }

  return widths.map((width) => Math.min(600, Math.round(width)));
}

export const SpreadsheetGrid: React.FC = () => {
  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const isDraggingSelection = useRef(false);

  const workbook = useSheetStore((s) => s.workbook);
  const activeSheetIndex = useSheetStore((s) => s.activeSheetIndex);
  const colWidthsOverride = useSheetStore((s) => s.colWidthsOverride[activeSheetIndex]);
  const rowHeightsOverride = useSheetStore((s) => s.rowHeightsOverride[activeSheetIndex]);
  const gridDimensionsOverride = useSheetStore(
    (s) => s.gridDimensionsOverride[activeSheetIndex],
  );
  const frozenOverride = useSheetStore((s) => s.frozenPanesOverride[activeSheetIndex]);
  const sortState = useSheetStore((s) => s.sortState[activeSheetIndex] ?? null);
  const sheetFilters = useSheetStore((s) => s.filters[activeSheetIndex]);
  const scrollPos = useSheetStore((s) => s.scrollPositions[activeSheetIndex]);

  const activeCell = useSheetStore((s) => s.activeCell);
  const selection = useSheetStore((s) => s.selection);
  const editingCell = useSheetStore((s) => s.editingCell);
  const zoom = useSheetStore((s) => s.zoom);
  const theme = useSheetStore((s) => s.theme);
  const showGridLines = useSheetStore((s) => s.showGridLines);
  const showHeaders = useSheetStore((s) => s.showHeaders);
  const showFormulaIndicators = useSheetStore((s) => s.showFormulaIndicators);

  const searchResults = useSheetStore((s) => s.searchResults);
  const activeSearchIndex = useSheetStore((s) => s.activeSearchIndex);

  const setSelection = useSheetStore((s) => s.setSelection);
  const setEditingCell = useSheetStore((s) => s.setEditingCell);
  const setColumnWidth = useSheetStore((s) => s.setColumnWidth);
  const setRowHeight = useSheetStore((s) => s.setRowHeight);
  const updateCellValue = useSheetStore((s) => s.updateCellValue);
  const deleteColumn = useSheetStore((s) => s.deleteColumn);
  const clearColumn = useSheetStore((s) => s.clearColumn);
  const setScrollPosition = useSheetStore((s) => s.setScrollPosition);

  const [filterPopover, setFilterPopover] = useState<{
    colIndex: number;
    top: number;
    left: number;
  } | null>(null);

  const [colContextMenu, setColContextMenu] = useState<{
    colIndex: number;
    top: number;
    left: number;
  } | null>(null);

  useKeyboardNavigation(scrollContainerRef);

  const sheet = workbook?.sheets[activeSheetIndex];
  const hiddenColSet = useMemo(() => new Set(sheet?.hiddenCols ?? []), [sheet]);
  const gridColCount = sheet
    ? getGridColCount(sheet, gridDimensionsOverride?.cols)
    : 0;
  const autoFitColWidths = useMemo(
    () => (sheet ? measureAllColumnWidths(sheet) : []),
    [sheet],
  );
  const scale = zoom / 100;
  const rowHeaderWidth = showHeaders ? Math.round(BASE_ROW_HEADER_WIDTH * Math.max(0.8, scale)) : 0;
  const colHeaderHeight = showHeaders ? Math.round(BASE_COL_HEADER_HEIGHT * Math.max(0.8, scale)) : 0;

  const visibleRowIndices = useMemo(() => {
    if (!sheet) return [];
    return computeVisibleRowIndices(
      sheet,
      sortState,
      sheetFilters,
      gridDimensionsOverride?.rows,
    );
  }, [sheet, sortState, sheetFilters, gridDimensionsOverride?.rows]);

  const frozenRows = useMemo(() => {
    if (!sheet) return 0;
    const raw = frozenOverride ? frozenOverride.rows : sheet.frozenRows;
    return Math.min(raw, Math.max(0, visibleRowIndices.length - 1));
  }, [sheet, frozenOverride, visibleRowIndices.length]);

  const frozenCols = useMemo(() => {
    if (!sheet) return 0;
    const raw = frozenOverride ? frozenOverride.cols : sheet.frozenCols;
    return Math.min(raw, Math.max(0, gridColCount - 1));
  }, [sheet, frozenOverride, gridColCount]);

  const getColWidth = useCallback(
    (colIdx: number) => {
      if (hiddenColSet.has(colIdx)) return 0;
      const base =
        colWidthsOverride?.[colIdx] ??
        autoFitColWidths[colIdx] ??
        sheet?.defaultColWidth ??
        DEFAULT_COL_WIDTH;
      return Math.round(base * scale);
    },
    [colWidthsOverride, autoFitColWidths, hiddenColSet, sheet, scale],
  );

  const getRowHeight = useCallback(
    (visualRowIdx: number) => {
      const actualRow = visibleRowIndices[visualRowIdx] ?? visualRowIdx;
      const base =
        rowHeightsOverride?.[actualRow] ??
        sheet?.rowHeights[actualRow] ??
        sheet?.defaultRowHeight ??
        DEFAULT_ROW_HEIGHT;
      return Math.round(base * scale);
    },
    [visibleRowIndices, rowHeightsOverride, sheet, scale],
  );

  const rowVirtualizer = useVirtualizer({
    count: visibleRowIndices.length,
    getScrollElement: () => scrollContainerRef.current,
    estimateSize: getRowHeight,
    overscan: 8,
  });

  const colVirtualizer = useVirtualizer({
    horizontal: true,
    count: gridColCount,
    getScrollElement: () => scrollContainerRef.current,
    estimateSize: getColWidth,
    overscan: 5,
  });

  useEffect(() => {
    rowVirtualizer.measure();
    colVirtualizer.measure();
  }, [
    zoom,
    colWidthsOverride,
    rowHeightsOverride,
    activeSheetIndex,
    visibleRowIndices.length,
    gridColCount,
    getRowHeight,
    getColWidth,
    rowVirtualizer,
    colVirtualizer,
  ]);

  useEffect(() => {
    const el = scrollContainerRef.current;
    if (!el) return;
    if (scrollPos) {
      el.scrollTop = scrollPos.top;
      el.scrollLeft = scrollPos.left;
    } else {
      el.scrollTop = 0;
      el.scrollLeft = 0;
    }
  }, [activeSheetIndex]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (!sheet) return;
    rowVirtualizer.scrollToIndex(activeCell.row, { align: 'auto' });
    colVirtualizer.scrollToIndex(activeCell.col, { align: 'auto' });
  }, [activeCell.row, activeCell.col]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    const handleMouseUp = () => {
      isDraggingSelection.current = false;
    };
    window.addEventListener('mouseup', handleMouseUp);
    return () => window.removeEventListener('mouseup', handleMouseUp);
  }, []);

  const searchMatchSet = useMemo(() => {
    const set = new Set<string>();
    for (const m of searchResults) {
      if (m.sheetIndex === activeSheetIndex) {
        set.add(`${m.row}:${m.col}`);
      }
    }
    return set;
  }, [searchResults, activeSheetIndex]);

  const activeSearchKey = useMemo(() => {
    const m = searchResults[activeSearchIndex];
    if (m && m.sheetIndex === activeSheetIndex) {
      return `${m.row}:${m.col}`;
    }
    return null;
  }, [searchResults, activeSearchIndex, activeSheetIndex]);

  const handleColResizeStart = (e: React.MouseEvent, colIdx: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startX = e.clientX;
    const startBaseWidth =
      colWidthsOverride?.[colIdx] ?? autoFitColWidths[colIdx] ?? DEFAULT_COL_WIDTH;

    const onMouseMove = (moveEvent: MouseEvent) => {
      const delta = (moveEvent.clientX - startX) / scale;
      setColumnWidth(activeSheetIndex, colIdx, startBaseWidth + delta);
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };

    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const handleColAutoFit = (e: React.MouseEvent, colIdx: number) => {
    e.stopPropagation();
    e.preventDefault();

    const context = document.createElement('canvas').getContext('2d');
    if (!context || !sheet) return;
    setColumnWidth(activeSheetIndex, colIdx, measureColumnWidth(sheet, colIdx, context));
  };

  const handleRowResizeStart = (e: React.MouseEvent, actualRow: number) => {
    e.stopPropagation();
    e.preventDefault();
    const startY = e.clientY;
    const startBaseHeight = rowHeightsOverride?.[actualRow] ?? DEFAULT_ROW_HEIGHT;

    const onMouseMove = (moveEvent: MouseEvent) => {
      const delta = (moveEvent.clientY - startY) / scale;
      setRowHeight(activeSheetIndex, actualRow, startBaseHeight + delta);
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };

    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  if (!sheet) return null;

  const virtualRows = rowVirtualizer.getVirtualItems();
  const virtualCols = colVirtualizer.getVirtualItems();

  const totalWidth = colVirtualizer.getTotalSize() + rowHeaderWidth;
  const totalHeight = rowVirtualizer.getTotalSize() + colHeaderHeight;

  const minSelR = Math.min(selection.startRow, selection.endRow);
  const maxSelR = Math.max(selection.startRow, selection.endRow);
  const minSelC = Math.min(selection.startCol, selection.endCol);
  const maxSelC = Math.max(selection.startCol, selection.endCol);

  const frozenRowOffsets: number[] = [];
  let accTop = 0;
  for (let r = 0; r < frozenRows; r++) {
    frozenRowOffsets.push(accTop);
    accTop += getRowHeight(r);
  }

  const frozenColOffsets: number[] = [];
  let accLeft = 0;
  for (let c = 0; c < frozenCols; c++) {
    frozenColOffsets.push(accLeft);
    accLeft += getColWidth(c);
  }

  const isMergedActive = !sortState && (!sheetFilters || Object.keys(sheetFilters).length === 0);

  const handleCommitEdit = (
    rowIdx: number,
    colIdx: number,
    value: string,
    move: 'down' | 'right' | 'none' = 'none',
  ) => {
    updateCellValue(activeSheetIndex, rowIdx, colIdx, value);
    if (move === 'down') {
      const nextR = Math.min(visibleRowIndices.length - 1, rowIdx + 1);
      setSelection({ row: nextR, col: colIdx });
      scrollContainerRef.current?.focus({ preventScroll: true });
    } else if (move === 'right') {
      const nextC = Math.min(gridColCount - 1, colIdx + 1);
      setSelection({ row: rowIdx, col: nextC });
      scrollContainerRef.current?.focus({ preventScroll: true });
    }
  };

  const renderCell = (
    rowIdx: number,
    rowStart: number,
    rowSize: number,
    colIdx: number,
    colStart: number,
    colSize: number,
    zBase: number,
  ) => {
    if (hiddenColSet.has(colIdx)) return null;
    const actualRow = visibleRowIndices[rowIdx] ?? rowIdx;
    const rowMap = sheet.rows[actualRow];
    const merge = isMergedActive ? sheet.mergeMap[`${actualRow}:${colIdx}`] : undefined;
    if (merge && (merge.startRow !== actualRow || merge.startCol !== colIdx)) {
      return null;
    }

    let cellWidth = colSize;
    let cellHeight = rowSize;
    if (merge) {
      cellWidth = 0;
      for (let c = merge.startCol; c <= merge.endCol; c++) {
        cellWidth += getColWidth(c);
      }
      cellHeight = 0;
      for (let r = merge.startRow; r <= merge.endRow; r++) {
        cellHeight += getRowHeight(r);
      }
    }

    const isSelected =
      rowIdx >= minSelR && rowIdx <= maxSelR && colIdx >= minSelC && colIdx <= maxSelC;
    const isActive = activeCell.row === rowIdx && activeCell.col === colIdx;
    const isEditing = editingCell?.row === rowIdx && editingCell?.col === colIdx;
    const cellKey = `${actualRow}:${colIdx}`;
    const isSearchMatch = searchMatchSet.has(cellKey);
    const isActiveSearchMatch = activeSearchKey === cellKey;
    const isFrozenRowEdge = frozenRows > 0 && rowIdx === frozenRows - 1;
    const isFrozenColEdge = frozenCols > 0 && colIdx === frozenCols - 1;

    return (
      <GridCell
        key={`c-${rowIdx}-${colIdx}`}
        cell={rowMap?.[colIdx]}
        width={cellWidth}
        height={cellHeight}
        top={rowStart}
        left={colStart}
        zIndex={merge ? zBase + 3 : zBase}
        scale={scale}
        isDark={theme === 'dark'}
        isSelected={isSelected}
        isActive={isActive}
        isEditing={isEditing}
        initialEditValue={isEditing ? editingCell?.initialValue : undefined}
        isSearchMatch={isSearchMatch}
        isActiveSearchMatch={isActiveSearchMatch}
        showGridLines={showGridLines && sheet.showGridLines}
        showFormulaIndicator={showFormulaIndicators}
        isFrozenRowEdge={isFrozenRowEdge}
        isFrozenColEdge={isFrozenColEdge}
        onMouseDown={(e) => {
          if (e.button !== 0) return;
          if (editingCell && (editingCell.row !== rowIdx || editingCell.col !== colIdx)) {
            setEditingCell(null);
          }
          if (e.shiftKey) {
            setSelection(activeCell, {
              startRow: activeCell.row,
              startCol: activeCell.col,
              endRow: rowIdx,
              endCol: colIdx,
            });
          } else {
            isDraggingSelection.current = true;
            setSelection({ row: rowIdx, col: colIdx });
          }
        }}
        onMouseEnter={() => {
          if (isDraggingSelection.current) {
            setSelection(activeCell, {
              startRow: activeCell.row,
              startCol: activeCell.col,
              endRow: rowIdx,
              endCol: colIdx,
            });
          }
        }}
        onDoubleClick={() => {
          setEditingCell({ row: rowIdx, col: colIdx });
        }}
        onCommitEdit={(val, move) => handleCommitEdit(rowIdx, colIdx, val, move)}
        onCancelEdit={() => {
          setEditingCell(null);
          scrollContainerRef.current?.focus({ preventScroll: true });
        }}
      />
    );
  };

  const renderColHeader = (colIdx: number, leftPos: number, width: number) => {
    if (hiddenColSet.has(colIdx)) return null;
    const isColSelected = colIdx >= minSelC && colIdx <= maxSelC;
    const isSorted = sortState?.col === colIdx;
    const isFiltered = Boolean(sheetFilters?.[colIdx]);
    const isFrozenColEdge = frozenCols > 0 && colIdx === frozenCols - 1;

    return (
      <div
        key={`ch-${colIdx}`}
        onClick={() =>
          setSelection(
            { row: 0, col: colIdx },
            {
              startRow: 0,
              startCol: colIdx,
              endRow: Math.max(0, visibleRowIndices.length - 1),
              endCol: colIdx,
            },
          )
        }
        onContextMenu={(e) => {
          e.preventDefault();
          setColContextMenu({ colIndex: colIdx, top: e.clientY, left: e.clientX });
        }}
        style={{
          position: 'absolute',
          top: 0,
          left: leftPos,
          width,
          minWidth: width,
          maxWidth: width,
          height: colHeaderHeight,
          boxSizing: 'border-box',
          fontFamily: "'Calibri', 'Aptos', 'Segoe UI', sans-serif",
        }}
        className={`group flex items-center justify-between border-b border-r px-1 text-[11px] font-normal select-none ${
          isFrozenColEdge ? 'border-r-2 border-r-[#217346]' : 'border-[var(--sv-border)]'
        } ${
          isColSelected
            ? 'border-b-2 border-b-[#217346] bg-[var(--sv-header-active)] font-semibold text-[#217346] dark:text-emerald-300'
            : 'bg-[var(--sv-header-bg)] text-[var(--sv-text-muted)]'
        }`}
      >
        <span className="flex-1 truncate text-center">{colIndexToLetter(colIdx)}</span>

        <button
          type="button"
          onClick={(e) => {
            e.stopPropagation();
            const rect = e.currentTarget.getBoundingClientRect();
            setFilterPopover({
              colIndex: colIdx,
              top: rect.bottom + 4,
              left: rect.left,
            });
          }}
          title="Sort & Filter column"
          className={`rounded p-0.5 transition-opacity ${
            isSorted || isFiltered
              ? 'text-[#217346] opacity-100 dark:text-emerald-400'
              : 'opacity-0 group-hover:opacity-100 hover:bg-[var(--sv-border-subtle)]'
          }`}
        >
          {isSorted ? (
            sortState.direction === 'asc' ? (
              <ArrowDown className="h-3 w-3" />
            ) : (
              <ArrowUp className="h-3 w-3" />
            )
          ) : (
            <Filter className="h-2.5 w-2.5" />
          )}
        </button>

        {sheet.colCount > 1 && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              deleteColumn(activeSheetIndex, colIdx);
            }}
            title={`Delete column ${colIndexToLetter(colIdx)}`}
            className="rounded p-0.5 text-[var(--sv-text-muted)] opacity-0 transition-opacity group-hover:opacity-100 hover:bg-red-500/15 hover:text-red-600"
          >
            <Trash2 className="h-2.5 w-2.5" />
          </button>
        )}

        <div
          onMouseDown={(e) => handleColResizeStart(e, colIdx)}
          onDoubleClick={(e) => handleColAutoFit(e, colIdx)}
          title="Double-click to fit column contents"
          className="absolute top-0 right-0 h-full w-1.5 cursor-col-resize hover:bg-[#217346]/60"
        />
      </div>
    );
  };

  const renderRowHeader = (rowIdx: number, topPos: number, height: number) => {
    const actualRow = visibleRowIndices[rowIdx] ?? rowIdx;
    const isRowSelected = rowIdx >= minSelR && rowIdx <= maxSelR;
    const isFrozenRowEdge = frozenRows > 0 && rowIdx === frozenRows - 1;

    return (
      <div
        key={`rh-${rowIdx}`}
        onClick={() =>
          setSelection(
            { row: rowIdx, col: 0 },
            {
              startRow: rowIdx,
              startCol: 0,
              endRow: rowIdx,
              endCol: Math.max(0, gridColCount - 1),
            },
          )
        }
        style={{
          position: 'absolute',
          top: topPos,
          left: 0,
          width: rowHeaderWidth,
          height,
          fontFamily: "'Calibri', 'Aptos', 'Segoe UI', sans-serif",
        }}
        className={`relative flex items-center justify-center border-r border-b text-[11px] font-normal select-none ${
          isFrozenRowEdge ? 'border-b-2 border-b-[#217346]' : 'border-[var(--sv-border)]'
        } ${
          isRowSelected
            ? 'border-r-2 border-r-[#217346] bg-[var(--sv-header-active)] font-semibold text-[#217346] dark:text-emerald-300'
            : 'bg-[var(--sv-header-bg)] text-[var(--sv-text-muted)]'
        }`}
      >
        <span>{actualRow + 1}</span>
        <div
          onMouseDown={(e) => handleRowResizeStart(e, actualRow)}
          className="absolute bottom-0 left-0 h-1 w-full cursor-row-resize hover:bg-[#217346]/60"
        />
      </div>
    );
  };

  return (
    <div className="relative flex-1 overflow-hidden bg-[var(--sv-bg)]">
      <div
        ref={scrollContainerRef}
        tabIndex={0}
        onScroll={(e) => {
          const el = e.currentTarget;
          setScrollPosition(activeSheetIndex, el.scrollTop, el.scrollLeft);
        }}
        className="h-full w-full overflow-auto outline-none"
      >
        <div style={{ width: totalWidth, height: totalHeight, position: 'relative' }}>
          {/* 1. Normal scrolling cells (non-frozen) */}
          {virtualRows.map((vr) => {
            if (vr.index < frozenRows) return null;
            return virtualCols.map((vc) => {
              if (vc.index < frozenCols) return null;
              return renderCell(
                vr.index,
                colHeaderHeight + vr.start,
                vr.size,
                vc.index,
                rowHeaderWidth + vc.start,
                vc.size,
                1,
              );
            });
          })}

          {/* 2. Frozen columns (sticky left, scrolls vertically) */}
          {frozenCols > 0 && (
            <div className="sticky left-0 z-15 h-0 w-0 overflow-visible">
              {virtualRows.map((vr) => {
                if (vr.index < frozenRows) return null;
                return Array.from({ length: frozenCols }, (_, c) =>
                  renderCell(
                    vr.index,
                    colHeaderHeight + vr.start,
                    vr.size,
                    c,
                    rowHeaderWidth + frozenColOffsets[c],
                    getColWidth(c),
                    15,
                  ),
                );
              })}
            </div>
          )}

          {/* 3. Frozen rows (sticky top, scrolls horizontally) */}
          {frozenRows > 0 && (
            <div className="sticky top-0 z-20 h-0 w-0 overflow-visible">
              {Array.from({ length: frozenRows }, (_, r) =>
                virtualCols.map((vc) => {
                  if (vc.index < frozenCols) return null;
                  return renderCell(
                    r,
                    colHeaderHeight + frozenRowOffsets[r],
                    getRowHeight(r),
                    vc.index,
                    rowHeaderWidth + vc.start,
                    vc.size,
                    20,
                  );
                }),
              )}
            </div>
          )}

          {/* 4. Frozen top-left intersection (sticky top + left) */}
          {frozenRows > 0 && frozenCols > 0 && (
            <div className="sticky top-0 left-0 z-25 h-0 w-0 overflow-visible">
              {Array.from({ length: frozenRows }, (_, r) =>
                Array.from({ length: frozenCols }, (_, c) =>
                  renderCell(
                    r,
                    colHeaderHeight + frozenRowOffsets[r],
                    getRowHeight(r),
                    c,
                    rowHeaderWidth + frozenColOffsets[c],
                    getColWidth(c),
                    25,
                  ),
                ),
              )}
            </div>
          )}

          {/* 5. Row headers (sticky left) */}
          {showHeaders && (
            <div className="sticky left-0 z-30 h-0 w-0 overflow-visible">
              {virtualRows.map((vr) => {
                if (vr.index < frozenRows) return null;
                return renderRowHeader(vr.index, colHeaderHeight + vr.start, vr.size);
              })}
            </div>
          )}

          {/* 6. Column headers (sticky top) */}
          {showHeaders && (
            <div className="sticky top-0 z-30 h-0 w-0 overflow-visible">
              {virtualCols.map((vc) => {
                if (vc.index < frozenCols) return null;
                return renderColHeader(vc.index, rowHeaderWidth + vc.start, vc.size);
              })}
            </div>
          )}

          {/* 7. Sticky top-left corner + frozen row/col headers */}
          {showHeaders && (
            <div className="sticky top-0 left-0 z-40 h-0 w-0 overflow-visible">
              <button
                type="button"
                onClick={() =>
                  setSelection(
                    { row: 0, col: 0 },
                    {
                      startRow: 0,
                      startCol: 0,
                      endRow: Math.max(0, visibleRowIndices.length - 1),
                      endCol: Math.max(0, gridColCount - 1),
                    },
                  )
                }
                title="Select all cells"
                style={{
                  position: 'absolute',
                  top: 0,
                  left: 0,
                  width: rowHeaderWidth,
                  height: colHeaderHeight,
                }}
                className="border-r border-b border-[var(--sv-border)] bg-[var(--sv-header-bg)] hover:bg-[var(--sv-border-subtle)]"
              />
              {Array.from({ length: frozenCols }, (_, c) =>
                renderColHeader(c, rowHeaderWidth + frozenColOffsets[c], getColWidth(c)),
              )}
              {Array.from({ length: frozenRows }, (_, r) =>
                renderRowHeader(r, colHeaderHeight + frozenRowOffsets[r], getRowHeight(r)),
              )}
            </div>
          )}
        </div>
      </div>

      {filterPopover && (
        <FilterPopover
          sheetIndex={activeSheetIndex}
          colIndex={filterPopover.colIndex}
          anchorRect={{ top: filterPopover.top, left: filterPopover.left }}
          onClose={() => setFilterPopover(null)}
        />
      )}

      {colContextMenu && (
        <>
          <div className="fixed inset-0 z-40" onClick={() => setColContextMenu(null)} />
          <div
            style={{
              top: Math.min(colContextMenu.top, window.innerHeight - 130),
              left: Math.min(colContextMenu.left, window.innerWidth - 180),
            }}
            className="fixed z-50 w-44 rounded-lg border border-[var(--sv-border)] bg-[var(--sv-surface-elevated)] p-1 text-xs shadow-xl"
          >
            <button
              type="button"
              onClick={() => {
                clearColumn(activeSheetIndex, colContextMenu.colIndex);
                setColContextMenu(null);
              }}
              className="flex w-full items-center gap-2 rounded px-2.5 py-1.5 text-left text-[var(--sv-text)] hover:bg-[var(--sv-border-subtle)]"
            >
              <Eraser className="h-3.5 w-3.5 text-[var(--sv-text-muted)]" />
              Clear Column {colIndexToLetter(colContextMenu.colIndex)}
            </button>
            <button
              type="button"
              disabled={sheet.colCount <= 1}
              onClick={() => {
                deleteColumn(activeSheetIndex, colContextMenu.colIndex);
                setColContextMenu(null);
              }}
              className="flex w-full items-center gap-2 rounded px-2.5 py-1.5 text-left text-red-600 hover:bg-red-500/10 disabled:opacity-40"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Delete Column {colIndexToLetter(colContextMenu.colIndex)}
            </button>
          </div>
        </>
      )}
    </div>
  );
};
