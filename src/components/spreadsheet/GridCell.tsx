import React, { useEffect, useRef, useState } from 'react';
import type { CellBorderSide, ParsedCell } from '../../engine/workbookTypes';

interface GridCellProps {
  cell: ParsedCell | undefined;
  width: number;
  height: number;
  top: number;
  left: number;
  zIndex: number;
  scale: number;
  isDark: boolean;
  isSelected: boolean;
  isActive: boolean;
  isEditing: boolean;
  initialEditValue?: string;
  isSearchMatch: boolean;
  isActiveSearchMatch: boolean;
  showGridLines: boolean;
  showFormulaIndicator: boolean;
  isFrozenRowEdge?: boolean;
  isFrozenColEdge?: boolean;
  onMouseDown: (e: React.MouseEvent) => void;
  onMouseEnter: () => void;
  onDoubleClick: () => void;
  onCommitEdit: (value: string, move?: 'down' | 'right' | 'none') => void;
  onCancelEdit: () => void;
}

function borderCss(side?: CellBorderSide): string | undefined {
  if (!side || !side.style) return undefined;
  const widthMap: Record<NonNullable<CellBorderSide['style']>, string> = {
    thin: '1px',
    medium: '2px',
    thick: '3px',
    dotted: '1px',
    dashed: '1px',
    double: '3px',
  };
  const styleMap: Record<NonNullable<CellBorderSide['style']>, string> = {
    thin: 'solid',
    medium: 'solid',
    thick: 'solid',
    dotted: 'dotted',
    dashed: 'dashed',
    double: 'double',
  };
  return `${widthMap[side.style]} ${styleMap[side.style]} ${side.color ?? '#9ca3af'}`;
}

function isLightHexColor(hex?: string): boolean {
  if (!hex) return false;
  const clean = hex.replace('#', '');
  if (clean.length !== 6 && clean.length !== 3) return false;
  const full =
    clean.length === 3
      ? clean[0] + clean[0] + clean[1] + clean[1] + clean[2] + clean[2]
      : clean;
  const r = parseInt(full.slice(0, 2), 16);
  const g = parseInt(full.slice(2, 4), 16);
  const b = parseInt(full.slice(4, 6), 16);
  const brightness = (r * 299 + g * 587 + b * 114) / 1000;
  return brightness > 200;
}

export const GridCell: React.FC<GridCellProps> = React.memo(
  ({
    cell,
    width,
    height,
    top,
    left,
    zIndex,
    scale,
    isDark,
    isSelected,
    isActive,
    isEditing,
    initialEditValue,
    isSearchMatch,
    isActiveSearchMatch,
    showGridLines,
    showFormulaIndicator,
    isFrozenRowEdge,
    isFrozenColEdge,
    onMouseDown,
    onMouseEnter,
    onDoubleClick,
    onCommitEdit,
    onCancelEdit,
  }) => {
    const inputRef = useRef<HTMLInputElement>(null);
    const defaultEditVal =
      initialEditValue !== undefined
        ? initialEditValue
        : cell?.type === 'formula' && cell.formula
          ? `=${cell.formula}`
          : cell?.rawValue !== null && cell?.rawValue !== undefined && cell.type !== 'date'
            ? String(cell.rawValue)
            : cell?.displayValue ?? '';

    const [draft, setDraft] = useState(defaultEditVal);

    useEffect(() => {
      if (isEditing) {
        setDraft(defaultEditVal);
        requestAnimationFrame(() => {
          inputRef.current?.focus();
          if (initialEditValue === undefined) {
            inputRef.current?.select();
          } else {
            const len = inputRef.current?.value.length ?? 0;
            inputRef.current?.setSelectionRange(len, len);
          }
        });
      }
    }, [isEditing, defaultEditVal, initialEditValue]);

    const style = cell?.style;
    const isNumeric = cell?.type === 'number';
    const isBoolean = cell?.type === 'boolean';
    const isError = cell?.type === 'error';
    const isFormula = cell?.type === 'formula';

    const horizontalAlign =
      style?.horizontalAlign ??
      (isNumeric ? 'right' : isBoolean || isError ? 'center' : 'left');

    const verticalAlign =
      style?.verticalAlign === 'top'
        ? 'flex-start'
        : style?.verticalAlign === 'bottom'
          ? 'flex-end'
          : 'center';

    const justifyContent =
      horizontalAlign === 'right'
        ? 'flex-end'
        : horizontalAlign === 'center'
          ? 'center'
          : 'flex-start';

    const baseFontSize = style?.fontSize ? style.fontSize : 11;
    const scaledFontSize = Math.max(7, baseFontSize * scale);
    const suppressLightBgInDark = isDark && isLightHexColor(style?.bgColor);
    const resolvedBg = suppressLightBgInDark
      ? 'var(--sv-bg)'
      : (style?.bgColor ?? 'var(--sv-bg)');

    const usingDefaultDarkBg = isDark && resolvedBg === 'var(--sv-bg)';
    const resolvedColor = isError
      ? '#dc2626'
      : usingDefaultDarkBg && style?.fontColor && !isLightHexColor(style.fontColor)
        ? 'var(--sv-text)'
        : style?.fontColor;

    const cellInlineStyle: React.CSSProperties = {
      position: 'absolute',
      top,
      left,
      width,
      minWidth: width,
      maxWidth: width,
      height,
      zIndex: isEditing ? zIndex + 20 : zIndex,
      fontFamily:
        style?.fontFamily ??
        "'Calibri', 'Aptos', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
      fontSize: `${scaledFontSize}px`,
      fontWeight: style?.bold ? 700 : 400,
      fontStyle: style?.italic ? 'italic' : undefined,
      textDecoration:
        [style?.underline ? 'underline' : '', style?.strike ? 'line-through' : '']
          .filter(Boolean)
          .join(' ') || undefined,
      color: resolvedColor,
      backgroundColor: resolvedBg,
      borderTop: borderCss(style?.borderTop),
      borderLeft: borderCss(style?.borderLeft),
      borderRight:
        borderCss(style?.borderRight) ??
        (isFrozenColEdge
          ? '2px solid var(--sv-accent)'
          : showGridLines
            ? '1px solid var(--sv-grid-line)'
            : undefined),
      borderBottom:
        borderCss(style?.borderBottom) ??
        (isFrozenRowEdge
          ? '2px solid var(--sv-accent)'
          : showGridLines
            ? '1px solid var(--sv-grid-line)'
            : undefined),
      display: 'flex',
      alignItems: verticalAlign,
      justifyContent,
      padding: `0px ${Math.max(2, Math.round(4 * scale))}px`,
      boxSizing: 'border-box',
      overflow: isEditing ? 'visible' : 'hidden',
      whiteSpace: style?.wrapText ? 'pre-wrap' : 'nowrap',
      wordBreak: style?.wrapText ? 'break-word' : undefined,
      lineHeight: 1.15,
      userSelect: isEditing ? 'text' : 'none',
    };

    return (
      <div
        style={cellInlineStyle}
        onMouseDown={onMouseDown}
        onMouseEnter={onMouseEnter}
        onDoubleClick={onDoubleClick}
        title={cell?.note ? `${cell.displayValue}\n\nNote: ${cell.note}` : cell?.displayValue}
        className="group"
      >
        {/* Selection tint overlay */}
        {isSelected && !isEditing && (
          <div
            className="pointer-events-none absolute inset-0"
            style={{ backgroundColor: 'var(--sv-selection-bg)' }}
          />
        )}

        {/* Active cell Excel green outline */}
        {isActive && !isEditing && (
          <>
            <div
              className="pointer-events-none absolute inset-0"
              style={{ boxShadow: 'inset 0 0 0 2px var(--sv-selection-border)' }}
            />
            <div
              className="pointer-events-none absolute right-[-2px] bottom-[-2px] h-[5px] w-[5px] border border-white"
              style={{ backgroundColor: 'var(--sv-selection-border)' }}
            />
          </>
        )}

        {/* Search match highlight */}
        {isSearchMatch && !isEditing && (
          <div
            className="pointer-events-none absolute inset-0"
            style={{
              backgroundColor: isActiveSearchMatch
                ? 'rgba(245, 158, 11, 0.35)'
                : 'rgba(250, 204, 21, 0.22)',
              boxShadow: isActiveSearchMatch ? 'inset 0 0 0 2px #d97706' : undefined,
            }}
          />
        )}

        {/* Formula corner indicator */}
        {showFormulaIndicator && isFormula && !isEditing && (
          <div
            className="pointer-events-none absolute top-0 left-0 h-0 w-0 border-t-[5px] border-r-[5px] border-t-emerald-600 border-r-transparent"
            title={`Formula: =${cell?.formula ?? ''}`}
          />
        )}

        {/* Comment/Note corner indicator */}
        {cell?.note && !isEditing && (
          <div className="pointer-events-none absolute top-0 right-0 h-0 w-0 border-t-[5px] border-l-[5px] border-t-red-500 border-l-transparent" />
        )}

        {isEditing ? (
          <input
            ref={inputRef}
            type="text"
            value={draft}
            onChange={(e) => setDraft(e.target.value)}
            onBlur={() => onCommitEdit(draft, 'none')}
            onKeyDown={(e) => {
              e.stopPropagation();
              if (e.key === 'Enter') {
                e.preventDefault();
                onCommitEdit(draft, 'down');
              } else if (e.key === 'Tab') {
                e.preventDefault();
                onCommitEdit(draft, 'right');
              } else if (e.key === 'Escape') {
                e.preventDefault();
                onCancelEdit();
              }
            }}
            style={{
              fontFamily: 'inherit',
              fontSize: 'inherit',
              textAlign: horizontalAlign === 'justify' ? 'left' : horizontalAlign,
            }}
            className="h-full w-full border-2 border-[#217346] bg-[var(--sv-bg)] px-1 text-[var(--sv-text)] outline-none"
          />
        ) : (
          <span
            style={{
              textAlign: horizontalAlign === 'justify' ? 'justify' : horizontalAlign,
              width: '100%',
            }}
            className={`relative ${
              style?.wrapText ? 'block whitespace-pre-wrap break-words' : 'truncate'
            } ${
              cell?.hyperlink ? 'text-blue-600 underline dark:text-blue-400' : ''
            }`}
          >
            {cell?.displayValue ?? ''}
          </span>
        )}
      </div>
    );
  },
);

GridCell.displayName = 'GridCell';
