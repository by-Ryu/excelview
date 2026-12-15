import type ExcelJS from 'exceljs';
import type { CellBorderSide, CellStyle } from './workbookTypes';

// Standard Office theme palette (fallback when ExcelJS provides theme index without argb)
const OFFICE_THEME_COLORS = [
  '#FFFFFF', // 0: lt1
  '#000000', // 1: dk1
  '#E7E6E6', // 2: lt2
  '#44546A', // 3: dk2
  '#4472C4', // 4: accent1
  '#ED7D31', // 5: accent2
  '#A5A5A5', // 6: accent3
  '#FFC000', // 7: accent4
  '#5B9BD5', // 8: accent5
  '#70AD47', // 9: accent6
];

function applyTint(hex: string, tint?: number): string {
  if (tint === undefined || tint === 0) return hex;
  const clean = hex.replace('#', '');
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);

  const adjust = (c: number) => {
    if (tint > 0) {
      return Math.round(c + (255 - c) * tint);
    }
    return Math.round(c * (1 + tint));
  };

  const toHex = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0');
  return `#${toHex(adjust(r))}${toHex(adjust(g))}${toHex(adjust(b))}`;
}

export function resolveExcelColor(color?: Partial<ExcelJS.Color>): string | undefined {
  if (!color) return undefined;
  // Skip system auto/foreground/background indexed colors (64, 65)
  const indexed = (color as { indexed?: number }).indexed;
  if (indexed === 64 || indexed === 65) return undefined;

  if (color.argb) {
    const argb = color.argb.trim();
    if (argb.length === 8) {
      // Skip fully transparent
      if (argb.startsWith('00')) return undefined;
      return `#${argb.slice(2)}`;
    }
    if (argb.length === 6) {
      return `#${argb}`;
    }
  }
  if (typeof color.theme === 'number' && OFFICE_THEME_COLORS[color.theme]) {
    const base = OFFICE_THEME_COLORS[color.theme];
    return applyTint(base, (color as { tint?: number }).tint);
  }
  return undefined;
}

function parseBorderSide(border?: Partial<ExcelJS.Border>): CellBorderSide | undefined {
  if (!border || !border.style) return undefined;
  const styleMap: Record<string, CellBorderSide['style']> = {
    thin: 'thin',
    hair: 'thin',
    medium: 'medium',
    thick: 'thick',
    dotted: 'dotted',
    dashed: 'dashed',
    dashDot: 'dashed',
    dashDotDot: 'dashed',
    double: 'double',
  };
  const mapped = styleMap[border.style] ?? 'thin';
  return {
    style: mapped,
    color: resolveExcelColor(border.color) ?? '#9ca3af',
  };
}

export function parseCellStyle(style?: Partial<ExcelJS.Style>): CellStyle | undefined {
  if (!style) return undefined;

  const result: CellStyle = {};
  let hasStyle = false;

  if (style.font) {
    const f = style.font;
    if (f.name) {
      result.fontFamily = f.name;
      hasStyle = true;
    }
    if (typeof f.size === 'number') {
      result.fontSize = f.size;
      hasStyle = true;
    }
    if (f.bold) {
      result.bold = true;
      hasStyle = true;
    }
    if (f.italic) {
      result.italic = true;
      hasStyle = true;
    }
    if (f.underline) {
      result.underline = true;
      hasStyle = true;
    }
    if (f.strike) {
      result.strike = true;
      hasStyle = true;
    }
    const fontColor = resolveExcelColor(f.color);
    if (fontColor) {
      result.fontColor = fontColor;
      hasStyle = true;
    }
  }

  if (style.fill && style.fill.type === 'pattern') {
    const fill = style.fill as ExcelJS.FillPattern;
    if (fill.pattern && fill.pattern !== 'none') {
      // For solid fills, only fgColor defines the fill color; do not fall back to bgColor
      const bg =
        fill.pattern === 'solid'
          ? resolveExcelColor(fill.fgColor)
          : resolveExcelColor(fill.fgColor) ?? resolveExcelColor(fill.bgColor);
      if (bg) {
        result.bgColor = bg;
        hasStyle = true;
      }
    }
  }

  if (style.alignment) {
    const a = style.alignment;
    if (a.horizontal === 'left' || a.horizontal === 'center' || a.horizontal === 'right' || a.horizontal === 'justify') {
      result.horizontalAlign = a.horizontal;
      hasStyle = true;
    }
    if (a.vertical === 'top' || a.vertical === 'middle' || a.vertical === 'bottom') {
      result.verticalAlign = a.vertical;
      hasStyle = true;
    }
    if (a.wrapText) {
      result.wrapText = true;
      hasStyle = true;
    }
  }

  if (style.numFmt && style.numFmt !== 'General') {
    result.numFmt = style.numFmt;
    hasStyle = true;
  }

  if (style.border) {
    const b = style.border;
    const top = parseBorderSide(b.top);
    const right = parseBorderSide(b.right);
    const bottom = parseBorderSide(b.bottom);
    const left = parseBorderSide(b.left);
    if (top) { result.borderTop = top; hasStyle = true; }
    if (right) { result.borderRight = right; hasStyle = true; }
    if (bottom) { result.borderBottom = bottom; hasStyle = true; }
    if (left) { result.borderLeft = left; hasStyle = true; }
  }

  return hasStyle ? result : undefined;
}
