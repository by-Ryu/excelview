import type ExcelJS from 'exceljs';
import { formatDateValue, formatNumberValue, isDateFormat } from './numberFormatter';
import { parseCellStyle } from './styleParser';
import type { CellValueType, ParsedCell } from './workbookTypes';

function extractRichText(val: { richText: Array<{ text: string }> }): string {
  return val.richText.map((part) => part.text ?? '').join('');
}

function extractNoteText(note?: string | ExcelJS.Comment): string | undefined {
  if (!note) return undefined;
  if (typeof note === 'string') return note;
  if (note.texts && Array.isArray(note.texts)) {
    return note.texts.map((t) => t.text ?? '').join('');
  }
  return undefined;
}

function formatScalar(
  val: unknown,
  numFmt?: string,
): { raw: string | number | boolean | null; display: string; type: CellValueType } {
  if (val === null || val === undefined) {
    return { raw: null, display: '', type: 'empty' };
  }
  if (val instanceof Date) {
    return {
      raw: val.getTime(),
      display: formatDateValue(val, numFmt),
      type: 'date',
    };
  }
  if (typeof val === 'number') {
    if (isDateFormat(numFmt)) {
      return {
        raw: val,
        display: formatNumberValue(val, numFmt),
        type: 'date',
      };
    }
    return {
      raw: val,
      display: formatNumberValue(val, numFmt),
      type: 'number',
    };
  }
  if (typeof val === 'boolean') {
    return {
      raw: val,
      display: val ? 'TRUE' : 'FALSE',
      type: 'boolean',
    };
  }
  if (typeof val === 'string') {
    return {
      raw: val,
      display: val,
      type: 'string',
    };
  }
  if (typeof val === 'object') {
    const obj = val as Record<string, unknown>;
    if ('error' in obj && typeof obj.error === 'string') {
      return { raw: obj.error, display: obj.error, type: 'error' };
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      const text = extractRichText(obj as { richText: Array<{ text: string }> });
      return { raw: text, display: text, type: 'richtext' };
    }
    if ('text' in obj && typeof obj.text === 'string') {
      return { raw: obj.text, display: obj.text, type: 'string' };
    }
  }
  const str = String(val);
  return { raw: str, display: str, type: 'string' };
}

export function parseExcelJSCell(
  cell: ExcelJS.Cell,
  rowIdx: number,
  colIdx: number,
  themeColors?: string[],
): ParsedCell | null {
  const value = cell.value;
  const style = parseCellStyle(cell.style, themeColors);
  const numFmt = style?.numFmt;
  const note = extractNoteText(cell.note);

  // Skip completely empty cells with no style or note
  if ((value === null || value === undefined) && !style && !note) {
    return null;
  }

  // Handle formula objects
  if (value !== null && typeof value === 'object' && !(value instanceof Date)) {
    const obj = value as unknown as Record<string, unknown>;

    if ('formula' in obj || 'sharedFormula' in obj) {
      const formulaStr = typeof obj.formula === 'string'
        ? obj.formula
        : (typeof obj.sharedFormula === 'string' ? `[Shared: ${obj.sharedFormula}]` : '');
      const hasResult = 'result' in obj && obj.result !== undefined;
      const formattedResult = hasResult
        ? formatScalar(obj.result, numFmt)
        : { raw: null, display: '', type: 'empty' as CellValueType };

      return {
        r: rowIdx,
        c: colIdx,
        rawValue: formattedResult.raw,
        displayValue: hasResult ? formattedResult.display : (formulaStr ? `=${formulaStr}` : ''),
        type: 'formula',
        formula: formulaStr,
        formulaResult: formattedResult.raw,
        note,
        style,
      };
    }

    if ('hyperlink' in obj && typeof obj.hyperlink === 'string') {
      const textVal = 'text' in obj ? formatScalar(obj.text, numFmt) : { raw: obj.hyperlink, display: obj.hyperlink, type: 'string' as CellValueType };
      return {
        r: rowIdx,
        c: colIdx,
        rawValue: textVal.raw,
        displayValue: textVal.display,
        type: textVal.type,
        hyperlink: obj.hyperlink,
        note,
        style,
      };
    }
  }

  const scalar = formatScalar(value, numFmt);
  return {
    r: rowIdx,
    c: colIdx,
    rawValue: scalar.raw,
    displayValue: scalar.display,
    type: scalar.type,
    note,
    style,
  };
}
