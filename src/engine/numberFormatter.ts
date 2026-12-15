/**
 * Lightweight Excel number & date formatter for display values.
 * Handles common Excel numFmt patterns: General, integer/decimal, thousands,
 * currency, percentage, scientific, and date/time formats.
 */

const MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_LONG = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

/**
 * Convert an Excel serial date number to a JS Date (UTC-based to avoid timezone drift).
 */
export function excelSerialToDate(serial: number): Date {
  // Excel's epoch is 1899-12-30 (accounting for the 1900 leap year bug)
  const utcDays = Math.floor(serial - 25569);
  const utcValue = utcDays * 86400;
  const fractionalDay = serial - Math.floor(serial);
  const totalSeconds = Math.round(fractionalDay * 86400);
  return new Date((utcValue + totalSeconds) * 1000);
}

export function isDateFormat(numFmt?: string): boolean {
  if (!numFmt || numFmt === 'General' || numFmt === '@') return false;
  // Strip quoted literals and bracketed tokens like [$-409] or [Red]
  const cleaned = numFmt
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .toLowerCase();
  // Look for date/time tokens y, m, d, h, s (avoiding '#,##0' or '0.00')
  return /[ydhs]/.test(cleaned) || (/m/.test(cleaned) && !/[0#]/.test(cleaned));
}

export function formatDateValue(date: Date, numFmt?: string): string {
  if (Number.isNaN(date.getTime())) return '';

  const year = date.getUTCFullYear();
  const month = date.getUTCMonth();
  const day = date.getUTCDate();
  const hours = date.getUTCHours();
  const minutes = date.getUTCMinutes();
  const seconds = date.getUTCSeconds();

  if (!numFmt || numFmt === 'General') {
    const hasTime = hours !== 0 || minutes !== 0 || seconds !== 0;
    const datePart = `${year}-${pad2(month + 1)}-${pad2(day)}`;
    return hasTime ? `${datePart} ${pad2(hours)}:${pad2(minutes)}` : datePart;
  }

  // Pick primary section (before ;)
  let fmt = numFmt.split(';')[0]
    .replace(/\[[^\]]*\]/g, '')
    .replace(/"([^"]*)"/g, '$1')
    .replace(/\\/g, '');

  const isAmPm = /am\/pm|a\/p/i.test(fmt);
  fmt = fmt.replace(/am\/pm|a\/p/gi, '');

  const displayHour = isAmPm ? (hours % 12 || 12) : hours;
  const ampm = hours >= 12 ? 'PM' : 'AM';

  // Replace tokens carefully using placeholders so month/minute 'm' don't collide
  let out = fmt;
  out = out.replace(/yyyy/gi, String(year));
  out = out.replace(/yy/gi, String(year).slice(-2));
  out = out.replace(/mmmm/gi, MONTH_LONG[month]);
  out = out.replace(/mmm/gi, MONTH_SHORT[month]);

  // Minutes if preceded by h/hh/: or followed by :s
  out = out.replace(/(?<=h{1,2}:)mm?/gi, (m) => (m.length === 2 ? pad2(minutes) : String(minutes)));
  out = out.replace(/mm?(?=:s)/gi, (m) => (m.length === 2 ? pad2(minutes) : String(minutes)));

  // Remaining m/mm are months
  out = out.replace(/\bmm\b/gi, pad2(month + 1));
  out = out.replace(/(^|[^a-zA-Z])m([^a-zA-Z]|$)/gi, `$1${month + 1}$2`);
  out = out.replace(/mm/gi, pad2(month + 1));

  out = out.replace(/dd/gi, pad2(day));
  out = out.replace(/(^|[^a-zA-Z])d([^a-zA-Z]|$)/gi, `$1${day}$2`);

  out = out.replace(/hh/gi, pad2(displayHour));
  out = out.replace(/(^|[^a-zA-Z])h([^a-zA-Z]|$)/gi, `$1${displayHour}$2`);

  out = out.replace(/ss/gi, pad2(seconds));
  out = out.replace(/(^|[^a-zA-Z])s([^a-zA-Z]|$)/gi, `$1${seconds}$2`);

  if (isAmPm) {
    out = `${out.trim()} ${ampm}`;
  }

  return out.trim();
}

export function formatNumberValue(value: number, numFmt?: string): string {
  if (!Number.isFinite(value)) return String(value);
  if (!numFmt || numFmt === 'General' || numFmt === '@') {
    // Clean floating point noise while preserving precision
    if (Number.isInteger(value)) return String(value);
    return Number(value.toPrecision(12)).toString();
  }

  if (isDateFormat(numFmt)) {
    return formatDateValue(excelSerialToDate(value), numFmt);
  }

  const sections = numFmt.split(';');
  let section = value < 0 && sections.length > 1 ? sections[1] : sections[0];
  const isNegative = value < 0;
  const absVal = Math.abs(value);

  const hasParens = section.includes('(') && section.includes(')');
  section = section
    .replace(/\[[^\]]*\]/g, '')
    .replace(/"([^"]*)"/g, '$1')
    .replace(/_.?/g, '')
    .replace(/\*/g, '');

  // Percentage
  if (section.includes('%')) {
    const pctVal = (isNegative && sections.length > 1 ? absVal : value) * 100;
    const decMatch = /\.([0#]+)/.exec(section);
    const decimals = decMatch ? decMatch[1].length : 0;
    const formatted = pctVal.toLocaleString('en-US', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    });
    return `${formatted}%`;
  }

  // Scientific notation
  if (/0\.?0*E[+-]0+/i.test(section)) {
    const decMatch = /\.([0#]+)/.exec(section);
    const decimals = decMatch ? decMatch[1].length : 2;
    return value.toExponential(decimals).toUpperCase();
  }

  // Extract currency symbol if present
  const currencyMatch = /([$€£¥₹])/.exec(section);
  const currencySymbol = currencyMatch ? currencyMatch[1] : '';

  const useGrouping = section.includes(',');
  const decMatch = /\.([0#]+)/.exec(section);
  const decimals = decMatch ? decMatch[1].length : 0;
  const minDecimals = decMatch ? (decMatch[1].match(/0/g)?.length ?? 0) : 0;

  const targetVal = sections.length > 1 && isNegative ? absVal : value;
  const numStr = Math.abs(targetVal).toLocaleString('en-US', {
    useGrouping,
    minimumFractionDigits: minDecimals,
    maximumFractionDigits: decimals,
  });

  const prefix = isNegative && !hasParens ? '-' : '';
  const body = `${currencySymbol}${numStr}`;
  if (isNegative && hasParens) {
    return `(${body})`;
  }
  return `${prefix}${body}`;
}
