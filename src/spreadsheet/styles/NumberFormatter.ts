// NumberFormatter.ts - Format cell values using Excel number format strings

/**
 * Excel built-in number format IDs (0–49) and their format strings.
 * These are part of the OOXML spec and do not appear in styles.xml.
 */
const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** Regex to detect date/time tokens in a format string. */
const DATE_TOKEN_RE = /\b(yy|yyyy|mm|m|dd|d|hh|h|ss|s|AM\/PM|am\/pm)\b/;

/**
 * Excel serial date: serial 25569 = Unix epoch (Jan 1, 1970) in Excel's 1900
 * date system. This already accounts for Excel's phantom Feb 29, 1900 bug.
 */
const UNIX_EPOCH_IN_EXCEL = 25569;
const MS_PER_DAY = 86400000;

function serialToDate(serial: number): Date {
  return new Date((serial - UNIX_EPOCH_IN_EXCEL) * MS_PER_DAY);
}

/** Pad a number with leading zeros to the given width. */
function pad(n: number, width: number): string {
  return String(n).padStart(width, '0');
}

/** Format a JS Date using an Excel date/time format string (simplified). */
function formatDate(date: Date, fmt: string): string {
  const y = date.getUTCFullYear();
  const mo = date.getUTCMonth() + 1;
  const d = date.getUTCDate();
  const h = date.getUTCHours();
  const mi = date.getUTCMinutes();
  const s = date.getUTCSeconds();

  let hour = h;
  let ampm = '';
  const hasAmPm = /AM\/PM|am\/pm/i.test(fmt);
  if (hasAmPm) {
    ampm = h >= 12 ? 'PM' : 'AM';
    hour = h % 12 || 12;
  }

  return fmt
    .replace(/AM\/PM/g, ampm)
    .replace(/am\/pm/g, ampm.toLowerCase())
    .replace(/yyyy/g, String(y))
    .replace(/yy/g, String(y).slice(-2))
    .replace(/mmm/g, ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][mo-1])
    .replace(/mm(?=[^m]|$)/g, () => pad(hasAmPm ? mi : mo, 2))
    .replace(/m(?=[^m]|$)/g, () => hasAmPm ? String(mi) : String(mo))
    .replace(/dd/g, pad(d, 2))
    .replace(/d(?!d)/g, String(d))
    .replace(/hh/g, pad(hour, 2))
    .replace(/h(?!h)/g, String(hour))
    .replace(/ss/g, pad(s, 2))
    .replace(/s(?!s)/g, String(s));
}

/**
 * Format a numeric value with a simplified subset of Excel number formatting.
 *
 * Handles the most common patterns:
 *  - Integers/decimals with optional thousands separator: #,##0.00
 *  - Percentages: 0.00%
 *  - Scientific: 0.00E+00
 *  - Date/time: m/d/yyyy, h:mm, etc.
 *  - Text passthrough: @
 *  - Positive/negative sections: format1;format2
 *
 * @param value      Raw cell value (number as string or actual number)
 * @param fmtString  Excel format string (e.g. '#,##0.00')
 * @returns Formatted display string, or the original value if no formatting applies.
 */
function applyFormatString(value: number, fmtString: string): string {
  const fmt = fmtString.trim();
  if (!fmt || fmt === 'General' || fmt === '@') return String(value);

  // Handle positive/negative/zero sections (split by unquoted semicolons)
  const sections = splitSections(fmt);
  let activeFmt = sections[0];
  if (value < 0 && sections.length >= 2) activeFmt = sections[1];
  else if (value === 0 && sections.length >= 3) activeFmt = sections[2];

  // Strip color annotations like [Red], [Blue], [$USD-409]
  const stripped = activeFmt.replace(/\[[^\]]*\]/g, '');

  // Date/time format
  if (DATE_TOKEN_RE.test(stripped)) {
    const date = serialToDate(value);
    return formatDate(date, stripped);
  }

  // Percentage
  const isPercent = stripped.includes('%');
  const numericFmt = stripped.replace('%', '').trim();
  const workingValue = isPercent ? value * 100 : value;

  // Count decimal places requested
  const dotIdx = numericFmt.lastIndexOf('.');
  const decimals = dotIdx >= 0 ? numericFmt.slice(dotIdx + 1).replace(/[^0#]/g, '').length : 0;

  // Thousands separator
  const useThousands = numericFmt.includes(',');

  // Scientific notation
  if (/[Ee]\+0/.test(numericFmt)) {
    // Count decimals from the mantissa part (before E), not the full string
    const mantissaPart = numericFmt.split(/[eE]/)[0];
    const mantissaDot = mantissaPart.lastIndexOf('.');
    const sciDecimals = mantissaDot >= 0
      ? mantissaPart.slice(mantissaDot + 1).replace(/[^0#]/g, '').length
      : 0;
    return workingValue.toExponential(sciDecimals).toUpperCase() + (isPercent ? '%' : '');
  }

  // Format the absolute value
  const absVal = Math.abs(workingValue);
  let formatted: string;
  if (useThousands) {
    formatted = absVal.toLocaleString('en-US', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      useGrouping: true,
    });
  } else {
    formatted = absVal.toFixed(decimals);
  }

  // Re-apply sign: sections[1] may contain parentheses for negative display
  if (value < 0 && sections.length >= 2) {
    const negFmt = sections[1].replace(/\[[^\]]*\]/g, '');
    if (negFmt.includes('(') && negFmt.includes(')')) {
      formatted = `(${formatted})`;
    } else {
      formatted = `-${formatted}`;
    }
  } else if (value < 0) {
    formatted = `-${formatted}`;
  }

  return formatted + (isPercent ? '%' : '');
}

/**
 * Split an Excel format string into its semicolon-delimited sections,
 * ignoring semicolons that appear inside quoted strings.
 */
function splitSections(fmt: string): string[] {
  const sections: string[] = [];
  let current = '';
  let inQuote = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') { inQuote = !inQuote; current += ch; }
    else if (ch === ';' && !inQuote) { sections.push(current); current = ''; }
    else { current += ch; }
  }
  sections.push(current);
  return sections;
}

/**
 * Main entry point for number formatting.
 *
 * @param rawValue   Raw cell value (string from XML `<v>` or formula result).
 * @param numFmtId   The `numFmtId` attribute of the cell's XF style entry.
 * @param customFmts Map of custom numFmtId → format string from styles.xml.
 * @returns Formatted display string, or the original rawValue when not applicable.
 */
export class NumberFormatter {
  static format(
    rawValue: any,
    numFmtId: string | null | undefined,
    customFmts: Record<string, string> = {},
  ): string {
    if (rawValue === null || rawValue === undefined || rawValue === '') return '';
    if (numFmtId == null) return String(rawValue);

    const id = parseInt(numFmtId, 10);

    // Format ID 0 = General, 49 = @ (text) — just show raw value
    if (id === 0 || id === 49) return String(rawValue);

    // Resolve format string: custom first, then built-in
    const fmtString: string | undefined = customFmts[numFmtId] ?? BUILTIN_FORMATS[id];
    if (!fmtString || fmtString === 'General') return String(rawValue);

    // Only apply numeric formatting to actual numbers
    const numericValue = typeof rawValue === 'number' ? rawValue : parseFloat(String(rawValue));
    if (Number.isNaN(numericValue)) return String(rawValue);

    return applyFormatString(numericValue, fmtString);
  }

  /**
   * Format a raw value directly using an already-resolved format string.
   * Use this when the caller has already looked up the format string from the
   * numFmtId (avoids re-doing the ID lookup on every cell).
   */
  static formatWithString(rawValue: any, fmtString: string | null | undefined): string {
    if (rawValue === null || rawValue === undefined || rawValue === '') return '';
    if (!fmtString || fmtString === 'General') return String(rawValue);

    const numericValue = typeof rawValue === 'number' ? rawValue : parseFloat(String(rawValue));
    if (Number.isNaN(numericValue)) return String(rawValue);

    return applyFormatString(numericValue, fmtString);
  }

  /**
   * Resolve the Excel format string for a given numFmtId.
   * Returns null when no meaningful format applies (General / text / no match).
   */
  static resolveFormatString(
    numFmtId: string | null | undefined,
    customFmts: Record<string, string> = {},
  ): string | null {
    if (numFmtId == null) return null;
    const id = parseInt(numFmtId, 10);
    if (id === 0 || id === 49) return null; // General or @
    const fmt = customFmts[numFmtId] ?? BUILTIN_FORMATS[id];
    return (fmt && fmt !== 'General') ? fmt : null;
  }

  /**
   * Returns true if the given numFmtId + custom format map corresponds to a
   * date/time format. Used by callers that want to detect date cells.
   */
  static isDateFormat(
    numFmtId: string | null | undefined,
    customFmts: Record<string, string> = {},
  ): boolean {
    if (numFmtId == null) return false;
    const id = parseInt(numFmtId, 10);
    // Built-in date/time format IDs: 14–22, 45–47
    if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true;
    const fmt = customFmts[numFmtId];
    return fmt ? DATE_TOKEN_RE.test(fmt.replace(/\[[^\]]*\]/g, '')) : false;
  }
}
