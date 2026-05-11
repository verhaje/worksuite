// number-formatter.test.ts — Unit tests for NumberFormatter

import { describe, it, expect } from 'vitest';
import { NumberFormatter } from '../../src/spreadsheet/styles/NumberFormatter';

const NO_CUSTOM: Record<string, string> = {};

describe('NumberFormatter.resolveFormatString', () => {
  it('returns null for General (id=0)', () => {
    expect(NumberFormatter.resolveFormatString('0', NO_CUSTOM)).toBeNull();
  });

  it('returns null for @ (id=49)', () => {
    expect(NumberFormatter.resolveFormatString('49', NO_CUSTOM)).toBeNull();
  });

  it('returns null for null/undefined numFmtId', () => {
    expect(NumberFormatter.resolveFormatString(null, NO_CUSTOM)).toBeNull();
    expect(NumberFormatter.resolveFormatString(undefined, NO_CUSTOM)).toBeNull();
  });

  it('resolves built-in format id=4 to #,##0.00', () => {
    expect(NumberFormatter.resolveFormatString('4', NO_CUSTOM)).toBe('#,##0.00');
  });

  it('resolves built-in format id=9 to 0%', () => {
    expect(NumberFormatter.resolveFormatString('9', NO_CUSTOM)).toBe('0%');
  });

  it('resolves custom format overriding built-in', () => {
    const custom = { '4': '€#,##0.00' };
    expect(NumberFormatter.resolveFormatString('4', custom)).toBe('€#,##0.00');
  });

  it('resolves custom format with id >= 164', () => {
    const custom = { '164': '#,##0.000' };
    expect(NumberFormatter.resolveFormatString('164', custom)).toBe('#,##0.000');
  });
});

describe('NumberFormatter.formatWithString – numbers', () => {
  it('returns empty string for empty values', () => {
    expect(NumberFormatter.formatWithString('', null)).toBe('');
    expect(NumberFormatter.formatWithString(null, '#,##0')).toBe('');
    expect(NumberFormatter.formatWithString(undefined, '#,##0')).toBe('');
  });

  it('returns raw string when format is null/undefined', () => {
    expect(NumberFormatter.formatWithString(1234, null)).toBe('1234');
    expect(NumberFormatter.formatWithString('hello', null)).toBe('hello');
  });

  it('passes through non-numeric values unchanged', () => {
    expect(NumberFormatter.formatWithString('hello', '#,##0.00')).toBe('hello');
  });

  it('#,##0 – comma thousands, no decimals', () => {
    expect(NumberFormatter.formatWithString(1234567, '#,##0')).toBe('1,234,567');
    expect(NumberFormatter.formatWithString(0, '#,##0')).toBe('0');
    expect(NumberFormatter.formatWithString(999, '#,##0')).toBe('999');
  });

  it('#,##0.00 – comma thousands, 2 decimals', () => {
    expect(NumberFormatter.formatWithString(1234.5, '#,##0.00')).toBe('1,234.50');
    expect(NumberFormatter.formatWithString(0, '#,##0.00')).toBe('0.00');
    expect(NumberFormatter.formatWithString('1234567.891', '#,##0.00')).toBe('1,234,567.89');
  });

  it('0.00 – fixed 2 decimals, no thousands', () => {
    expect(NumberFormatter.formatWithString(3.1, '0.00')).toBe('3.10');
    expect(NumberFormatter.formatWithString(3.145, '0.00')).toBe('3.15');
  });

  it('0% – percentage integer', () => {
    expect(NumberFormatter.formatWithString(0.5, '0%')).toBe('50%');
    expect(NumberFormatter.formatWithString(1, '0%')).toBe('100%');
    expect(NumberFormatter.formatWithString(0, '0%')).toBe('0%');
  });

  it('0.00% – percentage 2 decimals', () => {
    expect(NumberFormatter.formatWithString(0.1234, '0.00%')).toBe('12.34%');
    expect(NumberFormatter.formatWithString(0.5, '0.00%')).toBe('50.00%');
  });

  it('negative numbers – single section shows minus sign', () => {
    expect(NumberFormatter.formatWithString(-1234, '#,##0')).toBe('-1,234');
    expect(NumberFormatter.formatWithString(-0.5, '0.00')).toBe('-0.50');
  });

  it('negative numbers – two-section format with parentheses', () => {
    const fmt = '#,##0;(#,##0)';
    expect(NumberFormatter.formatWithString(-1234, fmt)).toBe('(1,234)');
    expect(NumberFormatter.formatWithString(1234, fmt)).toBe('1,234');
  });

  it('scientific notation 0.00E+00', () => {
    const result = NumberFormatter.formatWithString(12345.678, '0.00E+00');
    expect(result).toBe('1.23E+4');
  });
});

describe('NumberFormatter.formatWithString – dates', () => {
  // Excel serial date 1 = 1900-01-01, 45292 = 2024-01-01
  // Serial 44927 = 2023-01-01

  it('m/d/yyyy – basic date format', () => {
    // Serial 44927 should be 2023-01-01
    const result = NumberFormatter.formatWithString(44927, 'm/d/yyyy');
    expect(result).toMatch(/1\/1\/2023/);
  });

  it('yyyy – just the year', () => {
    const result = NumberFormatter.formatWithString(44927, 'yyyy');
    expect(result).toBe('2023');
  });

  it('mm/dd/yyyy – zero-padded month and day', () => {
    // 45292 = 2024-01-01
    const result = NumberFormatter.formatWithString(45292, 'mm/dd/yyyy');
    expect(result).toMatch(/01\/01\/2024/);
  });
});

describe('NumberFormatter.isDateFormat', () => {
  it('returns true for built-in date format ids 14-22', () => {
    for (let id = 14; id <= 22; id++) {
      expect(NumberFormatter.isDateFormat(String(id), NO_CUSTOM)).toBe(true);
    }
  });

  it('returns false for non-date format ids', () => {
    expect(NumberFormatter.isDateFormat('4', NO_CUSTOM)).toBe(false);
    expect(NumberFormatter.isDateFormat('9', NO_CUSTOM)).toBe(false);
    expect(NumberFormatter.isDateFormat('0', NO_CUSTOM)).toBe(false);
  });

  it('returns true for custom format containing date tokens', () => {
    const custom = { '164': 'dd/mm/yyyy' };
    expect(NumberFormatter.isDateFormat('164', custom)).toBe(true);
  });

  it('returns false for custom format without date tokens', () => {
    const custom = { '164': '#,##0.000' };
    expect(NumberFormatter.isDateFormat('164', custom)).toBe(false);
  });
});

describe('NumberFormatter.format – full integration', () => {
  it('uses built-in formats by id', () => {
    expect(NumberFormatter.format(1234.5, '4', NO_CUSTOM)).toBe('1,234.50');
    expect(NumberFormatter.format(0.5, '9', NO_CUSTOM)).toBe('50%');
  });

  it('uses custom formats by id', () => {
    const custom = { '164': '#,##0.000' };
    expect(NumberFormatter.format(1234.5, '164', custom)).toBe('1,234.500');
  });

  it('returns raw value for General (id=0)', () => {
    expect(NumberFormatter.format(42, '0', NO_CUSTOM)).toBe('42');
  });

  it('returns raw value for @ (id=49)', () => {
    expect(NumberFormatter.format('hello', '49', NO_CUSTOM)).toBe('hello');
  });

  it('returns empty string for null/undefined values', () => {
    expect(NumberFormatter.format(null, '4', NO_CUSTOM)).toBe('');
    expect(NumberFormatter.format(undefined, '4', NO_CUSTOM)).toBe('');
    expect(NumberFormatter.format('', '4', NO_CUSTOM)).toBe('');
  });
});
