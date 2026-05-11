// text-format.test.ts — Tests for TEXT() format codes and INDIRECT/OFFSET

import { describe, it, expect } from 'vitest';
import { applyExcelFormat } from '../../src/spreadsheet/formula/functions/text';
import { FormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';

// ─── applyExcelFormat ────────────────────────────────────────────────────────

describe('applyExcelFormat – number formats', () => {
  it('General / empty format returns string value', () => {
    expect(applyExcelFormat(42, 'General')).toBe('42');
    expect(applyExcelFormat(42, '')).toBe('42');
  });

  it('@  returns value as text', () => {
    expect(applyExcelFormat('hello', '@')).toBe('hello');
    expect(applyExcelFormat(123, '@')).toBe('123');
  });

  it('0  integer, no padding', () => {
    expect(applyExcelFormat(1234, '0')).toBe('1234');
    expect(applyExcelFormat(0,    '0')).toBe('0');
  });

  it('0.00  fixed two decimal places', () => {
    expect(applyExcelFormat(3.1,   '0.00')).toBe('3.10');
    expect(applyExcelFormat(3.145, '0.00')).toBe('3.15');  // rounds
    expect(applyExcelFormat(0,     '0.00')).toBe('0.00');
  });

  it('#,##0  thousands separator', () => {
    expect(applyExcelFormat(1234567, '#,##0')).toBe('1,234,567');
    expect(applyExcelFormat(0,       '#,##0')).toBe('0');
  });

  it('#,##0.00  thousands + 2dp', () => {
    expect(applyExcelFormat(1234.5,  '#,##0.00')).toBe('1,234.50');
    expect(applyExcelFormat(9999999, '#,##0.00')).toBe('9,999,999.00');
  });

  it('$#,##0.00  currency USD', () => {
    expect(applyExcelFormat(1234.56, '$#,##0.00')).toBe('$1,234.56');
  });

  it('0%  percentage integer', () => {
    expect(applyExcelFormat(0.25,  '0%')).toBe('25%');
    expect(applyExcelFormat(1,     '0%')).toBe('100%');
    expect(applyExcelFormat(0.005, '0%')).toBe('1%');
  });

  it('0.00%  percentage 2dp', () => {
    expect(applyExcelFormat(0.1234, '0.00%')).toBe('12.34%');
  });

  it('0.00E+00  scientific notation', () => {
    expect(applyExcelFormat(12345,  '0.00E+00')).toBe('1.23E+04');
    expect(applyExcelFormat(0.001,  '0.00E+00')).toBe('1.00E-03');
    expect(applyExcelFormat(0,      '0.00E+00')).toBe('0.00E+00');
  });

  it('#  suppresses zero', () => {
    expect(applyExcelFormat(0, '#')).toBe('');
    expect(applyExcelFormat(5, '#')).toBe('5');
  });

  it('negative values with single section get auto-minus', () => {
    expect(applyExcelFormat(-42, '0')).toBe('-42');
    expect(applyExcelFormat(-1234, '#,##0.00')).toBe('-1,234.00');
  });

  it('multi-section: negative section overrides', () => {
    // positive;negative — parentheses for negative
    expect(applyExcelFormat(100,   '#,##0;(#,##0)')).toBe('100');
    expect(applyExcelFormat(-100,  '#,##0;(#,##0)')).toBe('(100)');
  });

  it('multi-section: zero section overrides', () => {
    expect(applyExcelFormat(0, '0;0;"–"')).toBe('–');
  });

  it('prefix/suffix literals are preserved', () => {
    expect(applyExcelFormat(5, '"USD "0.00')).toBe('USD 5.00');
    expect(applyExcelFormat(5, '0.00" kg"')).toBe('5.00 kg');
  });
});

describe('applyExcelFormat – date/time formats', () => {
  // Excel serial 45292 = 2024-01-01 (Monday)
  // (45292 - 25569) * 86400000 = 1704067200000 ms → new Date(1704067200000 UTC) = 2024-01-01

  it('yyyy-mm-dd  ISO date', () => {
    expect(applyExcelFormat(45292, 'yyyy-mm-dd')).toBe('2024-01-01');
  });

  it('mm/dd/yyyy  US date', () => {
    expect(applyExcelFormat(45292, 'mm/dd/yyyy')).toBe('01/01/2024');
  });

  it('dd/mm/yyyy  EU date', () => {
    expect(applyExcelFormat(45292, 'dd/mm/yyyy')).toBe('01/01/2024');
  });

  it('d mmm yyyy  short month name', () => {
    expect(applyExcelFormat(45292, 'd mmm yyyy')).toBe('1 Jan 2024');
  });

  it('mmmm d, yyyy  full month name', () => {
    expect(applyExcelFormat(45292, 'mmmm d, yyyy')).toBe('January 1, 2024');
  });

  it('dddd  full weekday name', () => {
    expect(applyExcelFormat(45292, 'dddd')).toBe('Monday');
  });

  it('ddd  abbreviated weekday', () => {
    expect(applyExcelFormat(45292, 'ddd')).toBe('Mon');
  });

  it('yy  2-digit year', () => {
    expect(applyExcelFormat(45292, 'yy')).toBe('24');
  });

  // Serial 0.5 = 12:00:00 noon (half of 1 day)
  it('hh:mm:ss  24h time', () => {
    expect(applyExcelFormat(0.5, 'hh:mm:ss')).toBe('12:00:00');
  });

  it('h:mm AM/PM  12h time', () => {
    expect(applyExcelFormat(0.5,       'h:mm AM/PM')).toBe('12:00 PM');
    expect(applyExcelFormat(0.25,      'h:mm AM/PM')).toBe('6:00 AM');
  });

  it('h:mm after hour disambiguates mm as minutes', () => {
    // 13/24 of a day = exactly 13:00:00
    expect(applyExcelFormat(13 / 24, 'h:mm')).toBe('13:00');
  });

  it('mm/dd/yyyy h:mm AM/PM  datetime combined', () => {
    // Serial 45292.5 = 2024-01-01 noon
    const result = applyExcelFormat(45292.5, 'mm/dd/yyyy h:mm AM/PM');
    expect(result).toBe('01/01/2024 12:00 PM');
  });
});

// ─── TEXT() via formula engine ───────────────────────────────────────────────

describe('TEXT() formula function', () => {
  const engine = new FormulaEngine({});
  const evalF = (f: string) => engine.evaluateFormula(f, { resolveCell: async () => '' });

  it('TEXT(1234.56, "#,##0.00") → "1,234.56"', async () => {
    expect(await evalF('=TEXT(1234.56,"#,##0.00")')).toBe('1,234.56');
  });

  it('TEXT(0.75, "0%") → "75%"', async () => {
    expect(await evalF('=TEXT(0.75,"0%")')).toBe('75%');
  });

  it('TEXT(45292, "yyyy-mm-dd") → "2024-01-01"', async () => {
    expect(await evalF('=TEXT(45292,"yyyy-mm-dd")')).toBe('2024-01-01');
  });
});

// ─── INDIRECT via formula engine ─────────────────────────────────────────────

describe('INDIRECT()', () => {
  const cells: Record<string, any> = { A1: 42, B2: 'hello', C3: 99 };
  const resolveCell = async (ref: string) => cells[ref] ?? '';
  const engine = new FormulaEngine({});
  const evalF = (f: string) => engine.evaluateFormula(f, { resolveCell });

  it('INDIRECT("A1") returns value of A1', async () => {
    expect(await evalF('=INDIRECT("A1")')).toBe(42);
  });

  it('INDIRECT("B2") returns value of B2', async () => {
    expect(await evalF('=INDIRECT("B2")')).toBe('hello');
  });

  it('INDIRECT of non-existent ref returns empty string', async () => {
    expect(await evalF('=INDIRECT("Z99")')).toBe('');
  });

  it('INDIRECT of empty string returns #REF!', async () => {
    expect(await evalF('=INDIRECT("")')).toBe('#REF!');
  });
});

// ─── OFFSET via formula engine ───────────────────────────────────────────────

describe('OFFSET()', () => {
  // Grid:  A1=1  B1=2  C1=3
  //        A2=4  B2=5  C2=6
  //        A3=7  B3=8  C3=9
  const cells: Record<string, any> = {
    A1: 1, B1: 2, C1: 3,
    A2: 4, B2: 5, C2: 6,
    A3: 7, B3: 8, C3: 9,
  };
  const resolveCell = async (ref: string) => cells[ref] ?? '';
  const resolveRange = async (
    _sheet: string | undefined,
    sr: number, sc: number, er: number, ec: number,
  ) => {
    const vals: any[] = [];
    for (let r = sr; r <= er; r++) {
      for (let c = sc; c <= ec; c++) {
        const col = String.fromCharCode(65 + c - 1);
        vals.push(cells[`${col}${r}`] ?? '');
      }
    }
    return vals;
  };
  const engine = new FormulaEngine({});
  const evalF = (f: string) => engine.evaluateFormula(f, { resolveCell, resolveRange });

  it('OFFSET(A1, 0, 0) returns A1 value', async () => {
    expect(await evalF('=OFFSET(A1,0,0)')).toBe(1);
  });

  it('OFFSET(A1, 1, 0) returns A2', async () => {
    expect(await evalF('=OFFSET(A1,1,0)')).toBe(4);
  });

  it('OFFSET(A1, 0, 2) returns C1', async () => {
    expect(await evalF('=OFFSET(A1,0,2)')).toBe(3);
  });

  it('OFFSET(B2, 1, 1) returns C3', async () => {
    expect(await evalF('=OFFSET(B2,1,1)')).toBe(9);
  });

  it('OFFSET with negative offset moves up/left', async () => {
    expect(await evalF('=OFFSET(C3,-1,-1)')).toBe(5); // B2
  });

  it('OFFSET out of bounds returns #REF!', async () => {
    expect(await evalF('=OFFSET(A1,-1,0)')).toBe('#REF!');
  });

  it('OFFSET with height/width returns array and SUM works', async () => {
    // OFFSET(A1,0,0,3,1) = A1:A3 = [1,4,7] → SUM=12
    expect(await evalF('=SUM(OFFSET(A1,0,0,3,1))')).toBe(12);
  });
});
