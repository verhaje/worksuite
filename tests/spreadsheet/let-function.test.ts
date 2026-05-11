// let-function.test.ts — Tests for the LET() formula function

import { describe, it, expect } from 'vitest';
import { FormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';

const engine = new FormulaEngine({});

// A small grid used for cell-ref tests
const cells: Record<string, any> = {
  A1: 10, A2: 20, A3: 30,
  B1: 5,  B2: 15, B3: 25,
  C1: 'foo', C2: 'bar',
};

function evalF(formula: string) {
  return engine.evaluateFormula(formula, {
    resolveCell: async (ref) => cells[ref] ?? '',
  });
}

// ─── Basic usage ──────────────────────────────────────────────────────────────

describe('LET – basic', () => {
  it('LET(x, 5, x) → 5', async () => {
    expect(await evalF('=LET(x, 5, x)')).toBe(5);
  });

  it('LET(x, 5, SUM(x, 1)) → 6  (Microsoft example)', async () => {
    expect(await evalF('=LET(x, 5, SUM(x, 1))')).toBe(6);
  });

  it('LET(x, 10, x * 2) → 20', async () => {
    expect(await evalF('=LET(x, 10, x * 2)')).toBe(20);
  });

  it('LET(x, 3, x ^ 2) → 9', async () => {
    expect(await evalF('=LET(x, 3, x ^ 2)')).toBe(9);
  });

  it('LET with string literal', async () => {
    expect(await evalF('=LET(msg, "hello", msg)')).toBe('hello');
  });

  it('LET with boolean', async () => {
    expect(await evalF('=LET(flag, TRUE, NOT(flag))')).toBe(false);
  });
});

// ─── Multiple bindings ────────────────────────────────────────────────────────

describe('LET – multiple bindings', () => {
  it('LET(x, 2, y, 3, x + y) → 5', async () => {
    expect(await evalF('=LET(x, 2, y, 3, x + y)')).toBe(5);
  });

  it('LET(a, 10, b, 20, c, 30, a + b + c) → 60', async () => {
    expect(await evalF('=LET(a, 10, b, 20, c, 30, a + b + c)')).toBe(60);
  });

  it('later name can reference earlier name (sequential scoping)', async () => {
    // y = x+1 = 6, result = y*2 = 12
    expect(await evalF('=LET(x, 5, y, x + 1, y * 2)')).toBe(12);
  });

  it('chain of 4 bindings', async () => {
    // a=1, b=a+1=2, c=b+1=3, d=c+1=4, result=a+b+c+d=10
    expect(await evalF('=LET(a, 1, b, a+1, c, b+1, d, c+1, a+b+c+d)')).toBe(10);
  });
});

// ─── Cell references inside LET ───────────────────────────────────────────────

describe('LET – cell references', () => {
  it('binding a cell value', async () => {
    expect(await evalF('=LET(v, A1, v * 2)')).toBe(20);
  });

  it('binding a SUM range', async () => {
    // SUM(A1:A3) = 60
    expect(await evalF('=LET(total, SUM(A1:A3), total)')).toBe(60);
  });

  it('using a named value in arithmetic with a cell ref', async () => {
    expect(await evalF('=LET(factor, 3, factor * B1)')).toBe(15);
  });
});

// ─── Performance: value computed once ────────────────────────────────────────
// We can't directly observe call counts, but we verify correctness which depends
// on the value being stable across multiple uses in the calculation.

describe('LET – each binding computed once', () => {
  it('name used twice in calculation returns same value both times', async () => {
    // If x were re-evaluated each time the result could differ for volatile functs;
    // for deterministic values the formula must produce x + x = 10
    expect(await evalF('=LET(x, 5, x + x)')).toBe(10);
  });

  it('multiple uses of a named range-formula are consistent', async () => {
    // mySum = SUM(A1:A3) = 60; mySum + mySum = 120
    expect(await evalF('=LET(mySum, SUM(A1:A3), mySum + mySum)')).toBe(120);
  });
});

// ─── Nesting ──────────────────────────────────────────────────────────────────

describe('LET – nested LET', () => {
  it('inner LET has its own scope', async () => {
    // outer: x=10; inner: y=20, result=x+y=30
    expect(await evalF('=LET(x, 10, LET(y, 20, x + y))')).toBe(30);
  });

  it('inner binding shadows outer binding', async () => {
    // outer: x=10; inner: x=99, result=x=99
    expect(await evalF('=LET(x, 10, LET(x, 99, x))')).toBe(99);
  });

  it('inner scope does not leak into outer scope', async () => {
    // outer: x=10, inner: y=5 (temp), result is outer x*2=20
    // The inner LET returns its own calc, outer uses it
    expect(await evalF('=LET(x, LET(y, 5, y*2), x)')).toBe(10);
  });
});

// ─── LET in combination with other functions ──────────────────────────────────

describe('LET – composition with other functions', () => {
  it('LET inside IF', async () => {
    expect(await evalF('=IF(LET(x, 3, x > 2), "yes", "no")')).toBe('yes');
  });

  it('LET inside SUM', async () => {
    expect(await evalF('=SUM(LET(x, 5, x), 3)')).toBe(8);
  });

  it('TEXT(LET(…), format)', async () => {
    expect(await evalF('=TEXT(LET(x, 0.75, x), "0%")')).toBe('75%');
  });

  it('LET wrapping INDIRECT', async () => {
    expect(await evalF('=LET(ref, "A1", INDIRECT(ref))')).toBe(10);
  });
});

// ─── Error handling ───────────────────────────────────────────────────────────

describe('LET – errors', () => {
  it('even arg count (missing calculation) → #VALUE!', async () => {
    expect(await evalF('=LET(x, 5)')).toBe('#VALUE!');
  });

  it('undefined name in calculation → #NAME?', async () => {
    // 'z' is not defined
    expect(await evalF('=LET(x, 5, z)')).toBe('#NAME?');
  });
});
