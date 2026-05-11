// sequence.test.ts — Tests for SEQUENCE formula function

import { describe, it, expect } from 'vitest';
import { createFormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';

const engine = createFormulaEngine({});
const resolveCell = async (_ref: string) => '';

async function evalFormula(formula: string) {
  return engine.evaluateFormula(formula, { resolveCell });
}

describe('SEQUENCE', () => {
  // ─── Basic single-column (default cols=1) ────────────────────────────────
  it('SEQUENCE(1) → [1]', async () => {
    expect(await evalFormula('=SEQUENCE(1)')).toEqual([1]);
  });

  it('SEQUENCE(3) → [1, 2, 3]', async () => {
    expect(await evalFormula('=SEQUENCE(3)')).toEqual([1, 2, 3]);
  });

  it('SEQUENCE(3,1) → [1, 2, 3]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1)')).toEqual([1, 2, 3]);
  });

  // ─── Multi-column (row-major order) ─────────────────────────────────────
  it('SEQUENCE(2,3) → [1,2,3,4,5,6]', async () => {
    expect(await evalFormula('=SEQUENCE(2,3)')).toEqual([1, 2, 3, 4, 5, 6]);
  });

  it('SEQUENCE(3,2) → [1,2,3,4,5,6]', async () => {
    expect(await evalFormula('=SEQUENCE(3,2)')).toEqual([1, 2, 3, 4, 5, 6]);
  });

  // ─── Custom start ────────────────────────────────────────────────────────
  it('SEQUENCE(3,1,0) → [0, 1, 2]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,0)')).toEqual([0, 1, 2]);
  });

  it('SEQUENCE(3,1,10) → [10, 11, 12]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,10)')).toEqual([10, 11, 12]);
  });

  it('SEQUENCE(3,1,-5) → [-5, -4, -3]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,-5)')).toEqual([-5, -4, -3]);
  });

  // ─── Custom step ─────────────────────────────────────────────────────────
  it('SEQUENCE(3,1,5,2) → [5, 7, 9]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,5,2)')).toEqual([5, 7, 9]);
  });

  it('SEQUENCE(2,2,10,5) → [10, 15, 20, 25]', async () => {
    expect(await evalFormula('=SEQUENCE(2,2,10,5)')).toEqual([10, 15, 20, 25]);
  });

  it('SEQUENCE(2,3,0,-1) → [0,-1,-2,-3,-4,-5]', async () => {
    expect(await evalFormula('=SEQUENCE(2,3,0,-1)')).toEqual([0, -1, -2, -3, -4, -5]);
  });

  // ─── Fractional step ─────────────────────────────────────────────────────
  it('SEQUENCE(3,1,1,0.5) → [1, 1.5, 2]', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,1,0.5)')).toEqual([1, 1.5, 2]);
  });

  // ─── Truncation of non-integer row/col args ───────────────────────────────
  it('SEQUENCE(1.9) truncates rows to 1 → [1]', async () => {
    expect(await evalFormula('=SEQUENCE(1.9)')).toEqual([1]);
  });

  it('SEQUENCE(2.9,3.7) truncates to SEQUENCE(2,3) → [1,2,3,4,5,6]', async () => {
    expect(await evalFormula('=SEQUENCE(2.9,3.7)')).toEqual([1, 2, 3, 4, 5, 6]);
  });

  // ─── Error cases ─────────────────────────────────────────────────────────
  it('SEQUENCE(0) → #VALUE! (rows < 1)', async () => {
    expect(await evalFormula('=SEQUENCE(0)')).toBe('#VALUE!');
  });

  it('SEQUENCE(-1) → #VALUE! (negative rows)', async () => {
    expect(await evalFormula('=SEQUENCE(-1)')).toBe('#VALUE!');
  });

  it('SEQUENCE(3,0) → #VALUE! (cols < 1)', async () => {
    expect(await evalFormula('=SEQUENCE(3,0)')).toBe('#VALUE!');
  });

  it('SEQUENCE(3,-1) → #VALUE! (negative cols)', async () => {
    expect(await evalFormula('=SEQUENCE(3,-1)')).toBe('#VALUE!');
  });

  it('SEQUENCE("text") → #VALUE! (non-numeric rows)', async () => {
    expect(await evalFormula('=SEQUENCE("text")')).toBe('#VALUE!');
  });

  it('SEQUENCE(3,1,1,"text") → #VALUE! (non-numeric step)', async () => {
    expect(await evalFormula('=SEQUENCE(3,1,1,"text")')).toBe('#VALUE!');
  });
});
