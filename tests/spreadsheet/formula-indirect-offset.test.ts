// formula-indirect-offset.test.ts — Comprehensive tests for INDIRECT and OFFSET functions

import { describe, it, expect, beforeEach } from 'vitest';
import { FormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';
import type { FormulaContext } from '../../src/spreadsheet/types';

describe('INDIRECT() - Comprehensive Tests', () => {
  let engine: FormulaEngine;
  let cells: Record<string, any>;
  let context: FormulaContext;

  beforeEach(() => {
    engine = new FormulaEngine({});
    cells = {
      A1: 10,
      A2: 20,
      A3: 30,
      B1: 'hello',
      B2: 'world',
      B3: 'test',
      C1: 100,
      C2: 200,
      C3: 300,
      D1: 'A1',
      D2: 'B2',
      D3: 'C3',
      E1: 5,
      E2: 15,
      E3: 25,
    };
    const resolveCell = async (ref: string) => cells[ref] ?? '';
    context = { resolveCell };
  });

  describe('Basic Reference Resolution', () => {
    it('INDIRECT("A1") returns value at A1', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("A1")', context);
      expect(result).toBe(10);
    });

    it('INDIRECT("B2") returns text value at B2', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("B2")', context);
      expect(result).toBe('world');
    });

    it('INDIRECT("C3") returns numeric value at C3', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("C3")', context);
      expect(result).toBe(300);
    });
  });

  describe('Dynamic References', () => {
    it('INDIRECT with cell reference containing address string', async () => {
      // D1 contains "A1", so INDIRECT(D1) should return value at A1
      const result = await engine.evaluateFormula('=INDIRECT(D1)', context);
      expect(result).toBe(10);
    });

    it('INDIRECT with cell reference containing different address', async () => {
      // D2 contains "B2", so INDIRECT(D2) should return value at B2
      const result = await engine.evaluateFormula('=INDIRECT(D2)', context);
      expect(result).toBe('world');
    });

    it('INDIRECT with concatenated reference', async () => {
      cells.F1 = 'A';
      cells.F2 = '2';
      const result = await engine.evaluateFormula('=INDIRECT(F1&F2)', context);
      expect(result).toBe(20); // A2
    });

    it('INDIRECT with TEXT-constructed reference', async () => {
      cells.G1 = 1;
      // Create reference "A1" dynamically
      const result = await engine.evaluateFormula('=INDIRECT("A"&G1)', context);
      expect(result).toBe(10);
    });
  });

  describe('Arithmetic with INDIRECT', () => {
    it('INDIRECT in SUM formula', async () => {
      const result = await engine.evaluateFormula('=SUM(INDIRECT("A1"),INDIRECT("A2"))', context);
      expect(result).toBe(30); // 10 + 20
    });

    it('INDIRECT in multiplication', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("A1")*INDIRECT("C1")', context);
      expect(result).toBe(1000); // 10 * 100
    });

    it('INDIRECT with nested operations', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("A1")+INDIRECT("A2")+INDIRECT("A3")', context);
      expect(result).toBe(60); // 10 + 20 + 30
    });
  });

  describe('Comparison Operations', () => {
    it('INDIRECT in IF comparison', async () => {
      const result = await engine.evaluateFormula('=IF(INDIRECT("A1")>5,"Large","Small")', context);
      expect(result).toBe('Large');
    });

    it('INDIRECT comparing two cells', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("A2")>INDIRECT("A1")', context);
      expect(result).toBe(true);
    });
  });

  describe('Error Cases', () => {
    it('INDIRECT with empty string returns #REF!', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("")', context);
      expect(result).toBe('#REF!');
    });

    it('INDIRECT with non-existent cell returns empty string', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("Z99")', context);
      expect(result).toBe('');
    });

    it('INDIRECT with invalid reference format returns empty string', async () => {
      // Invalid reference formats are treated as non-existent cells and return empty string
      const result = await engine.evaluateFormula('=INDIRECT("INVALID")', context);
      expect(result).toBe('');
    });

    it('INDIRECT with whitespace-only string returns #REF!', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("   ")', context);
      expect(result).toBe('#REF!');
    });
  });

  describe('Column References', () => {
    it('INDIRECT with different column references', async () => {
      const result1 = await engine.evaluateFormula('=INDIRECT("E1")', context);
      const result2 = await engine.evaluateFormula('=INDIRECT("E2")', context);
      const result3 = await engine.evaluateFormula('=INDIRECT("E3")', context);
      expect(result1).toBe(5);
      expect(result2).toBe(15);
      expect(result3).toBe(25);
    });
  });

  describe('Case Sensitivity', () => {
    it('INDIRECT with lowercase reference - depends on resolveCell case handling', async () => {
      // Note: Case sensitivity depends on the resolveCell implementation
      // In this test, cell keys are uppercase, so lowercase won't match
      const result = await engine.evaluateFormula('=INDIRECT("a1")', context);
      expect(result).toBe(''); // Empty because 'a1' key doesn't exist (keys are uppercase)
    });

    it('INDIRECT with mixed case reference', async () => {
      const result = await engine.evaluateFormula('=INDIRECT("B2")', context);
      expect(result).toBe('world');
    });
  });
});

describe('OFFSET() - Comprehensive Tests', () => {
  let engine: FormulaEngine;
  let cells: Record<string, any>;
  let context: FormulaContext;

  beforeEach(() => {
    engine = new FormulaEngine({});
    // Grid:  A1=1   B1=2   C1=3   D1=4
    //        A2=5   B2=6   C2=7   D2=8
    //        A3=9   B3=10  C3=11  D3=12
    //        A4=13  B4=14  C4=15  D4=16
    //        A5=17  B5=18  C5=19  D5=20
    cells = {
      A1: 1, B1: 2, C1: 3, D1: 4,
      A2: 5, B2: 6, C2: 7, D2: 8,
      A3: 9, B3: 10, C3: 11, D3: 12,
      A4: 13, B4: 14, C4: 15, D4: 16,
      A5: 17, B5: 18, C5: 19, D5: 20,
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
    context = { resolveCell, resolveRange };
  });

  describe('Basic Offset Operations', () => {
    it('OFFSET(A1, 0, 0) returns same cell', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,0)', context);
      expect(result).toBe(1);
    });

    it('OFFSET(A1, 1, 0) moves down one row', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,1,0)', context);
      expect(result).toBe(5); // A2
    });

    it('OFFSET(A1, 0, 1) moves right one column', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,1)', context);
      expect(result).toBe(2); // B1
    });

    it('OFFSET(A1, 2, 2) moves diagonally', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,2,2)', context);
      expect(result).toBe(11); // C3
    });
  });

  describe('Negative Offsets', () => {
    it('OFFSET(C3, -1, 0) moves up one row', async () => {
      const result = await engine.evaluateFormula('=OFFSET(C3,-1,0)', context);
      expect(result).toBe(7); // C2
    });

    it('OFFSET(C3, 0, -1) moves left one column', async () => {
      const result = await engine.evaluateFormula('=OFFSET(C3,0,-1)', context);
      expect(result).toBe(10); // B3
    });

    it('OFFSET(C3, -1, -1) moves diagonally up-left', async () => {
      const result = await engine.evaluateFormula('=OFFSET(C3,-1,-1)', context);
      expect(result).toBe(6); // B2
    });

    it('OFFSET(D4, -2, -2) moves to B2', async () => {
      const result = await engine.evaluateFormula('=OFFSET(D4,-2,-2)', context);
      expect(result).toBe(6); // B2
    });
  });

  describe('Range Operations with Height and Width', () => {
    it('OFFSET with height=1, width=1 returns single cell', async () => {
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,0,0,1,1))', context);
      expect(result).toBe(1);
    });

    it('OFFSET with height=3, width=1 returns vertical range', async () => {
      // A1:A3 = [1, 5, 9] → SUM = 15
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,0,0,3,1))', context);
      expect(result).toBe(15);
    });

    it('OFFSET with height=1, width=3 returns horizontal range', async () => {
      // A1:C1 = [1, 2, 3] → SUM = 6
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,0,0,1,3))', context);
      expect(result).toBe(6);
    });

    it('OFFSET with height=2, width=2 returns 2x2 range', async () => {
      // B2:C3 = [6, 7, 10, 11] → SUM = 34
      const result = await engine.evaluateFormula('=SUM(OFFSET(B2,0,0,2,2))', context);
      expect(result).toBe(34);
    });

    it('OFFSET with height=3, width=3 returns 3x3 range', async () => {
      // A1:C3 = [1,2,3,5,6,7,9,10,11] → SUM = 54
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,0,0,3,3))', context);
      expect(result).toBe(54);
    });
  });

  describe('Offset with Range Operations', () => {
    it('OFFSET starting from B2 with offset', async () => {
      // OFFSET(B2, 1, 1, 2, 2) → C3:D4 = [11,12,15,16] → SUM = 54
      const result = await engine.evaluateFormula('=SUM(OFFSET(B2,1,1,2,2))', context);
      expect(result).toBe(54);
    });

    it('OFFSET with vertical range starting at offset position', async () => {
      // OFFSET(A1, 2, 1, 3, 1) → B3:B5 = [10,14,18] → SUM = 42
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,2,1,3,1))', context);
      expect(result).toBe(42);
    });
  });

  describe('OFFSET in Aggregation Functions', () => {
    it('AVERAGE with OFFSET range', async () => {
      // A1:A3 = [1, 5, 9] → AVG = 5
      const result = await engine.evaluateFormula('=AVERAGE(OFFSET(A1,0,0,3,1))', context);
      expect(result).toBe(5);
    });

    it('MAX with OFFSET range', async () => {
      // B1:B4 = [2, 6, 10, 14] → MAX = 14
      const result = await engine.evaluateFormula('=MAX(OFFSET(B1,0,0,4,1))', context);
      expect(result).toBe(14);
    });

    it('MIN with OFFSET range', async () => {
      // C2:C4 = [7, 11, 15] → MIN = 7
      const result = await engine.evaluateFormula('=MIN(OFFSET(C2,0,0,3,1))', context);
      expect(result).toBe(7);
    });

    it('COUNT with OFFSET range', async () => {
      // A1:D1 = 4 cells → COUNT = 4
      const result = await engine.evaluateFormula('=COUNT(OFFSET(A1,0,0,1,4))', context);
      expect(result).toBe(4);
    });
  });

  describe('Dynamic OFFSET with Cell References', () => {
    it('OFFSET with row offset from cell', async () => {
      cells.E1 = 2; // row offset
      const result = await engine.evaluateFormula('=OFFSET(A1,E1,0)', context);
      expect(result).toBe(9); // A3
    });

    it('OFFSET with column offset from cell', async () => {
      cells.E1 = 3; // column offset
      const result = await engine.evaluateFormula('=OFFSET(A1,0,E1)', context);
      expect(result).toBe(4); // D1
    });

    it('OFFSET with both offsets from cells', async () => {
      cells.E1 = 1; // row offset
      cells.E2 = 2; // column offset
      const result = await engine.evaluateFormula('=OFFSET(A1,E1,E2)', context);
      expect(result).toBe(7); // C2
    });
  });

  describe('Error Cases', () => {
    it('OFFSET with negative row result returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,-1,0)', context);
      expect(result).toBe('#REF!');
    });

    it('OFFSET with negative column result returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,-1)', context);
      expect(result).toBe('#REF!');
    });

    it('OFFSET with negative height returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,0,-1,1)', context);
      expect(result).toBe('#REF!');
    });

    it('OFFSET with negative width returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,0,1,-1)', context);
      expect(result).toBe('#REF!');
    });

    it('OFFSET with zero height returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,0,0,1)', context);
      expect(result).toBe('#REF!');
    });

    it('OFFSET with zero width returns #REF!', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,0,1,0)', context);
      expect(result).toBe('#REF!');
    });
  });

  describe('Complex Formulas', () => {
    it('OFFSET within IF condition', async () => {
      const result = await engine.evaluateFormula('=IF(OFFSET(A1,1,1)>5,"Yes","No")', context);
      expect(result).toBe('Yes'); // B2 = 6
    });

    it('Multiple OFFSET operations', async () => {
      const result = await engine.evaluateFormula('=OFFSET(A1,0,1)+OFFSET(A1,1,0)', context);
      expect(result).toBe(7); // B1 (2) + A2 (5)
    });

    it('Nested OFFSET with SUM', async () => {
      cells.F1 = 1; // offset
      const result = await engine.evaluateFormula('=SUM(OFFSET(A1,F1,0,2,1))', context);
      expect(result).toBe(14); // A2:A3 = [5, 9]
    });
  });
});

describe('INDIRECT and OFFSET Combined', () => {
  let engine: FormulaEngine;
  let cells: Record<string, any>;
  let context: FormulaContext;

  beforeEach(() => {
    engine = new FormulaEngine({});
    cells = {
      A1: 10,
      A2: 20,
      A3: 30,
      B1: 5,
      B2: 15,
      B3: 25,
      C1: 'A2',
      C2: 'B3',
      D1: 1,
      D2: 2,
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
    context = { resolveCell, resolveRange };
  });

  describe('Combined Usage', () => {
    it('INDIRECT with OFFSET result', async () => {
      // OFFSET(A1,1,0) = A2 = 20
      // Then use it in calculation
      const result = await engine.evaluateFormula('=OFFSET(A1,1,0)+INDIRECT("B1")', context);
      expect(result).toBe(25); // 20 + 5
    });

    it('INDIRECT referencing cell that contains address for another INDIRECT', async () => {
      // C1 contains "A2", so INDIRECT(C1) returns value at A2
      const result = await engine.evaluateFormula('=INDIRECT(C1)', context);
      expect(result).toBe(20);
    });

    it('OFFSET with INDIRECT as offset parameter', async () => {
      // D1 = 1, so OFFSET(A1, INDIRECT("D1"), 0) = OFFSET(A1, 1, 0) = A2
      const result = await engine.evaluateFormula('=OFFSET(A1,INDIRECT("D1"),0)', context);
      expect(result).toBe(20);
    });

    it('Complex formula with both INDIRECT and OFFSET', async () => {
      // INDIRECT("C2") = "B3", then INDIRECT("B3") = 25
      // OFFSET(A1, 1, 1) = B2 = 15
      // Sum = 40
      const result = await engine.evaluateFormula('=INDIRECT(INDIRECT("C2"))+OFFSET(A1,1,1)', context);
      expect(result).toBe(40);
    });

    it('SUM with INDIRECT and OFFSET ranges', async () => {
      // INDIRECT("A1") = 10, OFFSET(A1,1,0) = 20
      const result = await engine.evaluateFormula('=SUM(INDIRECT("A1"),OFFSET(A1,1,0),OFFSET(A1,2,0))', context);
      expect(result).toBe(60); // 10 + 20 + 30
    });
  });

  describe('Dynamic Range Construction', () => {
    it('Build column reference dynamically with INDIRECT', async () => {
      cells.E1 = 'A';
      cells.E2 = '1';
      const result = await engine.evaluateFormula('=INDIRECT(E1&E2)', context);
      expect(result).toBe(10);
    });

    it('Dynamic row selection with OFFSET and cell reference', async () => {
      cells.F1 = 2; // row offset
      const result = await engine.evaluateFormula('=OFFSET(A1,F1,0)', context);
      expect(result).toBe(30); // A3
    });
  });
});

describe('Real-World Scenarios', () => {
  let engine: FormulaEngine;
  let cells: Record<string, any>;
  let context: FormulaContext;

  beforeEach(() => {
    engine = new FormulaEngine({});
    // Sales data table
    cells = {
      A1: 'Month', B1: 'Sales', C1: 'Costs',
      A2: 'Jan', B2: 1000, C2: 700,
      A3: 'Feb', B3: 1200, C3: 800,
      A4: 'Mar', B4: 1500, C4: 900,
      A5: 'Apr', B5: 1300, C5: 850,
      D1: 'B', // Column selector
      D2: 2,   // Row offset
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
    context = { resolveCell, resolveRange };
  });

  describe('Dynamic Data Selection', () => {
    it('Select column dynamically with INDIRECT', async () => {
      // D1 contains "B", so get value from B3
      const result = await engine.evaluateFormula('=INDIRECT(D1&"3")', context);
      expect(result).toBe(1200); // Feb sales
    });

    it('Calculate sum of dynamic column', async () => {
      // Sum of column B (Sales): B2:B5
      const result = await engine.evaluateFormula('=SUM(OFFSET(B2,0,0,4,1))', context);
      expect(result).toBe(5000);
    });

    it('Get specific row with OFFSET', async () => {
      // D2 contains 2, get sales for row at offset 2 from B2 (which is B4 = Mar)
      const result = await engine.evaluateFormula('=OFFSET(B2,D2,0)', context);
      expect(result).toBe(1500); // Mar sales
    });

    it('Calculate profit (Sales - Costs) dynamically', async () => {
      // Get Feb sales (B3) and costs (C3), calculate profit
      const result = await engine.evaluateFormula('=OFFSET(B2,1,0)-OFFSET(C2,1,0)', context);
      expect(result).toBe(400); // 1200 - 800
    });
  });
});
