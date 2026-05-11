import { describe, it, expect } from 'vitest';
import { FormulaShifter } from '../../src/spreadsheet/renderer/FormulaShifter';

describe('FormulaShifter', () => {
  it('shifts relative refs when filling down', () => {
    const source = 'B1+C1';
    expect(FormulaShifter.shiftFormulaRefs(source, 1, 0)).toBe('B2+C2');
    expect(FormulaShifter.shiftFormulaRefs(source, 2, 0)).toBe('B3+C3');
  });

  it('shifts relative refs when filling right', () => {
    const source = 'B1+C1';
    expect(FormulaShifter.shiftFormulaRefs(source, 0, 1)).toBe('C1+D1');
    expect(FormulaShifter.shiftFormulaRefs(source, 0, 2)).toBe('D1+E1');
  });

  it('keeps sticky row/column parts unchanged', () => {
    const source = '$B1+C$1+$D$5';
    expect(FormulaShifter.shiftFormulaRefs(source, 2, 3)).toBe('$B3+F$1+$D$5');
  });

  it('shifts ranges and sheet-qualified refs', () => {
    const source = "SUM('Data Sheet'!A1:B2,Sheet2!$C1:D$2)";
    expect(FormulaShifter.shiftFormulaRefs(source, 1, 1)).toBe("SUM('Data Sheet'!B2:C3,Sheet2!$C2:E$2)");
  });
});

describe('FormulaShifter – structural row/col shifts', () => {
  describe('shiftFormulaRowInsert', () => {
    it('shifts relative row refs >= atRow up by 1', () => {
      expect(FormulaShifter.shiftFormulaRowInsert('A1+A5', 3)).toBe('A1+A6');
    });
    it('does not shift refs before atRow', () => {
      expect(FormulaShifter.shiftFormulaRowInsert('A2+B2', 3)).toBe('A2+B2');
    });
    it('shifts the atRow ref itself', () => {
      expect(FormulaShifter.shiftFormulaRowInsert('A3', 3)).toBe('A4');
    });
    it('respects absolute row refs', () => {
      expect(FormulaShifter.shiftFormulaRowInsert('A$3+B5', 3)).toBe('A$3+B6');
    });
    it('shifts range endpoints correctly', () => {
      expect(FormulaShifter.shiftFormulaRowInsert('SUM(A2:A6)', 4)).toBe('SUM(A2:A7)');
    });
  });

  describe('shiftFormulaRowDelete', () => {
    it('replaces ref on deleted row with #REF!', () => {
      expect(FormulaShifter.shiftFormulaRowDelete('A3+B4', 3)).toBe('#REF!+B3');
    });
    it('shifts rows below deleted row up by 1', () => {
      expect(FormulaShifter.shiftFormulaRowDelete('A5', 3)).toBe('A4');
    });
    it('does not shift rows above deleted row', () => {
      expect(FormulaShifter.shiftFormulaRowDelete('A1+A2', 3)).toBe('A1+A2');
    });
    it('respects absolute row refs (no shift)', () => {
      expect(FormulaShifter.shiftFormulaRowDelete('A$5+B5', 3)).toBe('A$5+B4');
    });
    it('replaces whole range if start ref is deleted', () => {
      expect(FormulaShifter.shiftFormulaRowDelete('SUM(A3:A6)', 3)).toBe('SUM(#REF!)');
    });
  });

  describe('shiftFormulaColInsert', () => {
    it('shifts cols >= atCol right by 1', () => {
      expect(FormulaShifter.shiftFormulaColInsert('B1+E1', 3)).toBe('B1+F1');
    });
    it('shifts col at atCol itself', () => {
      expect(FormulaShifter.shiftFormulaColInsert('C1', 3)).toBe('D1');
    });
    it('respects absolute col refs', () => {
      expect(FormulaShifter.shiftFormulaColInsert('$C1+D1', 3)).toBe('$C1+E1');
    });
  });

  describe('shiftFormulaColDelete', () => {
    it('replaces deleted col with #REF!', () => {
      expect(FormulaShifter.shiftFormulaColDelete('C1+D1', 3)).toBe('#REF!+C1');
    });
    it('shifts cols to the right of deleted col left by 1', () => {
      expect(FormulaShifter.shiftFormulaColDelete('E1', 3)).toBe('D1');
    });
    it('leaves cols left of deleted col unchanged', () => {
      expect(FormulaShifter.shiftFormulaColDelete('A1+B1', 3)).toBe('A1+B1');
    });
  });
});
