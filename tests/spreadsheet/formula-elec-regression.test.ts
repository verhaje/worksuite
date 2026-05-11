import { describe, it, expect } from 'vitest';
import { createFormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';

describe('Spreadsheet formula regression: elec.xlsx POWER cube-root branch', () => {
  it('parses IF comparison arguments that start with a cell reference', async () => {
    const engine = createFormulaEngine({});
    const result = await engine.evaluateFormula('=IF(AF3=10,1,2)', {
      resolveCell: async (ref) => (ref === 'AF3' ? 10 : 0),
    });

    expect(result).toBe(1);
  });

  it('evaluates IF/ROUND/POWER with negative cube-root base to a numeric value', async () => {
    const engine = createFormulaEngine({});
    const cellValues: Record<string, number> = {
      AF3: 10,
      J3: 11,
      L3: 11,
      N3: 11,
      P3: 11,
      R3: 11,
      T3: 11,
      V3: 8,
      X3: 8,
      Z3: 8,
      AB3: 8,
      AD3: 8,
    };

    const formula = '=IF(AF3=10,ROUND(POWER((9 - AVERAGE(J3,L3,N3,P3,R3,T3))*(9 - AVERAGE(V3,X3,Z3))*(9 - AVERAGE(AB3,AD3)),1/3),0),9-AF3)';

    const result = await engine.evaluateFormula(formula, {
      resolveCell: async (ref) => cellValues[ref] ?? 0,
    });

    expect(result).toBe(-1);
  });
});
