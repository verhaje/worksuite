// @vitest-environment jsdom

/**
 * Tests for circular reference prevention in formulas and conditional formatting.
 */

import { describe, it, expect, beforeEach } from 'vitest';
import { DependencyGraph } from '../../src/spreadsheet/data/DependencyGraph';
import { CellStore } from '../../src/spreadsheet/data/CellStore';
import { RecalcEngine } from '../../src/spreadsheet/data/RecalcEngine';
import { ConditionalFormatting } from '../../src/spreadsheet/renderer/ConditionalFormatting';
import { createFormulaEngine } from '../../src/spreadsheet/formula/FormulaEngine';
import { ERRORS } from '../../src/spreadsheet/formula/Errors';
import type { IFormulaEngine, CfRule, CfEntry, CellRef, StyleResult } from '../../src/spreadsheet/types';

// ---------------------------------------------------------------------------
// DependencyGraph.wouldCreateCycle
// ---------------------------------------------------------------------------

describe('DependencyGraph.wouldCreateCycle', () => {
  let graph: DependencyGraph;

  beforeEach(() => {
    graph = new DependencyGraph();
  });

  it('returns true for direct self-reference (A1 = A1)', () => {
    expect(graph.wouldCreateCycle('Sheet1', 1, 1, 'A1')).toBe(true);
  });

  it('returns true for two-cell cycle (A1 = B1, then B1 = A1)', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'B1'); // A1 depends on B1
    expect(graph.wouldCreateCycle('Sheet1', 1, 2, 'A1')).toBe(true); // B1 → A1 would cycle
  });

  it('returns true for transitive cycle (A1→B1→C1, then C1→A1)', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'B1'); // A1 depends on B1
    graph.setFormulaDependencies('Sheet1', 1, 2, 'C1'); // B1 depends on C1
    expect(graph.wouldCreateCycle('Sheet1', 1, 3, 'A1')).toBe(true); // C1 → A1 would cycle
  });

  it('returns false for non-circular dependency', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'B1'); // A1 depends on B1
    expect(graph.wouldCreateCycle('Sheet1', 1, 3, 'B1')).toBe(false); // C1 → B1 is fine
  });

  it('returns false when there are no existing dependencies', () => {
    expect(graph.wouldCreateCycle('Sheet1', 1, 1, 'B1+C1')).toBe(false);
  });

  it('returns true for cross-sheet circular reference', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'Sheet2!A1'); // Sheet1!A1 → Sheet2!A1
    expect(graph.wouldCreateCycle('Sheet2', 1, 1, 'Sheet1!A1')).toBe(true);
  });

  it('returns false for cross-sheet non-circular reference', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'Sheet2!A1');
    expect(graph.wouldCreateCycle('Sheet2', 1, 1, 'B1')).toBe(false);
  });

  it('detects cycle through range references', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'SUM(B1:B3)'); // A1 depends on B1,B2,B3
    expect(graph.wouldCreateCycle('Sheet1', 1, 2, 'A1')).toBe(true); // B1 → A1 cycles
  });

  it('returns false for empty formula', () => {
    expect(graph.wouldCreateCycle('Sheet1', 1, 1, '')).toBe(false);
  });

  it('returns false for formula with only literal values', () => {
    expect(graph.wouldCreateCycle('Sheet1', 1, 1, '1+2+3')).toBe(false);
  });

  it('detects longer chain cycle (A→B→C→D→A)', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'B1'); // A1 → B1
    graph.setFormulaDependencies('Sheet1', 1, 2, 'C1'); // B1 → C1
    graph.setFormulaDependencies('Sheet1', 1, 3, 'D1'); // C1 → D1
    expect(graph.wouldCreateCycle('Sheet1', 1, 4, 'A1')).toBe(true); // D1 → A1 cycles
  });

  it('allows re-setting a formula on a cell already in a chain', () => {
    graph.setFormulaDependencies('Sheet1', 1, 1, 'B1'); // A1 → B1
    graph.setFormulaDependencies('Sheet1', 1, 2, 'C1'); // B1 → C1
    // Changing A1 formula to reference C1 is fine (no cycle: A1→C1)
    expect(graph.wouldCreateCycle('Sheet1', 1, 1, 'C1')).toBe(false);
  });
});

// ---------------------------------------------------------------------------
// RecalcEngine.setCellFormula — circular reference rejection
// ---------------------------------------------------------------------------

describe('RecalcEngine circular reference rejection', () => {
  let store: CellStore;
  let graph: DependencyGraph;
  let engine: IFormulaEngine;
  let recalc: RecalcEngine;
  let cellStores: Map<string, CellStore>;
  let updatedCells: Array<{ sheet: string; row: number; col: number; value: any }>;

  beforeEach(() => {
    store = new CellStore('Sheet1');
    graph = new DependencyGraph();
    engine = createFormulaEngine({});
    cellStores = new Map([['Sheet1', store]]);
    updatedCells = [];

    recalc = new RecalcEngine({
      cellStores,
      graph,
      formulaEngine: engine,
      sharedStrings: [],
      onCellUpdated: (sheet, row, col, value) => {
        updatedCells.push({ sheet, row, col, value });
      },
    });
  });

  it('returns #CYCLE! for direct self-reference', async () => {
    const result = await recalc.setCellFormula('Sheet1', 1, 1, '=A1');
    expect(result).toBe(ERRORS.CYCLE);
  });

  it('returns #CYCLE! for two-cell circular formula', async () => {
    store.load(1, 1, 10, null);
    store.load(1, 2, 20, null);

    // A1 = B1
    await recalc.setCellFormula('Sheet1', 1, 1, '=B1');
    // Now B1 = A1 should be rejected
    const result = await recalc.setCellFormula('Sheet1', 1, 2, '=A1');
    expect(result).toBe(ERRORS.CYCLE);
  });

  it('notifies the cell update callback with #CYCLE!', async () => {
    store.load(1, 1, 10, null);
    store.load(1, 2, 20, null);
    await recalc.setCellFormula('Sheet1', 1, 1, '=B1');

    updatedCells = [];
    await recalc.setCellFormula('Sheet1', 1, 2, '=A1');

    const cycleUpdate = updatedCells.find(c => c.row === 1 && c.col === 2);
    expect(cycleUpdate?.value).toBe(ERRORS.CYCLE);
  });

  it('allows non-circular formulas after a cycle rejection', async () => {
    store.load(1, 1, 10, null);
    store.load(1, 2, 20, null);
    await recalc.setCellFormula('Sheet1', 1, 1, '=B1');

    // This should be rejected
    await recalc.setCellFormula('Sheet1', 1, 2, '=A1');

    // But C1 = A1 + B1 should be fine
    const result = await recalc.setCellFormula('Sheet1', 1, 3, '=A1+B1');
    expect(result).not.toBe(ERRORS.CYCLE);
  });

  it('rejects transitive circular formulas', async () => {
    store.load(1, 1, 0, null);
    store.load(1, 2, 0, null);
    store.load(1, 3, 0, null);

    await recalc.setCellFormula('Sheet1', 1, 1, '=B1');  // A1 → B1
    await recalc.setCellFormula('Sheet1', 1, 2, '=C1');  // B1 → C1

    // C1 → A1 creates A1→B1→C1→A1 cycle
    const result = await recalc.setCellFormula('Sheet1', 1, 3, '=A1');
    expect(result).toBe(ERRORS.CYCLE);
  });
});

// ---------------------------------------------------------------------------
// ConditionalFormatting — circular evaluation guard
// ---------------------------------------------------------------------------

describe('ConditionalFormatting circular evaluation guard', () => {
  it('does not hang on self-referencing CF formula', async () => {
    const formulaEngine = createFormulaEngine({});
    const emptyStyles: StyleResult = {
      fonts: [],
      cellXfs: [],
      fills: [],
      borders: [],
      dxfs: [],
      cellStyleXfs: [],
      themeColors: {},
    };

    // Create a CF evaluator whose evaluateCellByRef calls back to evaluate
    // conditional formatting — simulating a circular dependency.
    let cfEvaluator: ConditionalFormatting;
    const evaluateCellByRef = async (ref: string): Promise<any> => {
      // Simulate evaluating the cell triggers CF re-evaluation on the same cell
      const anchor: CellRef = { row: 1, col: 1 };
      const rule: CfRule = {
        type: 'expression',
        operator: null,
        formula: 'A1>0',
        formula1: null,
        formula2: null,
        formulas: ['A1>0'],
        css: { fontWeight: 'bold' },
        priority: 1,
        stopIfTrue: false,
        text: null,
        top: null,
        bottom: null,
        percent: null,
        rank: null,
        aboveAverage: null,
        equalAverage: null,
        colorScale: null,
        dataBar: null,
        iconSet: null,
        order: 0,
        targets: new Map(),
      };
      const entry: CfEntry = { rule, anchor };
      // This would loop infinitely without the guard
      await cfEvaluator.evaluate(entry, 10, 1, 1);
      return 10;
    };

    cfEvaluator = new ConditionalFormatting(
      emptyStyles,
      evaluateCellByRef,
      formulaEngine,
      [],
      null,
    );

    const anchor: CellRef = { row: 1, col: 1 };
    const rule: CfRule = {
      type: 'expression',
      operator: null,
      formula: 'A1>0',
      formula1: null,
      formula2: null,
      formulas: ['A1>0'],
      css: { fontWeight: 'bold' },
      priority: 1,
      stopIfTrue: false,
      text: null,
      top: null,
      bottom: null,
      percent: null,
      rank: null,
      aboveAverage: null,
      equalAverage: null,
      colorScale: null,
      dataBar: null,
      iconSet: null,
      order: 0,
      targets: new Map(),
    };
    const entry: CfEntry = { rule, anchor };

    // Must complete without hanging (timeout guard via vitest)
    const result = await cfEvaluator.evaluate(entry, 10, 1, 1);
    // Either matches or not, but must not loop
    expect(result).toBeDefined();
  }, 5000);

  it('returns matched:false when re-entering the same cell', async () => {
    const formulaEngine = createFormulaEngine({});
    const emptyStyles: StyleResult = {
      fonts: [],
      cellXfs: [],
      fills: [],
      borders: [],
      dxfs: [],
      cellStyleXfs: [],
      themeColors: {},
    };

    let recursiveCallResult: any = null;
    let cfEvaluator: ConditionalFormatting;

    const evaluateCellByRef = async (_ref: string): Promise<any> => {
      // Re-enter CF evaluation for the same cell
      const anchor: CellRef = { row: 2, col: 2 };
      const rule: CfRule = {
        type: 'cellIs',
        operator: 'greaterThan',
        formula: '0',
        formula1: '0',
        formula2: null,
        formulas: ['0'],
        css: { color: 'red' },
        priority: 1,
        stopIfTrue: false,
        text: null,
        top: null,
        bottom: null,
        percent: null,
        rank: null,
        aboveAverage: null,
        equalAverage: null,
        colorScale: null,
        dataBar: null,
        iconSet: null,
        order: 0,
        targets: new Map(),
      };
      const entry: CfEntry = { rule, anchor };
      // Re-evaluate the same cell (row=2, col=2)
      recursiveCallResult = await cfEvaluator.evaluate(entry, 5, 2, 2);
      return 5;
    };

    cfEvaluator = new ConditionalFormatting(
      emptyStyles,
      evaluateCellByRef,
      formulaEngine,
      [],
      null,
    );

    const anchor: CellRef = { row: 2, col: 2 };
    const rule: CfRule = {
      type: 'expression',
      operator: null,
      formula: 'B2>0',
      formula1: null,
      formula2: null,
      formulas: ['B2>0'],
      css: { fontWeight: 'bold' },
      priority: 1,
      stopIfTrue: false,
      text: null,
      top: null,
      bottom: null,
      percent: null,
      rank: null,
      aboveAverage: null,
      equalAverage: null,
      colorScale: null,
      dataBar: null,
      iconSet: null,
      order: 0,
      targets: new Map(),
    };
    const entry: CfEntry = { rule, anchor };

    const result = await cfEvaluator.evaluate(entry, 5, 2, 2);
    expect(result).toBeDefined();
    // The recursive call should have returned { matched: false } due to guard
    expect(recursiveCallResult).toEqual({ matched: false });
  }, 5000);
});
