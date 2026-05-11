// pivot-table.test.ts — Unit tests for PivotEngine and PivotTableManager.

import { describe, it, expect, beforeEach } from 'vitest';
import { CellStore } from '../../src/spreadsheet/data/CellStore';
import { computePivot, readSourceData } from '../../src/spreadsheet/data/PivotEngine';
import { PivotTableManager, createDefaultPivot } from '../../src/spreadsheet/data/PivotTableManager';
import type { PivotTable } from '../../src/spreadsheet/types';

// ── Helpers ───────────────────────────────────────────────────────────────────

/**
 * Build a CellStore from a 2-D array (row-first, 1-based internally).
 * The first row is treated as headers.
 */
function buildStore(sheetName: string, data: (string | number)[][]): CellStore {
  const store = new CellStore(sheetName);
  data.forEach((row, ri) => {
    row.forEach((val, ci) => {
      store.set(ri + 1, ci + 1, val);
    });
  });
  return store;
}

/**
 * Source data used across several tests:
 *   Region  | Product | Quarter | Sales
 *   East    | Apples  | Q1      | 100
 *   West    | Bananas | Q1      | 200
 *   East    | Apples  | Q2      | 150
 *   West    | Apples  | Q2      | 120
 *   East    | Bananas | Q1      | 80
 */
const SAMPLE_DATA = [
  ['Region', 'Product', 'Quarter', 'Sales'],
  ['East',   'Apples',  'Q1',      100],
  ['West',   'Bananas', 'Q1',      200],
  ['East',   'Apples',  'Q2',      150],
  ['West',   'Apples',  'Q2',      120],
  ['East',   'Bananas', 'Q1',       80],
];

function makePivot(overrides: Partial<PivotTable> = {}): PivotTable {
  return createDefaultPivot({
    sourceRef:   'sheet1!A1:D6',
    targetSheet: 'sheet1',
    ...overrides,
  });
}

// ── readSourceData ────────────────────────────────────────────────────────────

describe('readSourceData', () => {
  let stores: Map<string, CellStore>;

  beforeEach(() => {
    const store = buildStore('sheet1', SAMPLE_DATA);
    stores = new Map([['sheet1', store]]);
  });

  it('reads headers from the first row', () => {
    const result = readSourceData(stores, 'sheet1!A1:D6');
    expect(result).not.toBeNull();
    expect(result!.headers).toEqual(['Region', 'Product', 'Quarter', 'Sales']);
  });

  it('reads the correct number of data rows', () => {
    const result = readSourceData(stores, 'sheet1!A1:D6');
    expect(result!.rows).toHaveLength(5);
  });

  it('returns null for an invalid range', () => {
    const result = readSourceData(stores, 'sheet1!A1');   // no colon
    expect(result).toBeNull();
  });

  it('returns null when sheet is missing', () => {
    const result = readSourceData(stores, 'NoSuchSheet!A1:D6');
    expect(result).toBeNull();
  });
});

// ── computePivot – basic sum ──────────────────────────────────────────────────

describe('computePivot – sum', () => {
  let stores: Map<string, CellStore>;

  beforeEach(() => {
    stores = new Map([['sheet1', buildStore('sheet1', SAMPLE_DATA)]]);
  });

  it('sums values grouped by a single row field', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
    });

    const result = computePivot(pivot, stores);
    expect(result).not.toBeNull();

    // East: 100 + 150 + 80 = 330
    // West: 200 + 120 = 320
    const eastRow = result!.rowHeaders.findIndex((h) => h[0] === 'East');
    const westRow = result!.rowHeaders.findIndex((h) => h[0] === 'West');
    expect(result!.cells[eastRow][0]).toBe(330);
    expect(result!.cells[westRow][0]).toBe(320);
  });

  it('produces correct grand totals', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
    });

    const result = computePivot(pivot, stores)!;
    const grandTotal = result.cells.reduce((acc, row) => acc + (row[0] as number), 0);
    expect(grandTotal).toBe(650); // 100+200+150+120+80
  });

  it('sums with two row fields', () => {
    const pivot = makePivot({
      rowFields: [
        { fieldIndex: 0, name: 'Region' },
        { fieldIndex: 1, name: 'Product' },
      ],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
    });

    const result = computePivot(pivot, stores)!;

    // East + Apples = 100 + 150 = 250
    const eastAppleRow = result.rowHeaders.findIndex(
      (h) => h[0] === 'East' && h[1] === 'Apples',
    );
    expect(result.cells[eastAppleRow][0]).toBe(250);
  });

  it('sums with a column field', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [{ fieldIndex: 2, name: 'Quarter' }],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
    });

    const result = computePivot(pivot, stores)!;

    // Row = East; Col = Q1 → 100 + 80 = 180
    const eastRow = result.rowHeaders.findIndex((h) => h[0] === 'East');
    const q1Col   = result.colHeaders.findIndex((h) => h[0] === 'Q1');
    expect(result.cells[eastRow][q1Col]).toBe(180);
  });
});

// ── computePivot – aggregations ───────────────────────────────────────────────

describe('computePivot – aggregations', () => {
  let stores: Map<string, CellStore>;

  beforeEach(() => {
    stores = new Map([['sheet1', buildStore('sheet1', SAMPLE_DATA)]]);
  });

  it('counts rows correctly', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'count' }],
    });

    const result = computePivot(pivot, stores)!;
    const eastRow = result.rowHeaders.findIndex((h) => h[0] === 'East');
    const westRow = result.rowHeaders.findIndex((h) => h[0] === 'West');
    expect(result.cells[eastRow][0]).toBe(3);
    expect(result.cells[westRow][0]).toBe(2);
  });

  it('computes average correctly', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'average' }],
    });

    const result = computePivot(pivot, stores)!;
    const eastRow = result.rowHeaders.findIndex((h) => h[0] === 'East');
    // East total = 330, count = 3 → avg = 110
    expect(result.cells[eastRow][0]).toBeCloseTo(110);
  });

  it('computes min/max correctly', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [
        { fieldIndex: 3, name: 'Sales', aggregation: 'min' },
        { fieldIndex: 3, name: 'Sales', aggregation: 'max' },
      ],
    });

    const result = computePivot(pivot, stores)!;
    const eastRow = result.rowHeaders.findIndex((h) => h[0] === 'East');
    // East values: 100, 150, 80 → min=80, max=150
    expect(result.cells[eastRow][0]).toBe(80);
    expect(result.cells[eastRow][1]).toBe(150);
  });
});

// ── computePivot – filters ────────────────────────────────────────────────────

describe('computePivot – filters', () => {
  let stores: Map<string, CellStore>;

  beforeEach(() => {
    stores = new Map([['sheet1', buildStore('sheet1', SAMPLE_DATA)]]);
  });

  it('filters by a single field value', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
      filterFields: [{ fieldIndex: 1, name: 'Product' }],
      activeFilters: new Map([[1, new Set(['Apples'])]]),
    });

    const result = computePivot(pivot, stores)!;
    // Only Apples rows: East=100+150=250, West=120
    const eastRow = result.rowHeaders.findIndex((h) => h[0] === 'East');
    const westRow = result.rowHeaders.findIndex((h) => h[0] === 'West');
    expect(result.cells[eastRow][0]).toBe(250);
    expect(result.cells[westRow][0]).toBe(120);
  });

  it('returns empty cells when filter excludes all rows', () => {
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      colFields:   [],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
      activeFilters: new Map([[0, new Set<string>()]]),  // empty = nothing allowed
    });

    const result = computePivot(pivot, stores)!;
    expect(result.rowHeaders).toHaveLength(0);
    expect(result.cells).toHaveLength(0);
  });
});

// ── computePivot – edge cases ─────────────────────────────────────────────────

describe('computePivot – edge cases', () => {
  it('returns null when no value fields are specified', () => {
    const stores = new Map([['sheet1', buildStore('sheet1', SAMPLE_DATA)]]);
    const pivot = makePivot({
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      valueFields: [],
    });
    expect(computePivot(pivot, stores)).toBeNull();
  });

  it('handles a source range with no data rows gracefully', () => {
    const headerOnlyData = [['Region', 'Product', 'Quarter', 'Sales']];
    const stores = new Map([['sheet1', buildStore('sheet1', headerOnlyData)]]);
    const pivot = makePivot({
      sourceRef: 'sheet1!A1:D1',
      rowFields:   [{ fieldIndex: 0, name: 'Region' }],
      valueFields: [{ fieldIndex: 3, name: 'Sales', aggregation: 'sum' }],
    });
    const result = computePivot(pivot, stores);
    expect(result).not.toBeNull();
    expect(result!.rowHeaders).toHaveLength(0);
  });
});

// ── PivotTableManager ─────────────────────────────────────────────────────────

describe('PivotTableManager', () => {
  it('adds and retrieves a pivot table', () => {
    const mgr = new PivotTableManager();
    const pivot = createDefaultPivot({ targetSheet: 'Sheet1' });
    mgr.addPivotTable('Sheet1', pivot);
    expect(mgr.getPivotTables('Sheet1')).toHaveLength(1);
  });

  it('updates a pivot table', () => {
    const mgr = new PivotTableManager();
    const pivot = createDefaultPivot({ targetSheet: 'Sheet1' });
    mgr.addPivotTable('Sheet1', pivot);
    mgr.updatePivotTable('Sheet1', pivot.id, { left: 999 });
    expect(mgr.getPivotTables('Sheet1')[0].left).toBe(999);
  });

  it('removes a pivot table', () => {
    const mgr = new PivotTableManager();
    const pivot = createDefaultPivot({ targetSheet: 'Sheet1' });
    mgr.addPivotTable('Sheet1', pivot);
    mgr.removePivotTable('Sheet1', pivot.id);
    expect(mgr.getPivotTables('Sheet1')).toHaveLength(0);
  });

  it('renames a sheet and moves pivot tables', () => {
    const mgr = new PivotTableManager();
    const pivot = createDefaultPivot({ targetSheet: 'OldName' });
    mgr.addPivotTable('OldName', pivot);
    mgr.renameSheet('OldName', 'NewName');
    expect(mgr.getPivotTables('OldName')).toHaveLength(0);
    expect(mgr.getPivotTables('NewName')).toHaveLength(1);
    expect(mgr.getPivotTables('NewName')[0].targetSheet).toBe('NewName');
  });

  it('returns empty array for an unknown sheet', () => {
    const mgr = new PivotTableManager();
    expect(mgr.getPivotTables('Unknown')).toHaveLength(0);
  });

  it('clears all pivot tables for a sheet', () => {
    const mgr = new PivotTableManager();
    mgr.addPivotTable('Sheet1', createDefaultPivot({ targetSheet: 'Sheet1' }));
    mgr.addPivotTable('Sheet1', createDefaultPivot({ targetSheet: 'Sheet1' }));
    mgr.clearSheet('Sheet1');
    expect(mgr.getPivotTables('Sheet1')).toHaveLength(0);
  });
});
