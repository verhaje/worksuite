// sort-dialog.test.ts — Tests for SortEngine and SortDialog helpers

import { describe, it, expect, beforeEach } from 'vitest';
import { CellStore } from '../../src/spreadsheet/data/CellStore';
import { SortEngine } from '../../src/spreadsheet/data/SortEngine';
import { SortDialog } from '../../src/spreadsheet/ui/SortDialog';
import type { SortRange, SortLevel } from '../../src/spreadsheet/data/SortEngine';

// ─── Helpers ─────────────────────────────────────────────────────────────────

function fillStore(store: CellStore, rows: (string | number | boolean | null)[][]): void {
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      const v = rows[r][c];
      if (v !== null) store.set(r + 1, c + 1, v as string | number | boolean);
    }
  }
}

function readRows(store: CellStore, firstRow: number, lastRow: number, cols: number): any[][] {
  const out: any[][] = [];
  for (let r = firstRow; r <= lastRow; r++) {
    const row: any[] = [];
    for (let c = 1; c <= cols; c++) {
      row.push(store.get(r, c)?.value ?? '');
    }
    out.push(row);
  }
  return out;
}

// ─── SortEngine ──────────────────────────────────────────────────────────────

describe('SortEngine', () => {
  let store: CellStore;

  beforeEach(() => {
    store = new CellStore('Sheet1');
  });

  it('sorts a single column ascending', () => {
    fillStore(store, [
      ['Banana'],
      ['Apple'],
      ['Cherry'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 1 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    expect(readRows(store, 1, 3, 1)).toEqual([['Apple'], ['Banana'], ['Cherry']]);
  });

  it('sorts a single column descending', () => {
    fillStore(store, [
      ['Banana'],
      ['Apple'],
      ['Cherry'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 1 };
    SortEngine.sort(store, range, [{ col: 1, order: 'desc' }]);
    expect(readRows(store, 1, 3, 1)).toEqual([['Cherry'], ['Banana'], ['Apple']]);
  });

  it('sorts numbers numerically (not lexicographically)', () => {
    fillStore(store, [[10], [2], [100], [20]]);
    const range: SortRange = { firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 1 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    expect(readRows(store, 1, 4, 1)).toEqual([[2], [10], [20], [100]]);
  });

  it('sorts numbers descending', () => {
    fillStore(store, [[10], [2], [100], [20]]);
    const range: SortRange = { firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 1 };
    SortEngine.sort(store, range, [{ col: 1, order: 'desc' }]);
    expect(readRows(store, 1, 4, 1)).toEqual([[100], [20], [10], [2]]);
  });

  it('preserves multi-column row integrity during sort', () => {
    fillStore(store, [
      ['Banana', 2],
      ['Apple',  1],
      ['Cherry', 3],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 2 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    expect(readRows(store, 1, 3, 2)).toEqual([
      ['Apple', 1],
      ['Banana', 2],
      ['Cherry', 3],
    ]);
  });

  it('multi-level sort: primary col 2 desc, secondary col 1 asc', () => {
    fillStore(store, [
      ['B', 2],
      ['A', 2],
      ['C', 1],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 2 };
    const levels: SortLevel[] = [
      { col: 2, order: 'desc' },
      { col: 1, order: 'asc' },
    ];
    SortEngine.sort(store, range, levels);
    expect(readRows(store, 1, 3, 2)).toEqual([
      ['A', 2],
      ['B', 2],
      ['C', 1],
    ]);
  });

  it('does not touch the header row when firstRow is 2', () => {
    fillStore(store, [
      ['Name', 'Score'],  // row 1 — header
      ['Zoe',  80],
      ['Ada',  95],
    ]);
    const range: SortRange = { firstRow: 2, lastRow: 3, firstCol: 1, lastCol: 2 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    // Row 1 unchanged
    expect(store.get(1, 1)?.value).toBe('Name');
    expect(store.get(1, 2)?.value).toBe('Score');
    // Data rows sorted
    expect(readRows(store, 2, 3, 2)).toEqual([
      ['Ada', 95],
      ['Zoe', 80],
    ]);
  });

  it('sorts within a scoped column range (only columns 2–3)', () => {
    fillStore(store, [
      [10, 'Z', 30],
      [10, 'A', 10],
      [10, 'M', 20],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 2, lastCol: 3 };
    SortEngine.sort(store, range, [{ col: 2, order: 'asc' }]);
    // Col 1 untouched
    expect(store.get(1, 1)?.value).toBe(10);
    expect(store.get(2, 1)?.value).toBe(10);
    expect(store.get(3, 1)?.value).toBe(10);
    // Cols 2-3 sorted
    expect(readRows(store, 1, 3, 3).map((r) => r.slice(1))).toEqual([
      ['A', 10],
      ['M', 20],
      ['Z', 30],
    ]);
  });

  it('places empty cells at the bottom when sorting ascending', () => {
    fillStore(store, [
      [null, 'C'],  // col 1 empty
      [2,    'B'],
      [null, 'A'],  // col 1 empty
      [1,    'D'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 2 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    const col1 = readRows(store, 1, 4, 2).map((r) => r[0]);
    // Numbers first
    expect(col1[0]).toBe(1);
    expect(col1[1]).toBe(2);
    // Empty cells last (value is '' since they were never set)
    expect(col1[2]).toBe('');
    expect(col1[3]).toBe('');
  });

  it('returns a snapshot matching original row order before sort', () => {
    fillStore(store, [
      ['B'],
      ['A'],
      ['C'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 1 };
    const { snapshot } = SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);

    // Snapshot should have 3 row entries
    expect(snapshot.size).toBe(3);
    // Row 1 snapshot captured 'B' (original first row)
    expect(snapshot.get(1)?.get(1)?.value).toBe('B');
    expect(snapshot.get(2)?.get(1)?.value).toBe('A');
    expect(snapshot.get(3)?.get(1)?.value).toBe('C');
  });

  it('restores original row order from snapshot (undo)', () => {
    fillStore(store, [
      ['B'],
      ['A'],
      ['C'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 1 };
    const { snapshot } = SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    // After sort: A, B, C
    expect(store.get(1, 1)?.value).toBe('A');

    SortEngine.restore(store, range, snapshot);
    // After restore: B, A, C
    expect(readRows(store, 1, 3, 1)).toEqual([['B'], ['A'], ['C']]);
  });

  it('throws when no sort levels are provided', () => {
    fillStore(store, [['A']]);
    const range: SortRange = { firstRow: 1, lastRow: 1, firstCol: 1, lastCol: 1 };
    expect(() => SortEngine.sort(store, range, [])).toThrow();
  });

  it('throws when firstRow > lastRow', () => {
    fillStore(store, [['A']]);
    const range: SortRange = { firstRow: 5, lastRow: 3, firstCol: 1, lastCol: 1 };
    expect(() => SortEngine.sort(store, range, [{ col: 1, order: 'asc' }])).toThrow();
  });

  it('is stable: equal rows preserve original order', () => {
    fillStore(store, [
      ['X', 'first'],
      ['X', 'second'],
      ['X', 'third'],
    ]);
    const range: SortRange = { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 2 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    expect(readRows(store, 1, 3, 2)).toEqual([
      ['X', 'first'],
      ['X', 'second'],
      ['X', 'third'],
    ]);
  });

  it('case-insensitive text sort', () => {
    fillStore(store, [['b'], ['A'], ['c'], ['B'], ['a']]);
    const range: SortRange = { firstRow: 1, lastRow: 5, firstCol: 1, lastCol: 1 };
    SortEngine.sort(store, range, [{ col: 1, order: 'asc' }]);
    const values = readRows(store, 1, 5, 1).map((r) => r[0]);
    // Group: A/a before B/b before c — case insensitive
    const lower = values.map((v: any) => String(v).toLowerCase());
    expect(lower).toEqual(['a', 'a', 'b', 'b', 'c'].sort());
  });
});

// ─── SortDialog static helpers ───────────────────────────────────────────────

describe('SortDialog.buildColumnOptions', () => {
  it('returns empty array for empty store', () => {
    const store = new CellStore('S');
    expect(SortDialog.buildColumnOptions(store)).toEqual([]);
  });

  it('uses letter labels when row 1 is empty', () => {
    const store = new CellStore('S');
    store.set(2, 1, 'data'); // only row 2 has data, row 1 col 1 is empty
    const opts = SortDialog.buildColumnOptions(store);
    expect(opts[0].label).toBe('A');
  });

  it('includes header text when row 1 has string values', () => {
    const store = new CellStore('S');
    store.set(1, 1, 'Name');
    store.set(1, 2, 'Score');
    store.set(2, 1, 'Alice');
    store.set(2, 2, 100);
    const opts = SortDialog.buildColumnOptions(store);
    expect(opts[0].label).toBe('A — Name');
    expect(opts[1].label).toBe('B — Score');
  });
});

describe('SortDialog.deriveSortRange', () => {
  let store: CellStore;

  beforeEach(() => {
    store = new CellStore('S');
    fillStore(store, [
      ['H1', 'H2'],
      ['a',  'x'],
      ['b',  'y'],
    ]);
  });

  it('uses full sheet when no selection', () => {
    const range = SortDialog.deriveSortRange(store, null, false);
    expect(range.firstRow).toBe(1);
    expect(range.lastRow).toBe(3);
  });

  it('skips first row when hasHeader is true (full sheet)', () => {
    const range = SortDialog.deriveSortRange(store, null, true);
    expect(range.firstRow).toBe(2);
    expect(range.lastRow).toBe(3);
  });

  it('uses selection range when multi-cell selected', () => {
    const sel = { startRow: 2, endRow: 3, startCol: 1, endCol: 2 };
    const range = SortDialog.deriveSortRange(store, sel, false);
    expect(range.firstRow).toBe(2);
    expect(range.lastRow).toBe(3);
    expect(range.firstCol).toBe(1);
    expect(range.lastCol).toBe(2);
  });

  it('falls back to full sheet for single-cell selection', () => {
    const sel = { startRow: 2, endRow: 2, startCol: 1, endCol: 1 };
    const range = SortDialog.deriveSortRange(store, sel, false);
    // Single-cell selection → treat as full sheet
    expect(range.firstRow).toBe(1);
    expect(range.lastRow).toBe(3);
  });
});
