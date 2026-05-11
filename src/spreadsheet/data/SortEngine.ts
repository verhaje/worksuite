// SortEngine.ts — Pure, testable sort logic for a range of CellStore rows.

import type { CellStore, CellData } from './CellStore';

export type SortOrder = 'asc' | 'desc';

export interface SortLevel {
  /** 1-based column index to sort by. */
  col: number;
  order: SortOrder;
}

export interface SortRange {
  /** First data row (1-based, inclusive). If the range has a header row this is the row AFTER it. */
  firstRow: number;
  /** Last data row (1-based, inclusive). */
  lastRow: number;
  /** First column (1-based, inclusive) — used to limit which columns get copied back. */
  firstCol: number;
  /** Last column (1-based, inclusive). */
  lastCol: number;
}

/**
 * One complete snapshot of a row (col → CellData), used for undo.
 */
export type RowSnapshot = Map<number, CellData>;

/**
 * Snapshot of every row in the sort range before sorting.
 * Maps row-index → RowSnapshot.
 */
export type SortSnapshot = Map<number, RowSnapshot>;

/**
 * Result of a sort operation:
 *  - `snapshot` — the state before sorting (for undo)
 *  - `sorted`   — the new row order (each entry is a col→CellData map)
 *                 in the same row index order (firstRow … lastRow)
 */
export interface SortResult {
  snapshot: SortSnapshot;
  sorted: RowSnapshot[];
}

// ─── Comparison helpers ──────────────────────────────────────────────────────

/**
 * Compare two raw cell values in a spreadsheet-natural way:
 *  numbers < text < booleans < errors < empty
 */
function compareValues(a: any, b: any): number {
  const typeRank = (v: any): number => {
    if (v === null || v === undefined || v === '') return 4;
    if (typeof v === 'boolean') return 2;
    if (typeof v === 'number') return 0;
    const s = String(v);
    if (s.startsWith('#') && s.endsWith('!')) return 3; // error
    const n = Number(s);
    if (!Number.isNaN(n) && s.trim() !== '') return 0; // numeric string
    return 1; // text
  };

  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra - rb;

  // Same type bucket
  if (ra === 4) return 0; // both empty
  if (ra === 0) {
    const na = typeof a === 'number' ? a : Number(a);
    const nb = typeof b === 'number' ? b : Number(b);
    return na < nb ? -1 : na > nb ? 1 : 0;
  }
  if (ra === 2) {
    // boolean: false < true
    return (a ? 1 : 0) - (b ? 1 : 0);
  }
  // text or error
  return String(a).localeCompare(String(b), undefined, { sensitivity: 'base' });
}

// ─── Main export ─────────────────────────────────────────────────────────────

export class SortEngine {
  /**
   * Sort a range of rows in a CellStore according to one or more sort levels.
   *
   * The sort is stable (preserves original order for equal rows).
   * The store is mutated in place. Returns a `SortResult` containing
   * both the pre-sort snapshot (for undo) and the sorted row data.
   *
   * @param store   The CellStore to sort.
   * @param range   The row/col bounds for the sort.
   * @param levels  Up to 3 sort levels (primary → secondary → …).
   */
  static sort(store: CellStore, range: SortRange, levels: SortLevel[]): SortResult {
    if (levels.length === 0) throw new Error('At least one sort level is required.');
    if (range.firstRow > range.lastRow) throw new Error('firstRow must be ≤ lastRow.');

    // 1. Snapshot + extract rows
    const snapshot: SortSnapshot = new Map();
    const rows: RowSnapshot[] = [];

    for (let r = range.firstRow; r <= range.lastRow; r++) {
      const snap = SortEngine.snapshotRow(store, r, range.firstCol, range.lastCol);
      snapshot.set(r, snap);
      rows.push(snap);
    }

    // 2. Sort (stable — Array.prototype.sort is stable in V8 ES2019+)
    rows.sort((a, b) => {
      for (const level of levels) {
        const va = a.get(level.col)?.value ?? '';
        const vb = b.get(level.col)?.value ?? '';
        const cmp = compareValues(va, vb);
        if (cmp !== 0) return level.order === 'asc' ? cmp : -cmp;
      }
      return 0;
    });

    // 3. Write sorted rows back into the store
    for (let i = 0; i < rows.length; i++) {
      const targetRow = range.firstRow + i;
      SortEngine.writeRow(store, targetRow, range.firstCol, range.lastCol, rows[i]);
    }

    return { snapshot, sorted: rows };
  }

  /**
   * Restore the store to its pre-sort state using a `SortSnapshot`.
   */
  static restore(store: CellStore, range: SortRange, snapshot: SortSnapshot): void {
    for (let r = range.firstRow; r <= range.lastRow; r++) {
      const snap = snapshot.get(r);
      if (!snap) continue;
      // Clear the row first so stale columns don't linger
      SortEngine.clearRow(store, r, range.firstCol, range.lastCol);
      store.restoreRow(r, snap);
    }
  }

  // ─── Private helpers ────────────────────────────────────────────────────

  /** Snapshot only columns in [firstCol..lastCol] for a given row. */
  private static snapshotRow(
    store: CellStore,
    row: number,
    firstCol: number,
    lastCol: number,
  ): RowSnapshot {
    const snap: RowSnapshot = new Map();
    for (let c = firstCol; c <= lastCol; c++) {
      const data = store.get(row, c);
      if (data) snap.set(c, { ...data });
    }
    return snap;
  }

  /** Write a RowSnapshot into the store at the given row. */
  private static writeRow(
    store: CellStore,
    row: number,
    firstCol: number,
    lastCol: number,
    snap: RowSnapshot,
  ): void {
    SortEngine.clearRow(store, row, firstCol, lastCol);
    snap.forEach((data, col) => {
      if (col < firstCol || col > lastCol) return;
      if (data.formula) {
        store.setFormula(row, col, data.formula, data.value);
      } else if (data.value !== null && data.value !== undefined && data.value !== '') {
        const raw = typeof data.value === 'string' ? data.value
          : typeof data.value === 'number' ? data.value
          : typeof data.value === 'boolean' ? data.value
          : String(data.value);
        store.set(row, col, raw as string | number | boolean, {
          styleIndex: data.styleIndex,
          numberFormat: data.numberFormat,
        });
      }
    });
  }

  /** Remove all cells in [firstCol..lastCol] for a given row. */
  private static clearRow(
    store: CellStore,
    row: number,
    firstCol: number,
    lastCol: number,
  ): void {
    for (let c = firstCol; c <= lastCol; c++) {
      store.delete(row, c);
    }
  }
}
