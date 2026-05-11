// CellStore.ts - In-memory cell data model
//
// Stores cell values, formulas, and types for all sheets. Designed to be the
// single source of truth for cell data, replacing XML element lookups after
// initial load. Future-proof: contains enough metadata to reconstruct XLSX
// sheet XML for saving.

import { CellReference } from '../core/CellReference';
import type { CellRef, RichTextRun } from '../types';

// ---- Cell Data Types ----

/**
 * The type of data stored in a cell.
 */
export type CellDataType = 'string' | 'number' | 'boolean' | 'formula' | 'date' | 'error' | 'empty';

/**
 * Represents a single cell's data in memory.
 *
 * Memory optimization notes:
 * - `styleIndex` is stored as number|undefined (was string) — saves ~20 bytes per cell
 * - `dirty` is not stored here; dirty cells are tracked in a separate Set in CellStore
 * - Optional fields (formula, numberFormat) are omitted when not needed
 */
export interface CellData {
  /** The raw value (for formulas, this is the computed result). */
  value: any;
  /** Formula text (without leading '='), null if not a formula cell. */
  formula: string | null;
  /** The type of data. */
  type: CellDataType;
  /** Original style index from the XLSX ('s' attribute on <c>), as a number. */
  styleIndex?: number;
  /** Number format string (e.g. '#,##0.00', 'yyyy-mm-dd') for future XLSX save. */
  numberFormat?: string;
  /** Rich text runs (when cell contains formatted inline/shared-string text). */
  richText?: RichTextRun[];
}

/**
 * CellStore manages all in-memory cell data for a single sheet.
 * Keys follow the project convention: `${row}-${col}` (1-based).
 */
export class CellStore {
  /** sheet name (for cross-sheet refs and save) */
  readonly sheetName: string;

  /** All cell data, keyed by numeric key row*16384+col (1-based). */
  private cells: Map<number, CellData> = new Map();

  /** Track dirty cells separately to avoid a boolean on every CellData. */
  private _dirtyCells: Set<number> = new Set();

  /** Track formula cell keys for fast getFormulaCells() without full scan. */
  private _formulaKeys: Set<number> = new Set();

  /** Track max extents for iteration. */
  private _maxRow = 0;
  private _maxCol = 0;

  // ---- TypedArray compact storage ----
  // After compact() is called, pure numeric cells (no formula, no richText) are
  // migrated out of `cells` into these flat typed arrays.  This reduces the per-cell
  // overhead from ~200 bytes (Map entry + JS object) to ~10 bytes (Float64 + Uint16).
  //
  // Layout: index = (row - 1) * _cCols + (col - 1)  (row-major, 1-based coords)
  // Sentinel values: NaN in _cVals = no numeric cell at this position.
  //                  0xFFFF in _cStyle = no style index.
  private _cVals: Float64Array | null = null;
  private _cStyle: Uint16Array | null = null;
  private _cRows = 0;   // rows dimension of the compact arrays
  private _cCols = 0;   // cols dimension of the compact arrays

  constructor(sheetName: string) {
    this.sheetName = sheetName;
  }

  // ---- TypedArray helpers ----

  /** Row-major flat index into compact arrays (1-based row/col). */
  private _ci(row: number, col: number): number {
    return (row - 1) * this._cCols + (col - 1);
  }

  /** True when (row, col) is within the compact array bounds. */
  private _inCompact(row: number, col: number): boolean {
    return this._cVals !== null && row >= 1 && row <= this._cRows && col >= 1 && col <= this._cCols;
  }

  /**
   * Migrate pure numeric cells from the Map into compact typed arrays.
   * Only applied when the sheet is dense enough to benefit (>= 15% fill).
   * Call once after initial bulk loading completes.
   */
  compact(): void {
    if (this._maxRow === 0 || this._maxCol === 0) return;
    const capacity = this._maxRow * this._maxCol;
    // Only worth compacting for reasonably dense sheets.
    if (this.cells.size < capacity * 0.15) return;

    const cVals = new Float64Array(capacity); // default 0
    const cStyle = new Uint16Array(capacity); // default 0
    cVals.fill(NaN); // NaN = absent
    cStyle.fill(0xFFFF); // 0xFFFF = no style

    const toDelete: number[] = [];
    this.cells.forEach((data, key) => {
      // Only pure numeric cells with no formula / richText qualify.
      if (data.formula !== null) return;
      if (data.richText && data.richText.length > 0) return;
      if (typeof data.value !== 'number') return;
      if (data.type !== 'number') return;
      if (data.numberFormat) return; // keep cells with custom formats in Map for save

      const row = Math.floor(key / 16384);
      const col = key % 16384;
      if (row < 1 || row > this._maxRow || col < 1 || col > this._maxCol) return;

      const idx = (row - 1) * this._maxCol + (col - 1);
      cVals[idx] = data.value;
      if (data.styleIndex !== undefined && data.styleIndex < 0xFFFF) cStyle[idx] = data.styleIndex;
      toDelete.push(key);
    });

    for (const k of toDelete) this.cells.delete(k);
    this._cVals = cVals;
    this._cStyle = cStyle;
    this._cRows = this._maxRow;
    this._cCols = this._maxCol;
  }

  /**
   * Restore all compact-array cells back to the Map.
   * Called before any structural operation (row/col insert/delete) that
   * would invalidate the array indices.
   */
  private _unpackCompact(): void {
    if (this._cVals === null) return;
    for (let r = 1; r <= this._cRows; r++) {
      for (let c = 1; c <= this._cCols; c++) {
        const idx = (r - 1) * this._cCols + (c - 1);
        const v = this._cVals[idx];
        if (!Number.isNaN(v)) {
          const sIdx = this._cStyle![idx];
          this.cells.set(CellReference.cellKeyNum(r, c), {
            value: v,
            formula: null,
            type: 'number',
            styleIndex: sIdx < 0xFFFF ? sIdx : undefined,
          });
        }
      }
    }
    this._cVals = null;
    this._cStyle = null;
    this._cRows = 0;
    this._cCols = 0;
  }

  // ---- Accessors ----

  get maxRow(): number { return this._maxRow; }
  get maxCol(): number { return this._maxCol; }

  /**
   * Get cell data by row-col key.
   */
  getByKey(key: string): CellData | undefined {
    if (this._cVals !== null) {
      const dash = key.indexOf('-');
      const row = parseInt(key.slice(0, dash), 10);
      const col = parseInt(key.slice(dash + 1), 10);
      if (this._inCompact(row, col)) {
        const idx = this._ci(row, col);
        const v = this._cVals[idx];
        if (!Number.isNaN(v)) {
          const sIdx = this._cStyle![idx];
          return { value: v, formula: null, type: 'number', styleIndex: sIdx < 0xFFFF ? sIdx : undefined };
        }
      }
    }
    return this.cells.get(CellReference.cellKeyNum(
      parseInt(key.slice(0, key.indexOf('-')), 10),
      parseInt(key.slice(key.indexOf('-') + 1), 10),
    ));
  }

  /**
   * Get cell data by row and col (1-based).
   */
  get(row: number, col: number): CellData | undefined {
    if (this._inCompact(row, col)) {
      const idx = this._ci(row, col);
      const v = this._cVals![idx];
      if (!Number.isNaN(v)) {
        const sIdx = this._cStyle![idx];
        return { value: v, formula: null, type: 'number', styleIndex: sIdx < 0xFFFF ? sIdx : undefined };
      }
    }
    return this.cells.get(CellReference.cellKeyNum(row, col));
  }

  /**
   * Get cell data by A1-style reference.
   */
  getByRef(a1: string): CellData | undefined {
    const ref = CellReference.parse(a1);
    if (!ref.row || !ref.col) return undefined;
    return this.get(ref.row, ref.col);
  }

  /**
   * Check if a cell exists.
   */
  has(row: number, col: number): boolean {
    if (this._inCompact(row, col)) {
      if (!Number.isNaN(this._cVals![this._ci(row, col)])) return true;
    }
    return this.cells.has(CellReference.cellKeyNum(row, col));
  }

  /**
   * Get the computed value of a cell. Returns '' for missing cells.
   */
  getValue(row: number, col: number): any {
    const cell = this.get(row, col);
    return cell ? cell.value : '';
  }

  /**
   * Get the formula of a cell, or null if it's not a formula cell.
   */
  getFormula(row: number, col: number): string | null {
    const cell = this.get(row, col);
    return cell ? cell.formula : null;
  }

  // ---- Mutators ----

  /**
   * Set a cell's data. Automatically detects formulas (starting with '=').
   * Returns the previous CellData (or undefined) for undo support.
   */
  set(row: number, col: number, input: string | number | boolean, options?: {
    styleIndex?: number;
    numberFormat?: string;
  }): CellData | undefined {
    const key = CellReference.cellKeyNum(row, col);
    // Capture previous value from whichever storage holds it.
    const prev = this.get(row, col);
    this._maxRow = Math.max(this._maxRow, row);
    this._maxCol = Math.max(this._maxCol, col);

    const cellData = CellStore.createCellData(input, options);
    this._dirtyCells.add(key);
    if (cellData.formula) {
      this._formulaKeys.add(key);
      // Formula cells always live in the Map; clear any compact slot.
      if (this._inCompact(row, col)) this._cVals![this._ci(row, col)] = NaN;
      this.cells.set(key, cellData);
    } else if (
      typeof cellData.value === 'number' &&
      !options?.numberFormat &&
      this._inCompact(row, col)
    ) {
      // Write numeric cell directly into compact arrays.
      const idx = this._ci(row, col);
      this._cVals![idx] = cellData.value;
      const sIdx = options?.styleIndex;
      this._cStyle![idx] = sIdx !== undefined && sIdx < 0xFFFF ? sIdx : 0xFFFF;
      this.cells.delete(key);
      this._formulaKeys.delete(key);
    } else {
      // Non-numeric or has numberFormat: clear compact slot, store in Map.
      if (this._inCompact(row, col)) this._cVals![this._ci(row, col)] = NaN;
      this._formulaKeys.delete(key);
      this.cells.set(key, cellData);
    }
    return prev;
  }

  /**
   * Set a cell's computed value (after formula evaluation).
   * Does NOT mark the cell dirty — used by the recalc engine.
   */
  setComputedValue(row: number, col: number, value: any): void {
    const key = CellReference.cellKeyNum(row, col);
    const cell = this.cells.get(key);
    if (cell) {
      cell.value = value;
    }
  }

  /**
   * Set a formula cell. The formula text should NOT include the leading '='.
   */
  setFormula(row: number, col: number, formulaText: string, computedValue?: any): CellData | undefined {
    const key = CellReference.cellKeyNum(row, col);
    const prev = this.get(row, col);
    this._maxRow = Math.max(this._maxRow, row);
    this._maxCol = Math.max(this._maxCol, col);
    // Formula cells cannot live in the compact array.
    if (this._inCompact(row, col)) this._cVals![this._ci(row, col)] = NaN;

    this.cells.set(key, {
      value: computedValue ?? '',
      formula: formulaText,
      type: 'formula',
    });
    this._dirtyCells.add(key);
    this._formulaKeys.add(key);
    return prev;
  }

  /**
   * Bulk-load cell data from parsed sheet (used during initial load).
   * Does NOT mark cells as dirty.
   */
  load(row: number, col: number, value: any, formula: string | null, options?: {
    styleIndex?: number;
    type?: CellDataType;
    richText?: RichTextRun[];
  }): void {
    const key = CellReference.cellKeyNum(row, col);
    this._maxRow = Math.max(this._maxRow, row);
    this._maxCol = Math.max(this._maxCol, col);

    let type: CellDataType = options?.type || 'empty';
    if (formula) {
      type = 'formula';
      this._formulaKeys.add(key);
    } else if (type === 'empty') {
      type = CellStore.inferType(value);
    }

    const cell: CellData = {
      value,
      formula,
      type,
    };
    if (options?.styleIndex !== undefined) cell.styleIndex = options.styleIndex;
    if (options?.richText) cell.richText = options.richText;
    this.cells.set(key, cell);
  }

  /**
   * Delete a cell.
   */
  delete(row: number, col: number): CellData | undefined {
    const key = CellReference.cellKeyNum(row, col);
    const prev = this.get(row, col);
    if (this._inCompact(row, col)) this._cVals![this._ci(row, col)] = NaN;
    this.cells.delete(key);
    this._dirtyCells.delete(key);
    this._formulaKeys.delete(key);
    return prev;
  }

  // ---- Structural Operations (insert/delete row/column) ----

  /** Snapshot all cells in `row` keyed by column index (for undo). */
  snapshotRow(row: number): Map<number, CellData> {
    const snap = new Map<number, CellData>();
    // Include compact numeric cells for this row.
    if (this._cVals !== null && row >= 1 && row <= this._cRows) {
      for (let c = 1; c <= this._cCols; c++) {
        const idx = (row - 1) * this._cCols + (c - 1);
        const v = this._cVals[idx];
        if (!Number.isNaN(v)) {
          const sIdx = this._cStyle![idx];
          snap.set(c, { value: v, formula: null, type: 'number', styleIndex: sIdx < 0xFFFF ? sIdx : undefined });
        }
      }
    }
    this.cells.forEach((data, key) => {
      const r = Math.floor(key / 16384);
      if (r === row) {
        snap.set(key % 16384, { ...data });
      }
    });
    return snap;
  }

  /** Snapshot all cells in `col` keyed by row index (for undo). */
  snapshotCol(col: number): Map<number, CellData> {
    const snap = new Map<number, CellData>();
    // Include compact numeric cells for this column.
    if (this._cVals !== null && col >= 1 && col <= this._cCols) {
      for (let r = 1; r <= this._cRows; r++) {
        const idx = (r - 1) * this._cCols + (col - 1);
        const v = this._cVals[idx];
        if (!Number.isNaN(v)) {
          const sIdx = this._cStyle![idx];
          snap.set(r, { value: v, formula: null, type: 'number', styleIndex: sIdx < 0xFFFF ? sIdx : undefined });
        }
      }
    }
    this.cells.forEach((data, key) => {
      if (key % 16384 === col) {
        snap.set(Math.floor(key / 16384), { ...data });
      }
    });
    return snap;
  }

  /**
   * Shift rows in the cell map.
   *  count > 0 — insert: cells at row >= atRow move down by count.
   *  count < 0 — delete: cells in [atRow, atRow+|count|-1] are removed;
   *              cells below move up by |count|.
   * Formula text is NOT rewritten here — call rewriteFormulas() afterwards.
   */
  shiftRows(atRow: number, count: number): void {
    this._unpackCompact();
    const newCells = new Map<number, CellData>();
    const newFormulas = new Set<number>();
    const newDirty = new Set<number>();
    let newMaxRow = 0;
    let newMaxCol = 0;
    const deleteEnd = count < 0 ? atRow + Math.abs(count) - 1 : -1;

    this.cells.forEach((data, key) => {
      const r = Math.floor(key / 16384);
      const c = key % 16384;
      let nr = r;
      if (count > 0) {
        if (r >= atRow) nr = r + count;
      } else {
        if (r >= atRow && r <= deleteEnd) return; // deleted row
        if (r > deleteEnd) nr = r + count;
      }
      const nk = CellReference.cellKeyNum(nr, c);
      newCells.set(nk, data);
      if (nr > newMaxRow) newMaxRow = nr;
      if (c > newMaxCol) newMaxCol = c;
      if (data.formula) newFormulas.add(nk);
      if (this._dirtyCells.has(key)) newDirty.add(nk);
    });

    this.cells = newCells;
    this._maxRow = newMaxRow;
    this._maxCol = Math.max(newMaxCol, this._maxCol);
    this._formulaKeys = newFormulas;
    this._dirtyCells = newDirty;
  }

  /**
   * Shift columns in the cell map.
   *  count > 0 — insert: cells at col >= atCol move right by count.
   *  count < 0 — delete: cells in [atCol, atCol+|count|-1] removed; rest move left.
   * Formula text is NOT rewritten here — call rewriteFormulas() afterwards.
   */
  shiftCols(atCol: number, count: number): void {
    this._unpackCompact();
    const newCells = new Map<number, CellData>();
    const newFormulas = new Set<number>();
    const newDirty = new Set<number>();
    let newMaxRow = 0;
    let newMaxCol = 0;
    const deleteEnd = count < 0 ? atCol + Math.abs(count) - 1 : -1;

    this.cells.forEach((data, key) => {
      const r = Math.floor(key / 16384);
      const c = key % 16384;
      let nc = c;
      if (count > 0) {
        if (c >= atCol) nc = c + count;
      } else {
        if (c >= atCol && c <= deleteEnd) return;
        if (c > deleteEnd) nc = c + count;
      }
      const nk = CellReference.cellKeyNum(r, nc);
      newCells.set(nk, data);
      if (r > newMaxRow) newMaxRow = r;
      if (nc > newMaxCol) newMaxCol = nc;
      if (data.formula) newFormulas.add(nk);
      if (this._dirtyCells.has(key)) newDirty.add(nk);
    });

    this.cells = newCells;
    this._maxRow = Math.max(newMaxRow, this._maxRow);
    this._maxCol = newMaxCol;
    this._formulaKeys = newFormulas;
    this._dirtyCells = newDirty;
  }

  /**
   * Rewrite every formula cell's formula text via the provided transform.
   * Receives the bare formula text plus the cell's row/col; returns new text.
   */
  rewriteFormulas(transform: (formula: string, row: number, col: number) => string): void {
    const newFormulas = new Set<number>();
    this.cells.forEach((data, key) => {
      if (data.formula) {
        const r = Math.floor(key / 16384);
        const c = key % 16384;
        data.formula = transform(data.formula, r, c);
        newFormulas.add(key);
      }
    });
    this._formulaKeys = newFormulas;
  }

  /** Restore a snapshotted row into the store (used for undo of deleteRow). */
  restoreRow(row: number, snapshot: Map<number, CellData>): void {
    this._unpackCompact();
    snapshot.forEach((data, col) => {
      const key = CellReference.cellKeyNum(row, col);
      this.cells.set(key, { ...data });
      if (row > this._maxRow) this._maxRow = row;
      if (col > this._maxCol) this._maxCol = col;
      if (data.formula) this._formulaKeys.add(key);
      this._dirtyCells.add(key);
    });
  }

  /** Restore a snapshotted column into the store (used for undo of deleteCol). */
  restoreCol(col: number, snapshot: Map<number, CellData>): void {
    this._unpackCompact();
    snapshot.forEach((data, row) => {
      const key = CellReference.cellKeyNum(row, col);
      this.cells.set(key, { ...data });
      if (row > this._maxRow) this._maxRow = row;
      if (col > this._maxCol) this._maxCol = col;
      if (data.formula) this._formulaKeys.add(key);
      this._dirtyCells.add(key);
    });
  }

  /**
   * Iterate all non-empty cells.
   */
  forEach(callback: (key: string, data: CellData, row: number, col: number) => void): void {
    // Yield compact numeric cells first (row-major order).
    if (this._cVals !== null) {
      for (let r = 1; r <= this._cRows; r++) {
        for (let c = 1; c <= this._cCols; c++) {
          const idx = (r - 1) * this._cCols + (c - 1);
          const v = this._cVals[idx];
          if (!Number.isNaN(v)) {
            const sIdx = this._cStyle![idx];
            callback(CellReference.cellKey(r, c), { value: v, formula: null, type: 'number', styleIndex: sIdx < 0xFFFF ? sIdx : undefined }, r, c);
          }
        }
      }
    }
    this.cells.forEach((data, key) => {
      const r = Math.floor(key / 16384);
      const c = key % 16384;
      callback(CellReference.cellKey(r, c), data, r, c);
    });
  }

  /**
   * Get all formula cells (used for dependency graph building).
   */
  getFormulaCells(): Array<{ row: number; col: number; key: string; formula: string }> {
    const result: Array<{ row: number; col: number; key: string; formula: string }> = [];
    for (const key of this._formulaKeys) {
      const data = this.cells.get(key);
      if (data?.formula) {
        const r = Math.floor(key / 16384);
        const c = key % 16384;
        result.push({ row: r, col: c, key: CellReference.cellKey(r, c), formula: data.formula });
      }
    }
    return result;
  }

  /**
   * Get all dirty cells (for future save functionality).
   */
  getDirtyCells(): Array<{ row: number; col: number; key: string; data: CellData }> {
    const result: Array<{ row: number; col: number; key: string; data: CellData }> = [];
    for (const key of this._dirtyCells) {
      const data = this.cells.get(key);
      if (data) {
        const r = Math.floor(key / 16384);
        const c = key % 16384;
        result.push({ row: r, col: c, key: CellReference.cellKey(r, c), data });
      }
    }
    return result;
  }

  /**
   * Check if a cell is dirty.
   */
  isDirty(row: number, col: number): boolean {
    return this._dirtyCells.has(CellReference.cellKeyNum(row, col));
  }

  /**
   * Clear all dirty flags (e.g. after saving).
   */
  clearDirtyFlags(): void {
    this._dirtyCells.clear();
  }

  /**
   * Get the total number of cells (Map cells + compact numeric cells).
   */
  get size(): number {
    if (this._cVals === null) return this.cells.size;
    let count = this.cells.size;
    for (let i = 0; i < this._cVals.length; i++) {
      if (!Number.isNaN(this._cVals[i])) count++;
    }
    return count;
  }

  // ---- Static Helpers ----

  /**
   * Create CellData from a user input value.
   */
  static createCellData(input: string | number | boolean, options?: {
    styleIndex?: number;
    numberFormat?: string;
  }): CellData {
    if (typeof input === 'string' && input.startsWith('=')) {
      const cell: CellData = {
        value: '',
        formula: input.slice(1), // strip leading '='
        type: 'formula',
      };
      if (options?.styleIndex !== undefined) cell.styleIndex = options.styleIndex;
      if (options?.numberFormat) cell.numberFormat = options.numberFormat;
      return cell;
    }

    const type = CellStore.inferType(input);
    let value: any = input;

    // Attempt numeric coercion for string inputs that look numeric
    if (typeof input === 'string' && type === 'number') {
      value = Number(input);
    }

    const cell: CellData = {
      value,
      formula: null,
      type,
    };
    if (options?.styleIndex !== undefined) cell.styleIndex = options.styleIndex;
    if (options?.numberFormat) cell.numberFormat = options.numberFormat;
    return cell;
  }

  /**
   * Infer CellDataType from a runtime value.
   */
  static inferType(value: any): CellDataType {
    if (value === null || value === undefined || value === '') return 'empty';
    if (typeof value === 'number') return 'number';
    if (typeof value === 'boolean') return 'boolean';
    if (typeof value === 'string') {
      if (value.startsWith('#') && value.endsWith('!')) return 'error';
      const n = Number(value);
      if (!Number.isNaN(n) && value.trim() !== '') return 'number';
      return 'string';
    }
    return 'string';
  }
}
