// PivotTableManager.ts — In-memory store for user-created pivot tables per sheet.
//
// Pivot tables are keyed by (targetSheet, id). The SpreadsheetApp owns one
// PivotTableManager shared across all sheets.

import type { PivotTable, PivotField, PivotValueField, PivotAggregation } from '../types';

let _nextId = 1;
function generateId(): string {
  return `pivot-${Date.now()}-${_nextId++}`;
}

export function createDefaultPivot(overrides: Partial<PivotTable> = {}): PivotTable {
  return {
    id: generateId(),
    sourceRef: '',
    targetSheet: '',
    targetCell: 'A1',
    rowFields: [],
    colFields: [],
    valueFields: [],
    filterFields: [],
    left: 80,
    top: 80,
    ...overrides,
  };
}

export class PivotTableManager {
  /** targetSheet → PivotTable[] */
  private readonly sheets = new Map<string, PivotTable[]>();

  getPivotTables(sheetName: string): PivotTable[] {
    return this.sheets.get(sheetName) ?? [];
  }

  addPivotTable(sheetName: string, pivot: PivotTable): void {
    const list = this.sheets.get(sheetName) ?? [];
    list.push(pivot);
    this.sheets.set(sheetName, list);
  }

  updatePivotTable(sheetName: string, id: string, patch: Partial<PivotTable>): void {
    const list = this.sheets.get(sheetName);
    if (!list) return;
    const idx = list.findIndex((p) => p.id === id);
    if (idx === -1) return;
    list[idx] = { ...list[idx], ...patch };
  }

  removePivotTable(sheetName: string, id: string): void {
    const list = this.sheets.get(sheetName);
    if (!list) return;
    const idx = list.findIndex((p) => p.id === id);
    if (idx !== -1) list.splice(idx, 1);
  }

  clearSheet(sheetName: string): void {
    this.sheets.delete(sheetName);
  }

  renameSheet(oldName: string, newName: string): void {
    const pivots = this.sheets.get(oldName);
    if (!pivots) return;
    this.sheets.delete(oldName);
    // Update targetSheet on all pivots
    for (const p of pivots) {
      p.targetSheet = newName;
    }
    this.sheets.set(newName, pivots);
  }
}
