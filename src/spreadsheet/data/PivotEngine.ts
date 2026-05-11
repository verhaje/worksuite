// PivotEngine.ts — Computes pivot table results from raw cell data.
//
// Reads source data from a CellStore range, groups rows by rowFields,
// groups columns by colFields, and aggregates values using the specified
// aggregation function.

import type { CellStore } from './CellStore';
import type {
  PivotTable,
  PivotTableData,
  PivotAggregation,
  PivotValueField,
} from '../types';

// ── Aggregation helpers ──────────────────────────────────────────────────────

function aggregate(values: number[], fn: PivotAggregation): number | null {
  if (values.length === 0) return null;
  switch (fn) {
    case 'sum':
      return values.reduce((a, b) => a + b, 0);
    case 'count':
      return values.length;
    case 'count-numbers':
      return values.filter((v) => !isNaN(v)).length;
    case 'average': {
      const sum = values.reduce((a, b) => a + b, 0);
      return sum / values.length;
    }
    case 'min':
      return Math.min(...values);
    case 'max':
      return Math.max(...values);
    default:
      return values.reduce((a, b) => a + b, 0);
  }
}

function toNumber(v: unknown): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'string') {
    const n = parseFloat(v);
    return isNaN(n) ? NaN : n;
  }
  return NaN;
}

function cellStr(v: unknown): string {
  if (v === null || v === undefined) return '';
  return String(v);
}

// ── Source data reader ───────────────────────────────────────────────────────

interface SourceRow {
  values: unknown[];
}

/**
 * Parse a cell reference like "A1" → { row, col } (1-based).
 * Handles optional "$" absolute markers.
 */
function parseA1(a1: string): { row: number; col: number } | null {
  const m = a1.replace(/\$/g, '').match(/^([A-Za-z]{1,3})([0-9]+)$/);
  if (!m) return null;
  const colStr = m[1].toUpperCase();
  let col = 0;
  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64);
  }
  return { row: parseInt(m[2], 10), col };
}

/**
 * Extract sheet name and cell reference from "Sheet1!A1:B10" style strings.
 */
function parseSourceRef(sourceRef: string): { sheetName: string; startRow: number; startCol: number; endRow: number; endCol: number } | null {
  const bangIdx = sourceRef.indexOf('!');
  let sheetName = '';
  let rangePart = sourceRef;
  if (bangIdx !== -1) {
    sheetName = sourceRef.slice(0, bangIdx).replace(/^'|'$/g, '');
    rangePart = sourceRef.slice(bangIdx + 1);
  }
  const parts = rangePart.split(':');
  if (parts.length !== 2) return null;
  const start = parseA1(parts[0]);
  const end = parseA1(parts[1]);
  if (!start || !end) return null;
  return { sheetName, startRow: start.row, startCol: start.col, endRow: end.row, endCol: end.col };
}

/**
 * Read source data rows from a CellStore.
 * First row is treated as the header row.
 */
export function readSourceData(
  stores: Map<string, CellStore>,
  sourceRef: string,
): { headers: string[]; rows: SourceRow[] } | null {
  const parsed = parseSourceRef(sourceRef);
  if (!parsed) return null;

  const { sheetName, startRow, startCol, endRow, endCol } = parsed;
  const store = sheetName ? stores.get(sheetName) : [...stores.values()][0];
  if (!store) return null;

  const headers: string[] = [];
  const rows: SourceRow[] = [];
  const colCount = endCol - startCol + 1;

  // Read header row
  for (let c = 0; c < colCount; c++) {
    const cell = store.get(startRow, startCol + c);
    headers.push(cellStr(cell?.value ?? cell?.formula ?? ''));
  }

  // Read data rows
  for (let r = startRow + 1; r <= endRow; r++) {
    const values: unknown[] = [];
    for (let c = 0; c < colCount; c++) {
      const cell = store.get(r, startCol + c);
      values.push(cell?.value ?? null);
    }
    rows.push({ values });
  }

  return { headers, rows };
}

// ── Main computation ─────────────────────────────────────────────────────────

/**
 * Compute a pivot table result from the raw source data plus pivot configuration.
 */
export function computePivot(
  pivot: PivotTable,
  stores: Map<string, CellStore>,
): PivotTableData | null {
  const source = readSourceData(stores, pivot.sourceRef);
  if (!source) return null;

  const { rows } = source;

  // --- Apply active filters ---
  const filteredRows = applyFilters(rows, pivot);

  const rowFields = pivot.rowFields;
  const colFields = pivot.colFields;
  const valueFields = pivot.valueFields;

  if (valueFields.length === 0) return null;

  // --- Collect unique row keys ---
  const rowKeySet: string[] = [];
  const rowKeyMap = new Map<string, number>();

  // --- Collect unique col keys ---
  const colKeySet: string[] = [];
  const colKeyMap = new Map<string, number>();

  for (const row of filteredRows) {
    const rKey = buildKey(row, rowFields);
    if (!rowKeyMap.has(rKey)) {
      rowKeyMap.set(rKey, rowKeySet.length);
      rowKeySet.push(rKey);
    }

    if (colFields.length > 0) {
      const cKey = buildKey(row, colFields);
      if (!colKeyMap.has(cKey)) {
        colKeyMap.set(cKey, colKeySet.length);
        colKeySet.push(cKey);
      }
    }
  }

  // When there are multiple value fields and no column fields, each value field
  // becomes its own column
  const hasColFields = colFields.length > 0;
  const effectiveColCount = hasColFields
    ? colKeySet.length * valueFields.length
    : valueFields.length;

  // Build bucket: [rowIdx][colIdx] → number[]
  const buckets: number[][][] = Array.from({ length: rowKeySet.length }, () =>
    Array.from({ length: effectiveColCount }, () => []),
  );

  for (const row of filteredRows) {
    const rKey = buildKey(row, rowFields);
    const rIdx = rowKeyMap.get(rKey) ?? -1;
    if (rIdx === -1) continue;

    for (let vi = 0; vi < valueFields.length; vi++) {
      const vf = valueFields[vi];
      const rawVal = row.values[vf.fieldIndex];
      const num = toNumber(rawVal);
      if (isNaN(num) && vf.aggregation !== 'count') continue;

      let cIdx: number;
      if (hasColFields) {
        const cKey = buildKey(row, colFields);
        const baseColIdx = (colKeyMap.get(cKey) ?? 0) * valueFields.length;
        cIdx = baseColIdx + vi;
      } else {
        cIdx = vi;
      }

      if (cIdx >= 0 && cIdx < effectiveColCount) {
        if (vf.aggregation === 'count') {
          buckets[rIdx][cIdx].push(1);
        } else {
          if (!isNaN(num)) buckets[rIdx][cIdx].push(num);
        }
      }
    }
  }

  // --- Build result cells ---
  const cells: (number | string | null)[][] = buckets.map((rowBuckets, ri) =>
    rowBuckets.map((bucket, ci) => {
      const vf = valueFields[hasColFields ? ci % valueFields.length : ci];
      return aggregate(bucket, vf.aggregation);
    }),
  );

  // --- Build header structures ---
  const rowHeaders = buildRowHeaders(rowKeySet, rowFields.length);
  const colHeaders = buildColHeaders(colKeySet, colFields.length, valueFields, hasColFields);

  return {
    rowHeaders,
    colHeaders,
    cells,
    rowFieldNames: rowFields.map((f) => f.name),
    colFieldNames: colFields.map((f) => f.name),
  };
}

// ── Helpers ──────────────────────────────────────────────────────────────────

function buildKey(row: SourceRow, fields: Array<{ fieldIndex: number }>): string {
  return fields.map((f) => cellStr(row.values[f.fieldIndex])).join('\u0000');
}

function applyFilters(rows: SourceRow[], pivot: PivotTable): SourceRow[] {
  const filters = pivot.activeFilters;
  if (!filters || filters.size === 0) return rows;
  return rows.filter((row) => {
    for (const [fieldIndex, allowed] of filters) {
      const val = cellStr(row.values[fieldIndex]);
      if (!allowed.has(val)) return false;
    }
    return true;
  });
}

/**
 * Split composite keys back into per-field labels.
 */
function buildRowHeaders(keySet: string[], fieldCount: number): string[][] {
  return keySet.map((key) => {
    const parts = key.split('\u0000');
    while (parts.length < fieldCount) parts.push('');
    return parts;
  });
}

function buildColHeaders(
  keySet: string[],
  fieldCount: number,
  valueFields: PivotValueField[],
  hasColFields: boolean,
): string[][] {
  if (!hasColFields) {
    // Each value field is a column
    return valueFields.map((vf) => [vf.displayName ?? `${labelForAgg(vf.aggregation)} of ${vf.name}`]);
  }

  // One column group per unique col key, then one sub-column per value field
  const result: string[][] = [];
  for (const key of keySet) {
    const parts = key.split('\u0000');
    while (parts.length < fieldCount) parts.push('');
    for (const vf of valueFields) {
      result.push([
        ...parts,
        vf.displayName ?? `${labelForAgg(vf.aggregation)} of ${vf.name}`,
      ]);
    }
  }
  return result;
}

function labelForAgg(agg: PivotAggregation): string {
  switch (agg) {
    case 'sum': return 'Sum';
    case 'count': return 'Count';
    case 'count-numbers': return 'Count Numbers';
    case 'average': return 'Average';
    case 'min': return 'Min';
    case 'max': return 'Max';
    default: return 'Sum';
  }
}
