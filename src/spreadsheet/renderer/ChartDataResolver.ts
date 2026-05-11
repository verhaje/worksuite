// ChartDataResolver.ts — Resolves UserChart range references to ChartData for rendering.
//
// Reads values directly from the WorkbookManager's CellStores so no async IO is needed
// once sheets are loaded.

import type { UserChart, UserChartSeries, ChartData, ChartSeries, ChartSeriesPoint } from '../types';
import type { WorkbookManager } from '../data/WorkbookManager';
import { CellReference } from '../core/CellReference';

/**
 * Parse a range string like "Sheet1!A2:B10" or "A2:B10" and return cell values.
 * Returns an array of strings (first column) or numbers (subsequent columns).
 */
function parseRangeRef(ref: string): { sheetName: string | undefined; startRow: number; startCol: number; endRow: number; endCol: number } | null {
  if (!ref || ref.trim() === '') return null;

  let sheetName: string | undefined;
  let rangeStr = ref.trim();

  // Check for sheet prefix: Sheet1!A1:B10 or 'My Sheet'!A1:B10
  const exclamation = rangeStr.indexOf('!');
  if (exclamation !== -1) {
    sheetName = rangeStr.substring(0, exclamation).replace(/^'|'$/g, '');
    rangeStr = rangeStr.substring(exclamation + 1);
  }

  // A1 or A1:B10
  const colonIdx = rangeStr.indexOf(':');
  let start: { row: number; col: number } | null;
  let end: { row: number; col: number } | null;

  if (colonIdx === -1) {
    const cell = CellReference.parse(rangeStr.replace(/\$/g, ''));
    if (!cell || cell.row === 0) return null;
    start = cell;
    end = cell;
  } else {
    const startRef = rangeStr.substring(0, colonIdx).replace(/\$/g, '');
    const endRef = rangeStr.substring(colonIdx + 1).replace(/\$/g, '');
    const s = CellReference.parse(startRef);
    const e = CellReference.parse(endRef);
    if (!s || s.row === 0 || !e || e.row === 0) return null;
    start = s;
    end = e;
  }

  return {
    sheetName,
    startRow: start.row,
    startCol: start.col,
    endRow: end.row,
    endCol: end.col,
  };
}

function getCellValue(wbm: WorkbookManager, sheetName: string, row: number, col: number): string {
  const store = wbm.cellStores.get(sheetName);
  if (!store) return '';
  const cell = store.get(row, col);
  if (!cell) return '';
  const val = cell.value;
  return val !== null && val !== undefined ? String(val) : '';
}

function resolveRangeToStrings(wbm: WorkbookManager, ref: string, defaultSheet: string): string[] {
  const parsed = parseRangeRef(ref);
  if (!parsed) return [];
  const sheet = parsed.sheetName ?? defaultSheet;
  const result: string[] = [];
  // Single column range → vertical list
  for (let row = parsed.startRow; row <= parsed.endRow; row++) {
    for (let col = parsed.startCol; col <= parsed.endCol; col++) {
      result.push(getCellValue(wbm, sheet, row, col));
    }
  }
  return result;
}

function resolveRangeToNumbers(wbm: WorkbookManager, ref: string, defaultSheet: string): number[] {
  const parsed = parseRangeRef(ref);
  if (!parsed) return [];
  const sheet = parsed.sheetName ?? defaultSheet;
  const result: number[] = [];
  for (let row = parsed.startRow; row <= parsed.endRow; row++) {
    for (let col = parsed.startCol; col <= parsed.endCol; col++) {
      const raw = getCellValue(wbm, sheet, row, col);
      result.push(parseFloat(raw) || 0);
    }
  }
  return result;
}

/**
 * Convert a UserChart + workbook data into a ChartData object ready for drawing.
 * Falls back to placeholder data if refs are empty.
 */
export function resolveChartData(chart: UserChart, wbm: WorkbookManager | null, activeSheet: string): ChartData {
  const colors = chart.colors.length > 0 ? chart.colors : [
    '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
    '#70AD47', '#264478', '#9B57A0',
  ];

  // Resolve category labels
  let categoryLabels: string[] = [];
  if (wbm && chart.categoryRef) {
    categoryLabels = resolveRangeToStrings(wbm, chart.categoryRef, activeSheet);
  }

  // If no chart series, show placeholder
  if (chart.series.length === 0) {
    return {
      type: chart.type,
      title: chart.title,
      series: [],
      usesCache: false,
    };
  }

  const series: ChartSeries[] = chart.series.map((s, si) => {
    let name = s.name || `Series ${si + 1}`;
    if (wbm && s.nameRef) {
      const parsed = parseRangeRef(s.nameRef);
      if (parsed) {
        const sheet = parsed.sheetName ?? activeSheet;
        const v = getCellValue(wbm, sheet, parsed.startRow, parsed.startCol);
        if (v) name = v;
      }
    }

    let values: number[] = [];
    if (wbm && s.dataRef) {
      values = resolveRangeToNumbers(wbm, s.dataRef, activeSheet);
    }

    const points: ChartSeriesPoint[] = values.map((val, i) => ({
      category: categoryLabels[i] ?? String(i + 1),
      value: val,
    }));

    return {
      name,
      points,
      color: s.color ?? colors[si % colors.length],
    };
  });

  return {
    type: chart.type,
    title: chart.title,
    series,
    categoryAxis: chart.axes.xTitle ? { title: chart.axes.xTitle, id: 'x' } : undefined,
    valueAxis: chart.axes.yTitle ? { title: chart.axes.yTitle, id: 'y' } : undefined,
    usesCache: false,
  };
}
