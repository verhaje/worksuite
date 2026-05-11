// ChartManager.ts — In-memory store for user-created charts per sheet.
//
// Charts are keyed by (sheetName, chartId). Each chart carries full configuration
// (type, series, position, dimensions, rotation, colours, axes, etc.).
// The SpreadsheetApp owns one ChartManager shared across all sheets.

import type { UserChart, UserChartSeries, ChartType, LegendPosition, UserChartAxes } from '../types';

const DEFAULT_COLORS = [
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
  '#70AD47', '#264478', '#9B57A0', '#636363', '#EB5757',
];

let _nextId = 1;
function generateId(): string {
  return `chart-${Date.now()}-${_nextId++}`;
}

const DEFAULT_AXES: UserChartAxes = {
  xTitle: '',
  yTitle: '',
  showXGridlines: true,
  showYGridlines: true,
  xNumberFormat: 'General',
  yNumberFormat: 'General',
};

export function createDefaultChart(overrides: Partial<UserChart> = {}): UserChart {
  return {
    id: generateId(),
    type: 'col',
    title: 'Chart Title',
    series: [],
    categoryRef: '',
    left: 100,
    top: 100,
    width: 400,
    height: 280,
    rotation: 0,
    colors: [...DEFAULT_COLORS],
    backgroundColor: '#ffffff',
    borderColor: '#d1d5db',
    showLegend: true,
    legendPosition: 'bottom' as LegendPosition,
    stacked: false,
    stacked100: false,
    showDataLabels: false,
    smoothLines: false,
    axes: { ...DEFAULT_AXES },
    ...overrides,
  };
}

export class ChartManager {
  /** sheetName → chart[] */
  private readonly sheets = new Map<string, UserChart[]>();

  /** Return charts for a sheet (never null). */
  getCharts(sheetName: string): UserChart[] {
    return this.sheets.get(sheetName) ?? [];
  }

  addChart(sheetName: string, chart: UserChart): void {
    const list = this.sheets.get(sheetName) ?? [];
    list.push(chart);
    this.sheets.set(sheetName, list);
  }

  updateChart(sheetName: string, id: string, patch: Partial<UserChart>): void {
    const list = this.sheets.get(sheetName);
    if (!list) return;
    const idx = list.findIndex((c) => c.id === id);
    if (idx === -1) return;
    list[idx] = { ...list[idx], ...patch };
  }

  removeChart(sheetName: string, id: string): void {
    const list = this.sheets.get(sheetName);
    if (!list) return;
    const idx = list.findIndex((c) => c.id === id);
    if (idx !== -1) list.splice(idx, 1);
  }

  /** Remove all charts for a sheet (e.g. when a sheet is deleted). */
  clearSheet(sheetName: string): void {
    this.sheets.delete(sheetName);
  }

  /** Rename sheet references (tab rename). */
  renameSheet(oldName: string, newName: string): void {
    const charts = this.sheets.get(oldName);
    if (!charts) return;
    this.sheets.delete(oldName);
    this.sheets.set(newName, charts);
  }
}
