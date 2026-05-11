// chart-manager.test.ts — Unit tests for ChartManager and ChartDataResolver.

import { describe, it, expect, beforeEach } from 'vitest';
import { ChartManager, createDefaultChart } from '../../src/spreadsheet/data/ChartManager';
import type { UserChart } from '../../src/spreadsheet/types';

describe('createDefaultChart', () => {
  it('returns a chart with required defaults', () => {
    const chart = createDefaultChart();
    expect(chart.id).toMatch(/^chart-/);
    expect(chart.type).toBe('col');
    expect(chart.title).toBe('Chart Title');
    expect(chart.series).toHaveLength(0);
    expect(chart.width).toBe(400);
    expect(chart.height).toBe(280);
    expect(chart.rotation).toBe(0);
    expect(chart.showLegend).toBe(true);
    expect(chart.legendPosition).toBe('bottom');
    expect(chart.stacked).toBe(false);
    expect(chart.colors.length).toBeGreaterThan(0);
    expect(chart.axes).toBeDefined();
    expect(chart.axes.showXGridlines).toBe(true);
    expect(chart.axes.showYGridlines).toBe(true);
  });

  it('accepts overrides', () => {
    const chart = createDefaultChart({ type: 'pie', width: 600, title: 'My Chart' });
    expect(chart.type).toBe('pie');
    expect(chart.width).toBe(600);
    expect(chart.title).toBe('My Chart');
  });

  it('generates unique IDs per call', () => {
    const a = createDefaultChart();
    const b = createDefaultChart();
    expect(a.id).not.toBe(b.id);
  });
});

describe('ChartManager', () => {
  let manager: ChartManager;

  beforeEach(() => {
    manager = new ChartManager();
  });

  it('getCharts returns empty array for unknown sheet', () => {
    expect(manager.getCharts('Sheet1')).toEqual([]);
  });

  it('addChart stores a chart under the sheet', () => {
    const chart = createDefaultChart();
    manager.addChart('Sheet1', chart);
    const charts = manager.getCharts('Sheet1');
    expect(charts).toHaveLength(1);
    expect(charts[0].id).toBe(chart.id);
  });

  it('stores charts independently per sheet', () => {
    const c1 = createDefaultChart();
    const c2 = createDefaultChart();
    manager.addChart('Sheet1', c1);
    manager.addChart('Sheet2', c2);
    expect(manager.getCharts('Sheet1')).toHaveLength(1);
    expect(manager.getCharts('Sheet2')).toHaveLength(1);
    expect(manager.getCharts('Sheet1')[0].id).toBe(c1.id);
    expect(manager.getCharts('Sheet2')[0].id).toBe(c2.id);
  });

  it('updateChart updates matching chart', () => {
    const chart = createDefaultChart();
    manager.addChart('Sheet1', chart);
    manager.updateChart('Sheet1', chart.id, { title: 'Updated', type: 'bar' });
    const updated = manager.getCharts('Sheet1')[0];
    expect(updated.title).toBe('Updated');
    expect(updated.type).toBe('bar');
    // Other fields should remain
    expect(updated.width).toBe(chart.width);
  });

  it('updateChart is a no-op for unknown chart id', () => {
    const chart = createDefaultChart();
    manager.addChart('Sheet1', chart);
    manager.updateChart('Sheet1', 'unknown-id', { title: 'X' });
    expect(manager.getCharts('Sheet1')[0].title).toBe(chart.title);
  });

  it('removeChart removes the correct chart', () => {
    const c1 = createDefaultChart();
    const c2 = createDefaultChart();
    manager.addChart('Sheet1', c1);
    manager.addChart('Sheet1', c2);
    manager.removeChart('Sheet1', c1.id);
    const remaining = manager.getCharts('Sheet1');
    expect(remaining).toHaveLength(1);
    expect(remaining[0].id).toBe(c2.id);
  });

  it('removeChart is a no-op for unknown id', () => {
    const chart = createDefaultChart();
    manager.addChart('Sheet1', chart);
    manager.removeChart('Sheet1', 'no-such-id');
    expect(manager.getCharts('Sheet1')).toHaveLength(1);
  });

  it('clearSheet removes all charts for the sheet', () => {
    manager.addChart('Sheet1', createDefaultChart());
    manager.addChart('Sheet1', createDefaultChart());
    manager.addChart('Sheet2', createDefaultChart());
    manager.clearSheet('Sheet1');
    expect(manager.getCharts('Sheet1')).toHaveLength(0);
    expect(manager.getCharts('Sheet2')).toHaveLength(1);
  });

  it('renameSheet moves charts to the new name', () => {
    const chart = createDefaultChart();
    manager.addChart('OldName', chart);
    manager.renameSheet('OldName', 'NewName');
    expect(manager.getCharts('OldName')).toHaveLength(0);
    expect(manager.getCharts('NewName')).toHaveLength(1);
    expect(manager.getCharts('NewName')[0].id).toBe(chart.id);
  });

  it('multiple charts can be added to same sheet', () => {
    for (let i = 0; i < 5; i++) {
      manager.addChart('Sheet1', createDefaultChart({ title: `Chart ${i}` }));
    }
    expect(manager.getCharts('Sheet1')).toHaveLength(5);
  });
});

describe('UserChart structure', () => {
  it('axes has all required fields', () => {
    const chart = createDefaultChart();
    expect(chart.axes.xTitle).toBe('');
    expect(chart.axes.yTitle).toBe('');
    expect(chart.axes.showXGridlines).toBe(true);
    expect(chart.axes.showYGridlines).toBe(true);
    expect(chart.axes.xNumberFormat).toBe('General');
    expect(chart.axes.yNumberFormat).toBe('General');
    expect(chart.axes.yMin).toBeUndefined();
    expect(chart.axes.yMax).toBeUndefined();
  });

  it('series data structure is correct', () => {
    const chart = createDefaultChart({
      series: [
        { name: 'Sales', dataRef: 'Sheet1!B2:B10', color: '#FF0000' },
        { name: 'Costs', dataRef: 'Sheet1!C2:C10' },
      ],
    });
    expect(chart.series[0].name).toBe('Sales');
    expect(chart.series[0].dataRef).toBe('Sheet1!B2:B10');
    expect(chart.series[0].color).toBe('#FF0000');
    expect(chart.series[1].name).toBe('Costs');
    expect(chart.series[1].color).toBeUndefined();
  });
});
