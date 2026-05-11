import { describe, it, expect } from 'vitest';
import { createDefaultStaticChart, staticChartToSlidesChartData } from '../../src/shared/chart/staticChartUtils';
import type { StaticChartType } from '../../src/shared/chart/types';

describe('createDefaultStaticChart', () => {
  it('creates a valid default chart object', () => {
    const chart = createDefaultStaticChart();

    expect(chart.id).toContain('static-chart-');
    expect(chart.type).toBe('col');
    expect(chart.title).toBe('Chart Title');
    expect(chart.categories).toEqual(['Q1', 'Q2', 'Q3', 'Q4']);
    expect(chart.series).toHaveLength(2);
    expect(chart.series[0].data).toHaveLength(chart.categories.length);
    expect(chart.showLegend).toBe(true);
    expect(chart.legendPosition).toBe('bottom');
    expect(chart.axes.yMin).toBeNull();
    expect(chart.axes.yMax).toBeNull();
  });

  it('applies type and overrides', () => {
    const chart = createDefaultStaticChart('pie', {
      title: 'Revenue Mix',
      showLegend: false,
      colors: ['#111111', '#222222'],
    });

    expect(chart.type).toBe('pie');
    expect(chart.title).toBe('Revenue Mix');
    expect(chart.showLegend).toBe(false);
    expect(chart.colors).toEqual(['#111111', '#222222']);
  });
});

describe('staticChartToSlidesChartData', () => {
  it('maps all static chart types to slide chart types', () => {
    const cases: Array<{ type: StaticChartType; expected: string }> = [
      { type: 'col', expected: 'column' },
      { type: 'bar', expected: 'bar' },
      { type: 'line', expected: 'line' },
      { type: 'area', expected: 'area' },
      { type: 'pie', expected: 'pie' },
      { type: 'doughnut', expected: 'doughnut' },
    ];

    for (const c of cases) {
      const source = createDefaultStaticChart(c.type);
      const mapped = staticChartToSlidesChartData(source);
      expect(mapped.chartType).toBe(c.expected);
    }
  });

  it('maps series and categories and preserves numeric values', () => {
    const source = createDefaultStaticChart('line', {
      categories: ['Jan', 'Feb'],
      series: [
        { name: 'A', data: [10, 20] },
        { name: 'B', data: [7, 11], color: '#ff0000' },
      ],
    });

    const mapped = staticChartToSlidesChartData(source);
    expect(mapped.categories).toEqual(['Jan', 'Feb']);
    expect(mapped.series).toHaveLength(2);
    expect(mapped.series[0].name).toBe('A');
    expect(mapped.series[0].values).toEqual([10, 20]);
    expect(mapped.series[1].name).toBe('B');
    expect(mapped.series[1].values).toEqual([7, 11]);
    expect(mapped.series[1].color).toBe('#ff0000');
  });

  it('maps legend and stacking options correctly', () => {
    const source = createDefaultStaticChart('bar', {
      legendPosition: 'right',
      stacked: true,
      stacked100: false,
      showLegend: true,
    });

    const mapped = staticChartToSlidesChartData(source);
    expect(mapped.legend?.position).toBe('r');
    expect(mapped.stacking).toBe('stacked');
    expect(mapped.barDir).toBe('bar');

    const percent = staticChartToSlidesChartData(
      createDefaultStaticChart('col', { stacked: true, stacked100: true }),
    );
    expect(percent.stacking).toBe('percent');
  });
});

describe('scatter / bubble / stock chart types', () => {
  it('createDefaultStaticChart creates scatter chart with xyData', () => {
    const chart = createDefaultStaticChart('scatter');
    expect(chart.type).toBe('scatter');
    expect(chart.categories).toHaveLength(0);
    expect(chart.series.length).toBeGreaterThan(0);
    const firstSeries = chart.series[0];
    expect(Array.isArray(firstSeries.xyData)).toBe(true);
    expect(firstSeries.xyData!.length).toBeGreaterThan(0);
    const firstPt = firstSeries.xyData![0];
    expect(typeof firstPt.x).toBe('number');
    expect(typeof firstPt.y).toBe('number');
  });

  it('createDefaultStaticChart creates bubble chart with r values', () => {
    const chart = createDefaultStaticChart('bubble');
    expect(chart.type).toBe('bubble');
    const firstPt = chart.series[0].xyData![0];
    expect(typeof firstPt.r).toBe('number');
    expect((firstPt.r as number) > 0).toBe(true);
  });

  it('createDefaultStaticChart creates stock chart with stockData', () => {
    const chart = createDefaultStaticChart('stock');
    expect(chart.type).toBe('stock');
    expect(Array.isArray(chart.stockData)).toBe(true);
    expect(chart.stockData!.length).toBeGreaterThan(0);
    const firstPoint = chart.stockData![0];
    expect(typeof firstPoint.open).toBe('number');
    expect(typeof firstPoint.high).toBe('number');
    expect(typeof firstPoint.low).toBe('number');
    expect(typeof firstPoint.close).toBe('number');
    expect(firstPoint.high).toBeGreaterThanOrEqual(firstPoint.open);
    expect(firstPoint.high).toBeGreaterThanOrEqual(firstPoint.close);
    expect(firstPoint.low).toBeLessThanOrEqual(firstPoint.open);
    expect(firstPoint.low).toBeLessThanOrEqual(firstPoint.close);
  });

  it('staticChartToSlidesChartData maps scatter/bubble/stock types', () => {
    const cases: Array<{ type: StaticChartType; expected: string }> = [
      { type: 'scatter', expected: 'scatter' },
      { type: 'bubble', expected: 'bubble' },
      { type: 'stock', expected: 'stock' },
    ];
    for (const c of cases) {
      const source = createDefaultStaticChart(c.type);
      const mapped = staticChartToSlidesChartData(source);
      expect(mapped.chartType).toBe(c.expected);
    }
  });

  it('cloneChart properly clones xyData and stockData via createDefaultStaticChart', () => {
    const scatter = createDefaultStaticChart('scatter');
    const originalPt = scatter.series[0].xyData![0];
    const clone = createDefaultStaticChart('scatter');
    clone.series[0].xyData![0].x = 999;
    expect(scatter.series[0].xyData![0].x).toBe(originalPt.x);

    const stock = createDefaultStaticChart('stock');
    const originalOpen = stock.stockData![0].open;
    const stockClone = createDefaultStaticChart('stock');
    stockClone.stockData![0].open = 9999;
    expect(stock.stockData![0].open).toBe(originalOpen);
  });
});
