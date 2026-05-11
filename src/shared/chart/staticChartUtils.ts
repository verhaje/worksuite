/**
 * Utility helpers for static user charts.
 */

import type { StaticUserChart, StaticChartType, StaticStockPoint } from './types';
import type { ChartData, ChartSeries } from '../../slides/types';

const DEFAULT_COLORS = [
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
  '#70AD47', '#264478', '#9B57A0', '#636363', '#EB5757',
];

let _idCounter = 0;
function generateId(): string {
  _idCounter += 1;
  return `static-chart-${Date.now()}-${_idCounter}`;
}

/** Sample categories and values for default charts. */
const SAMPLE_CATEGORIES = ['Q1', 'Q2', 'Q3', 'Q4'];

const SAMPLE_SERIES = [
  { name: 'Series 1', data: [42, 58, 73, 65] },
  { name: 'Series 2', data: [30, 45, 52, 80] },
];

const SAMPLE_XY_SERIES = [
  { name: 'Group A', xyData: [{ x: 10, y: 20 }, { x: 30, y: 45 }, { x: 50, y: 15 }, { x: 70, y: 60 }] },
  { name: 'Group B', xyData: [{ x: 20, y: 35 }, { x: 40, y: 10 }, { x: 60, y: 55 }, { x: 80, y: 30 }] },
];

const SAMPLE_BUBBLE_SERIES = [
  { name: 'Group A', xyData: [{ x: 10, y: 20, r: 8 }, { x: 30, y: 45, r: 15 }, { x: 50, y: 15, r: 5 }, { x: 70, y: 60, r: 20 }] },
  { name: 'Group B', xyData: [{ x: 20, y: 35, r: 12 }, { x: 40, y: 10, r: 6 }, { x: 60, y: 55, r: 18 }, { x: 80, y: 30, r: 10 }] },
];

const SAMPLE_STOCK_CATEGORIES = ['Jan', 'Feb', 'Mar', 'Apr', 'May'];
const SAMPLE_STOCK_DATA: StaticStockPoint[] = [
  { open: 100, high: 115, low: 92, close: 110 },
  { open: 110, high: 120, low: 105, close: 108 },
  { open: 108, high: 130, low: 104, close: 125 },
  { open: 125, high: 128, low: 110, close: 112 },
  { open: 112, high: 140, low: 108, close: 135 },
];

/**
 * Create a new StaticUserChart with sensible defaults and sample data.
 * Pass `overrides` to customize any fields.
 */
export function createDefaultStaticChart(
  type: StaticChartType = 'col',
  overrides: Partial<StaticUserChart> = {},
): StaticUserChart {
  const isXY = type === 'scatter' || type === 'bubble';
  const isStock = type === 'stock';

  const defaultSeries = isXY
    ? (type === 'bubble' ? SAMPLE_BUBBLE_SERIES : SAMPLE_XY_SERIES).map(s => ({ ...s, data: [], xyData: s.xyData.map(p => ({ ...p })) }))
    : SAMPLE_SERIES.map(s => ({ ...s, data: [...s.data] }));

  return {
    id: generateId(),
    type,
    title: 'Chart Title',
    categories: isStock ? [...SAMPLE_STOCK_CATEGORIES] : (isXY ? [] : [...SAMPLE_CATEGORIES]),
    series: defaultSeries,
    stockData: isStock ? SAMPLE_STOCK_DATA.map(p => ({ ...p })) : undefined,
    colors: [...DEFAULT_COLORS],
    backgroundColor: '#ffffff',
    borderColor: '#d1d5db',
    showLegend: true,
    legendPosition: 'bottom',
    stacked: false,
    stacked100: false,
    showDataLabels: false,
    smoothLines: false,
    axes: {
      xTitle: '',
      yTitle: '',
      yMin: null,
      yMax: null,
      showGridLines: true,
    },
    ...overrides,
  };
}

/**
 * Convert a StaticUserChart to the ChartData format expected by the slides
 * SVG ChartRenderer. This lets slides use its existing SVG rendering path
 * for user-created static charts.
 */
export function staticChartToSlidesChartData(chart: StaticUserChart): ChartData {
  const typeMap: Record<StaticChartType, string> = {
    col: 'column',
    bar: 'bar',
    line: 'line',
    area: 'area',
    pie: 'pie',
    doughnut: 'doughnut',
    scatter: 'scatter',
    bubble: 'bubble',
    stock: 'stock',
  };

  const palette = chart.colors.length > 0 ? chart.colors : DEFAULT_COLORS;

  const series: ChartSeries[] = chart.series.map((s, si) => ({
    name: s.name,
    values: s.data,
    color: s.color ?? palette[si % palette.length],
  }));

  return {
    chartType: typeMap[chart.type] ?? 'column',
    categories: [...chart.categories],
    series,
    stacking: chart.stacked100 ? 'percent' : chart.stacked ? 'stacked' : null,
    barDir: chart.type === 'bar' ? 'bar' : 'column',
    legend: chart.showLegend ? { position: positionMap(chart.legendPosition) } : null,
    axes: {
      value: {
        min: chart.axes.yMin ?? null,
        max: chart.axes.yMax ?? null,
      },
    },
  };
}

function positionMap(pos: StaticUserChart['legendPosition']): string {
  const map: Record<string, string> = { top: 't', bottom: 'b', left: 'l', right: 'r', none: 'none' };
  return map[pos] ?? 'b';
}
