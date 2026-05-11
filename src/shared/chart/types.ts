/**
 * Shared types for user-created static charts (slides & word apps).
 * "Static" means data is stored inline, not resolved from spreadsheet cell refs.
 */

export type StaticChartType = 'col' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'stock';

/** One data point for scatter / bubble charts. */
export interface StaticScatterPoint {
  x: number;
  y: number;
  /** Bubble radius in data units (used by bubble charts). Defaults to 1. */
  r?: number;
}

/** One OHLC candlestick for stock charts. */
export interface StaticStockPoint {
  open: number;
  high: number;
  low: number;
  close: number;
}

export type StaticLegendPosition = 'top' | 'bottom' | 'left' | 'right' | 'none';

export interface StaticChartSeries {
  /** Display name shown in legend and tooltips. */
  name: string;
  /** Data values, one per category (used by col/bar/line/area/pie/doughnut). */
  data: number[];
  /** XY points used by scatter and bubble charts. */
  xyData?: StaticScatterPoint[];
  /** Optional per-series color override. */
  color?: string;
}

export interface StaticChartAxes {
  xTitle?: string;
  yTitle?: string;
  yMin?: number | null;
  yMax?: number | null;
  showGridLines?: boolean;
}

export interface StaticUserChart {
  id: string;
  type: StaticChartType;
  title: string;
  /** Category labels, one per data point (not used by scatter/bubble). */
  categories: string[];
  series: StaticChartSeries[];
  /** OHLC data for stock charts. Each entry corresponds to one category. */
  stockData?: StaticStockPoint[];
  /** Color palette — each series picks from this in order. */
  colors: string[];
  backgroundColor: string;
  borderColor: string;
  showLegend: boolean;
  legendPosition: StaticLegendPosition;
  stacked: boolean;
  stacked100: boolean;
  showDataLabels: boolean;
  smoothLines: boolean;
  axes: StaticChartAxes;
}
