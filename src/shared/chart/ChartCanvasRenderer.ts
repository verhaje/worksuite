/**
 * Canvas-based renderer for static user charts.
 * Draws directly onto a CanvasRenderingContext2D so it can be used by both
 * the dialog preview and the Word chart renderer.
 */

import type { StaticUserChart } from './types';

// ─── Color palette ────────────────────────────────────────────────────────────

const DEFAULT_COLORS = [
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
  '#70AD47', '#264478', '#9B57A0', '#636363', '#EB5757',
];

// ─── Layout constants ─────────────────────────────────────────────────────────

const PAD = { top: 40, right: 20, bottom: 60, left: 60 };
const LEGEND_H = 24;

// ─── Helpers ──────────────────────────────────────────────────────────────────

function hexToRgba(hex: string, alpha: number): string {
  const h = hex.replace('#', '');
  const bigint = parseInt(h.length === 3 ? h.split('').map(c => c + c).join('') : h, 16);
  const r = (bigint >> 16) & 255;
  const g = (bigint >> 8) & 255;
  const b = bigint & 255;
  return `rgba(${r},${g},${b},${alpha})`;
}

function formatValue(v: number): string {
  if (Math.abs(v) >= 1_000_000) return `${(v / 1_000_000).toFixed(1)}M`;
  if (Math.abs(v) >= 1_000) return `${(v / 1_000).toFixed(1)}k`;
  return Number.isInteger(v) ? String(v) : v.toFixed(1);
}

function roundRect(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, r: number): void {
  if (w < 0 || h < 0) return;
  ctx.beginPath();
  ctx.moveTo(x + r, y);
  ctx.lineTo(x + w - r, y);
  ctx.arcTo(x + w, y, x + w, y + r, r);
  ctx.lineTo(x + w, y + h - r);
  ctx.arcTo(x + w, y + h, x + w - r, y + h, r);
  ctx.lineTo(x + r, y + h);
  ctx.arcTo(x, y + h, x, y + h - r, r);
  ctx.lineTo(x, y + r);
  ctx.arcTo(x, y, x + r, y, r);
  ctx.closePath();
  ctx.fill();
}

function getColor(chart: StaticUserChart, seriesIdx: number): string {
  const palette = chart.colors.length > 0 ? chart.colors : DEFAULT_COLORS;
  return palette[seriesIdx % palette.length];
}

function drawYAxis(ctx: CanvasRenderingContext2D, x: number, y: number, h: number, min: number, max: number): void {
  const range = max - min || 1;
  ctx.strokeStyle = '#d1d5db';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(x, y);
  ctx.lineTo(x, y + h);
  ctx.stroke();

  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'right';
  ctx.textBaseline = 'middle';
  for (let i = 0; i <= 5; i++) {
    const val = min + (range * i) / 5;
    const ty = y + h - (h * i) / 5;
    ctx.fillText(formatValue(val), x - 6, ty);
  }
}

function drawGridLines(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number): void {
  ctx.strokeStyle = '#f3f4f6';
  ctx.lineWidth = 1;
  for (let i = 1; i <= 5; i++) {
    const ty = y + h - (h * i) / 5;
    ctx.beginPath();
    ctx.moveTo(x, ty);
    ctx.lineTo(x + w, ty);
    ctx.stroke();
  }
}

// ─── Chart drawing functions ──────────────────────────────────────────────────

function drawColChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number): void {
  const { series, categories } = chart;
  if (series.length === 0 || categories.length === 0) return;

  const allVals = series.flatMap(s => s.data);
  const maxVal = Math.max(...allVals, 0);
  const minVal = Math.min(...allVals, 0);
  const range = maxVal - minVal || 1;

  const plotLeft = PAD.left;
  const plotTop = PAD.top;
  const plotW = w - PAD.left - PAD.right;
  const plotH = h - PAD.top - PAD.bottom - LEGEND_H;
  if (plotW <= 0 || plotH <= 0) return;

  drawYAxis(ctx, plotLeft, plotTop, plotH, minVal, maxVal);
  drawGridLines(ctx, plotLeft, plotTop, plotW, plotH);

  const groupW = plotW / categories.length;
  const barW = Math.max((groupW / (series.length + 1)), 2);
  const barGap = (groupW - barW * series.length) / (series.length + 1);
  const zeroY = plotTop + plotH - ((0 - minVal) / range) * plotH;

  // X-axis category labels
  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  categories.forEach((cat, i) => {
    const x = plotLeft + i * groupW + groupW / 2;
    const label = cat.length > 10 ? cat.slice(0, 9) + '…' : cat;
    ctx.fillText(label, x, plotTop + plotH + 8);
  });

  series.forEach((s, si) => {
    const color = s.color ?? getColor(chart, si);
    ctx.fillStyle = color;
    s.data.forEach((val, pi) => {
      if (pi >= categories.length) return;
      const x = plotLeft + pi * groupW + barGap + si * (barW + barGap);
      const barH = (Math.abs(val) / range) * plotH;
      const y = val >= 0 ? zeroY - barH : zeroY;
      roundRect(ctx, x, y, barW, Math.max(barH, 1), 2);
    });
  });

  if (minVal < 0) {
    ctx.strokeStyle = '#d1d5db';
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(plotLeft, zeroY);
    ctx.lineTo(plotLeft + plotW, zeroY);
    ctx.stroke();
  }
}

function drawBarChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number): void {
  const { series, categories } = chart;
  if (series.length === 0 || categories.length === 0) return;

  const allVals = series.flatMap(s => s.data);
  const maxVal = Math.max(...allVals, 0);
  const minVal = Math.min(...allVals, 0);
  const range = maxVal - minVal || 1;

  const plotLeft = PAD.left;
  const plotTop = PAD.top;
  const plotW = w - PAD.left - PAD.right;
  const plotH = h - PAD.top - PAD.bottom - LEGEND_H;
  if (plotW <= 0 || plotH <= 0) return;

  const groupH = plotH / categories.length;
  const barH = Math.max((groupH / (series.length + 1)), 2);
  const barGap = (groupH - barH * series.length) / (series.length + 1);

  // Y-axis labels
  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'right';
  ctx.textBaseline = 'middle';
  categories.forEach((cat, i) => {
    const y = plotTop + i * groupH + groupH / 2;
    const label = cat.length > 10 ? cat.slice(0, 9) + '…' : cat;
    ctx.fillText(label, plotLeft - 6, y);
  });

  // X-axis
  ctx.strokeStyle = '#d1d5db';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(plotLeft, plotTop + plotH);
  ctx.lineTo(plotLeft + plotW, plotTop + plotH);
  ctx.stroke();

  series.forEach((s, si) => {
    const color = s.color ?? getColor(chart, si);
    ctx.fillStyle = color;
    s.data.forEach((val, pi) => {
      if (pi >= categories.length) return;
      const y = plotTop + pi * groupH + barGap + si * (barH + barGap);
      const bw = ((val - minVal) / range) * plotW;
      roundRect(ctx, plotLeft, y, Math.max(bw, 1), barH, 2);
    });
  });
}

function drawLineAreaChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number, isArea: boolean): void {
  const { series, categories } = chart;
  if (series.length === 0 || categories.length === 0) return;

  const allVals = series.flatMap(s => s.data);
  const maxVal = Math.max(...allVals, 0);
  const minVal = Math.min(...allVals, 0);
  const range = maxVal - minVal || 1;

  const plotLeft = PAD.left;
  const plotTop = PAD.top;
  const plotW = w - PAD.left - PAD.right;
  const plotH = h - PAD.top - PAD.bottom - LEGEND_H;
  if (plotW <= 0 || plotH <= 0) return;

  drawYAxis(ctx, plotLeft, plotTop, plotH, minVal, maxVal);
  drawGridLines(ctx, plotLeft, plotTop, plotW, plotH);

  const step = categories.length > 1 ? plotW / (categories.length - 1) : 0;
  const baselineY = plotTop + plotH;

  // X category labels
  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  categories.forEach((cat, i) => {
    const x = plotLeft + i * step;
    const label = cat.length > 8 ? cat.slice(0, 7) + '…' : cat;
    ctx.fillText(label, x, plotTop + plotH + 8);
  });

  const drawOrder = isArea ? [...series].reverse() : series;

  drawOrder.forEach((s) => {
    const si = series.indexOf(s);
    const color = s.color ?? getColor(chart, si);

    if (isArea) {
      ctx.fillStyle = hexToRgba(color, 0.3);
      ctx.beginPath();
      ctx.moveTo(plotLeft, baselineY);
      s.data.forEach((val, pi) => {
        const x = plotLeft + (categories.length > 1 ? pi * step : plotW / 2);
        const y = baselineY - ((val - minVal) / range) * plotH;
        ctx.lineTo(x, y);
      });
      const lastX = plotLeft + (categories.length > 1 ? (s.data.length - 1) * step : plotW / 2);
      ctx.lineTo(lastX, baselineY);
      ctx.closePath();
      ctx.fill();
    }

    ctx.strokeStyle = color;
    ctx.lineWidth = 2;
    ctx.lineJoin = 'round';
    ctx.beginPath();
    s.data.forEach((val, pi) => {
      const x = plotLeft + (categories.length > 1 ? pi * step : plotW / 2);
      const y = baselineY - ((val - minVal) / range) * plotH;
      if (pi === 0) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
    });
    ctx.stroke();

    // Data points
    ctx.fillStyle = color;
    s.data.forEach((val, pi) => {
      const x = plotLeft + (categories.length > 1 ? pi * step : plotW / 2);
      const y = baselineY - ((val - minVal) / range) * plotH;
      ctx.beginPath();
      ctx.arc(x, y, 3, 0, Math.PI * 2);
      ctx.fill();
    });
  });
}

function drawScatterChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number, isBubble: boolean): void {
  const { series } = chart;
  if (series.length === 0) return;

  const allPoints = series.flatMap(s => s.xyData ?? []);
  if (allPoints.length === 0) return;

  const allX = allPoints.map(p => p.x);
  const allY = allPoints.map(p => p.y);
  const xMin = Math.min(...allX);
  const xMax = Math.max(...allX);
  const yMin = Math.min(...allY);
  const yMax = Math.max(...allY);
  const xRange = (xMax - xMin) || 1;
  const yRange = (yMax - yMin) || 1;

  const maxR = isBubble ? Math.max(...allPoints.map(p => p.r ?? 1), 1) : 1;

  const pad = { ...PAD, left: PAD.left + 10, bottom: PAD.bottom + 10 };
  const plotLeft = pad.left;
  const plotTop = pad.top;
  const plotW = w - pad.left - pad.right;
  const plotH = h - pad.top - pad.bottom - LEGEND_H;
  if (plotW <= 0 || plotH <= 0) return;

  drawYAxis(ctx, plotLeft, plotTop, plotH, yMin, yMax);
  drawGridLines(ctx, plotLeft, plotTop, plotW, plotH);

  // X-axis numeric labels
  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  for (let i = 0; i <= 4; i++) {
    const val = xMin + (xRange * i) / 4;
    const x = plotLeft + (plotW * i) / 4;
    ctx.fillText(formatValue(val), x, plotTop + plotH + 8);
  }

  // X-axis baseline
  ctx.strokeStyle = '#d1d5db';
  ctx.lineWidth = 1;
  ctx.beginPath();
  ctx.moveTo(plotLeft, plotTop + plotH);
  ctx.lineTo(plotLeft + plotW, plotTop + plotH);
  ctx.stroke();

  series.forEach((s, si) => {
    const color = s.color ?? getColor(chart, si);
    const points = s.xyData ?? [];
    points.forEach(pt => {
      const cx = plotLeft + ((pt.x - xMin) / xRange) * plotW;
      const cy = plotTop + plotH - ((pt.y - yMin) / yRange) * plotH;
      const r = isBubble ? Math.max(3, ((pt.r ?? 1) / maxR) * 20) : 4;
      ctx.fillStyle = isBubble ? hexToRgba(color, 0.55) : color;
      if (isBubble) {
        ctx.strokeStyle = color;
        ctx.lineWidth = 1.5;
        ctx.beginPath();
        ctx.arc(cx, cy, r, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();
      } else {
        ctx.beginPath();
        ctx.arc(cx, cy, r, 0, Math.PI * 2);
        ctx.fill();
      }
    });
  });
}

function drawStockChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number): void {
  const { categories, stockData } = chart;
  if (!stockData || stockData.length === 0 || categories.length === 0) return;

  const count = Math.min(stockData.length, categories.length);
  const allVals = stockData.flatMap(p => [p.open, p.high, p.low, p.close]);
  const maxVal = Math.max(...allVals);
  const minVal = Math.min(...allVals);
  const range = (maxVal - minVal) || 1;

  const plotLeft = PAD.left;
  const plotTop = PAD.top;
  const plotW = w - PAD.left - PAD.right;
  const plotH = h - PAD.top - PAD.bottom - LEGEND_H;
  if (plotW <= 0 || plotH <= 0) return;

  drawYAxis(ctx, plotLeft, plotTop, plotH, minVal, maxVal);
  drawGridLines(ctx, plotLeft, plotTop, plotW, plotH);

  const slotW = plotW / count;
  const bodyW = Math.max(4, slotW * 0.5);

  const toY = (val: number) => plotTop + plotH - ((val - minVal) / range) * plotH;

  // Category labels
  ctx.fillStyle = '#6b7280';
  ctx.font = '10px Inter, sans-serif';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'top';
  for (let i = 0; i < count; i++) {
    const cx = plotLeft + i * slotW + slotW / 2;
    ctx.fillText(categories[i], cx, plotTop + plotH + 8);
  }

  for (let i = 0; i < count; i++) {
    const pt = stockData[i];
    const cx = plotLeft + i * slotW + slotW / 2;
    const isRising = pt.close >= pt.open;
    const color = isRising ? '#22c55e' : '#ef4444';

    const openY = toY(pt.open);
    const closeY = toY(pt.close);
    const highY = toY(pt.high);
    const lowY = toY(pt.low);

    // Wick (high-low line)
    ctx.strokeStyle = color;
    ctx.lineWidth = 1.5;
    ctx.beginPath();
    ctx.moveTo(cx, highY);
    ctx.lineTo(cx, lowY);
    ctx.stroke();

    // Body (open-close rect)
    const bodyTop = Math.min(openY, closeY);
    const bodyH = Math.max(Math.abs(closeY - openY), 1);
    ctx.fillStyle = isRising ? color : color;
    if (isRising) {
      ctx.fillStyle = color;
      ctx.fillRect(cx - bodyW / 2, bodyTop, bodyW, bodyH);
    } else {
      ctx.fillStyle = color;
      ctx.fillRect(cx - bodyW / 2, bodyTop, bodyW, bodyH);
    }
  }
}

function drawPieChart(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number, isDoughnut: boolean): void {
  const firstSeries = chart.series[0];
  if (!firstSeries || firstSeries.data.length === 0) return;

  const centerX = w / 2;
  const centerY = (PAD.top + h - LEGEND_H) / 2;
  const radius = Math.min((w - PAD.left - PAD.right) / 2, (h - PAD.top - PAD.bottom - LEGEND_H) / 2) * 0.85;
  if (radius <= 0) return;

  const total = firstSeries.data.reduce((acc, v) => acc + Math.abs(v), 0);
  if (total === 0) return;

  let startAngle = -Math.PI / 2;

  firstSeries.data.forEach((val, i) => {
    const sliceAngle = (Math.abs(val) / total) * Math.PI * 2;
    const color = getColor(chart, i);

    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.moveTo(centerX, centerY);
    ctx.arc(centerX, centerY, radius, startAngle, startAngle + sliceAngle);
    ctx.closePath();
    ctx.fill();

    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = 2;
    ctx.stroke();

    if (sliceAngle > 0.2) {
      const midAngle = startAngle + sliceAngle / 2;
      const labelR = radius * 0.65;
      const pct = ((Math.abs(val) / total) * 100).toFixed(0);
      ctx.fillStyle = '#ffffff';
      ctx.font = 'bold 11px Inter, sans-serif';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(`${pct}%`, centerX + Math.cos(midAngle) * labelR, centerY + Math.sin(midAngle) * labelR);
    }
    startAngle += sliceAngle;
  });

  if (isDoughnut) {
    ctx.fillStyle = '#ffffff';
    ctx.beginPath();
    ctx.arc(centerX, centerY, radius * 0.5, 0, Math.PI * 2);
    ctx.fill();
  }
}

function drawLegend(ctx: CanvasRenderingContext2D, chart: StaticUserChart, w: number, h: number): void {
  const { series, categories } = chart;
  if (!chart.showLegend) return;

  const isPie = (chart.type === 'pie' || chart.type === 'doughnut') && series.length === 1;
  const items = isPie
    ? categories.map((cat, i) => ({ name: cat, color: getColor(chart, i) }))
    : series.map((s, i) => ({ name: s.name, color: s.color ?? getColor(chart, i) }));

  if (items.length <= 1 && !isPie) return;

  const legendY = h - LEGEND_H + 4;
  const swatchSize = 10;
  const padding = 12;

  ctx.font = '10px Inter, sans-serif';
  let totalWidth = 0;
  items.forEach(item => {
    totalWidth += swatchSize + 4 + ctx.measureText(item.name).width + padding;
  });
  totalWidth -= padding;

  let x = Math.max(PAD.left, (w - totalWidth) / 2);

  items.forEach(item => {
    ctx.fillStyle = item.color;
    ctx.fillRect(x, legendY, swatchSize, swatchSize);

    ctx.fillStyle = '#6b7280';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillText(item.name, x + swatchSize + 4, legendY + swatchSize / 2, w - x - 10);

    x += swatchSize + 4 + ctx.measureText(item.name).width + padding;
  });
}

// ─── Public API ───────────────────────────────────────────────────────────────

/**
 * Draw a StaticUserChart onto a canvas 2D context.
 * The context should already be scaled for device pixel ratio.
 */
export function drawStaticChart(
  ctx: CanvasRenderingContext2D,
  chart: StaticUserChart,
  width: number,
  height: number,
): void {
  // Background
  ctx.fillStyle = chart.backgroundColor || '#ffffff';
  ctx.fillRect(0, 0, width, height);

  // Title
  if (chart.title) {
    ctx.fillStyle = '#1f2937';
    ctx.font = 'bold 14px Inter, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'alphabetic';
    ctx.fillText(chart.title, width / 2, 24, width - 20);
  }

  if (chart.series.length === 0 || chart.categories.length === 0) {
    ctx.fillStyle = '#9ca3af';
    ctx.font = '12px Inter, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText('No data', width / 2, height / 2);
    return;
  }

  switch (chart.type) {
    case 'col':
      drawColChart(ctx, chart, width, height);
      break;
    case 'bar':
      drawBarChart(ctx, chart, width, height);
      break;
    case 'line':
      drawLineAreaChart(ctx, chart, width, height, false);
      break;
    case 'area':
      drawLineAreaChart(ctx, chart, width, height, true);
      break;
    case 'pie':
      drawPieChart(ctx, chart, width, height, false);
      break;
    case 'doughnut':
      drawPieChart(ctx, chart, width, height, true);
      break;
    case 'scatter':
      drawScatterChart(ctx, chart, width, height, false);
      break;
    case 'bubble':
      drawScatterChart(ctx, chart, width, height, true);
      break;
    case 'stock':
      drawStockChart(ctx, chart, width, height);
      break;
    default:
      drawColChart(ctx, chart, width, height);
  }

  drawLegend(ctx, chart, width, height);
}

/**
 * Render a StaticUserChart to an <canvas> element and return it.
 * The canvas is sized to the given CSS dimensions with DPR scaling applied.
 */
export function renderStaticChartCanvas(chart: StaticUserChart, cssWidth: number, cssHeight: number): HTMLCanvasElement {
  const canvas = document.createElement('canvas');
  const dpr = typeof window !== 'undefined' ? (window.devicePixelRatio || 1) : 1;
  canvas.width = cssWidth * dpr;
  canvas.height = cssHeight * dpr;
  canvas.style.width = `${cssWidth}px`;
  canvas.style.height = `${cssHeight}px`;

  const ctx = canvas.getContext('2d');
  if (ctx) {
    ctx.scale(dpr, dpr);
    drawStaticChart(ctx, chart, cssWidth, cssHeight);
  }
  return canvas;
}
