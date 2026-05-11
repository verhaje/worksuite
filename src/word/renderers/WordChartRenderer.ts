import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { ChartElement } from '../models';
import { ChartRenderer } from '../../spreadsheet/renderer/ChartRenderer';
import { drawStaticChart } from '@/shared/chart/ChartCanvasRenderer';

const DEFAULT_WIDTH = 500;
const DEFAULT_HEIGHT = 300;

/**
 * Renders a ChartElement as a canvas element.
 * Supports both DOCX-imported charts (chartData) and user-created static charts (userChart).
 */
export class WordChartRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Chart;
  }

  render(element: IDocumentElement): HTMLElement {
    const chartEl = element as ChartElement;

    const widthPx = chartEl.style.width ? parseInt(chartEl.style.width, 10) : DEFAULT_WIDTH;
    const heightPx = chartEl.style.height ? parseInt(chartEl.style.height, 10) : DEFAULT_HEIGHT;

    const wrapper = document.createElement('div');
    wrapper.setAttribute('data-doc-type', 'chart');
    wrapper.className = 'docx-chart';
    if (chartEl.userChart) {
      wrapper.setAttribute('data-user-chart', 'true');
    }
    wrapper.style.display = 'inline-block';
    wrapper.style.background = '#ffffff';
    wrapper.style.border = '1px solid #d1d5db';
    wrapper.style.borderRadius = '6px';
    wrapper.style.boxShadow = '0 2px 8px rgba(0,0,0,0.08)';
    wrapper.style.overflow = 'hidden';
    wrapper.style.width = `${widthPx}px`;
    wrapper.style.height = `${heightPx}px`;
    if (chartEl.rotation) {
      wrapper.style.transform = `rotate(${chartEl.rotation}deg)`;
      wrapper.style.transformOrigin = 'center center';
    }

    const canvas = document.createElement('canvas');
    const dpr = window.devicePixelRatio || 1;
    canvas.width = widthPx * dpr;
    canvas.height = heightPx * dpr;
    canvas.style.width = `${widthPx}px`;
    canvas.style.height = `${heightPx}px`;

    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.scale(dpr, dpr);
      if (chartEl.userChart) {
        drawStaticChart(ctx, chartEl.userChart, widthPx, heightPx);
      } else if (chartEl.chartData) {
        ChartRenderer.drawChart(ctx, chartEl.chartData, widthPx, heightPx);
      }
    }

    wrapper.appendChild(canvas);
    return wrapper;
  }
}
