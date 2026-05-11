// ChartTypePicker.ts — Dropdown displayed from the toolbar chart button.
//
// Shows a grid of chart type tiles with mini preview SVGs.
// The user clicks a tile to insert a new chart of that type.

import type { ChartType } from '../types';
import {
  SVG_CHART_BAR,
  SVG_CHART_COL,
  SVG_CHART_LINE,
  SVG_CHART_PIE,
  SVG_CHART_AREA,
  SVG_CHART_SCATTER,
  SVG_CHART_DOUGHNUT,
} from '@/shared/ui/ToolbarIcons';

export interface ChartTypeOption {
  type: ChartType;
  label: string;
  icon: string;
}

const CHART_OPTIONS: ChartTypeOption[] = [
  { type: 'col',      label: 'Column',    icon: SVG_CHART_COL },
  { type: 'bar',      label: 'Bar',       icon: SVG_CHART_BAR },
  { type: 'line',     label: 'Line',      icon: SVG_CHART_LINE },
  { type: 'pie',      label: 'Pie',       icon: SVG_CHART_PIE },
  { type: 'area',     label: 'Area',      icon: SVG_CHART_AREA },
  { type: 'scatter',  label: 'Scatter',   icon: SVG_CHART_SCATTER },
  { type: 'doughnut', label: 'Doughnut',  icon: SVG_CHART_DOUGHNUT },
];

/**
 * A lightweight dropdown panel that appears near the toolbar chart button.
 * Calls `onSelect(type)` when a chart type tile is clicked.
 * Automatically closes on outside click or Escape.
 */
export class ChartTypePicker {
  private readonly panel: HTMLElement;
  private readonly outsideClickHandler: (e: MouseEvent) => void;
  private readonly keyHandler: (e: KeyboardEvent) => void;

  constructor(anchorEl: HTMLElement, onSelect: (type: ChartType) => void) {
    this.panel = this.buildPanel(onSelect);
    document.body.appendChild(this.panel);
    this.positionPanel(anchorEl);

    this.outsideClickHandler = (e: MouseEvent) => {
      if (!this.panel.contains(e.target as Node) && e.target !== anchorEl) {
        this.destroy();
      }
    };
    this.keyHandler = (e: KeyboardEvent) => {
      if (e.key === 'Escape') this.destroy();
    };

    // Defer so the current click event doesn't immediately close it
    setTimeout(() => {
      document.addEventListener('click', this.outsideClickHandler, true);
      document.addEventListener('keydown', this.keyHandler);
    }, 0);
  }

  private buildPanel(onSelect: (type: ChartType) => void): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-type-picker';

    const title = document.createElement('div');
    title.className = 'chart-type-picker__title';
    title.textContent = 'Insert Chart';
    panel.appendChild(title);

    const grid = document.createElement('div');
    grid.className = 'chart-type-picker__grid';

    for (const opt of CHART_OPTIONS) {
      const tile = document.createElement('button');
      tile.className = 'chart-type-picker__tile';
      tile.title = opt.label;
      tile.innerHTML = `
        <span class="chart-type-picker__icon">${opt.icon}</span>
        <span class="chart-type-picker__label">${opt.label}</span>
      `;
      tile.addEventListener('click', () => {
        onSelect(opt.type);
        this.destroy();
      });
      grid.appendChild(tile);
    }

    panel.appendChild(grid);
    return panel;
  }

  private positionPanel(anchor: HTMLElement): void {
    const rect = anchor.getBoundingClientRect();
    const panelWidth = 220;

    let left = rect.left;
    if (left + panelWidth > window.innerWidth) {
      left = window.innerWidth - panelWidth - 8;
    }

    this.panel.style.position = 'fixed';
    this.panel.style.left = `${left}px`;
    this.panel.style.top = `${rect.bottom + 4}px`;
    this.panel.style.zIndex = '9998';
  }

  destroy(): void {
    document.removeEventListener('click', this.outsideClickHandler, true);
    document.removeEventListener('keydown', this.keyHandler);
    this.panel.remove();
  }
}
