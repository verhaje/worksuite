// InteractiveChartOverlay.ts — Renders user-created charts with move/resize/rotate.
//
// Each chart gets a wrapper div with:
//  - A canvas with the chart drawing.
//  - 8 resize handles (corners + edge midpoints).
//  - 1 rotation handle.
//  - Click-to-select (shows handles), double-click to edit configuration.
//
// Charts can be deselected by clicking outside any chart wrapper.

import type { UserChart } from '../types';
import { ChartRenderer } from './ChartRenderer';
import type { ChartData } from '../types';

export interface InteractiveChartCallbacks {
  onUpdate: (id: string, patch: Partial<UserChart>) => void;
  onEdit: (id: string) => void;
  onDelete: (id: string) => void;
  /** Called when the selected chart changes. null means no chart is selected. */
  onSelectChange?: (id: string | null) => void;
}

type HandlePosition = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w' | 'rot';

interface DragState {
  type: 'move' | 'resize' | 'rotate';
  handle?: HandlePosition;
  startMouseX: number;
  startMouseY: number;
  startLeft: number;
  startTop: number;
  startWidth: number;
  startHeight: number;
  startRotation: number;
  centerX: number;
  centerY: number;
}

/** Container div that holds all chart wrappers for a sheet. */
export class InteractiveChartOverlay {
  private readonly container: HTMLElement;
  private readonly callbacks: InteractiveChartCallbacks;
  /** id → wrapper element */
  private readonly wrappers = new Map<string, HTMLElement>();
  private selectedId: string | null = null;
  private dragState: DragState | null = null;
  private readonly mouseMoveHandler: (e: MouseEvent) => void;
  private readonly mouseUpHandler: (e: MouseEvent) => void;
  private readonly documentClickHandler: (e: MouseEvent) => void;

  constructor(tableContainer: HTMLElement, callbacks: InteractiveChartCallbacks) {
    this.callbacks = callbacks;

    this.container = document.createElement('div');
    this.container.className = 'chart-interactive-layer';
    this.container.style.cssText = 'position:absolute;top:0;left:0;pointer-events:none;width:100%;height:0;z-index:25;';
    tableContainer.style.position = 'relative';
    tableContainer.appendChild(this.container);

    this.mouseMoveHandler = (e) => this.onMouseMove(e);
    this.mouseUpHandler = (e) => this.onMouseUp(e);
    this.documentClickHandler = (e) => {
      if (!this.container.contains(e.target as Node)) {
        this.deselectAll();
      }
    };

    document.addEventListener('mousemove', this.mouseMoveHandler);
    document.addEventListener('mouseup', this.mouseUpHandler);
    document.addEventListener('click', this.documentClickHandler, true);
  }

  dispose(): void {
    document.removeEventListener('mousemove', this.mouseMoveHandler);
    document.removeEventListener('mouseup', this.mouseUpHandler);
    document.removeEventListener('click', this.documentClickHandler, true);
    this.container.remove();
  }

  /** Render or update the full set of charts for the current sheet. */
  render(charts: UserChart[], resolveData: (chart: UserChart) => ChartData): void {
    // Remove wrappers for charts that no longer exist
    const ids = new Set(charts.map((c) => c.id));
    for (const [id, el] of this.wrappers) {
      if (!ids.has(id)) {
        el.remove();
        this.wrappers.delete(id);
      }
    }

    for (const chart of charts) {
      const data = resolveData(chart);
      const existing = this.wrappers.get(chart.id);
      if (existing) {
        this.updateWrapper(existing, chart, data);
      } else {
        const wrapper = this.createWrapper(chart, data);
        this.container.appendChild(wrapper);
        this.wrappers.set(chart.id, wrapper);
      }
    }
  }

  deselectAll(): void {
    if (this.selectedId) {
      const el = this.wrappers.get(this.selectedId);
      if (el) this.setSelected(el, false);
      this.selectedId = null;
      this.callbacks.onSelectChange?.(null);
    }
  }

  selectChart(id: string): void {
    this.deselectAll();
    const el = this.wrappers.get(id);
    if (el) {
      this.setSelected(el, true);
      this.selectedId = id;
      this.callbacks.onSelectChange?.(id);
    }
  }

  /** Returns the ID of the currently selected chart, or null. */
  getSelectedId(): string | null {
    return this.selectedId;
  }

  // ── wrapper creation ────────────────────────────────────────────────────────

  private createWrapper(chart: UserChart, data: ChartData): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'chart-wrapper-interactive';
    wrapper.dataset.chartId = chart.id;
    wrapper.style.pointerEvents = 'auto';
    this.positionWrapper(wrapper, chart);

    // Canvas
    const canvasEl = this.makeCanvas(chart.width, chart.height, data);
    wrapper.appendChild(canvasEl);

    // Resize & rotation handles (hidden by default)
    const handles = this.makeHandles(chart.id);
    for (const h of handles) wrapper.appendChild(h);

    // Interaction events
    wrapper.addEventListener('mousedown', (e) => this.onWrapperMouseDown(e, chart.id, wrapper));
    wrapper.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      this.callbacks.onEdit(chart.id);
    });

    // Context menu – delete
    wrapper.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      e.stopPropagation();
      this.showContextMenu(e, chart.id);
    });

    return wrapper;
  }

  private updateWrapper(wrapper: HTMLElement, chart: UserChart, data: ChartData): void {
    this.positionWrapper(wrapper, chart);
    const canvas = wrapper.querySelector('canvas');
    if (canvas) {
      const dpr = window.devicePixelRatio || 1;
      (canvas as HTMLCanvasElement).width = chart.width * dpr;
      (canvas as HTMLCanvasElement).height = chart.height * dpr;
      canvas.style.width = `${chart.width}px`;
      canvas.style.height = `${chart.height}px`;
      const ctx = (canvas as HTMLCanvasElement).getContext('2d');
      if (ctx) {
        ctx.scale(dpr, dpr);
        ChartRenderer.drawChart(ctx, data, chart.width, chart.height);
      }
    }
  }

  private positionWrapper(wrapper: HTMLElement, chart: UserChart): void {
    const transform = chart.rotation !== 0 ? `rotate(${chart.rotation}deg)` : '';
    wrapper.style.cssText = `
      position: absolute;
      left: ${chart.left}px;
      top: ${chart.top}px;
      width: ${chart.width}px;
      height: ${chart.height}px;
      transform: ${transform};
      transform-origin: center center;
      background: ${chart.backgroundColor};
      border: 1px solid ${chart.borderColor};
      border-radius: 6px;
      box-shadow: 0 2px 8px rgba(0,0,0,0.12);
      overflow: hidden;
      pointer-events: auto;
      cursor: move;
      user-select: none;
    `;
  }

  private makeCanvas(width: number, height: number, data: ChartData): HTMLCanvasElement {
    const dpr = window.devicePixelRatio || 1;
    const canvas = document.createElement('canvas');
    canvas.width = width * dpr;
    canvas.height = height * dpr;
    canvas.style.width = `${width}px`;
    canvas.style.height = `${height}px`;
    canvas.style.display = 'block';
    canvas.style.pointerEvents = 'none';

    const ctx = canvas.getContext('2d');
    if (ctx) {
      ctx.scale(dpr, dpr);
      ChartRenderer.drawChart(ctx, data, width, height);
    }
    return canvas;
  }

  private makeHandles(chartId: string): HTMLElement[] {
    const positions: HandlePosition[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
    const elements: HTMLElement[] = [];

    for (const pos of positions) {
      const h = document.createElement('div');
      h.className = `chart-handle chart-handle--${pos}`;
      h.dataset.handle = pos;
      h.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        this.onHandleMouseDown(e, pos, chartId);
      });
      elements.push(h);
    }

    // Rotation handle
    const rot = document.createElement('div');
    rot.className = 'chart-handle chart-handle--rot';
    rot.dataset.handle = 'rot';
    rot.title = 'Rotate';
    rot.addEventListener('mousedown', (e) => {
      e.stopPropagation();
      this.onHandleMouseDown(e, 'rot', chartId);
    });
    elements.push(rot);

    return elements;
  }

  private setSelected(wrapper: HTMLElement, selected: boolean): void {
    wrapper.classList.toggle('chart-wrapper--selected', selected);
  }

  // ── context menu ────────────────────────────────────────────────────────────

  private showContextMenu(e: MouseEvent, chartId: string): void {
    const existing = document.querySelector('.chart-ctx-menu');
    if (existing) existing.remove();

    const menu = document.createElement('div');
    menu.className = 'chart-ctx-menu';
    menu.style.cssText = `
      position: fixed;
      left: ${e.clientX}px;
      top: ${e.clientY}px;
      background: var(--bg-elevated, #1e293b);
      border: 1px solid var(--border, #334155);
      border-radius: 8px;
      box-shadow: 0 8px 24px rgba(0,0,0,0.3);
      padding: 4px 0;
      z-index: 9999;
      min-width: 140px;
    `;

    const items: Array<{ label: string; action: () => void }> = [
      { label: 'Edit Chart…', action: () => this.callbacks.onEdit(chartId) },
      { label: 'Delete Chart', action: () => { this.callbacks.onDelete(chartId); menu.remove(); } },
    ];

    for (const item of items) {
      const btn = document.createElement('button');
      btn.textContent = item.label;
      btn.style.cssText = 'display:block;width:100%;text-align:left;padding:8px 14px;background:none;border:none;color:var(--text-primary,#f8fafc);cursor:pointer;font-size:13px;';
      btn.addEventListener('click', () => { item.action(); menu.remove(); });
      btn.addEventListener('mouseenter', () => { btn.style.background = 'var(--bg-hover, #334155)'; });
      btn.addEventListener('mouseleave', () => { btn.style.background = 'none'; });
      menu.appendChild(btn);
    }

    document.body.appendChild(menu);
    const close = (ev: MouseEvent) => {
      if (!menu.contains(ev.target as Node)) {
        menu.remove();
        document.removeEventListener('click', close, true);
      }
    };
    setTimeout(() => document.addEventListener('click', close, true), 0);
  }

  // ── drag handling ───────────────────────────────────────────────────────────

  private getChartFromId(chartId: string, charts: UserChart[]): UserChart | undefined {
    return charts.find((c) => c.id === chartId);
  }

  private onWrapperMouseDown(e: MouseEvent, chartId: string, wrapper: HTMLElement): void {
    if ((e.target as HTMLElement).dataset.handle) return; // let handle take over
    e.stopPropagation();

    if (this.selectedId !== chartId) {
      this.deselectAll();
      this.selectedId = chartId;
      this.setSelected(wrapper, true);
      this.callbacks.onSelectChange?.(chartId);
    }

    const rect = wrapper.getBoundingClientRect();
    this.dragState = {
      type: 'move',
      startMouseX: e.clientX,
      startMouseY: e.clientY,
      startLeft: parseFloat(wrapper.style.left),
      startTop: parseFloat(wrapper.style.top),
      startWidth: parseFloat(wrapper.style.width),
      startHeight: parseFloat(wrapper.style.height),
      startRotation: 0,
      centerX: rect.left + rect.width / 2,
      centerY: rect.top + rect.height / 2,
    };
  }

  private onHandleMouseDown(e: MouseEvent, pos: HandlePosition, chartId: string): void {
    e.preventDefault();
    const wrapper = this.wrappers.get(chartId);
    if (!wrapper) return;

    const rect = wrapper.getBoundingClientRect();
    const rotation = parseFloat(wrapper.style.transform?.match(/rotate\(([^d]+)deg\)/)?.[1] ?? '0');

    this.dragState = {
      type: pos === 'rot' ? 'rotate' : 'resize',
      handle: pos,
      startMouseX: e.clientX,
      startMouseY: e.clientY,
      startLeft: parseFloat(wrapper.style.left),
      startTop: parseFloat(wrapper.style.top),
      startWidth: parseFloat(wrapper.style.width),
      startHeight: parseFloat(wrapper.style.height),
      startRotation: rotation,
      centerX: rect.left + rect.width / 2,
      centerY: rect.top + rect.height / 2,
    };
  }

  private onMouseMove(e: MouseEvent): void {
    if (!this.dragState || !this.selectedId) return;

    const wrapper = this.wrappers.get(this.selectedId);
    if (!wrapper) return;

    const ds = this.dragState;
    const dx = e.clientX - ds.startMouseX;
    const dy = e.clientY - ds.startMouseY;

    if (ds.type === 'move') {
      const newLeft = Math.max(0, ds.startLeft + dx);
      const newTop = Math.max(0, ds.startTop + dy);
      wrapper.style.left = `${newLeft}px`;
      wrapper.style.top = `${newTop}px`;
    } else if (ds.type === 'rotate') {
      const angle = Math.atan2(e.clientY - ds.centerY, e.clientX - ds.centerX) * (180 / Math.PI) + 90;
      const snapped = Math.round(angle / 5) * 5;
      wrapper.style.transform = `rotate(${snapped}deg)`;
    } else if (ds.type === 'resize' && ds.handle) {
      this.applyResize(wrapper, ds, dx, dy);
    }
  }

  private applyResize(wrapper: HTMLElement, ds: DragState, dx: number, dy: number): void {
    const handle = ds.handle!;
    let newLeft = ds.startLeft;
    let newTop = ds.startTop;
    let newWidth = ds.startWidth;
    let newHeight = ds.startHeight;
    const minSize = 120;

    if (['nw', 'w', 'sw'].includes(handle)) {
      newLeft = ds.startLeft + dx;
      newWidth = Math.max(minSize, ds.startWidth - dx);
    }
    if (['ne', 'e', 'se'].includes(handle)) {
      newWidth = Math.max(minSize, ds.startWidth + dx);
    }
    if (['nw', 'n', 'ne'].includes(handle)) {
      newTop = ds.startTop + dy;
      newHeight = Math.max(minSize, ds.startHeight - dy);
    }
    if (['sw', 's', 'se'].includes(handle)) {
      newHeight = Math.max(minSize, ds.startHeight + dy);
    }

    wrapper.style.left = `${Math.max(0, newLeft)}px`;
    wrapper.style.top = `${Math.max(0, newTop)}px`;
    wrapper.style.width = `${newWidth}px`;
    wrapper.style.height = `${newHeight}px`;
  }

  private onMouseUp(_e: MouseEvent): void {
    if (!this.dragState || !this.selectedId) {
      this.dragState = null;
      return;
    }

    const wrapper = this.wrappers.get(this.selectedId);
    if (wrapper) {
      const rotation = parseFloat(
        wrapper.style.transform?.match(/rotate\(([^d]+)deg\)/)?.[1] ?? '0'
      );
      const patch: Partial<UserChart> = {
        left: parseFloat(wrapper.style.left),
        top: parseFloat(wrapper.style.top),
        width: parseFloat(wrapper.style.width),
        height: parseFloat(wrapper.style.height),
        rotation,
      };
      this.callbacks.onUpdate(this.selectedId, patch);
    }

    this.dragState = null;
  }
}
