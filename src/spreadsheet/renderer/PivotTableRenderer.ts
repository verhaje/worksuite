// PivotTableRenderer.ts — Renders user-created pivot tables as interactive floating tables.
//
// Each pivot table gets a draggable wrapper div containing an HTML table.
// Double-click to edit configuration. Click × to delete.

import type { PivotTable, PivotTableData } from '../types';
import { computePivot } from '../data/PivotEngine';
import type { CellStore } from '../data/CellStore';

export interface PivotTableRendererCallbacks {
  onUpdate: (id: string, patch: Partial<PivotTable>) => void;
  onEdit: (id: string) => void;
  onDelete: (id: string) => void;
}

export class PivotTableRenderer {
  private readonly container: HTMLElement;
  private readonly callbacks: PivotTableRendererCallbacks;
  private readonly wrappers = new Map<string, HTMLElement>();

  private dragState: {
    id: string;
    startMouseX: number;
    startMouseY: number;
    startLeft: number;
    startTop: number;
  } | null = null;

  private readonly mouseMoveHandler: (e: MouseEvent) => void;
  private readonly mouseUpHandler: (e: MouseEvent) => void;

  constructor(tableContainer: HTMLElement, callbacks: PivotTableRendererCallbacks) {
    this.callbacks = callbacks;

    this.container = document.createElement('div');
    this.container.className = 'pivot-interactive-layer';
    this.container.style.cssText =
      'position:absolute;top:0;left:0;pointer-events:none;width:100%;height:0;z-index:20;';
    tableContainer.style.position = 'relative';
    tableContainer.appendChild(this.container);

    this.mouseMoveHandler = (e) => this.onMouseMove(e);
    this.mouseUpHandler = () => this.onMouseUp();
    document.addEventListener('mousemove', this.mouseMoveHandler);
    document.addEventListener('mouseup', this.mouseUpHandler);
  }

  dispose(): void {
    document.removeEventListener('mousemove', this.mouseMoveHandler);
    document.removeEventListener('mouseup', this.mouseUpHandler);
    this.container.remove();
  }

  /** Render or update the full set of pivot tables for the current sheet. */
  render(pivots: PivotTable[], stores: Map<string, CellStore>): void {
    const ids = new Set(pivots.map((p) => p.id));

    // Remove stale wrappers
    for (const [id, el] of this.wrappers) {
      if (!ids.has(id)) {
        el.remove();
        this.wrappers.delete(id);
      }
    }

    for (const pivot of pivots) {
      const data = computePivot(pivot, stores);
      const existing = this.wrappers.get(pivot.id);
      if (existing) {
        this.updateWrapper(existing, pivot, data);
      } else {
        const wrapper = this.createWrapper(pivot, data);
        this.container.appendChild(wrapper);
        this.wrappers.set(pivot.id, wrapper);
      }
    }
  }

  /** Remove all pivot tables from the overlay. */
  clear(): void {
    for (const el of this.wrappers.values()) el.remove();
    this.wrappers.clear();
  }

  // ── Private helpers ────────────────────────────────────────────────────────

  private createWrapper(pivot: PivotTable, data: PivotTableData | null): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'pivot-wrapper';
    wrapper.dataset.pivotId = pivot.id;
    wrapper.style.cssText = `
      position:absolute;
      left:${pivot.left}px;
      top:${pivot.top}px;
      pointer-events:all;
      cursor:move;
      z-index:20;
      background:var(--bg-elevated,#1e293b);
      border:2px solid var(--accent,#3b82f6);
      border-radius:6px;
      box-shadow:0 4px 20px rgba(0,0,0,.35);
      user-select:none;
      min-width:120px;
    `;

    // Header bar
    const header = document.createElement('div');
    header.className = 'pivot-wrapper__header';
    header.style.cssText =
      'display:flex;align-items:center;justify-content:space-between;padding:4px 8px;gap:8px;border-bottom:1px solid var(--border,#334155);';

    const title = document.createElement('span');
    title.className = 'pivot-wrapper__title';
    title.style.cssText = 'font-size:11px;font-weight:600;color:var(--text-secondary,#94a3b8);white-space:nowrap;';
    title.textContent = 'Pivot Table';
    header.appendChild(title);

    const btnRow = document.createElement('div');
    btnRow.style.cssText = 'display:flex;gap:4px;';

    const editBtn = this.makeHeaderBtn('✎', 'Edit pivot table', () => this.callbacks.onEdit(pivot.id));
    const delBtn = this.makeHeaderBtn('×', 'Delete pivot table', () => this.callbacks.onDelete(pivot.id));
    delBtn.style.fontSize = '16px';
    btnRow.appendChild(editBtn);
    btnRow.appendChild(delBtn);
    header.appendChild(btnRow);
    wrapper.appendChild(header);

    // Content area
    const content = document.createElement('div');
    content.className = 'pivot-wrapper__content';
    content.style.cssText = 'overflow:auto;max-width:800px;max-height:400px;';
    this.renderTableInto(content, pivot, data);
    wrapper.appendChild(content);

    // Drag on header
    header.addEventListener('mousedown', (e) => {
      if ((e.target as HTMLElement).tagName === 'BUTTON') return;
      e.preventDefault();
      const rect = wrapper.getBoundingClientRect();
      const containerRect = this.container.parentElement!.getBoundingClientRect();
      this.dragState = {
        id: pivot.id,
        startMouseX: e.clientX,
        startMouseY: e.clientY,
        startLeft: rect.left - containerRect.left + (this.container.parentElement?.scrollLeft ?? 0),
        startTop: rect.top - containerRect.top + (this.container.parentElement?.scrollTop ?? 0),
      };
    });

    return wrapper;
  }

  private updateWrapper(wrapper: HTMLElement, pivot: PivotTable, data: PivotTableData | null): void {
    wrapper.style.left = `${pivot.left}px`;
    wrapper.style.top = `${pivot.top}px`;

    const content = wrapper.querySelector<HTMLElement>('.pivot-wrapper__content');
    if (content) {
      this.renderTableInto(content, pivot, data);
    }
  }

  private renderTableInto(
    container: HTMLElement,
    pivot: PivotTable,
    data: PivotTableData | null,
  ): void {
    container.innerHTML = '';

    if (!data || (data.cells.length === 0 && data.colHeaders.length === 0)) {
      const empty = document.createElement('div');
      empty.style.cssText = 'padding:16px 20px;font-size:12px;color:var(--text-secondary,#94a3b8);';
      empty.textContent = pivot.valueFields.length === 0
        ? 'Double-click to configure…'
        : 'No data matches the current filter.';
      container.appendChild(empty);
      return;
    }

    const table = document.createElement('table');
    table.className = 'pivot-table';
    table.style.cssText =
      'border-collapse:collapse;font-size:12px;color:var(--text-primary,#f8fafc);min-width:100%;';

    const thead = document.createElement('thead');

    // Multi-level column header (one row per col field level + value row)
    const maxColLevels = Math.max(...data.colHeaders.map((h) => h.length), 1);
    for (let level = 0; level < maxColLevels; level++) {
      const tr = document.createElement('tr');

      // Corner cells for row fields
      for (let rf = 0; rf < Math.max(data.rowFieldNames.length, 1); rf++) {
        const th = buildTh(level === maxColLevels - 1 && rf < data.rowFieldNames.length
          ? (data.rowFieldNames[rf] ?? '')
          : '');
        th.style.cssText = HEADER_STYLE + 'text-align:left;min-width:80px;';
        tr.appendChild(th);
      }

      // Column headers for this level
      for (const colHeader of data.colHeaders) {
        const th = buildTh(colHeader[level] ?? '');
        th.style.cssText = HEADER_STYLE + 'text-align:right;min-width:80px;';
        tr.appendChild(th);
      }

      thead.appendChild(tr);
    }
    table.appendChild(thead);

    // Body rows
    const tbody = document.createElement('tbody');
    for (let ri = 0; ri < data.rowHeaders.length; ri++) {
      const tr = document.createElement('tr');
      tr.style.cssText = ri % 2 === 1 ? 'background:rgba(255,255,255,.04);' : '';

      // Row labels
      const rowLabel = data.rowHeaders[ri];
      const labelCount = Math.max(data.rowFieldNames.length, 1);
      for (let lv = 0; lv < labelCount; lv++) {
        const td = document.createElement('td');
        td.textContent = rowLabel[lv] ?? '';
        td.style.cssText = CELL_STYLE + 'font-weight:500;text-align:left;';
        tr.appendChild(td);
      }

      // Data cells
      const rowCells = data.cells[ri] ?? [];
      for (let ci = 0; ci < data.colHeaders.length; ci++) {
        const td = document.createElement('td');
        const val = rowCells[ci];
        td.textContent = val === null ? '' : formatPivotValue(val);
        td.style.cssText = CELL_STYLE + 'text-align:right;';
        tr.appendChild(td);
      }

      tbody.appendChild(tr);
    }
    table.appendChild(tbody);

    // Grand total row
    if (data.cells.length > 0) {
      const tfoot = document.createElement('tfoot');
      const tr = document.createElement('tr');
      tr.style.cssText = 'border-top:2px solid var(--border,#334155);font-weight:600;';

      const labelCount = Math.max(data.rowFieldNames.length, 1);
      for (let lv = 0; lv < labelCount; lv++) {
        const td = document.createElement('td');
        td.textContent = lv === 0 ? 'Grand Total' : '';
        td.style.cssText = CELL_STYLE + 'text-align:left;';
        tr.appendChild(td);
      }

      for (let ci = 0; ci < data.colHeaders.length; ci++) {
        const td = document.createElement('td');
        let total = 0;
        for (const rowCells of data.cells) {
          const v = rowCells[ci];
          if (typeof v === 'number') total += v;
        }
        td.textContent = formatPivotValue(total);
        td.style.cssText = CELL_STYLE + 'text-align:right;';
        tr.appendChild(td);
      }

      tfoot.appendChild(tr);
      table.appendChild(tfoot);
    }

    container.appendChild(table);

    // Double-click on the table body opens the config dialog
    table.addEventListener('dblclick', () => this.callbacks.onEdit(pivot.id));
  }

  private makeHeaderBtn(label: string, title: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.textContent = label;
    btn.title = title;
    btn.style.cssText =
      'background:transparent;border:none;color:var(--text-secondary,#94a3b8);' +
      'cursor:pointer;padding:0 3px;font-size:13px;line-height:1;border-radius:3px;';
    btn.addEventListener('mouseenter', () => {
      btn.style.color = 'var(--text-primary,#f8fafc)';
      btn.style.background = 'var(--bg-hover,#334155)';
    });
    btn.addEventListener('mouseleave', () => {
      btn.style.color = 'var(--text-secondary,#94a3b8)';
      btn.style.background = 'transparent';
    });
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      onClick();
    });
    return btn;
  }

  private onMouseMove(e: MouseEvent): void {
    if (!this.dragState) return;
    const dx = e.clientX - this.dragState.startMouseX;
    const dy = e.clientY - this.dragState.startMouseY;
    const newLeft = Math.max(0, this.dragState.startLeft + dx);
    const newTop = Math.max(0, this.dragState.startTop + dy);

    const wrapper = this.wrappers.get(this.dragState.id);
    if (wrapper) {
      wrapper.style.left = `${newLeft}px`;
      wrapper.style.top = `${newTop}px`;
    }
  }

  private onMouseUp(): void {
    if (!this.dragState) return;
    const { id } = this.dragState;
    const wrapper = this.wrappers.get(id);
    if (wrapper) {
      const newLeft = parseInt(wrapper.style.left, 10);
      const newTop = parseInt(wrapper.style.top, 10);
      this.callbacks.onUpdate(id, { left: newLeft, top: newTop });
    }
    this.dragState = null;
  }
}

// ── Style constants ───────────────────────────────────────────────────────────

const HEADER_STYLE =
  'padding:5px 10px;background:var(--bg-surface,#0f172a);border:1px solid var(--border,#334155);font-weight:600;white-space:nowrap;';

const CELL_STYLE =
  'padding:4px 10px;border:1px solid var(--border,#334155);white-space:nowrap;';

// ── Helpers ───────────────────────────────────────────────────────────────────

function buildTh(text: string): HTMLTableCellElement {
  const th = document.createElement('th') as unknown as HTMLTableCellElement;
  th.textContent = text;
  return th;
}

function formatPivotValue(v: number | string | null): string {
  if (v === null) return '';
  if (typeof v === 'number') {
    // Round to at most 6 significant digits to avoid floating point noise
    if (Number.isInteger(v)) return String(v);
    const rounded = parseFloat(v.toPrecision(10));
    return String(rounded);
  }
  return String(v);
}
