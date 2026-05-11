// TableGridRenderer.ts — Renders TableEditorData as a CSS Grid layout.
//
// Supports two modes:
//   - 'view': read-only static rendering (for document display)
//   - 'edit': interactive cells with data attributes for event wiring

import type {
  TableEditorData,
  TableEditorCell,
  TableEditorCellBorder,
  CellContent,
} from './types.js';
import { resolveEffectiveCellStyle } from './TableEditorUtils.js';

// ── Options ───────────────────────────────────────────────────────────────────

export interface TableGridRendererOptions {
  /** Render mode: 'view' for read-only, 'edit' for interactive. */
  mode: 'view' | 'edit';
  /** Additional CSS class added to the grid root. */
  className?: string;
}

// ── Renderer ──────────────────────────────────────────────────────────────────

export class TableGridRenderer {
  /**
   * Renders the table data into a CSS Grid container element.
   * Returns the root div that can be appended to the DOM.
   */
  render(data: TableEditorData, options: TableGridRendererOptions): HTMLElement {
    const grid = document.createElement('div');
    grid.className = ['te-grid', options.className ?? ''].filter(Boolean).join(' ');

    // Compute grid template from column widths and row heights
    grid.style.gridTemplateColumns = data.columns.map(c => c.width).join(' ');
    grid.style.gridTemplateRows = data.rows
      .map(r => r.height ?? 'auto')
      .join(' ');

    // Render each cell
    for (let r = 0; r < data.rows.length; r++) {
      const row = data.rows[r];
      for (let c = 0; c < row.cells.length; c++) {
        const cell = row.cells[c];
        if (cell.hidden) continue;

        const cellEl = this.renderCell(data, cell, r, c, options);
        grid.appendChild(cellEl);
      }
    }

    return grid;
  }

  // ── Cell rendering ──────────────────────────────────────────────────────────

  private renderCell(
    data: TableEditorData,
    cell: TableEditorCell,
    rowIdx: number,
    colIdx: number,
    options: TableGridRendererOptions,
  ): HTMLElement {
    const el = document.createElement('div');
    el.className = 'te-grid-cell';

    // Grid placement (1-based CSS grid lines)
    const gridRowStart = rowIdx + 1;
    const gridRowEnd = gridRowStart + cell.rowSpan;
    const gridColStart = colIdx + 1;
    const gridColEnd = gridColStart + cell.colSpan;
    el.style.gridRow = `${gridRowStart} / ${gridRowEnd}`;
    el.style.gridColumn = `${gridColStart} / ${gridColEnd}`;

    // Data attributes for event delegation
    el.dataset['row'] = String(rowIdx);
    el.dataset['col'] = String(colIdx);

    if (cell.isHeader) el.classList.add('te-grid-cell--header');

    // Apply visual styles
    this.applyCellStyles(el, data, cell, rowIdx, colIdx);

    // Render cell content
    this.renderCellContent(el, cell, options);

    // Make editable in edit mode
    if (options.mode === 'edit') {
      el.setAttribute('tabindex', '0');
    }

    return el;
  }

  private applyCellStyles(
    el: HTMLElement,
    data: TableEditorData,
    cell: TableEditorCell,
    rowIdx: number,
    colIdx: number,
  ): void {
    const s = el.style;

    // Resolve themed styles
    const effective = resolveEffectiveCellStyle(data, rowIdx, colIdx);
    if (effective.backgroundColor) s.backgroundColor = effective.backgroundColor;
    if (effective.textColor) s.color = effective.textColor;
    s.fontWeight = effective.fontWeight;
    s.fontStyle = cell.fontStyle ?? 'normal';
    s.textDecoration = cell.textDecoration ?? 'none';
    if (cell.fontFamily) s.fontFamily = cell.fontFamily;
    if (cell.fontSize) s.fontSize = cell.fontSize;

    // Text alignment
    s.textAlign = cell.textAlign;

    // Vertical alignment
    switch (cell.verticalAlign) {
      case 'top': s.justifyContent = 'flex-start'; break;
      case 'bottom': s.justifyContent = 'flex-end'; break;
      case 'middle': default: s.justifyContent = 'center'; break;
    }

    // Cell padding
    if (cell.padding) {
      const { top = 0, right = 0, bottom = 0, left = 0 } = cell.padding;
      s.padding = `${top}px ${right}px ${bottom}px ${left}px`;
    }

    // Borders
    const { borders } = cell;
    const defaultBorder = data.defaultBorder;
    const themeWhole = data.theme?.whole;
    const sides = ['top', 'bottom', 'left', 'right'] as const;

    for (const side of sides) {
      const border: TableEditorCellBorder | undefined = borders[side] ?? defaultBorder;
      if (border) {
        const w = border.width ?? 1;
        const style = border.style ?? 'solid';
        const color = border.color ?? themeWhole?.borderColor ?? 'var(--te-border-color)';
        const prop = `border${side.charAt(0).toUpperCase() + side.slice(1)}`;
        (s as unknown as Record<string, string>)[prop] = `${w}px ${style} ${color}`;
      }
    }
  }

  // ── Content rendering ───────────────────────────────────────────────────────

  private renderCellContent(
    el: HTMLElement,
    cell: TableEditorCell,
    options: TableGridRendererOptions,
  ): void {
    // If the cell has children, render them
    if (cell.children.length > 0) {
      for (const child of cell.children) {
        const childEl = this.renderContentItem(child, options);
        el.appendChild(childEl);
      }
      return;
    }

    // Fallback: render legacy 'content' field
    if (options.mode === 'edit') {
      el.contentEditable = 'true';
      el.spellcheck = true;
    }
    el.textContent = cell.content;
  }

  private renderContentItem(content: CellContent, options: TableGridRendererOptions): HTMLElement {
    switch (content.type) {
      case 'text':
        return this.renderTextContent(content.html, options);
      case 'image':
        return this.renderImageContent(content);
      case 'shape':
        return this.renderShapeContent(content);
      case 'table':
        return this.renderNestedTable(content.data, options);
    }
  }

  private renderTextContent(html: string, options: TableGridRendererOptions): HTMLElement {
    const el = document.createElement('div');
    el.className = 'te-content-text';
    if (options.mode === 'edit') {
      el.contentEditable = 'true';
      el.spellcheck = true;
    }
    el.innerHTML = html;
    return el;
  }

  private renderImageContent(content: CellContent & { type: 'image' }): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'te-content-image';
    const img = document.createElement('img');
    img.src = content.src;
    img.style.width = content.width;
    img.style.height = content.height;
    if (content.alt) img.alt = content.alt;
    img.draggable = false;
    wrapper.appendChild(img);
    return wrapper;
  }

  private renderShapeContent(content: CellContent & { type: 'shape' }): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'te-content-shape';
    wrapper.style.width = content.width;
    wrapper.style.height = content.height;
    wrapper.innerHTML = content.svg;
    return wrapper;
  }

  private renderNestedTable(data: TableEditorData, options: TableGridRendererOptions): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'te-content-nested-table';
    // Recursive render — always in view mode for nested tables
    const nestedGrid = this.render(data, { mode: options.mode === 'edit' ? 'view' : 'view' });
    wrapper.appendChild(nestedGrid);
    return wrapper;
  }
}
