// VirtualRowRenderer.ts - Append-on-scroll virtual row management
//
// After SheetRenderer renders an initial batch of rows, this class takes
// ownership of the <tbody> and appends new row batches as the user scrolls
// toward the bottom. Rows already in the DOM are never removed (append-only),
// so the CellEditor and selection system work without modification.
//
// Memory benefit: a 10,000-row sheet initially renders ~200 rows instead of
// 10,020 — ~98% fewer DOM nodes on first load. Memory grows incrementally
// only as the user actually scrolls into unseen rows.
//
// Formula values for newly appended rows come from the XLSX-cached results
// stored in CellStore (populated during WorkbookManager.loadSheet). This
// avoids costly formula re-evaluation for off-screen rows.

import type { CellStore } from '../data/CellStore';
import type { StyleResult, SheetModel } from '../types';
import { StyleApplicator } from '../styles/StyleApplicator';
import { CellReference } from '../core/CellReference';
import { SheetRenderer } from './SheetRenderer';
import type { VisibilityManager } from '../data/VisibilityManager';
import type { FreezePaneManager } from '../data/FreezePaneManager';

export interface VirtualRowRendererOptions {
  store: CellStore;
  styles: StyleResult;
  sheetModel: SheetModel;
  /** Total rows to eventually render (data maxRow + EXTRA_ROWS). */
  totalRows: number;
  /** Total columns per row (data maxCol + EXTRA_COLS). */
  totalCols: number;
  /** Visibility manager for hidden rows/columns (optional) */
  visibilityManager?: VisibilityManager;
  /** Freeze pane manager for frozen rows/columns (optional) */
  freezePaneManager?: FreezePaneManager;
}

/**
 * Manages incremental row appending for large sheets. Attach after the initial
 * render; rows are added in batches of BATCH_SIZE whenever the scroll sentinel
 * enters the IntersectionObserver root margin.
 */
export class VirtualRowRenderer {
  /** Rows appended per scroll trigger. */
  static readonly BATCH_SIZE = 100;
  /** Upper/lower bounds for columns appended on each horizontal trigger. */
  static readonly COL_BATCH_SIZE_MAX = 24;
  static readonly COL_BATCH_SIZE_MIN = 8;
  /** Target number of new cells appended per horizontal batch. */
  private static readonly COL_APPEND_CELL_BUDGET = 3200;
  private static readonly HORIZONTAL_PREFETCH_PX = 900;

  private renderedToRow: number;
  private renderedToCol: number;
  private readonly totalRows: number;
  private readonly totalCols: number;
  private table: HTMLTableElement | null = null;
  private headerRow: HTMLTableRowElement | null = null;
  private tbody: HTMLTableSectionElement | null = null;
  private scrollContainer: HTMLElement | null = null;
  private sentinel: HTMLTableRowElement | null = null;
  private observer: IntersectionObserver | null = null;
  private isRendering = false;
  private isAppendingCols = false;
  private horizontalRafId: number | null = null;

  private readonly store: CellStore;
  private readonly styles: StyleResult;
  private readonly sheetModel: SheetModel;
  private readonly visibilityManager?: VisibilityManager;
  private readonly freezePaneManager?: FreezePaneManager;

  constructor(options: VirtualRowRendererOptions, initialRenderedRow: number, initialRenderedCol: number) {
    this.store = options.store;
    this.styles = options.styles;
    this.sheetModel = options.sheetModel;
    this.totalRows = options.totalRows;
    this.totalCols = options.totalCols;
    this.renderedToRow = initialRenderedRow;
    this.renderedToCol = Math.max(1, Math.min(initialRenderedCol, this.totalCols));
    this.visibilityManager = options.visibilityManager;
    this.freezePaneManager = options.freezePaneManager;
  }

  /** The highest row index currently in the DOM (for cache bookkeeping). */
  get currentRenderedRow(): number {
    return this.renderedToRow;
  }

  /**
   * Attach to the table tbody and begin observing for scroll.
   * Must be called after the table is mounted in the DOM.
   */
  attach(table: HTMLTableElement, scrollContainer: HTMLElement): void {
    this.table = table;
    this.scrollContainer = scrollContainer;
    this.tbody = table.querySelector('tbody');
    this.headerRow = table.querySelector('thead tr');

    if (!this.tbody) return;

    // Recompute rendered column count from actual table DOM so cache restore stays accurate.
    if (this.headerRow) {
      const headerCols = Math.max(0, this.headerRow.querySelectorAll('th').length - 1);
      if (headerCols > 0) {
        this.renderedToCol = Math.min(this.totalCols, headerCols);
      }
    }

    if (this.renderedToRow >= this.totalRows) return;

    this.addSentinel();

    this.observer = new IntersectionObserver(
      (entries) => {
        if (entries[0]?.isIntersecting && !this.isRendering) {
          void this.appendNextBatch();
        }
      },
      { root: scrollContainer, rootMargin: '400px' },
    );

    if (this.sentinel) this.observer.observe(this.sentinel);

    this.attachHorizontalScroll();
  }

  /**
   * Detach observers without removing rendered rows. Call when the sheet is
   * hidden so the observer does not fire for an off-screen container.
   */
  dispose(): void {
    this.observer?.disconnect();
    this.observer = null;
    this.sentinel?.remove();
    this.sentinel = null;
    if (this.scrollContainer) {
      this.scrollContainer.removeEventListener('scroll', this.onHorizontalScroll);
    }
    this.scrollContainer = null;
    if (this.horizontalRafId !== null) {
      cancelAnimationFrame(this.horizontalRafId);
      this.horizontalRafId = null;
    }
  }

  // ---- Private helpers ----

  private addSentinel(): void {
    if (!this.tbody) return;
    this.sentinel?.remove();

    const tr = document.createElement('tr');
    tr.className = 'vr-sentinel';
    tr.setAttribute('aria-hidden', 'true');
    tr.style.cssText = 'height:1px;visibility:hidden;';
    const td = document.createElement('td');
    td.style.cssText = 'padding:0;border:none;height:1px;';
    tr.appendChild(td);
    this.tbody.appendChild(tr);
    this.sentinel = tr;
  }

  private async appendNextBatch(): Promise<void> {
    if (this.isRendering || !this.tbody) return;
    this.isRendering = true;

    const startRow = this.renderedToRow + 1;
    const endRow = Math.min(this.totalRows, startRow + VirtualRowRenderer.BATCH_SIZE - 1);

    // Remove sentinel before inserting rows so the new sentinel lands at the bottom.
    this.sentinel?.remove();
    this.sentinel = null;

    const frag = document.createDocumentFragment();
    for (let row = startRow; row <= endRow; row++) {
      // Skip hidden rows
      if (this.visibilityManager?.isRowHidden(row)) continue;
      frag.appendChild(this.buildRow(row));
    }

    this.tbody.appendChild(frag);
    this.renderedToRow = endRow;

    if (this.renderedToRow < this.totalRows) {
      this.addSentinel();
      if (this.observer && this.sentinel) {
        this.observer.observe(this.sentinel);
      }
    } else {
      this.dispose();
    }

    this.isRendering = false;
  }

  private buildRow(row: number): HTMLTableRowElement {
    const tr = document.createElement('tr');

    // Apply frozen row classes if applicable
    const freezePane = this.freezePaneManager?.getFreezePane();
    if (freezePane && row <= freezePane.frozenRows) {
      tr.classList.add('frozen-row');
      if (row === freezePane.frozenRows) {
        tr.classList.add('frozen-row-last');
      }
    }

    const rowHeader = document.createElement('th');
    rowHeader.textContent = String(row);
    rowHeader.dataset.rowIndex = String(row);
    tr.appendChild(rowHeader);

    for (let col = 1; col <= this.renderedToCol; col++) {
      // Skip hidden columns
      if (this.visibilityManager?.isColumnHidden(col)) continue;
      const td = this.buildCell(row, col);
      if (td) tr.appendChild(td);
    }

    return tr;
  }

  private buildCell(row: number, col: number): HTMLTableCellElement | null {
    const key = `${row}-${col}`;
    if (this.sheetModel.coveredMap.has(key)) return null;

    const td = document.createElement('td');
    td.dataset.rowIndex = String(row);
    td.dataset.colIndex = String(col);

    // Apply frozen column classes if applicable
    const freezePane = this.freezePaneManager?.getFreezePane();
    if (freezePane && col <= freezePane.frozenCols) {
      td.classList.add('frozen-col');
      if (col === freezePane.frozenCols) {
        td.classList.add('frozen-col-last');
      }
    }

    const cellData = this.store.get(row, col);

    if (cellData) {
      const value = cellData.value ?? '';
      td.dataset.value = String(value);

      const styleIdx = cellData.styleIndex != null ? String(cellData.styleIndex) : null;
      const baseStyle = StyleApplicator.getCellStyle(
        null,
        this.styles.cellXfs,
        this.styles.fonts,
        this.styles.themeColors,
        this.styles.fills,
        this.styles.borders,
        this.styles.cellStyleXfs,
        styleIdx,
      );

      let cellStyle = baseStyle;
      if (cellData.richText && cellData.richText.length > 0) {
        const baseline = baseStyle?.type === 'single' ? baseStyle.style : {};
        cellStyle = StyleApplicator.richRunsToCellStyle(cellData.richText, baseline, this.styles.themeColors);
      }

      SheetRenderer.applyCellContent(
        td,
        value,
        cellStyle,
        this.sheetModel,
        key,
        cellData.numberFormat
          ?? SheetRenderer.resolveNumFmt(null, this.styles, styleIdx),
        cellData.styleIndex ?? null,
      );
    } else {
      td.dataset.value = '';
      td.classList.add('empty-cell');
    }

    return td;
  }

  private attachHorizontalScroll(): void {
    if (!this.scrollContainer) return;
    this.scrollContainer.removeEventListener('scroll', this.onHorizontalScroll);
    this.scrollContainer.addEventListener('scroll', this.onHorizontalScroll, { passive: true });
    this.scheduleHorizontalCheck();
  }

  private readonly onHorizontalScroll = (): void => {
    this.scheduleHorizontalCheck();
  };

  private scheduleHorizontalCheck(): void {
    if (this.horizontalRafId !== null) return;
    this.horizontalRafId = requestAnimationFrame(() => {
      this.horizontalRafId = null;
      void this.checkHorizontalPrefetch();
    });
  }

  private async checkHorizontalPrefetch(): Promise<void> {
    const container = this.scrollContainer;
    if (!container) return;
    if (this.renderedToCol >= this.totalCols) return;
    if (this.isAppendingCols) return;

    const rightEdge = container.scrollLeft + container.clientWidth;
    const triggerAt = container.scrollWidth - VirtualRowRenderer.HORIZONTAL_PREFETCH_PX;
    if (rightEdge >= triggerAt) {
      await this.appendNextColBatch();
    }
  }

  private async appendNextColBatch(): Promise<void> {
    if (this.isAppendingCols) return;
    if (!this.table || !this.tbody || !this.headerRow) return;
    if (this.renderedToCol >= this.totalCols) return;

    this.isAppendingCols = true;
    try {
      const startCol = this.renderedToCol + 1;
      const bodyRows = Array.from(this.tbody.querySelectorAll('tr')).filter((tr) => !tr.classList.contains('vr-sentinel'));
      const activeRowCount = Math.max(1, bodyRows.length);
      const budgetCols = Math.floor(VirtualRowRenderer.COL_APPEND_CELL_BUDGET / activeRowCount);
      const colBatchSize = Math.max(
        VirtualRowRenderer.COL_BATCH_SIZE_MIN,
        Math.min(VirtualRowRenderer.COL_BATCH_SIZE_MAX, budgetCols),
      );
      const endCol = Math.min(this.totalCols, startCol + colBatchSize - 1);

      const colgroup = this.table.querySelector('colgroup');
      if (!colgroup) return;

      const colFrag = document.createDocumentFragment();
      const headerFrag = document.createDocumentFragment();

      for (let col = startCol; col <= endCol; col++) {
        const colEl = document.createElement('col');
        colEl.dataset.colIndex = String(col);
        colEl.style.width = '80px';
        colFrag.appendChild(colEl);

        const th = document.createElement('th');
        th.textContent = CellReference.columnIndexToName(col);
        th.dataset.colIndex = String(col);
        headerFrag.appendChild(th);
      }

      colgroup.appendChild(colFrag);
      this.headerRow.appendChild(headerFrag);

      for (const tr of bodyRows) {
        const rowHeader = tr.querySelector('th');
        const row = Number(rowHeader?.dataset.rowIndex ?? '0');
        if (!Number.isFinite(row) || row <= 0) continue;
        for (let col = startCol; col <= endCol; col++) {
          const td = this.buildCell(row, col);
          if (td) tr.appendChild(td);
        }
      }

      this.renderedToCol = endCol;
      if (this.renderedToCol < this.totalCols) {
        this.scheduleHorizontalCheck();
      }
    } finally {
      this.isAppendingCols = false;
    }
  }
}
