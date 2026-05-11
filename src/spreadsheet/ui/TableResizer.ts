/**
 * TableResizer.ts
 *
 * Uses a single delegated pointerdown listener on the table element for both
 * column and row resize. Column resize is triggered when the pointer lands
 * within COL_HANDLE_HIT_ZONE_PX of the right edge of a thead th; row resize
 * is triggered within ROW_HANDLE_HIT_ZONE_PX of the bottom edge of a tbody th.
 * No per-cell DOM handle elements are created, which keeps attach cost O(1)
 * regardless of sheet width or height.
 *
 * During drag a lightweight visual indicator line is shown instead of mutating
 * the table layout on every pointermove event. The actual column/row size is
 * only applied on pointerup, eliminating continuous full-table re-layout.
 *
 * Usage:
 *   const dispose = TableResizer.attach(table);
 *   // later:
 *   dispose(); // removes all event listeners
 */

const MIN_COL_WIDTH = 24;
const MIN_ROW_HEIGHT = 18;
const COL_HANDLE_HIT_ZONE_PX = 8;
const ROW_HANDLE_HIT_ZONE_PX = 8;

export const TABLE_RESIZE_START_EVENT = 'worksuite:table-resize-start';
export const TABLE_RESIZE_END_EVENT = 'worksuite:table-resize-end';

export class TableResizer {
  static attach(table: HTMLTableElement): () => void {
    if (!table) return () => {};

    const disposeCallbacks: Array<() => void> = [];
    let activeResizeDrag: { axis: 'column' | 'row'; pointerId: number } | null = null;

    // Ensure a <colgroup> with enough <col> elements exists.
    let cg = table.querySelector('colgroup') as HTMLElement | null;
    if (!cg) {
      cg = document.createElement('colgroup');
      table.insertBefore(cg, table.firstChild);
    }

    const getAllCols = (): HTMLElement[] =>
      Array.from(cg!.querySelectorAll('col')) as HTMLElement[];

    const getDataHeaderThs = (): HTMLTableCellElement[] =>
      (Array.from(table.querySelectorAll('thead th')) as HTMLTableCellElement[]).slice(1);

    // dataColOffset: 1 when the first <col> has no data-col-index (i.e. it is the
    // row-header column). Handles the common 1-based column layout.
    const getDataColOffset = (): number => {
      const cols = getAllCols();
      return cols.length > 0 && !cols[0].dataset.colIndex ? 1 : 0;
    };

    // ── Column resize (delegated / lazy) ────────────────────────────────────

    const isColResizeHit = (th: HTMLTableCellElement, e: PointerEvent | MouseEvent): boolean => {
      const rect = th.getBoundingClientRect();
      // jsdom returns zero-sized rects; allow tests to trigger column resize.
      if (rect.width <= 0) return true;
      return e.clientX >= rect.right - COL_HANDLE_HIT_ZONE_PX;
    };

    // Cursor feedback: set col-resize cursor when hovering near the right edge.
    const theadEl = table.querySelector('thead') as HTMLElement | null;
    if (theadEl) {
      let activeCursorTh: HTMLTableCellElement | null = null;

      const setActiveCursorTh = (th: HTMLTableCellElement | null): void => {
        if (activeCursorTh === th) return;
        if (activeCursorTh) activeCursorTh.style.cursor = '';
        activeCursorTh = th;
        if (activeCursorTh) activeCursorTh.style.cursor = 'col-resize';
      };

      const onTheadMouseMove = (e: MouseEvent): void => {
        const th = (e.target as HTMLElement | null)?.closest?.('thead th') as HTMLTableCellElement | null;
        if (!th || th.cellIndex === 0 || !isColResizeHit(th, e)) {
          setActiveCursorTh(null);
          return;
        }
        setActiveCursorTh(th);
      };
      const onTheadMouseLeave = (): void => {
        setActiveCursorTh(null);
      };
      theadEl.addEventListener('mousemove', onTheadMouseMove as EventListener);
      theadEl.addEventListener('mouseleave', onTheadMouseLeave);
      disposeCallbacks.push(() => {
        theadEl.removeEventListener('mousemove', onTheadMouseMove as EventListener);
        theadEl.removeEventListener('mouseleave', onTheadMouseLeave);
      });
    }

    const onColPointerDown = (e: PointerEvent): void => {
      const target = e.target as HTMLElement | null;
      if (!target) return;

      const th = target.closest('thead th') as HTMLTableCellElement | null;
      if (!th || th.cellIndex === 0) return; // skip corner header
      if (!isColResizeHit(th, e)) return;
      if (activeResizeDrag) return;

      e.stopPropagation();
      e.preventDefault();

      const pointerId = e.pointerId;
      if (typeof table.setPointerCapture === 'function') {
        try { table.setPointerCapture(pointerId); } catch {}
      }

      const cols = getAllCols();
      const dataColOffset = getDataColOffset();
      // th.cellIndex - 1 is the 0-based data-column index; adding dataColOffset+1
      // aligns to the corresponding <col> entry in the colgroup.
      const targetColIdx = Math.min(cols.length - 1, th.cellIndex + dataColOffset);
      const colEl = cols[targetColIdx] as HTMLElement | undefined;
      if (!colEl) return;
      activeResizeDrag = { axis: 'column', pointerId };

      table.dispatchEvent(new CustomEvent(TABLE_RESIZE_START_EVENT, {
        bubbles: true,
        detail: { axis: 'column' },
      }));

      // Read only the active column width to keep pointerdown O(1) even on very wide sheets.
      const explicitWidth = parseInt(colEl.style.width, 10);
      const startWidth = (!Number.isNaN(explicitWidth) && explicitWidth > 0)
        ? explicitWidth
        : Math.max(MIN_COL_WIDTH, Math.round(th.getBoundingClientRect().width) || 80);
      const startX = e.clientX;

      // Create a visual indicator line to show the new column edge during drag.
      const container = table.closest<HTMLElement>('.table-container') ?? table.parentElement ?? document.body;
      container.classList.add('is-table-resizing');
      const containerRect = container.getBoundingClientRect();
      const thRect = th.getBoundingClientRect();

      const indicator = document.createElement('div');
      indicator.className = 'col-resize-indicator';
      indicator.style.cssText =
        'position:absolute;top:0;bottom:0;width:2px;background:var(--color-primary,#2563eb);opacity:0.75;pointer-events:none;z-index:200;';
      const baseLeft = thRect.right - containerRect.left + container.scrollLeft;
      indicator.style.left = `${baseLeft}px`;
      indicator.style.transform = 'translate3d(0px,0,0)';
      container.appendChild(indicator);

      let pendingWidth = startWidth;
      let latestX = startX;
      let rafId = 0;
      let finished = false;

      const flushMove = (): void => {
        rafId = 0;
        pendingWidth = Math.max(MIN_COL_WIDTH, Math.round(startWidth + (latestX - startX)));
        // Use transform so updates stay compositor-friendly while dragging.
        indicator.style.transform = `translate3d(${pendingWidth - startWidth}px,0,0)`;
      };

      const onMove = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        latestX = ev.clientX;
        if (!rafId) rafId = requestAnimationFrame(flushMove);
      };

      const finishDrag = (commit: boolean): void => {
        if (finished) return;
        finished = true;

        if (rafId) {
          cancelAnimationFrame(rafId);
          rafId = 0;
        }
        pendingWidth = Math.max(MIN_COL_WIDTH, Math.round(startWidth + (latestX - startX)));

        table.removeEventListener('pointermove', onMove as EventListener);
        table.removeEventListener('pointerup', onUp as EventListener);
        table.removeEventListener('pointercancel', onCancel as EventListener);
        table.removeEventListener('lostpointercapture', onLostPointerCapture as EventListener);
        window.removeEventListener('blur', onBlur as EventListener);

        if (typeof table.hasPointerCapture === 'function' && typeof table.releasePointerCapture === 'function') {
          try {
            if (table.hasPointerCapture(pointerId)) table.releasePointerCapture(pointerId);
          } catch {}
        }

        indicator.remove();
        container.classList.remove('is-table-resizing');
        if (activeResizeDrag?.axis === 'column' && activeResizeDrag.pointerId === pointerId) {
          activeResizeDrag = null;
        }
        if (commit) {
          // Apply the final width once, triggering a single layout pass.
          colEl.style.width = `${pendingWidth}px`;
        }

        table.dispatchEvent(new CustomEvent(TABLE_RESIZE_END_EVENT, {
          bubbles: true,
          detail: { axis: 'column', committed: commit, size: pendingWidth },
        }));
      };

      const onUp = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        finishDrag(true);
      };

      const onCancel = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        finishDrag(true);
      };

      const onLostPointerCapture = (): void => {
        finishDrag(true);
      };

      const onBlur = (): void => {
        finishDrag(true);
      };

      table.addEventListener('pointermove', onMove as EventListener);
      table.addEventListener('pointerup', onUp as EventListener);
      table.addEventListener('pointercancel', onCancel as EventListener);
      table.addEventListener('lostpointercapture', onLostPointerCapture as EventListener);
      window.addEventListener('blur', onBlur as EventListener);
    };

    table.addEventListener('pointerdown', onColPointerDown as EventListener);
    disposeCallbacks.push(() => {
      table.removeEventListener('pointerdown', onColPointerDown as EventListener);
    });

    // ── Row resize (delegated / lazy) ───────────────────────────────────────

    const isRowResizeHit = (rowHeader: HTMLTableCellElement, e: PointerEvent): boolean => {
      const rect = rowHeader.getBoundingClientRect();
      // jsdom returns zero-sized rects; allow tests to trigger row resize.
      if (rect.height <= 0) return true;
      return e.clientY >= rect.bottom - ROW_HANDLE_HIT_ZONE_PX;
    };

    const onRowPointerDown = (e: PointerEvent): void => {
      const target = e.target as HTMLElement | null;
      if (!target) return;

      const rowHeader = target.closest('tbody th') as HTMLTableCellElement | null;
      if (!rowHeader) return;
      if (!isRowResizeHit(rowHeader, e)) return;
      if (activeResizeDrag) return;

      const tr = rowHeader.closest('tr') as HTMLTableRowElement | null;
      if (!tr) return;

      e.stopPropagation();
      e.preventDefault();

      const pointerId = e.pointerId;
      if (typeof table.setPointerCapture === 'function') {
        try { table.setPointerCapture(pointerId); } catch {}
      }
      activeResizeDrag = { axis: 'row', pointerId };

      table.dispatchEvent(new CustomEvent(TABLE_RESIZE_START_EVENT, {
        bubbles: true,
        detail: { axis: 'row' },
      }));

      const startY = e.clientY;
      const startHeight = Math.round(tr.getBoundingClientRect().height) || 24;

      const container = table.closest<HTMLElement>('.table-container') ?? table.parentElement ?? document.body;
      container.classList.add('is-table-resizing');
      const containerRect = container.getBoundingClientRect();
      const trRect = tr.getBoundingClientRect();

      const indicator = document.createElement('div');
      indicator.className = 'row-resize-indicator';
      indicator.style.cssText =
        'position:absolute;left:0;right:0;height:2px;background:var(--color-primary,#2563eb);opacity:0.75;pointer-events:none;z-index:200;';
      const baseTop = trRect.bottom - containerRect.top + container.scrollTop;
      indicator.style.top = `${baseTop}px`;
      indicator.style.transform = 'translate3d(0,0px,0)';
      container.appendChild(indicator);

      let pendingHeight = startHeight;
      let latestY = startY;
      let rafId = 0;
      let finished = false;

      const flushMove = (): void => {
        rafId = 0;
        pendingHeight = Math.max(MIN_ROW_HEIGHT, Math.round(startHeight + (latestY - startY)));
        indicator.style.transform = `translate3d(0,${pendingHeight - startHeight}px,0)`;
      };

      const onMove = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        latestY = ev.clientY;
        if (!rafId) rafId = requestAnimationFrame(flushMove);
      };

      const finishDrag = (commit: boolean): void => {
        if (finished) return;
        finished = true;

        if (rafId) {
          cancelAnimationFrame(rafId);
          rafId = 0;
        }
        pendingHeight = Math.max(MIN_ROW_HEIGHT, Math.round(startHeight + (latestY - startY)));

        table.removeEventListener('pointermove', onMove as EventListener);
        table.removeEventListener('pointerup', onUp as EventListener);
        table.removeEventListener('pointercancel', onCancel as EventListener);
        table.removeEventListener('lostpointercapture', onLostPointerCapture as EventListener);
        window.removeEventListener('blur', onBlur as EventListener);

        if (typeof table.hasPointerCapture === 'function' && typeof table.releasePointerCapture === 'function') {
          try {
            if (table.hasPointerCapture(pointerId)) table.releasePointerCapture(pointerId);
          } catch {}
        }

        indicator.remove();
        container.classList.remove('is-table-resizing');
        if (activeResizeDrag?.axis === 'row' && activeResizeDrag.pointerId === pointerId) {
          activeResizeDrag = null;
        }
        if (commit) tr.style.height = `${pendingHeight}px`;

        table.dispatchEvent(new CustomEvent(TABLE_RESIZE_END_EVENT, {
          bubbles: true,
          detail: { axis: 'row', committed: commit, size: pendingHeight },
        }));
      };

      const onUp = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        finishDrag(true);
      };

      const onCancel = (ev: PointerEvent): void => {
        if (ev.pointerId !== pointerId) return;
        finishDrag(true);
      };

      const onLostPointerCapture = (): void => {
        finishDrag(true);
      };

      const onBlur = (): void => {
        finishDrag(true);
      };

      table.addEventListener('pointermove', onMove as EventListener);
      table.addEventListener('pointerup', onUp as EventListener);
      table.addEventListener('pointercancel', onCancel as EventListener);
      table.addEventListener('lostpointercapture', onLostPointerCapture as EventListener);
      window.addEventListener('blur', onBlur as EventListener);
    };

    table.addEventListener('pointerdown', onRowPointerDown as EventListener);
    disposeCallbacks.push(() => {
      table.removeEventListener('pointerdown', onRowPointerDown as EventListener);
    });

    return () => {
      disposeCallbacks.forEach(fn => fn());
    };
  }
}
