export interface WordTableResizerCallbacks {
  onColumnResize?: (tableIndex: number, columnIndex: number, widthPx: number) => void;
  onRowResize?: (tableIndex: number, rowIndex: number, heightPx: number) => void;
  onTableMove?: (tableIndex: number, deltaXPx: number, deltaYPx: number) => void;
}

export class WordTableResizer {
  static attach(renderedDocument: HTMLElement, enabled: boolean, callbacks?: WordTableResizerCallbacks): () => void {
    if (!enabled) {
      return () => {};
    }

    const disposers: Array<() => void> = [];
    const wrappers = Array.from(renderedDocument.querySelectorAll<HTMLElement>('.docx-table-wrapper'));

    wrappers.forEach((wrapper) => {
      const table = wrapper.querySelector<HTMLTableElement>('table');
      if (!table) {
        return;
      }
      disposers.push(this.attachTable(wrapper, table, callbacks));
    });

    return () => {
      disposers.forEach((dispose) => {
        try {
          dispose();
        } catch {
          // no-op
        }
      });
    };
  }

  private static attachTable(wrapper: HTMLElement, table: HTMLTableElement, callbacks?: WordTableResizerCallbacks): () => void {
    const disposers: Array<() => void> = [];

    const tablePathRaw = wrapper.dataset.docPath ?? table.dataset.docPath ?? '';
    const tablePath = tablePathRaw.split('.').map((token) => Number.parseInt(token, 10)).filter((value) => Number.isFinite(value));
    const tableIndex = tablePath.length > 0 ? tablePath[0] : null;

    wrapper.classList.add('word-table-resizable');
    wrapper.style.position = wrapper.style.position || 'relative';

    const rows = Array.from(table.querySelectorAll('tr')) as HTMLTableRowElement[];
    if (rows.length === 0) {
      return () => {
        wrapper.classList.remove('word-table-resizable');
      };
    }

    const firstRowCells = Array.from(rows[0].children).filter((el) => el instanceof HTMLTableCellElement) as HTMLTableCellElement[];
    if (firstRowCells.length === 0) {
      return () => {
        wrapper.classList.remove('word-table-resizable');
      };
    }

    // Use the existing colgroup rendered from model column widths, or create one as a fallback.
    let colgroup = table.querySelector<HTMLElement>('colgroup');
    let insertedColgroup = false;
    if (!colgroup) {
      const colCount = firstRowCells.reduce((sum, cell) => sum + Math.max(1, cell.colSpan || 1), 0);
      if (colCount <= 0) {
        return () => {
          wrapper.classList.remove('word-table-resizable');
        };
      }
      colgroup = document.createElement('colgroup');
      const firstRowRectWidth = Math.max(1, rows[0].getBoundingClientRect().width);
      const baseColWidth = Math.max(24, Math.round(firstRowRectWidth / colCount));
      for (let colIndex = 0; colIndex < colCount; colIndex++) {
        const col = document.createElement('col');
        col.style.width = `${baseColWidth}px`;
        colgroup.appendChild(col);
      }
      table.insertBefore(colgroup, table.firstChild);
      insertedColgroup = true;
    }

    // Freeze the current column widths from layout before switching to fixed layout,
    // so the table does not reflow and change apparent column sizes.
    const cols = Array.from(colgroup.querySelectorAll('col')) as HTMLElement[];
    cols.forEach((col) => {
      if (!col.style.width) {
        col.style.width = `${Math.max(24, Math.round(col.getBoundingClientRect().width))}px`;
      }
    });

    table.style.tableLayout = 'fixed';
    if (!table.style.width) {
      table.style.width = `${Math.max(240, Math.round(table.getBoundingClientRect().width))}px`;
    }

    disposers.push(() => {
      if (insertedColgroup && colgroup!.parentElement) {
        colgroup!.parentElement.removeChild(colgroup!);
      }
    });

    cols.forEach((colEl, colIndex) => {
      const cell = firstRowCells[Math.min(colIndex, firstRowCells.length - 1)];
      if (!cell) {
        return;
      }

      cell.style.position = cell.style.position || 'relative';
      const handle = document.createElement('div');
      handle.className = 'word-table-col-resize-handle';
      handle.title = 'Resize column';
      cell.appendChild(handle);

      let pointerMove: ((event: PointerEvent) => void) | null = null;
      let pointerUp: ((event: PointerEvent) => void) | null = null;

      const onPointerDown = (event: PointerEvent): void => {
        event.preventDefault();
        event.stopPropagation();

        const startX = event.clientX;
        const startWidth = colEl.getBoundingClientRect().width || 24;

        pointerMove = (moveEvent: PointerEvent) => {
          moveEvent.preventDefault();
          const deltaX = moveEvent.clientX - startX;
          const nextWidth = Math.max(24, Math.round(startWidth + deltaX));
          colEl.style.width = `${nextWidth}px`;
        };

        pointerUp = () => {
          if (tableIndex !== null && callbacks?.onColumnResize) {
            callbacks.onColumnResize(tableIndex, colIndex, Math.max(24, Math.round(colEl.getBoundingClientRect().width || 24)));
          }
          document.removeEventListener('pointermove', pointerMove as EventListener);
          document.removeEventListener('pointerup', pointerUp as EventListener);
          pointerMove = null;
          pointerUp = null;
        };

        document.addEventListener('pointermove', pointerMove as EventListener);
        document.addEventListener('pointerup', pointerUp as EventListener);
      };

      handle.addEventListener('pointerdown', onPointerDown as EventListener);
      disposers.push(() => {
        handle.removeEventListener('pointerdown', onPointerDown as EventListener);
        if (handle.parentElement) {
          handle.parentElement.removeChild(handle);
        }
      });
    });

    rows.forEach((row, rowIndex) => {
      row.style.position = row.style.position || 'relative';
      const rowHandle = document.createElement('div');
      rowHandle.className = 'word-table-row-resize-handle';
      rowHandle.title = 'Resize row';
      row.appendChild(rowHandle);

      let pointerMove: ((event: PointerEvent) => void) | null = null;
      let pointerUp: ((event: PointerEvent) => void) | null = null;

      const onPointerDown = (event: PointerEvent): void => {
        event.preventDefault();
        event.stopPropagation();

        rowHandle.classList.add('word-table-row-resize-handle--active');
        const startY = event.clientY;
        const startHeight = row.getBoundingClientRect().height || 24;

        pointerMove = (moveEvent: PointerEvent) => {
          moveEvent.preventDefault();
          const deltaY = moveEvent.clientY - startY;
          const nextHeight = Math.max(20, Math.round(startHeight + deltaY));
          row.style.height = `${nextHeight}px`;
        };

        pointerUp = () => {
          rowHandle.classList.remove('word-table-row-resize-handle--active');
          if (tableIndex !== null && callbacks?.onRowResize) {
            callbacks.onRowResize(tableIndex, rowIndex, Math.max(20, Math.round(row.getBoundingClientRect().height || 20)));
          }
          document.removeEventListener('pointermove', pointerMove as EventListener);
          document.removeEventListener('pointerup', pointerUp as EventListener);
          pointerMove = null;
          pointerUp = null;
        };

        document.addEventListener('pointermove', pointerMove as EventListener);
        document.addEventListener('pointerup', pointerUp as EventListener);
      };

      rowHandle.addEventListener('pointerdown', onPointerDown as EventListener);
      disposers.push(() => {
        rowHandle.removeEventListener('pointerdown', onPointerDown as EventListener);
        if (rowHandle.parentElement) {
          rowHandle.parentElement.removeChild(rowHandle);
        }
      });
    });

    const tableHandle = document.createElement('div');
    tableHandle.className = 'word-table-size-handle';
    tableHandle.title = 'Resize table';
    wrapper.appendChild(tableHandle);

    let tablePointerMove: ((event: PointerEvent) => void) | null = null;
    let tablePointerUp: ((event: PointerEvent) => void) | null = null;

    const onTablePointerDown = (event: PointerEvent): void => {
      event.preventDefault();
      event.stopPropagation();

      const startX = event.clientX;
      const startY = event.clientY;
      const startWidth = table.getBoundingClientRect().width || 320;
      const startHeight = table.getBoundingClientRect().height || 120;
      const startRowHeights = rows.map((row) => row.getBoundingClientRect().height || 24);

      tablePointerMove = (moveEvent: PointerEvent) => {
        moveEvent.preventDefault();

        const nextWidth = Math.max(160, Math.round(startWidth + (moveEvent.clientX - startX)));
        const nextHeight = Math.max(80, Math.round(startHeight + (moveEvent.clientY - startY)));

        table.style.width = `${nextWidth}px`;

        const ratioY = nextHeight / Math.max(1, startHeight);
        rows.forEach((row, index) => {
          const scaledHeight = Math.max(20, Math.round(startRowHeights[index] * ratioY));
          row.style.height = `${scaledHeight}px`;
        });

        updateMoveAnchorPosition();
      };

      tablePointerUp = () => {
        document.removeEventListener('pointermove', tablePointerMove as EventListener);
        document.removeEventListener('pointerup', tablePointerUp as EventListener);
        tablePointerMove = null;
        tablePointerUp = null;
      };

      document.addEventListener('pointermove', tablePointerMove as EventListener);
      document.addEventListener('pointerup', tablePointerUp as EventListener);
    };

    tableHandle.addEventListener('pointerdown', onTablePointerDown as EventListener);
    disposers.push(() => {
      tableHandle.removeEventListener('pointerdown', onTablePointerDown as EventListener);
      if (tableHandle.parentElement) {
        tableHandle.parentElement.removeChild(tableHandle);
      }
    });

    // ── Table move anchor (top-right black rectangle) ──────────────────
    const moveAnchor = document.createElement('div');
    moveAnchor.className = 'word-table-move-anchor';
    moveAnchor.title = 'Move table';
    wrapper.appendChild(moveAnchor);

    const updateMoveAnchorPosition = (): void => {
      const wrapperRect = wrapper.getBoundingClientRect();
      const tableRect = table.getBoundingClientRect();
      const anchorSize = 8;
      const inset = 3;
      const top = Math.max(0, Math.round(tableRect.top - wrapperRect.top + inset));
      const left = Math.max(
        0,
        Math.round(tableRect.left - wrapperRect.left + tableRect.width - anchorSize - inset),
      );

      moveAnchor.style.top = `${top}px`;
      moveAnchor.style.left = `${left}px`;
      moveAnchor.style.right = 'auto';
    };

    updateMoveAnchorPosition();

    let movePointerMove: ((event: PointerEvent) => void) | null = null;
    let movePointerUp: ((event: PointerEvent) => void) | null = null;

    const onMovePointerDown = (event: PointerEvent): void => {
      event.preventDefault();
      event.stopPropagation();

      const startX = event.clientX;
      const startY = event.clientY;
      const startMarginLeft = parseFloat(table.style.marginLeft ?? '0') || 0;
      const startMarginTop = parseFloat(wrapper.style.marginTop ?? '0') || 0;

      movePointerMove = (moveEvent: PointerEvent) => {
        moveEvent.preventDefault();
        const deltaX = moveEvent.clientX - startX;
        const deltaY = moveEvent.clientY - startY;
        const nextMarginLeft = Math.max(0, startMarginLeft + deltaX);
        const nextMarginTop = Math.max(0, startMarginTop + deltaY);
        table.style.marginLeft = `${nextMarginLeft}px`;
        wrapper.style.marginTop = `${nextMarginTop}px`;
        updateMoveAnchorPosition();
      };

      movePointerUp = (upEvent: PointerEvent) => {
        if (tableIndex !== null && callbacks?.onTableMove) {
          const deltaX = upEvent.clientX - startX;
          const deltaY = upEvent.clientY - startY;
          callbacks.onTableMove(tableIndex, deltaX, deltaY);
        }
        document.removeEventListener('pointermove', movePointerMove as EventListener);
        document.removeEventListener('pointerup', movePointerUp as EventListener);
        movePointerMove = null;
        movePointerUp = null;
      };

      document.addEventListener('pointermove', movePointerMove as EventListener);
      document.addEventListener('pointerup', movePointerUp as EventListener);
    };

    moveAnchor.addEventListener('pointerdown', onMovePointerDown as EventListener);
    disposers.push(() => {
      moveAnchor.removeEventListener('pointerdown', onMovePointerDown as EventListener);
      if (moveAnchor.parentElement) {
        moveAnchor.parentElement.removeChild(moveAnchor);
      }
    });

    const onWindowResize = (): void => {
      updateMoveAnchorPosition();
    };
    window.addEventListener('resize', onWindowResize);
    disposers.push(() => {
      window.removeEventListener('resize', onWindowResize);
    });

    return () => {
      disposers.forEach((dispose) => {
        try {
          dispose();
        } catch {
          // no-op
        }
      });
      wrapper.classList.remove('word-table-resizable');
    };
  }
}
