// CellEditor.ts - Inline cell editing and formula bar integration
//
// Manages the editing lifecycle:
// - Formula bar: shows "=FORMULA" for formula cells, value for data cells
// - Inline editing: double-click a cell to edit its value (non-formula)
// - Formula edit: click formula bar to edit formulas
// - Commits changes via RecalcEngine which cascades to dependents

import { CellReference } from '../core/CellReference';
import { WorkbookManager } from '../data/WorkbookManager';
import { FormulaShifter } from '../renderer/FormulaShifter';
import { FormulaAutocomplete } from './FormulaAutocomplete';
import { TABLE_RESIZE_END_EVENT, TABLE_RESIZE_START_EVENT } from './TableResizer';
import type { CellStore, CellData } from '../data/CellStore';
import { SpreadsheetPerf } from '../perf/SpreadsheetPerf';

export interface CellEditorOptions {
  /** The table container element */
  tableContainer: HTMLElement;
  /** The formula bar input element */
  formulaInput: HTMLInputElement;
  /** The cell reference display element */
  formulaCellRef: HTMLElement;
  /** The formula bar container (for autocomplete positioning) */
  formulaBar: HTMLElement;
  /** The workbook manager */
  workbookManager: WorkbookManager;
  /** Called whenever the active cell selection changes. */
  onCellSelected?: (td: HTMLTableCellElement | null) => void;
  /**
   * Called after a cell value/formula is committed successfully.
   * `previousData` is the cell's data snapshot BEFORE the edit (may be undefined for empty cells).
   * `newValue` is the raw string that was committed (including leading '=' for formulas).
   */
  onCellCommitted?: (sheet: string, row: number, col: number, previousData: CellData | undefined, newValue: string) => void;
  /**
   * Called after a cell is cleared via Delete/Backspace.
   * `previousData` is the cell's data snapshot before clearing.
   */
  onCellCleared?: (sheet: string, row: number, col: number, previousData: CellData | undefined) => void;
}

/**
 * CellEditor handles all cell editing interactions.
 */
export class CellEditor {
  private tableContainer: HTMLElement;
  private formulaInput: HTMLInputElement;
  private formulaCellRef: HTMLElement;
  private formulaBar: HTMLElement;
  private manager: WorkbookManager;
  private autocomplete: FormulaAutocomplete;

  /** Currently selected cell */
  private selectedTd: HTMLTableCellElement | null = null;
  private selectedRow = 0;
  private selectedCol = 0;
  private rangeAnchorTd: HTMLTableCellElement | null = null;
  private selectedCells: HTMLTableCellElement[] = [];
  private rangeDragMoveHandler: ((e: PointerEvent) => void) | null = null;
  private rangeDragEndHandler: ((e: PointerEvent) => void) | null = null;
  private isRangeDragging = false;

  /** Selection overlay for drawing a single border around the selected range */
  private selectionOverlayEl: HTMLDivElement | null = null;
  private scrollHandler: (() => void) | null = null;
  private selectionResizeObserver: ResizeObserver | null = null;
  private selectionMutationObserver: MutationObserver | null = null;
  /** True when pointermove fired during the current drag — suppresses the subsequent click. */
  private _rangeWasDragged = false;

  /** Edit state */
  private isEditing = false;
  private editMode: 'inline' | 'formulaBar' | null = null;
  private inlineInput: HTMLInputElement | null = null;
  /** Overlay element that hosts the inline editor (positioned over the cell without mutating the table DOM). */
  private inlineEditorOverlay: HTMLElement | null = null;
  private editEnabled = false;

  /** Pending rAF id for batching selection-overlay position updates. */
  private _overlayRafId: number | null = null;
  /** True while a row/column resize drag is active. */
  private isTableResizeInProgress = false;
  /** Whether overlay refresh was requested while resize drag was active. */
  private pendingOverlayUpdateAfterResize = false;

  /** Called when cell selection changes (used by toolbar to sync formatting state). */
  private readonly onCellSelected: ((td: HTMLTableCellElement | null) => void) | undefined;
  private readonly onCellCommitted: CellEditorOptions['onCellCommitted'];
  private readonly onCellCleared: CellEditorOptions['onCellCleared'];

  /** Event handler references for cleanup */
  private cellClickHandler: ((e: Event) => void) | null = null;
  private cellDblClickHandler: ((e: Event) => void) | null = null;
  private formulaInputKeyHandler: ((e: KeyboardEvent) => void) | null = null;
  private formulaInputHandler: ((e: Event) => void) | null = null;
  private formulaFocusHandler: ((e: Event) => void) | null = null;
  private formulaBlurHandler: ((e: Event) => void) | null = null;
  private keydownHandler: ((e: KeyboardEvent) => void) | null = null;
  private cellPointerDownHandler: ((e: PointerEvent) => void) | null = null;
  private tableResizeStartHandler: ((e: Event) => void) | null = null;
  private tableResizeEndHandler: ((e: Event) => void) | null = null;

  /** Fill handle drag state */
  private fillHandleEl: HTMLDivElement | null = null;
  private fillPreviewCells: HTMLTableCellElement[] = [];
  private fillDragMoveHandler: ((e: PointerEvent) => void) | null = null;
  private fillDragEndHandler: ((e: PointerEvent) => void) | null = null;
  private fillDragState: {
    sourceRow: number;
    sourceCol: number;
    sourceTd: HTMLTableCellElement;
    axis: 'row' | 'col' | null;
    steps: number;
  } | null = null;

  constructor(options: CellEditorOptions) {
    this.tableContainer = options.tableContainer;
    this.formulaInput = options.formulaInput;
    this.formulaCellRef = options.formulaCellRef;
    this.formulaBar = options.formulaBar;
    this.manager = options.workbookManager;
    this.onCellSelected = options.onCellSelected;
    this.onCellCommitted = options.onCellCommitted;
    this.onCellCleared = options.onCellCleared;

    // Create autocomplete
    this.autocomplete = new FormulaAutocomplete(this.formulaBar);
    this.autocomplete.onSelect = (name: string) => this.insertAutocomplete(name);

    // Set up the workbook manager's DOM update callback
    this.manager.onCellUpdated = (sheetName, row, col, value) => {
      this.updateCellDOM(sheetName, row, col, value);
    };

    // Create and attach selection overlay
    this.selectionOverlayEl = document.createElement('div');
    this.selectionOverlayEl.className = 'selection-overlay';
    this.tableContainer.appendChild(this.selectionOverlayEl);

    this.scrollHandler = () => this.scheduleOverlayUpdate();
    this.tableContainer.addEventListener('scroll', this.scrollHandler);

    this.tableResizeStartHandler = () => {
      this.isTableResizeInProgress = true;
    };
    this.tableResizeEndHandler = () => {
      this.isTableResizeInProgress = false;
      if (this.pendingOverlayUpdateAfterResize) {
        this.pendingOverlayUpdateAfterResize = false;
        this.scheduleOverlayUpdate();
      }
    };
    this.tableContainer.addEventListener(TABLE_RESIZE_START_EVENT, this.tableResizeStartHandler as EventListener);
    this.tableContainer.addEventListener(TABLE_RESIZE_END_EVENT, this.tableResizeEndHandler as EventListener);

    this.attachSelectionOverlayObservers();

    this.setupEventListeners();
  }

  /**
   * Refresh the editor for a new active sheet.
   */
  refresh(): void {
    this.cancelEdit();
    this.clearFillPreview();
    this.removeFillHandle();
    this.selectedTd = null;
    this.selectedRow = 0;
    this.selectedCol = 0;
    this.rangeAnchorTd = null;
    this.clearSelectionHighlight();
    this.formulaCellRef.textContent = 'A1';
    if (this.formulaCellRef instanceof HTMLInputElement) this.formulaCellRef.value = 'A1';
    this.formulaInput.value = '';
    this.updateFormulaInputEditability();
  }

  /** Returns all currently selected cells (single-cell selection returns a 1-item array). */
  getSelectedCells(): HTMLTableCellElement[] {
    if (this.selectedCells.length > 0) return [...this.selectedCells];
    return this.selectedTd ? [this.selectedTd] : [];
  }

  setEditEnabled(enabled: boolean): void {
    this.editEnabled = enabled;
    if (!enabled) {
      this.cancelEdit();
      this.clearFillPreview();
      this.removeFillHandle();
    } else {
      this.updateFillHandle();
    }
    this.updateFormulaInputEditability();
  }

  /**
   * Apply dirty (user-edited) cell values from the CellStore onto the rendered DOM.
   * Call this after SheetRenderer.renderSheet to overlay edits on the re-rendered table.
   */
  applyDirtyCells(): void {
    const sheetName = this.manager.activeSheet;
    const store = this.manager.cellStores.get(sheetName);
    if (!store) return;

    const dirtyCells = store.getDirtyCells();
    for (const { row, col, data } of dirtyCells) {
      const td = this.findTdByRowCol(row, col);
      if (!td) continue;

      const displayValue = data.value !== undefined && data.value !== null ? String(data.value) : '';
      td.textContent = displayValue;
      td.dataset.value = displayValue;
      if (data.formula) {
        td.dataset.formula = data.formula;
      } else {
        delete td.dataset.formula;
      }
    }
  }

  /**
   * Clean up all event listeners.
   */
  dispose(): void {
    if (this.cellClickHandler) this.tableContainer.removeEventListener('click', this.cellClickHandler);
    if (this.cellDblClickHandler) this.tableContainer.removeEventListener('dblclick', this.cellDblClickHandler);
    if (this.formulaInputKeyHandler) this.formulaInput.removeEventListener('keydown', this.formulaInputKeyHandler);
    if (this.formulaInputHandler) this.formulaInput.removeEventListener('input', this.formulaInputHandler);
    if (this.formulaFocusHandler) this.formulaInput.removeEventListener('focus', this.formulaFocusHandler);
    if (this.formulaBlurHandler) this.formulaInput.removeEventListener('blur', this.formulaBlurHandler);
    if (this.keydownHandler) document.removeEventListener('keydown', this.keydownHandler);
    if (this.cellPointerDownHandler) this.tableContainer.removeEventListener('pointerdown', this.cellPointerDownHandler);
    if (this.scrollHandler) this.tableContainer.removeEventListener('scroll', this.scrollHandler);
    if (this.tableResizeStartHandler) {
      this.tableContainer.removeEventListener(TABLE_RESIZE_START_EVENT, this.tableResizeStartHandler as EventListener);
    }
    if (this.tableResizeEndHandler) {
      this.tableContainer.removeEventListener(TABLE_RESIZE_END_EVENT, this.tableResizeEndHandler as EventListener);
    }
    if (this.selectionResizeObserver) {
      this.selectionResizeObserver.disconnect();
      this.selectionResizeObserver = null;
    }
    if (this.selectionMutationObserver) {
      this.selectionMutationObserver.disconnect();
      this.selectionMutationObserver = null;
    }
    this.detachRangeDragListeners();
    this.detachFillDragListeners();
    this.clearFillPreview();
    this.removeFillHandle();
    if (this._overlayRafId !== null) { cancelAnimationFrame(this._overlayRafId); this._overlayRafId = null; }
    if (this.inlineEditorOverlay) { this.inlineEditorOverlay.remove(); this.inlineEditorOverlay = null; }
    if (this.selectionOverlayEl) { this.selectionOverlayEl.remove(); this.selectionOverlayEl = null; }
    this.autocomplete.dispose();
  }

  // ---- Private: Event setup ----

  private setupEventListeners(): void {
    // Cell click → select cell, show in formula bar
    this.cellClickHandler = (e: Event) => {
      const target = e.target as HTMLElement;
      // Don't interfere with inline editing
      if (target.tagName === 'INPUT') return;

      const headerTh = target.closest('th') as HTMLTableCellElement | null;
      if (headerTh) {
        const rowIndex = Number(headerTh.dataset.rowIndex ?? 0);
        const colIndex = Number(headerTh.dataset.colIndex ?? 0);

        if (rowIndex > 0) {
          this.selectEntireRow(rowIndex);
          return;
        }
        if (colIndex > 0) {
          this.selectEntireColumn(colIndex);
          return;
        }
      }

      const td = target.closest('td') as HTMLTableCellElement | null;
      if (!td) return;

      // Suppress click that fires at the end of a pointer-drag selection
      if (this._rangeWasDragged) {
        this._rangeWasDragged = false;
        return;
      }

      // If we're editing a different cell, commit first
      if (this.isEditing) {
        this.commitEdit();
      }

      const mouse = e as MouseEvent;
      this.selectCell(td, { extendRange: Boolean(mouse.shiftKey) });
    };
    this.tableContainer.addEventListener('click', this.cellClickHandler);

    this.cellPointerDownHandler = (e: PointerEvent) => {
      if (this.isEditing) return;
      const target = e.target as HTMLElement;
      if (!target || target.closest('.cell-fill-handle')) return;
      const td = target.closest('td') as HTMLTableCellElement | null;
      if (!td) return;

      // Shift-click: let the click handler handle range extension from the existing anchor.
      // Only initiate drag-selection behaviour for plain (non-shift) pointer down.
      if (e.shiftKey) return;

      // Prevent text selection while dragging across cells
      e.preventDefault();

      this.isRangeDragging = true;
      this._rangeWasDragged = false;
      this.selectCell(td, { setAnchor: true });

      // Capture the pointer so we keep receiving events even outside the table
      try { (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId); } catch { /* ignore */ }

      this.rangeDragMoveHandler = (ev: PointerEvent) => {
        if (!this.isRangeDragging || !this.rangeAnchorTd) return;
        // Temporarily hide the fill handle so it doesn't intercept elementFromPoint
        const fillHandle = this.fillHandleEl;
        if (fillHandle) fillHandle.style.display = 'none';
        const hovered = (document.elementFromPoint(ev.clientX, ev.clientY) as HTMLElement | null)
          ?.closest('td') as HTMLTableCellElement | null;
        if (fillHandle) fillHandle.style.display = '';
        if (!hovered) return;
        this._rangeWasDragged = true;
        this.selectCell(hovered, { extendRange: true, keepAnchor: true });
      };
      this.rangeDragEndHandler = () => {
        this.isRangeDragging = false;
        this.detachRangeDragListeners();
      };

      document.addEventListener('pointermove', this.rangeDragMoveHandler);
      document.addEventListener('pointerup', this.rangeDragEndHandler, { once: true });
      document.addEventListener('pointercancel', this.rangeDragEndHandler, { once: true });
    };
    this.tableContainer.addEventListener('pointerdown', this.cellPointerDownHandler);

    // Double-click → inline edit
    this.cellDblClickHandler = (e: Event) => {
      if (!this.editEnabled) return;
      e.preventDefault(); // Prevent default text selection and scroll
      const target = e.target as HTMLElement;
      const td = target.closest('td') as HTMLTableCellElement | null;
      if (!td) return;

      this.selectCell(td);
      this.startInlineEdit();
    };
    this.tableContainer.addEventListener('dblclick', this.cellDblClickHandler);

    this.updateFormulaInputEditability();

    // Formula bar focus → start formula bar edit
    this.formulaFocusHandler = () => {
      if (!this.editEnabled) {
        this.formulaInput.blur();
        return;
      }
      if (!this.isEditing && this.selectedTd) {
        this.editMode = 'formulaBar';
        this.isEditing = true;
        this.formulaInput.classList.add('editing');
      }
    };
    this.formulaInput.addEventListener('focus', this.formulaFocusHandler);

    // Formula bar blur → commit (unless autocomplete took focus)
    this.formulaBlurHandler = () => {
      // Small delay to allow autocomplete click to fire
      setTimeout(() => {
        if (this.isEditing && this.editMode === 'formulaBar' && !this.autocomplete.isVisible()) {
          this.commitEdit();
        }
      }, 150);
    };
    this.formulaInput.addEventListener('blur', this.formulaBlurHandler);

    // Formula bar input → update autocomplete
    this.formulaInputHandler = () => {
      const val = this.formulaInput.value;
      if (val.startsWith('=')) {
        this.autocomplete.update(val, this.formulaInput.selectionStart || val.length);
      } else {
        this.autocomplete.hide();
      }
    };
    this.formulaInput.addEventListener('input', this.formulaInputHandler);

    // Formula bar keydown → handle Enter/Escape/autocomplete
    this.formulaInputKeyHandler = async (e: KeyboardEvent) => {
      if (!this.editEnabled) {
        e.preventDefault();
        return;
      }
      // Let autocomplete handle first
      if (this.autocomplete.handleKey(e)) return;

      if (e.key === 'Enter') {
        e.preventDefault();
        await this.commitEdit();
        this.formulaInput.blur();
        // Move to next row
        this.moveSelection(1, 0);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.cancelEdit();
        this.formulaInput.blur();
      } else if (e.key === 'Tab') {
        e.preventDefault();
        await this.commitEdit();
        this.formulaInput.blur();
        this.moveSelection(0, e.shiftKey ? -1 : 1);
      }
    };
    this.formulaInput.addEventListener('keydown', this.formulaInputKeyHandler);

    // Global keydown for typing into selected cell
    this.keydownHandler = (e: KeyboardEvent) => {
      // Only if not already editing and a cell is selected
      if (this.isEditing || !this.selectedTd) return;
      if (!this.editEnabled) return;
      // Ignore modifier keys, function keys, etc
      if (e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key.length !== 1 && e.key !== 'Backspace' && e.key !== 'Delete' && e.key !== 'F2') return;

      // F2 → edit current cell
      if (e.key === 'F2') {
        e.preventDefault();
        const cellData = this.getSelectedCellData();
        if (cellData?.formula) {
          // Edit formula in formula bar
          this.formulaInput.focus();
        } else {
          this.startInlineEdit();
        }
        return;
      }

      // Delete/Backspace → clear cell
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        this.clearSelectedCell();
        return;
      }

      // Typing starts → begin editing
      // If it starts with '=', use formula bar
      if (e.key === '=') {
        e.preventDefault();
        this.formulaInput.value = '=';
        this.formulaInput.focus();
        // Place cursor at end
        this.formulaInput.setSelectionRange(1, 1);
        return;
      }

      // Otherwise, start inline edit with the typed character
      this.startInlineEdit(e.key);
      e.preventDefault();
    };
    document.addEventListener('keydown', this.keydownHandler);
  }

  // ---- Cell Selection ----

  private selectCell(
    td: HTMLTableCellElement,
    options: { extendRange?: boolean; setAnchor?: boolean; keepAnchor?: boolean } = {},
  ): void {
    const { extendRange = false, setAnchor = false, keepAnchor = false } = options;

    if (!extendRange) {
      this.clearSelectionHighlight();
      td.classList.add('selected');
      this.selectedCells = [td];
      if (setAnchor || !this.rangeAnchorTd || !keepAnchor) {
        this.rangeAnchorTd = td;
      }
    } else {
      const anchor = this.rangeAnchorTd ?? td;
      this.rangeAnchorTd = anchor;
      const newCells = this.collectRangeCells(anchor, td);
      this.clearSelectionHighlight();
      this.selectedCells = newCells;
      for (const cell of this.selectedCells) {
        cell.classList.add('selected');
      }
    }

    this.selectedTd = td;
    this.onCellSelected?.(td);

    const rowIndex = td.dataset.rowIndex ? Number(td.dataset.rowIndex) : 0;
    const colIndex = td.dataset.colIndex ? Number(td.dataset.colIndex) : 0;
    this.selectedRow = rowIndex;
    this.selectedCol = colIndex;

    if (colIndex > 0 && rowIndex > 0) {
      const colLetter = CellReference.columnIndexToName(colIndex);
      const cellRef = `${colLetter}${rowIndex}`;
      if (this.formulaCellRef instanceof HTMLInputElement) {
        this.formulaCellRef.value = cellRef;
      } else {
        this.formulaCellRef.textContent = cellRef;
      }

      // Show formula or value in formula bar
      const cellData = this.getSelectedCellData();
      if (cellData?.formula) {
        // Show with leading '=' for formulas
        this.formulaInput.value = '=' + cellData.formula;
      } else if (cellData) {
        this.formulaInput.value = cellData.value !== undefined && cellData.value !== null
          ? String(cellData.value) : '';
      } else {
        // Fall back to td data attributes (for compatibility during initial render)
        const formula = td.dataset.formula;
        if (formula) {
          this.formulaInput.value = '=' + formula;
        } else {
          this.formulaInput.value = td.dataset.value ?? td.textContent ?? '';
        }
      }
    }

    this.updateFillHandle();
    this.scheduleOverlayUpdate();
  }

  private clearSelectionHighlight(): void {
    for (const cell of this.selectedCells) {
      cell.classList.remove('selected');
    }
    this.selectedCells = [];
    if (this.selectedTd) {
      this.selectedTd.classList.remove('selected');
    }
    this.tableContainer
      .querySelectorAll('.sheet-table th.selected, .sheet-table tr.selected')
      .forEach((el) => el.classList.remove('selected'));
    if (this.selectionOverlayEl) {
      this.selectionOverlayEl.style.display = 'none';
    }
  }

  private selectEntireRow(rowIndex: number): void {
    const rowCells = Array.from(this.tableContainer.querySelectorAll<HTMLTableCellElement>(
      `td[data-row-index="${rowIndex}"]`,
    ));
    if (rowCells.length === 0) return;

    this.clearSelectionHighlight();
    this.selectedCells = rowCells;
    for (const cell of rowCells) {
      cell.classList.add('selected');
    }

    const rowHeader = this.tableContainer.querySelector<HTMLTableCellElement>(
      `tbody th[data-row-index="${rowIndex}"]`,
    );
    rowHeader?.classList.add('selected');

    const anchor = rowCells[0];
    this.selectedTd = anchor;
    this.rangeAnchorTd = anchor;
    this.selectedRow = rowIndex;
    this.selectedCol = Number(anchor.dataset.colIndex ?? 1);
    this.onCellSelected?.(anchor);

    const colLetter = CellReference.columnIndexToName(this.selectedCol);
    const cellRef = `${colLetter}${this.selectedRow}`;
    if (this.formulaCellRef instanceof HTMLInputElement) {
      this.formulaCellRef.value = cellRef;
    } else {
      this.formulaCellRef.textContent = cellRef;
    }

    const cellData = this.getSelectedCellData();
    if (cellData?.formula) {
      this.formulaInput.value = '=' + cellData.formula;
    } else {
      this.formulaInput.value = cellData?.value !== undefined && cellData.value !== null
        ? String(cellData.value)
        : '';
    }

    this.updateFillHandle();
    this.scheduleOverlayUpdate();
  }

  private selectEntireColumn(colIndex: number): void {
    const colCells = Array.from(this.tableContainer.querySelectorAll<HTMLTableCellElement>(
      `td[data-col-index="${colIndex}"]`,
    ));
    if (colCells.length === 0) return;

    this.clearSelectionHighlight();
    this.selectedCells = colCells;
    for (const cell of colCells) {
      cell.classList.add('selected');
    }

    const colHeader = this.tableContainer.querySelector<HTMLTableCellElement>(
      `thead th[data-col-index="${colIndex}"]`,
    );
    colHeader?.classList.add('selected');

    const anchor = colCells[0];
    this.selectedTd = anchor;
    this.rangeAnchorTd = anchor;
    this.selectedRow = Number(anchor.dataset.rowIndex ?? 1);
    this.selectedCol = colIndex;
    this.onCellSelected?.(anchor);

    const colLetter = CellReference.columnIndexToName(this.selectedCol);
    const cellRef = `${colLetter}${this.selectedRow}`;
    if (this.formulaCellRef instanceof HTMLInputElement) {
      this.formulaCellRef.value = cellRef;
    } else {
      this.formulaCellRef.textContent = cellRef;
    }

    const cellData = this.getSelectedCellData();
    if (cellData?.formula) {
      this.formulaInput.value = '=' + cellData.formula;
    } else {
      this.formulaInput.value = cellData?.value !== undefined && cellData.value !== null
        ? String(cellData.value)
        : '';
    }

    this.updateFillHandle();
    this.scheduleOverlayUpdate();
  }

  private updateSelectionOverlay(): void {
    const overlay = this.selectionOverlayEl;
    if (!overlay) return;
    const cells = this.selectedCells.length > 0 ? this.selectedCells : (this.selectedTd ? [this.selectedTd] : []);
    if (cells.length === 0) {
      overlay.style.display = 'none';
      return;
    }

    const containerRect = this.tableContainer.getBoundingClientRect();
    let minTop = Infinity, minLeft = Infinity, maxBottom = -Infinity, maxRight = -Infinity;
    for (const cell of cells) {
      const rect = cell.getBoundingClientRect();
      minTop = Math.min(minTop, rect.top);
      minLeft = Math.min(minLeft, rect.left);
      maxBottom = Math.max(maxBottom, rect.bottom);
      maxRight = Math.max(maxRight, rect.right);
    }

    const top = minTop - containerRect.top + this.tableContainer.scrollTop;
    const left = minLeft - containerRect.left + this.tableContainer.scrollLeft;
    const width = maxRight - minLeft;
    const height = maxBottom - minTop;

    overlay.style.top = `${top}px`;
    overlay.style.left = `${left}px`;
    overlay.style.width = `${width}px`;
    overlay.style.height = `${height}px`;
    overlay.style.display = 'block';
  }

  /**
   * Schedules a selection-overlay position update via requestAnimationFrame.
   * Coalesces multiple calls within the same frame into a single layout read,
   * preventing forced-synchronous-layout during event handlers.
   */
  private scheduleOverlayUpdate(): void {
    if (this.isTableResizeInProgress) {
      this.pendingOverlayUpdateAfterResize = true;
      return;
    }
    if (this._overlayRafId !== null) return; // already scheduled
    this._overlayRafId = requestAnimationFrame(() => {
      this._overlayRafId = null;
      this.updateSelectionOverlay();
    });
  }

  private attachSelectionOverlayObservers(): void {
    if (typeof ResizeObserver !== 'undefined') {
      this.selectionResizeObserver = new ResizeObserver(() => {
        if (this.isTableResizeInProgress) {
          this.pendingOverlayUpdateAfterResize = true;
          return;
        }
        this.scheduleOverlayUpdate();
      });
      this.selectionResizeObserver.observe(this.tableContainer);
      const table = this.tableContainer.querySelector('table');
      if (table) {
        this.selectionResizeObserver.observe(table);
      }
    }

    if (typeof MutationObserver !== 'undefined') {
      this.selectionMutationObserver = new MutationObserver((records) => {
        if (this.isTableResizeInProgress) {
          this.pendingOverlayUpdateAfterResize = true;
          return;
        }
        if (!this.selectionOverlayEl || this.selectionOverlayEl.style.display === 'none') {
          return;
        }

        const hasSizingMutation = records.some((record) => this.isSelectionOverlaySizingMutation(record));

        if (hasSizingMutation) {
          this.scheduleOverlayUpdate();
        }
      });

      this.selectionMutationObserver.observe(this.tableContainer, {
        subtree: true,
        attributes: true,
        attributeFilter: ['style'],
        attributeOldValue: true,
      });
    }
  }

  private isSelectionOverlaySizingMutation(record: MutationRecord): boolean {
    if (record.type !== 'attributes' || record.attributeName !== 'style') {
      return false;
    }

    const target = record.target as HTMLElement;
    if (!target || target === this.selectionOverlayEl) {
      return false;
    }

    if (target.classList.contains('col-resize-indicator') || target.classList.contains('row-resize-indicator')) {
      return false;
    }

    const tag = target.tagName;
    if (tag !== 'TD' && tag !== 'TH' && tag !== 'TR' && tag !== 'TABLE' && tag !== 'COL') {
      return false;
    }

    return this.didTrackedStylePropertyChange(record.oldValue ?? '', target.getAttribute('style') ?? '');
  }

  private didTrackedStylePropertyChange(previousStyle: string, nextStyle: string): boolean {
    const previousMap = this.parseInlineStyle(previousStyle);
    const nextMap = this.parseInlineStyle(nextStyle);
    const propertyNames = new Set([...previousMap.keys(), ...nextMap.keys()]);

    for (const propertyName of propertyNames) {
      if (!this.isTrackedSizingStyleProperty(propertyName)) {
        continue;
      }

      if ((previousMap.get(propertyName) ?? '') !== (nextMap.get(propertyName) ?? '')) {
        return true;
      }
    }

    return false;
  }

  private parseInlineStyle(styleText: string): Map<string, string> {
    const propertyMap = new Map<string, string>();
    for (const declaration of styleText.split(';')) {
      const separatorIndex = declaration.indexOf(':');
      if (separatorIndex === -1) {
        continue;
      }

      const propertyName = declaration.slice(0, separatorIndex).trim().toLowerCase();
      const propertyValue = declaration.slice(separatorIndex + 1).trim();
      if (!propertyName) {
        continue;
      }

      propertyMap.set(propertyName, propertyValue);
    }

    return propertyMap;
  }

  private isTrackedSizingStyleProperty(propertyName: string): boolean {
    return propertyName === 'width'
      || propertyName === 'min-width'
      || propertyName === 'max-width'
      || propertyName === 'height'
      || propertyName === 'min-height'
      || propertyName === 'max-height'
      || propertyName === 'line-height'
      || propertyName === 'display'
      || propertyName === 'position'
      || propertyName === 'top'
      || propertyName === 'left'
      || propertyName === 'right'
      || propertyName === 'bottom'
      || propertyName === 'transform'
      || propertyName === 'white-space'
      || propertyName.startsWith('padding')
      || propertyName.startsWith('margin')
      || propertyName.startsWith('border')
      || propertyName.startsWith('font');
  }

  private collectRangeCells(
    startTd: HTMLTableCellElement,
    endTd: HTMLTableCellElement,
  ): HTMLTableCellElement[] {
    const startRow = Number(startTd.dataset.rowIndex ?? 0);
    const startCol = Number(startTd.dataset.colIndex ?? 0);
    const endRow = Number(endTd.dataset.rowIndex ?? 0);
    const endCol = Number(endTd.dataset.colIndex ?? 0);
    if (startRow <= 0 || startCol <= 0 || endRow <= 0 || endCol <= 0) return [endTd];

    const minRow = Math.min(startRow, endRow);
    const maxRow = Math.max(startRow, endRow);
    const minCol = Math.min(startCol, endCol);
    const maxCol = Math.max(startCol, endCol);
    const cells: HTMLTableCellElement[] = [];
    for (let row = minRow; row <= maxRow; row += 1) {
      for (let col = minCol; col <= maxCol; col += 1) {
        const td = this.findTdByRowCol(row, col);
        if (td) cells.push(td);
      }
    }
    return cells;
  }

  private detachRangeDragListeners(): void {
    if (this.rangeDragMoveHandler) {
      document.removeEventListener('pointermove', this.rangeDragMoveHandler);
      this.rangeDragMoveHandler = null;
    }
    if (this.rangeDragEndHandler) {
      document.removeEventListener('pointerup', this.rangeDragEndHandler);
      document.removeEventListener('pointercancel', this.rangeDragEndHandler);
      this.rangeDragEndHandler = null;
    }
  }

  private updateFillHandle(): void {
    if (!this.editEnabled || !this.selectedTd || this.selectedRow <= 0 || this.selectedCol <= 0) {
      this.removeFillHandle();
      return;
    }

    if (!this.fillHandleEl) {
      const handle = document.createElement('div');
      handle.className = 'cell-fill-handle';
      handle.title = 'Drag to fill';
      handle.addEventListener('pointerdown', (e) => this.startFillDrag(e));
      handle.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
      });
      this.fillHandleEl = handle;
    }

    this.selectedTd.appendChild(this.fillHandleEl);
  }

  private removeFillHandle(): void {
    if (!this.fillHandleEl) return;
    this.fillHandleEl.remove();
  }

  private startFillDrag(e: PointerEvent): void {
    if (!this.editEnabled || !this.selectedTd || this.selectedRow <= 0 || this.selectedCol <= 0) return;
    if (this.isEditing) return;

    e.preventDefault();
    e.stopPropagation();

    this.fillDragState = {
      sourceRow: this.selectedRow,
      sourceCol: this.selectedCol,
      sourceTd: this.selectedTd,
      axis: null,
      steps: 0,
    };

    this.fillDragMoveHandler = (ev: PointerEvent) => this.onFillDragMove(ev);
    this.fillDragEndHandler = (ev: PointerEvent) => {
      ev.preventDefault();
      void this.finishFillDrag();
    };

    document.addEventListener('pointermove', this.fillDragMoveHandler);
    document.addEventListener('pointerup', this.fillDragEndHandler, { once: true });
    document.addEventListener('pointercancel', this.fillDragEndHandler, { once: true });
  }

  private detachFillDragListeners(): void {
    if (this.fillDragMoveHandler) {
      document.removeEventListener('pointermove', this.fillDragMoveHandler);
      this.fillDragMoveHandler = null;
    }
    if (this.fillDragEndHandler) {
      document.removeEventListener('pointerup', this.fillDragEndHandler);
      document.removeEventListener('pointercancel', this.fillDragEndHandler);
      this.fillDragEndHandler = null;
    }
  }

  private onFillDragMove(e: PointerEvent): void {
    const state = this.fillDragState;
    if (!state) return;

    const element = document.elementFromPoint(e.clientX, e.clientY) as HTMLElement | null;
    const td = element?.closest('td') as HTMLTableCellElement | null;
    if (!td) return;

    const row = td.dataset.rowIndex ? Number(td.dataset.rowIndex) : 0;
    const col = td.dataset.colIndex ? Number(td.dataset.colIndex) : 0;
    if (row <= 0 || col <= 0) return;

    const rowDelta = row - state.sourceRow;
    const colDelta = col - state.sourceCol;

    if (rowDelta === 0 && colDelta === 0) {
      state.axis = null;
      state.steps = 0;
      this.clearFillPreview();
      return;
    }

    if (Math.abs(rowDelta) >= Math.abs(colDelta)) {
      state.axis = 'row';
      state.steps = rowDelta;
    } else {
      state.axis = 'col';
      state.steps = colDelta;
    }

    this.updateFillPreview(state.sourceRow, state.sourceCol, state.axis, state.steps);
  }

  private async finishFillDrag(): Promise<void> {
    const state = this.fillDragState;
    this.detachFillDragListeners();

    if (!state) {
      this.clearFillPreview();
      return;
    }

    this.fillDragState = null;

    if (!state.axis || state.steps === 0) {
      this.clearFillPreview();
      return;
    }

    const finalizedState = {
      sourceRow: state.sourceRow,
      sourceCol: state.sourceCol,
      sourceTd: state.sourceTd,
      axis: state.axis,
      steps: state.steps,
    };

    await this.applyFillDrag(finalizedState);
    this.clearFillPreview();
    this.updateFillHandle();
  }

  private updateFillPreview(sourceRow: number, sourceCol: number, axis: 'row' | 'col', steps: number): void {
    this.clearFillPreview();
    if (steps === 0) return;

    const count = Math.abs(steps);
    const dir = steps > 0 ? 1 : -1;

    for (let i = 1; i <= count; i += 1) {
      const row = sourceRow + (axis === 'row' ? dir * i : 0);
      const col = sourceCol + (axis === 'col' ? dir * i : 0);
      if (row < 1 || col < 1) continue;
      const td = this.findTdByRowCol(row, col);
      if (!td) continue;
      td.classList.add('fill-target');
      this.fillPreviewCells.push(td);
    }
  }

  private clearFillPreview(): void {
    for (const td of this.fillPreviewCells) {
      td.classList.remove('fill-target');
    }
    this.fillPreviewCells = [];
  }

  private async applyFillDrag(state: {
    sourceRow: number;
    sourceCol: number;
    sourceTd: HTMLTableCellElement;
    axis: 'row' | 'col';
    steps: number;
  }): Promise<void> {
    const sheetName = this.manager.activeSheet;
    let store = this.manager.cellStores.get(sheetName);
    if (!store) {
      this.manager.ensureSheetStore(sheetName);
      store = this.manager.cellStores.get(sheetName);
    }
    if (!store) return;

    await this.manager.ensureGraphReady();

    // Resolve source data — prefer CellStore but fall back to DOM attributes
    const sourceStoreData = store.get(state.sourceRow, state.sourceCol);
    const domValue = state.sourceTd.dataset.value ?? state.sourceTd.textContent ?? '';
    const domFormula = state.sourceTd.dataset.formula ?? null;

    const sourceFormula: string | null = sourceStoreData?.formula ?? domFormula;
    const sourceRawValue: unknown = sourceStoreData?.value ?? (domValue !== '' ? this.parseNumericString(domValue) : '');
    const sourceNumeric: number | null = typeof sourceRawValue === 'number' ? sourceRawValue : null;

    const count = Math.abs(state.steps);
    const dir = state.steps > 0 ? 1 : -1;

    for (let i = 1; i <= count; i += 1) {
      const targetRow = state.sourceRow + (state.axis === 'row' ? dir * i : 0);
      const targetCol = state.sourceCol + (state.axis === 'col' ? dir * i : 0);
      if (targetRow < 1 || targetCol < 1) continue;

      const rowOffset = targetRow - state.sourceRow;
      const colOffset = targetCol - state.sourceCol;

      if (sourceFormula) {
        const shiftedFormula = FormulaShifter.shiftFormulaRefs(sourceFormula, rowOffset, colOffset);
        await this.manager.recalcEngine.setCellFormula(sheetName, targetRow, targetCol, `=${shiftedFormula}`);
      } else if (sourceNumeric !== null) {
        // Increment numbers by step each cell (Excel behaviour: fill series)
        const fillValue = sourceNumeric + dir * i;
        await this.manager.recalcEngine.setCellValue(sheetName, targetRow, targetCol, fillValue);
      } else {
        const rawValue = sourceRawValue;
        await this.manager.recalcEngine.setCellValue(
          sheetName, targetRow, targetCol,
          rawValue == null ? '' : String(rawValue),
        );
      }

      // Copy style from source to target td
      const targetTd = this.findTdByRowCol(targetRow, targetCol);
      if (targetTd) {
        targetTd.style.cssText = state.sourceTd.style.cssText;
        if (state.sourceTd.dataset.numberFormat) {
          targetTd.dataset.numberFormat = state.sourceTd.dataset.numberFormat;
        } else {
          delete targetTd.dataset.numberFormat;
        }
        // Update displayed value in DOM
        const targetStore = store.get(targetRow, targetCol);
        const displayValue = targetStore?.value !== undefined && targetStore.value !== null
          ? String(targetStore.value)
          : (sourceNumeric !== null ? String(sourceNumeric + dir * i) : String(sourceRawValue ?? ''));
        targetTd.textContent = displayValue;
        targetTd.dataset.value = displayValue;
      }

      // Propagate style metadata in store
      const targetData = store.get(targetRow, targetCol);
      if (targetData && sourceStoreData) {
        if (sourceStoreData.styleIndex !== undefined) {
          targetData.styleIndex = sourceStoreData.styleIndex;
        } else {
          delete targetData.styleIndex;
        }
        if (sourceStoreData.numberFormat !== undefined) {
          targetData.numberFormat = sourceStoreData.numberFormat;
        }
      }
    }
  }

  /** Parse a string to a number if it represents a plain number; otherwise return the string. */
  private parseNumericString(s: string): number | string {
    const n = Number(s);
    return s !== '' && !isNaN(n) ? n : s;
  }

  // ---- Inline Editing ----

  private startInlineEdit(initialChar?: string): void {
    if (!this.editEnabled) return;
    if (!this.selectedTd || this.selectedRow === 0 || this.selectedCol === 0) return;

    const cellData = this.getSelectedCellData();

    // If it's a formula cell, edit in formula bar instead
    if (cellData?.formula) {
      this.formulaInput.value = '=' + cellData.formula;
      this.formulaInput.focus();
      return;
    }

    this.isEditing = true;
    this.editMode = 'inline';

    // Create an inline input
    const td = this.selectedTd;
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'inline-cell-editor';

    if (initialChar) {
      input.value = initialChar;
    } else {
      input.value = cellData?.value !== undefined && cellData?.value !== null
        ? String(cellData.value) : (td.textContent || '');
    }

    // Style to match cell — inline styles here are redundant with the .inline-cell-editor CSS
    // class, but kept for robustness in case the class is not loaded.
    // We intentionally do NOT set input.style.font here; the overlay container inherits the
    // cell's inline font overrides (copied below) so `font: inherit` in CSS does the right thing.

    // If the user starts typing '=', switch to formula bar
    input.addEventListener('input', () => {
      if (input.value.startsWith('=')) {
        this.formulaInput.value = input.value;
        this.removeInlineInput();
        this.editMode = 'formulaBar';
        this.formulaInput.focus();
        // Position cursor at end
        this.formulaInput.setSelectionRange(input.value.length, input.value.length);
      } else {
        // Sync to formula bar
        this.formulaInput.value = input.value;
      }
    });

    input.addEventListener('keydown', async (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        await this.commitEdit();
        this.moveSelection(1, 0);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.cancelEdit();
      } else if (e.key === 'Tab') {
        e.preventDefault();
        await this.commitEdit();
        this.moveSelection(0, e.shiftKey ? -1 : 1);
      }
    });

    // Position a fixed overlay over the cell instead of mutating the table DOM.
    // This avoids triggering an expensive table-layout recalculation on every keypress.
    const tdRect = td.getBoundingClientRect();
    const overlay = document.createElement('div');
    overlay.className = 'inline-cell-editor-overlay';
    overlay.style.left = `${tdRect.left}px`;
    overlay.style.top = `${tdRect.top}px`;
    overlay.style.width = `${tdRect.width}px`;
    overlay.style.height = `${tdRect.height}px`;
    // Propagate any inline font overrides from the cell (zero cost — reads only inline styles).
    if (td.style.fontFamily) overlay.style.fontFamily = td.style.fontFamily;
    if (td.style.fontSize) overlay.style.fontSize = td.style.fontSize;
    if (td.style.color) overlay.style.color = td.style.color;
    overlay.appendChild(input);
    document.body.appendChild(overlay);
    this.inlineEditorOverlay = overlay;

    // Mark the td so CSS hides its text content while the overlay is active.
    td.classList.add('ss-cell-editing');

    this.inlineInput = input;
    input.focus({ preventScroll: true });

    if (initialChar) {
      input.setSelectionRange(1, 1);
    } else {
      input.select();
    }
  }

  private removeInlineInput(): void {
    if (this.inlineEditorOverlay) {
      this.inlineEditorOverlay.remove();
      this.inlineEditorOverlay = null;
    }
    // Remove the CSS class that hides the cell's text while the overlay was active.
    if (this.selectedTd) this.selectedTd.classList.remove('ss-cell-editing');
    this.inlineInput = null;
  }

  // ---- Edit Commit / Cancel ----

  private async commitEdit(): Promise<void> {
    await SpreadsheetPerf.measure('edit.commit.total', async () => {
      if (!this.editEnabled) {
        this.cancelEdit();
        return;
      }

      if (!this.isEditing || this.selectedRow === 0 || this.selectedCol === 0) {
        this.isEditing = false;
        this.editMode = null;
        return;
      }

      let newValue: string;

      if (this.editMode === 'inline' && this.inlineInput) {
        newValue = this.inlineInput.value;
        this.removeInlineInput();
      } else {
        newValue = this.formulaInput.value;
      }

      const commitTd = this.selectedTd;
      const commitRow = this.selectedRow;
      const commitCol = this.selectedCol;

      this.isEditing = false;
      this.editMode = null;
      this.formulaInput.classList.remove('editing');
      this.autocomplete.hide();

      const sheetName = this.manager.activeSheet;
      if (!sheetName) return;

      const store = this.manager.cellStores.get(sheetName);
      const previousData = store?.get(commitRow, commitCol);

      await SpreadsheetPerf.measure('edit.commit.ensureGraphReady', async () => await this.manager.ensureGraphReady());

      if (newValue.startsWith('=')) {
        const computedValue = await SpreadsheetPerf.measure(
          'edit.commit.setFormula',
          async () => await this.manager.recalcEngine.setCellFormula(sheetName, commitRow, commitCol, newValue)
        );

        const isCircular = computedValue === '#CYCLE!';

        if (commitTd) {
          commitTd.textContent = computedValue !== undefined && computedValue !== null
            ? String(computedValue) : '';
          if (isCircular) {
            delete commitTd.dataset.formula;
            commitTd.dataset.value = String(computedValue);
            commitTd.title = 'Circular reference detected';
          } else {
            commitTd.dataset.formula = newValue.slice(1);
            commitTd.dataset.value = String(computedValue ?? '');
            commitTd.title = '';
          }
        }
      } else {
        if (commitTd) {
          commitTd.textContent = newValue;
          delete commitTd.dataset.formula;
          commitTd.dataset.value = newValue;
          if (this.fillHandleEl && this.selectedTd === commitTd) {
            commitTd.appendChild(this.fillHandleEl);
          }
        }

        await SpreadsheetPerf.measure(
          'edit.commit.setValue',
          async () => await this.manager.recalcEngine.setCellValue(sheetName, commitRow, commitCol, newValue)
        );
      }

      this.onCellCommitted?.(sheetName, commitRow, commitCol, previousData, newValue);
    });
  }

  private cancelEdit(): void {
    if (this.editMode === 'inline') {
      this.removeInlineInput();
      // Restore original content
      if (this.selectedTd) {
        const cellData = this.getSelectedCellData();
        this.selectedTd.textContent = cellData?.value !== undefined && cellData?.value !== null
          ? String(cellData.value) : '';
      }
    }

    // Restore formula bar
    if (this.selectedTd) {
      const cellData = this.getSelectedCellData();
      if (cellData?.formula) {
        this.formulaInput.value = '=' + cellData.formula;
      } else {
        this.formulaInput.value = cellData?.value !== undefined && cellData?.value !== null
          ? String(cellData.value) : '';
      }
    }

    this.isEditing = false;
    this.editMode = null;
    this.formulaInput.classList.remove('editing');
    this.autocomplete.hide();
  }

  // ---- Helpers ----

  private getSelectedCellData(): CellData | undefined {
    if (this.selectedRow === 0 || this.selectedCol === 0) return undefined;
    const store = this.manager.cellStores.get(this.manager.activeSheet);
    return store?.get(this.selectedRow, this.selectedCol);
  }

  private clearSelectedCell(): void {
    if (!this.editEnabled) return;

    // Gather all cells to clear (multi-selection aware)
    const cellsToClear: HTMLTableCellElement[] = this.selectedCells.length > 0
      ? [...this.selectedCells]
      : (this.selectedTd ? [this.selectedTd] : []);

    if (cellsToClear.length === 0) return;

    const sheetName = this.manager.activeSheet;
    const store = this.manager.cellStores.get(sheetName);
    if (!store) return;

    for (const td of cellsToClear) {
      const row = Number(td.dataset.rowIndex ?? 0);
      const col = Number(td.dataset.colIndex ?? 0);
      if (row === 0 || col === 0) continue;

      const previousData = store.get(row, col);
      store.set(row, col, '');
      this.manager.graph.clearCell(sheetName, row, col);

      td.textContent = '';
      delete td.dataset.formula;
      td.dataset.value = '';

      this.onCellCleared?.(sheetName, row, col, previousData);
    }

    this.formulaInput.value = '';

    this.manager.ensureGraphReady().then(() => {
      for (const td of cellsToClear) {
        const row = Number(td.dataset.rowIndex ?? 0);
        const col = Number(td.dataset.colIndex ?? 0);
        if (row === 0 || col === 0) continue;
        this.manager.recalcEngine.setCellValue(sheetName, row, col, '');
      }
    });
  }

  /**
   * Update a cell's DOM representation after recalculation.
   */
  private updateCellDOM(sheetName: string, row: number, col: number, value: any): void {
    // Only update DOM cells on the active sheet
    if (sheetName !== this.manager.activeSheet) return;

    const td = this.findTdByRowCol(row, col);
    if (!td) return;

    td.textContent = value !== undefined && value !== null ? String(value) : '';
    td.dataset.value = String(value ?? '');

    // Restore fill handle if it was inside this cell
    if (this.fillHandleEl && this.selectedTd === td) {
      td.appendChild(this.fillHandleEl);
    }

    // If this is the selected cell, update formula bar too
    if (row === this.selectedRow && col === this.selectedCol) {
      const cellData = this.getSelectedCellData();
      if (cellData?.formula) {
        this.formulaInput.value = '=' + cellData.formula;
      } else {
        this.formulaInput.value = value !== undefined && value !== null ? String(value) : '';
      }
    }
  }

  private findTdByRowCol(row: number, col: number): HTMLTableCellElement | null {
    return this.tableContainer.querySelector(
      `td[data-row-index="${row}"][data-col-index="${col}"]`
    ) as HTMLTableCellElement | null;
  }

  /**
   * Move selection to an adjacent cell.
   */
  private moveSelection(rowDelta: number, colDelta: number): void {
    const newRow = this.selectedRow + rowDelta;
    const newCol = this.selectedCol + colDelta;
    if (newRow < 1 || newCol < 1) return;

    const td = this.findTdByRowCol(newRow, newCol);
    if (td) {
      this.selectCell(td);
    }
  }

  /**
   * Insert an autocomplete suggestion into the formula bar.
   */
  private insertAutocomplete(functionName: string): void {
    const input = this.formulaInput;
    const cursorPos = input.selectionStart || input.value.length;
    const text = input.value;

    // Find the token we're replacing
    const beforeCursor = text.slice(0, cursorPos);
    const match = /([A-Za-z_][A-Za-z0-9_]*)$/.exec(beforeCursor);

    if (match) {
      const tokenStart = cursorPos - match[1].length;
      const afterCursor = text.slice(cursorPos);
      const newText = text.slice(0, tokenStart) + functionName + '(' + afterCursor;
      input.value = newText;

      // Position cursor inside the parentheses
      const newCursorPos = tokenStart + functionName.length + 1;
      input.setSelectionRange(newCursorPos, newCursorPos);
      input.focus();
    }
  }

  private updateFormulaInputEditability(): void {
    if (this.editEnabled) {
      this.formulaInput.removeAttribute('readonly');
    } else {
      this.formulaInput.setAttribute('readonly', 'true');
      this.formulaInput.classList.remove('editing');
      this.autocomplete.hide();
    }
  }
}
