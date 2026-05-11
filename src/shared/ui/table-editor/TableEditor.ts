// TableEditor.ts — A fully interactive table editing component.
//
// Features:
//  - Render any TableEditorData as a CSS Grid editable table with theme support
//  - Click a cell to select it, drag to multi-select
//  - Context menu: add/delete row/col, merge, unmerge, insert content, delete table
//  - Inline cell editing (contenteditable)
//  - Column resize: drag right edge of column headers
//  - Row resize: drag bottom edge of rows
//  - Shift+Arrow extends selection; selection auto-expands over merged regions
//  - Del key clears selected cells; onDeleteTable callback for table deletion
//  - Emits 'change' events whenever the data changes
//
// Usage:
//   const editor = new TableEditor(container, {
//     data: myTableData,
//     onChange: (evt) => save(evt.data),
//     onDeleteTable: () => deleteShape(),
//   });

import type {
  TableEditorData,
  TableEditorCell,
  TableEditorCellBorder,
  CellContent,
  CellCoord,
  SelectionRange,
  TableEditorCellClickEvent,
  TableEditorChangeEvent,
  TableEditorSelectionEvent,
} from './types.js';

  // Phase 3: Formatting toolbar types
export interface FormattingOptions {
  textAlign?: 'left' | 'center' | 'right';
  verticalAlign?: 'top' | 'middle' | 'bottom';
  paddingPreset?: 'compact' | 'normal' | 'spacious';
  fontWeight?: 'normal' | 'bold';
  richTextFormat?: 'bold' | 'italic' | 'underline';
}

// Phase 4: Clipboard state for copy/paste
interface ClipboardState {
  cells: TableEditorCell[][];
  timestamp: number;
}

interface TextSelectionSnapshot {
  start: number;
  end: number;
}
import {
  cloneData,
  addRow,
  deleteRow,
  addColumn,
  deleteColumn,
  updateColumn,
  updateCell,
  mergeCells,
  unmergeCells,
  canMergeCells,
  applyPreset,
  insertCellContent,
  removeCellContent,
  resizeColumn,
  resizeRow,
  clearSelectedCells,
  resolveEffectiveCellStyle,
  normalizeRange,
  coordInRange,
  isMultiCellSelection,
  expandSelectionToMergedRegions,
  mergeRows,
  mergeColumns,
} from './TableEditorUtils.js';
import { TableGridRenderer } from './TableGridRenderer.js';
import { TableStylePicker, type TableStylePickerFlags } from './TableStylePicker.js';
import { UndoRedoManager } from '../../UndoRedoManager.js';

// ── Options ───────────────────────────────────────────────────────────────────

export interface TableEditorOptions {
  data: TableEditorData;
  /** Called whenever data changes (add/delete row/col, merge, cell edit, resize). */
  onChange?: (event: TableEditorChangeEvent) => void;
  /** Called when the cell selection changes (useful for updating toolbar context). */
  onSelectionChange?: (event: TableEditorSelectionEvent) => void;
  /** Called when the user clicks a cell. */
  onCellClick?: (event: TableEditorCellClickEvent) => void;
  /** Called when the user chooses "Delete table" from the context menu. */
  onDeleteTable?: () => void;
  /** When false the table is read-only (no editing or resize). Default true. */
  editable?: boolean;
  /** When false resize handles are hidden. Default true (requires editable). */
  resizable?: boolean;
  /** Class name added to the root element for custom theming. */
  className?: string;
  /** When false, internal mini toolbar is not rendered. Default true. */
  showMiniToolbar?: boolean;
  /** Document theme colors passed to style preset thumbnails. */
  themeColors?: Record<string, string>;
  /** Called when the user drags the table move handle. Delta values are in pixels. */
  onMoveTable?: (deltaXPx: number, deltaYPx: number) => void;
  /** Placement strategy for the table move handle. */
  moveHandlePlacement?: 'top-right' | 'first-row-last-cell-top';
}

// ── Resize state ──────────────────────────────────────────────────────────────

interface ColResizeState {
  kind: 'col';
  colIndex: number;
  startX: number;
  startWidthPx: number;
}

interface RowResizeState {
  kind: 'row';
  rowIndex: number;
  startY: number;
  startHeightPx: number;
}

type ResizeState = ColResizeState | RowResizeState;

interface MoveState {
  startX: number;
  startY: number;
}

// ── Component ─────────────────────────────────────────────────────────────────

export class TableEditor {
  private readonly root: HTMLElement;
  private readonly options: Required<Pick<TableEditorOptions, 'editable' | 'resizable'>> &
    Omit<TableEditorOptions, 'editable' | 'resizable'>;
  private readonly gridRenderer = new TableGridRenderer();
  private readonly history = new UndoRedoManager();

  private data: TableEditorData;
  private selection: SelectionRange | null = null;
  private isDragging = false;
  private editingCoord: CellCoord | null = null; // Track which cell is in edit mode (Phase 1)
  private miniToolbarEl: HTMLElement | null = null;

  private gridEl: HTMLElement | null = null;
  private contextMenuEl: HTMLElement | null = null;
  private columnDialogEl: HTMLElement | null = null;
  private stylePickerEl: HTMLElement | null = null;
  private stylePicker: TableStylePicker | null = null;
  private clipboard: ClipboardState | null = null; // Phase 4: Clipboard for copy/paste
  private isApplyingHistory = false;
  private pendingTextSelection: TextSelectionSnapshot | null = null;

  // Resize state
  private resizeState: ResizeState | null = null;
  private readonly onResizePointerMove: (e: PointerEvent) => void;
  private readonly onResizePointerUp: (e: PointerEvent) => void;
  private moveState: MoveState | null = null;
  private readonly onMovePointerMove: (e: PointerEvent) => void;
  private readonly onMovePointerUp: (e: PointerEvent) => void;

  // Bound handlers kept for later removeEventListener
  private readonly onDocClick: (e: MouseEvent) => void;
  private readonly onDocKeyDown: (e: KeyboardEvent) => void;

  private static toHexColor(color: string): string {
    const rgb = color.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/);
    if (!rgb) return color;
    return '#' + [rgb[1], rgb[2], rgb[3]]
      .map((value) => parseInt(value, 10).toString(16).padStart(2, '0'))
      .join('');
  }

  constructor(container: HTMLElement, options: TableEditorOptions) {
    this.options = { editable: true, resizable: true, showMiniToolbar: true, ...options };
    this.data = cloneData(options.data);
    this.root = document.createElement('div');
    this.root.className = ['table-editor', options.className ?? ''].filter(Boolean).join(' ');

    this.onDocClick = this.handleDocumentClick.bind(this);
    this.onDocKeyDown = this.handleDocumentKeyDown.bind(this);
    this.onResizePointerMove = this.handleResizePointerMove.bind(this);
    this.onResizePointerUp = this.handleResizePointerUp.bind(this);
    this.onMovePointerMove = this.handleMovePointerMove.bind(this);
    this.onMovePointerUp = this.handleMovePointerUp.bind(this);

    container.appendChild(this.root);
    this.render();
    document.addEventListener('click', this.onDocClick, true);
    document.addEventListener('keydown', this.onDocKeyDown);
  }

  // ── Public API ──────────────────────────────────────────────────────────────

  /** Replace the entire data set and re-render. */
  setData(data: TableEditorData): void {
    this.data = cloneData(data);
    this.selection = null;
    this.history.clear();
    this.render();
  }

  /** Returns a deep clone of the current data. */
  getData(): TableEditorData {
    return cloneData(this.data);
  }

  /** Merges the currently selected cells into one (no-op when nothing or a single cell is selected). */
  mergeSelectedCells(): void {
    this.doMerge();
  }

  /** Unmerges the top-left cell of the current selection (no-op when no merged cell is selected). */
  unmergeSelectedCell(): void {
    this.doUnmerge();
  }

  /** Returns a snapshot of the current selection state (same shape as `TableEditorSelectionEvent`). */
  getSelection(): { isMultiCell: boolean; anchorIsMerged: boolean } | null {
    if (!this.selection) return null;
    const multi = isMultiCellSelection(this.selection);
    const anchorCell = this.data.rows[this.selection.start.row]?.cells[this.selection.start.col];
    const anchorIsMerged = anchorCell ? anchorCell.colSpan > 1 || anchorCell.rowSpan > 1 : false;
    return { isMultiCell: multi, anchorIsMerged };
  }

  /** Returns a clone of the current selection range, or null when no selection exists. */
  getSelectionRange(): SelectionRange | null {
    if (!this.selection) return null;
    return {
      start: { ...this.selection.start },
      end: { ...this.selection.end },
    };
  }

  /**
   * Applies text/background style fields to every non-hidden cell in the active selection.
   * No-op when there is no active selection.
   */
  applyStyleToSelection(style: {
    fontWeight?: 'normal' | 'bold';
    fontStyle?: 'normal' | 'italic';
    textDecoration?: 'none' | 'underline';
    fontFamily?: string | null;
    fontSize?: string | null;
    textColor?: string | null;
    backgroundColor?: string | null;
    textAlign?: 'left' | 'center' | 'right';
  }): void {
    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    let nextData = this.data;

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!cell || cell.hidden) continue;
        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, {
          ...(style.fontWeight !== undefined ? { fontWeight: style.fontWeight } : {}),
          ...(style.fontStyle !== undefined ? { fontStyle: style.fontStyle } : {}),
          ...(style.textDecoration !== undefined ? { textDecoration: style.textDecoration } : {}),
          ...(style.fontFamily !== undefined ? { fontFamily: style.fontFamily } : {}),
          ...(style.fontSize !== undefined ? { fontSize: style.fontSize } : {}),
          ...(style.textColor !== undefined ? { textColor: style.textColor } : {}),
          ...(style.backgroundColor !== undefined ? { backgroundColor: style.backgroundColor } : {}),
          ...(style.textAlign !== undefined ? { textAlign: style.textAlign } : {}),
        });
      }
    }

    this.applyChange(nextData);
  }

  /**
   * Set text alignment for selected cells. (Phase 3)
   */
  setTextAlignment(align: 'left' | 'center' | 'right'): void {
    this.applyStyleToSelection({ textAlign: align });
  }

  /** Set font family for selected cells. */
  setFontFamily(fontFamily: string): void {
    this.applyStyleToSelection({ fontFamily });
  }

  /** Set font size for selected cells. Accepts CSS size values like '12pt'. */
  setFontSize(fontSize: string): void {
    this.applyStyleToSelection({ fontSize });
  }

  /** Toggle italic style for selected cells. */
  toggleItalic(): void {
    const anchor = this.getAnchorCell();
    const nextStyle: 'normal' | 'italic' = anchor?.fontStyle === 'italic' ? 'normal' : 'italic';
    this.applyStyleToSelection({ fontStyle: nextStyle });
  }

  /** Toggle underline style for selected cells. */
  toggleUnderline(): void {
    const anchor = this.getAnchorCell();
    const nextDecoration: 'none' | 'underline' = anchor?.textDecoration === 'underline' ? 'none' : 'underline';
    this.applyStyleToSelection({ textDecoration: nextDecoration });
  }

  /** Returns the browser Selection when it is inside this editor root, otherwise null. */
  getLiveSelectionWithinEditor(): Selection | null {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return null;
    const anchor = selection.anchorNode;
    if (!anchor || !this.root.contains(anchor)) return null;
    return selection;
  }

  /** Returns effective text style from the live text selection or selected anchor cell. */
  getSelectionTextStyle(): {
    bold: boolean;
    italic: boolean;
    underline: boolean;
    color: string;
    fontFamily: string;
    fontSizePt: number | null;
    textAlign: 'left' | 'center' | 'right';
  } | null {
    const liveSelection = this.getLiveSelectionWithinEditor();
    if (liveSelection && liveSelection.rangeCount > 0) {
      const anchor = liveSelection.anchorNode;
      const element = anchor?.nodeType === Node.ELEMENT_NODE
        ? (anchor as HTMLElement)
        : anchor?.parentElement;
      if (element) {
        const computed = window.getComputedStyle(element);
        return {
          bold: parseInt(computed.fontWeight, 10) >= 700,
          italic: computed.fontStyle === 'italic',
          underline: computed.textDecoration.includes('underline'),
          color: TableEditor.toHexColor(computed.color),
          fontFamily: computed.fontFamily.split(',')[0]?.replace(/["']/g, '').trim() ?? '',
          fontSizePt: Number.isFinite(parseFloat(computed.fontSize))
            ? Math.round(parseFloat(computed.fontSize) * 0.75)
            : null,
          textAlign: computed.textAlign === 'center' || computed.textAlign === 'right' ? computed.textAlign : 'left',
        };
      }
    }

    const anchorCell = this.getAnchorCell();
    if (!anchorCell) return null;
    const parsedCellSize = anchorCell.fontSize ? parseFloat(anchorCell.fontSize) : Number.NaN;
    return {
      bold: anchorCell.fontWeight === 'bold',
      italic: anchorCell.fontStyle === 'italic',
      underline: anchorCell.textDecoration === 'underline',
      color: anchorCell.textColor ?? '#000000',
      fontFamily: anchorCell.fontFamily ?? '',
      fontSizePt: Number.isFinite(parsedCellSize) ? Math.round(parsedCellSize) : null,
      textAlign: anchorCell.textAlign,
    };
  }

  /**
   * Set vertical alignment for selected cells. (Phase 3)
   */
  setVerticalAlignment(align: 'top' | 'middle' | 'bottom'): void {
    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    let nextData = this.data;

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!cell || cell.hidden) continue;
        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, { verticalAlign: align });
      }
    }

    this.applyChange(nextData);
  }

  /**
   * Set cell padding for selected cells. (Phase 3)
   * @param preset 'compact' (2px), 'normal' (8px), or 'spacious' (12px)
   */
  setCellPadding(preset: 'compact' | 'normal' | 'spacious'): void {
    const padValues = {
      compact: 2,
      normal: 8,
      spacious: 12,
    };
    const pad = padValues[preset];

    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    let nextData = this.data;

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!cell || cell.hidden) continue;
        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, {
          padding: { top: pad, right: pad, bottom: pad, left: pad },
        });
      }
    }

    this.applyChange(nextData);
  }

  /**
   * Toggle rich text formatting for the cell content. (Phase 3)
   * Applies formatting to currently focused cell if in edit mode.
   */
  toggleRichTextFormat(format: 'bold' | 'italic' | 'underline'): void {
    if (this.editingCoord === null) return;

    const commandMap: Record<string, string> = {
      bold: 'bold',
      italic: 'italic',
      underline: 'underline',
    };

    document.execCommand(commandMap[format], false);
  }

  /**
   * Copy selected cells to internal clipboard. (Phase 4)
   */
  copyCells(): void {
    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    const cells: TableEditorCell[][] = [];

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      const rowCells: TableEditorCell[] = [];
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = this.data.rows[rowIndex]?.cells[colIndex];
        if (cell && !cell.hidden) {
          rowCells.push({ ...cell }); // Deep copy
        }
      }
      if (rowCells.length > 0) cells.push(rowCells);
    }

    this.clipboard = { cells, timestamp: Date.now() };
  }

  /**
   * Paste cells from clipboard to current selection. (Phase 4)
   */
  pasteCells(): void {
    if (!this.clipboard || !this.selection || this.clipboard.cells.length === 0) return;

    const startCoord = this.selection.start;
    const clipCells = this.clipboard.cells;
    let nextData = this.data;

    for (let i = 0; i < clipCells.length; i++) {
      const rowIndex = startCoord.row + i;
      if (rowIndex >= nextData.rows.length) break;

      for (let j = 0; j < clipCells[i].length; j++) {
        const colIndex = startCoord.col + j;
        if (colIndex >= nextData.columns.length) break;

        const sourceCell = clipCells[i][j];
        const targetCell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!targetCell || targetCell.hidden) continue;

        // Copy content and formatting
        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, {
          content: sourceCell.content,
          children: [...sourceCell.children],
          textAlign: sourceCell.textAlign,
          verticalAlign: sourceCell.verticalAlign,
          backgroundColor: sourceCell.backgroundColor,
          textColor: sourceCell.textColor,
          fontWeight: sourceCell.fontWeight,
        });
      }
    }

    this.applyChange(nextData);
  }

  /**
   * Duplicate the selected row. (Phase 4)
   */
  duplicateSelectedRow(): void {
    if (!this.selection) return;
    const rowIndex = this.selection.start.row;
    const row = this.data.rows[rowIndex];
    if (!row) return;

    const newRow = {
      ...row,
      cells: row.cells.map(cell => ({ ...cell })), // Deep copy cells
    };

    const nextData = cloneData(this.data);
    nextData.rows.splice(rowIndex + 1, 0, newRow);
    this.applyChange(nextData);
  }

  /**
   * Duplicate the selected column. (Phase 4)
   */
  duplicateSelectedColumn(): void {
    if (!this.selection) return;
    const colIndex = this.selection.start.col;
    const column = this.data.columns[colIndex];
    if (!column) return;

    const newColumn = { ...column };
    let nextData = cloneData(this.data);
    nextData.columns.splice(colIndex + 1, 0, newColumn);

    // Insert cells in each row
    for (let rowIndex = 0; rowIndex < nextData.rows.length; rowIndex++) {
      const sourceCell = nextData.rows[rowIndex].cells[colIndex];
      if (sourceCell && !sourceCell.hidden) {
        const newCell = { ...sourceCell, colSpan: 1, rowSpan: 1 };
        nextData.rows[rowIndex].cells.splice(colIndex + 1, 0, newCell);
      }
    }

    this.applyChange(nextData);
  }

  /**
   * Clear content and formatting from selected cells. (Phase 4)
   */
  clearSelectedCellsFormat(): void {
    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    let nextData = this.data;

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!cell || cell.hidden) continue;

        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, {
          content: '',
          children: [],
          textAlign: 'left',
          verticalAlign: 'middle',
          backgroundColor: null,
          textColor: null,
          fontWeight: 'normal',
        });
      }
    }

    this.applyChange(nextData);
  }

  undo(): void {
    if (!this.history.canUndo()) return;
    this.history.undo();
  }

  redo(): void {
    if (!this.history.canRedo()) return;
    this.history.redo();
  }

  canUndo(): boolean {
    return this.history.canUndo();
  }

  canRedo(): boolean {
    return this.history.canRedo();
  }

  /** Inserts a row after the current selection (or at the end). */
  addRowAfterSelection(): void {
    this.doAddRow();
  }

  /** Inserts a row before the current selection (or at the beginning). */
  addRowBeforeSelection(): void {
    const beforeRow = this.selection?.start.row ?? 0;
    this.doAddRow(beforeRow - 1);
  }

  /** Deletes the row of the current selection. */
  deleteSelectedRow(): void {
    this.doDeleteRow();
  }

  /** Inserts a column after the current selection (or at the end). */
  addColumnAfterSelection(): void {
    this.doAddColumn();
  }

  /** Inserts a column before the current selection (or at the beginning). */
  addColumnBeforeSelection(): void {
    const beforeCol = this.selection?.start.col ?? 0;
    this.doAddColumn(beforeCol - 1);
  }

  /** Deletes the column of the current selection. */
  deleteSelectedColumn(): void {
    this.doDeleteColumn();
  }

  /** Expands the selection to all columns in the anchor row, then selects the whole row. */
  selectCurrentRow(): void {
    if (!this.selection) return;
    const row = this.selection.start.row;
    const lastCol = this.data.columns.length - 1;
    this.setSelection({ row, col: 0 }, { row, col: lastCol });
  }

  /** Expands the selection to all rows in the anchor column, then selects the whole column. */
  selectCurrentColumn(): void {
    if (!this.selection) return;
    const col = this.selection.start.col;
    const lastRow = this.data.rows.length - 1;
    this.setSelection({ row: 0, col }, { row: lastRow, col });
  }

  /**
   * Expands the current selection to the full width of the selected rows, then merges.
   * No-op when fewer than two rows are involved.
   */
  mergeSelectedRows(): void {
    if (!this.selection) return;
    const { start, end } = normalizeRange(this.selection);
    if (start.row === end.row) return;
    const lastCol = this.data.columns.length - 1;
    const rowIndices = Array.from({ length: end.row - start.row + 1 }, (_, i) => start.row + i);
    const nextData = mergeRows(this.data, rowIndices);
    if (nextData === this.data) return;
    this.selection = null;
    this.applyChange(nextData);
  }

  /**
   * Expands the current selection to the full height of the selected columns, then merges.
   * No-op when fewer than two columns are involved.
   */
  mergeSelectedColumns(): void {
    if (!this.selection) return;
    const { start, end } = normalizeRange(this.selection);
    if (start.col === end.col) return;
    const colIndices = Array.from({ length: end.col - start.col + 1 }, (_, i) => start.col + i);
    const nextData = mergeColumns(this.data, colIndices);
    if (nextData === this.data) return;
    this.selection = null;
    this.applyChange(nextData);
  }

  /** Opens (or closes) the style preset picker panel. */
  openDesignPicker(): void {
    this.toggleStylePicker();
  }

  /** Applies border color to all sides of selected cells. */
  setSelectionBorderColor(color: string): void {
    this.applyBorderToSelection({ color });
  }

  /** Applies border style to all sides of selected cells. */
  setSelectionBorderStyle(style: TableEditorCellBorder['style']): void {
    this.applyBorderToSelection({ style });
  }

  /** Returns effective border color for the anchor cell. */
  getAnchorBorderColor(): string {
    const anchor = this.getAnchorCell();
    const border = anchor?.borders.top ?? anchor?.borders.left ?? this.data.defaultBorder;
    return border?.color ?? '#111827';
  }

  /** Returns effective border style for the anchor cell. */
  getAnchorBorderStyle(): TableEditorCellBorder['style'] {
    const anchor = this.getAnchorCell();
    const border = anchor?.borders.top ?? anchor?.borders.left ?? this.data.defaultBorder;
    return border?.style ?? 'solid';
  }

  /** Remove the component from the DOM and detach all listeners. */
  destroy(): void {
    document.removeEventListener('click', this.onDocClick, true);
    document.removeEventListener('keydown', this.onDocKeyDown);
    document.removeEventListener('pointermove', this.onResizePointerMove);
    document.removeEventListener('pointerup', this.onResizePointerUp);
    document.removeEventListener('pointermove', this.onMovePointerMove);
    document.removeEventListener('pointerup', this.onMovePointerUp);
    this.closeContextMenu();
    this.closeColumnDialog();
    this.closeStylePicker();
    this.root.remove();
  }

  // ── Rendering ───────────────────────────────────────────────────────────────

  private render(): void {
    this.root.innerHTML = '';
    this.miniToolbarEl = null;

    // Use CSS Grid renderer
    this.gridEl = this.gridRenderer.render(this.data, {
      mode: this.options.editable ? 'edit' : 'view',
      className: this.options.className,
    });
    this.root.appendChild(this.gridEl);

    // Wire up cell event handlers on the grid
    this.attachCellHandlers();

    if (this.options.editable && this.options.showMiniToolbar) {
      const toolbar = this.buildMiniToolbar();
      this.miniToolbarEl = toolbar;
      this.root.prepend(toolbar);
    }

    if (this.options.editable && this.options.resizable) {
      this.attachResizeHandles();
    }

    if (this.options.editable && this.options.onMoveTable) {
      this.attachMoveHandle();
    }

    // Restore selection highlight after re-render
    if (this.selection) this.refreshSelectionHighlight();
    this.syncMiniToolbarState();
    this.restoreEditingCellAfterRender();
  }

  private restoreEditingCellAfterRender(): void {
    if (!this.gridEl || !this.editingCoord) return;

    const cellEl = this.gridEl.querySelector<HTMLElement>(
      `.te-grid-cell[data-row="${this.editingCoord.row}"][data-col="${this.editingCoord.col}"]`,
    );
    if (!cellEl) return;

    const editableEl = cellEl.querySelector<HTMLElement>('.te-content-text')
      ?? (cellEl.contentEditable === 'true' ? cellEl : null);
    if (!editableEl) return;

    cellEl.classList.add('te-grid-cell--editing');
    editableEl.focus();

    if (this.pendingTextSelection && this.restoreSelectionSnapshot(editableEl, this.pendingTextSelection)) {
      this.pendingTextSelection = null;
      return;
    }

    this.pendingTextSelection = null;
    const selection = window.getSelection();
    if (!selection) return;
    const range = document.createRange();
    range.selectNodeContents(editableEl);
    range.collapse(false);
    selection.removeAllRanges();
    selection.addRange(range);
  }

  private captureEditingSelection(): void {
    if (!this.gridEl || !this.editingCoord) {
      this.pendingTextSelection = null;
      return;
    }

    const cellEl = this.gridEl.querySelector<HTMLElement>(
      `.te-grid-cell[data-row="${this.editingCoord.row}"][data-col="${this.editingCoord.col}"]`,
    );
    const editableEl = cellEl?.querySelector<HTMLElement>('.te-content-text')
      ?? (cellEl?.contentEditable === 'true' ? cellEl : null);
    if (!editableEl) {
      this.pendingTextSelection = null;
      return;
    }

    this.pendingTextSelection = this.createSelectionSnapshot(editableEl);
  }

  private createSelectionSnapshot(root: HTMLElement): TextSelectionSnapshot | null {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return null;

    const range = selection.getRangeAt(0);
    if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null;

    return {
      start: this.getTextOffset(root, range.startContainer, range.startOffset),
      end: this.getTextOffset(root, range.endContainer, range.endOffset),
    };
  }

  private getTextOffset(root: HTMLElement, container: Node, offset: number): number {
    let total = 0;
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);

    while (walker.nextNode()) {
      const node = walker.currentNode;
      const textLength = node.textContent?.length ?? 0;
      if (node === container) {
        return total + Math.min(offset, textLength);
      }
      total += textLength;
    }

    if (container === root) {
      return Math.min(offset, root.textContent?.length ?? 0);
    }

    return total;
  }

  private restoreSelectionSnapshot(root: HTMLElement, snapshot: TextSelectionSnapshot): boolean {
    const selection = window.getSelection();
    if (!selection) return false;

    const start = this.resolveTextPosition(root, snapshot.start);
    const end = this.resolveTextPosition(root, snapshot.end);
    if (!start || !end) return false;

    const range = document.createRange();
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    selection.removeAllRanges();
    selection.addRange(range);
    return true;
  }

  private resolveTextPosition(root: HTMLElement, offset: number): { node: Node; offset: number } | null {
    let remaining = Math.max(0, offset);
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);

    while (walker.nextNode()) {
      const node = walker.currentNode;
      const textLength = node.textContent?.length ?? 0;
      if (remaining <= textLength) {
        return { node, offset: remaining };
      }
      remaining -= textLength;
    }

    const lastTextNode = root.lastChild;
    if (lastTextNode && lastTextNode.nodeType === Node.TEXT_NODE) {
      return { node: lastTextNode, offset: lastTextNode.textContent?.length ?? 0 };
    }

    return { node: root, offset: root.childNodes.length };
  }

  /** Attach event listeners to all grid cells via data attributes. */
  private attachCellHandlers(): void {
    if (!this.gridEl) return;
    const cells = this.gridEl.querySelectorAll<HTMLElement>('.te-grid-cell');

    cells.forEach(cellEl => {
      const r = Number(cellEl.dataset['row']);
      const c = Number(cellEl.dataset['col']);
      const coord: CellCoord = { row: r, col: c };

      if (this.options.editable) {
        // Find the contenteditable element (cell itself or a .te-content-text child)
        const editableEl = cellEl.querySelector<HTMLElement>('.te-content-text') ??
          (cellEl.contentEditable === 'true' ? cellEl : null);

        if (editableEl) {
          editableEl.addEventListener('focus', () => this.handleCellFocus(coord));
          editableEl.addEventListener('blur', e => this.handleCellBlur(e, coord, editableEl));
        }

        cellEl.addEventListener('mousedown', e => this.handleCellMouseDown(e, coord));
        cellEl.addEventListener('click', () => this.focusEditableCell(editableEl, coord));
        cellEl.addEventListener('mouseover', e => this.handleCellMouseOver(e, coord));
        cellEl.addEventListener('contextmenu', e => this.handleContextMenu(e, coord));
      } else {
        cellEl.addEventListener('click', () => this.handleCellClick(coord));
      }
    });

    this.gridEl.addEventListener('mouseup', () => {
      this.isDragging = false;
    });
  }

  // ── Mini toolbar ─────────────────────────────────────────────────────────────

  private buildMiniToolbar(): HTMLElement {
    const bar = document.createElement('div');
    bar.className = 'te-mini-toolbar';

    const buttons: Array<{ label: string; title: string; action: () => void }> = [
      { label: '＋ Row',   title: 'Add row after selection',    action: () => this.doAddRow() },
      { label: '− Row',   title: 'Delete selected row',         action: () => this.doDeleteRow() },
      { label: '＋ Col',   title: 'Add column after selection',  action: () => this.doAddColumn() },
      { label: '− Col',   title: 'Delete selected column',      action: () => this.doDeleteColumn() },
      { label: 'Merge',   title: 'Merge selected cells',        action: () => this.doMerge() },
      { label: 'Unmerge', title: 'Unmerge selected cell',       action: () => this.doUnmerge() },
      { label: '⚙ Column', title: 'Edit column properties',    action: () => this.openColumnDialog() },
      { label: '🎨 Design', title: 'Table design presets',      action: () => this.toggleStylePicker() },
    ];

    const structureGroup = document.createElement('div');
    structureGroup.className = 'te-toolbar-group';

    for (const btn of buttons) {
      structureGroup.appendChild(this.createToolbarButton(btn.label, btn.title, btn.action));
    }

    bar.appendChild(structureGroup);
    bar.appendChild(this.createToolbarSeparator());

    const formatGroup = document.createElement('div');
    formatGroup.className = 'te-toolbar-group';

    formatGroup.appendChild(this.createToolbarSelect(
      'text-align',
      'Horizontal alignment',
      [
        { value: 'left', label: 'Align Left' },
        { value: 'center', label: 'Align Center' },
        { value: 'right', label: 'Align Right' },
      ],
      value => this.setTextAlignment(value as 'left' | 'center' | 'right'),
    ));
    formatGroup.appendChild(this.createToolbarSelect(
      'vertical-align',
      'Vertical alignment',
      [
        { value: 'top', label: 'Align Top' },
        { value: 'middle', label: 'Align Middle' },
        { value: 'bottom', label: 'Align Bottom' },
      ],
      value => this.setVerticalAlignment(value as 'top' | 'middle' | 'bottom'),
    ));
    formatGroup.appendChild(this.createToolbarSelect(
      'padding',
      'Cell padding',
      [
        { value: 'compact', label: 'Padding Compact' },
        { value: 'normal', label: 'Padding Normal' },
        { value: 'spacious', label: 'Padding Spacious' },
      ],
      value => this.setCellPadding(value as 'compact' | 'normal' | 'spacious'),
    ));

    const boldButton = this.createToolbarButton('Bold', 'Toggle bold cell formatting', () => {
      const anchorCell = this.getAnchorCell();
      const nextWeight = anchorCell?.fontWeight === 'bold' ? 'normal' : 'bold';
      this.applyStyleToSelection({ fontWeight: nextWeight });
    });
    boldButton.dataset['toolbarControl'] = 'font-weight';
    formatGroup.appendChild(boldButton);

    formatGroup.appendChild(this.createToolbarButton('Italic', 'Italic for current text selection', () => {
      this.toggleRichTextFormat('italic');
    }, true));
    formatGroup.appendChild(this.createToolbarButton('Underline', 'Underline for current text selection', () => {
      this.toggleRichTextFormat('underline');
    }, true));

    bar.appendChild(formatGroup);
    bar.appendChild(this.createToolbarSeparator());

    const clipboardGroup = document.createElement('div');
    clipboardGroup.className = 'te-toolbar-group';
    clipboardGroup.appendChild(this.createToolbarButton('Copy', 'Copy selected cells', () => this.copyCells()));
    clipboardGroup.appendChild(this.createToolbarButton('Paste', 'Paste copied cells', () => this.pasteCells()));
    clipboardGroup.appendChild(this.createToolbarButton('Clear', 'Clear content and formatting', () => this.clearSelectedCellsFormat()));

    bar.appendChild(clipboardGroup);

    return bar;
  }

  private createToolbarButton(
    label: string,
    title: string,
    action: () => void,
    preserveEditableSelection = false,
  ): HTMLButtonElement {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = 'te-toolbar-btn';
    el.textContent = label;
    el.title = title;
    if (preserveEditableSelection) {
      el.addEventListener('mousedown', e => e.preventDefault());
    }
    el.addEventListener('click', action);
    return el;
  }

  private createToolbarSelect(
    control: string,
    title: string,
    options: Array<{ value: string; label: string }>,
    onChange: (value: string) => void,
  ): HTMLSelectElement {
    const select = document.createElement('select');
    select.className = 'te-toolbar-select';
    select.title = title;
    select.dataset['toolbarControl'] = control;

    for (const option of options) {
      const el = document.createElement('option');
      el.value = option.value;
      el.textContent = option.label;
      select.appendChild(el);
    }

    select.addEventListener('change', () => onChange(select.value));
    return select;
  }

  private createToolbarSeparator(): HTMLElement {
    const separator = document.createElement('div');
    separator.className = 'te-toolbar-separator';
    separator.setAttribute('aria-hidden', 'true');
    return separator;
  }

  // ── Resize handles ────────────────────────────────────────────────────────────

  /**
   * Appends drag handles for column and row resizing after the grid is in the DOM.
   * Column handles sit on the right edge of first-row cells (except the last column).
   * Row handles sit on the bottom edge of the first cell in each row.
   */
  private attachResizeHandles(): void {
    if (!this.gridEl) return;
    const cells = this.gridEl.querySelectorAll<HTMLElement>('.te-grid-cell');

    // Add column handles to every row for each non-last column border.
    const lastColIdx = this.data.columns.length - 1;
    const lastRowIdx = this.data.rows.length - 1;

    for (const cellEl of cells) {
      const row = Number(cellEl.dataset['row']);
      const col = Number(cellEl.dataset['col']);
      if (col >= lastColIdx) continue;
      const handle = document.createElement('div');
      handle.className = 'te-grid-col-resize-handle';
      handle.title = 'Drag to resize column';
      cellEl.appendChild(handle);
      this.wireColResizeHandle(handle, col);
      if (row < lastRowIdx) {
        const rowHandle = document.createElement('div');
        rowHandle.className = 'te-grid-row-resize-handle';
        rowHandle.title = 'Drag to resize row';
        cellEl.appendChild(rowHandle);
        this.wireRowResizeHandle(rowHandle, row);
      }
    }
  }

  private wireColResizeHandle(handle: HTMLElement, colIndex: number): void {
    handle.addEventListener('pointerdown', (e: PointerEvent) => {
      e.preventDefault();
      e.stopPropagation();

      // Measure rendered column width from the first cell in that column
      const cellEl = this.gridEl?.querySelector<HTMLElement>(
        `.te-grid-cell[data-row="0"][data-col="${colIndex}"]`,
      );
      const startWidthPx = cellEl
        ? cellEl.offsetWidth
        : parseFloat(this.data.columns[colIndex]?.width ?? '120');

      this.resizeState = {
        kind: 'col',
        colIndex,
        startX: e.clientX,
        startWidthPx: isNaN(startWidthPx) ? 120 : startWidthPx,
      };

      handle.setPointerCapture(e.pointerId);
      document.addEventListener('pointermove', this.onResizePointerMove);
      document.addEventListener('pointerup', this.onResizePointerUp);
    });
  }

  private wireRowResizeHandle(handle: HTMLElement, rowIndex: number): void {
    handle.addEventListener('pointerdown', (e: PointerEvent) => {
      e.preventDefault();
      e.stopPropagation();

      const cellEl = this.gridEl?.querySelector<HTMLElement>(
        `.te-grid-cell[data-row="${rowIndex}"][data-col="0"]`,
      );
      const startHeightPx = cellEl?.offsetHeight ?? 32;

      this.resizeState = {
        kind: 'row',
        rowIndex,
        startY: e.clientY,
        startHeightPx,
      };

      handle.setPointerCapture(e.pointerId);
      document.addEventListener('pointermove', this.onResizePointerMove);
      document.addEventListener('pointerup', this.onResizePointerUp);
    });
  }

  private handleResizePointerMove(e: PointerEvent): void {
    const state = this.resizeState;
    if (!state || !this.gridEl) return;

    if (state.kind === 'col') {
      const deltaX = e.clientX - state.startX;
      const newWidth = Math.max(40, state.startWidthPx + deltaX);
      // Live-update the grid template for visual feedback
      const widths = this.data.columns.map((c, i) =>
        i === state.colIndex ? `${newWidth}px` : c.width,
      );
      this.gridEl.style.gridTemplateColumns = widths.join(' ');
    } else {
      const deltaY = e.clientY - state.startY;
      const newHeight = Math.max(24, state.startHeightPx + deltaY);
      const heights = this.data.rows.map((r, i) =>
        i === state.rowIndex ? `${newHeight}px` : (r.height ?? 'auto'),
      );
      this.gridEl.style.gridTemplateRows = heights.join(' ');
    }
  }

  private handleResizePointerUp(e: PointerEvent): void {
    const state = this.resizeState;
    if (!state) return;

    document.removeEventListener('pointermove', this.onResizePointerMove);
    document.removeEventListener('pointerup', this.onResizePointerUp);

    if (state.kind === 'col') {
      const deltaX = e.clientX - state.startX;
      const newWidth = Math.max(40, state.startWidthPx + deltaX);
      this.applyChange(resizeColumn(this.data, state.colIndex, `${newWidth}px`));
    } else {
      const deltaY = e.clientY - state.startY;
      const newHeight = Math.max(24, state.startHeightPx + deltaY);
      this.applyChange(resizeRow(this.data, state.rowIndex, `${newHeight}px`));
    }

    this.resizeState = null;
  }

  private attachMoveHandle(): void {
    if (!this.gridEl) return;

    const handle = document.createElement('div');
    handle.className = 'te-grid-move-handle';
    handle.title = 'Move table';

    const placeOnFirstRowLastCell = this.options.moveHandlePlacement === 'first-row-last-cell-top';
    if (placeOnFirstRowLastCell) {
      const firstRowCells = Array.from(this.gridEl.querySelectorAll<HTMLElement>('.te-grid-cell[data-row="0"]'));
      const hostCell = firstRowCells
        .map(cell => ({
          cell,
          col: Number(cell.dataset['col'] ?? '-1'),
        }))
        .sort((a, b) => b.col - a.col)[0]?.cell;

      if (hostCell) {
        hostCell.classList.add('te-grid-cell--move-host');
        hostCell.appendChild(handle);
      } else {
        this.root.appendChild(handle);
      }
    } else {
      this.root.appendChild(handle);
    }

    handle.addEventListener('pointerdown', (e: PointerEvent) => {
      e.preventDefault();
      e.stopPropagation();
      this.moveState = {
        startX: e.clientX,
        startY: e.clientY,
      };
      handle.setPointerCapture(e.pointerId);
      document.addEventListener('pointermove', this.onMovePointerMove);
      document.addEventListener('pointerup', this.onMovePointerUp);
    });
  }

  private handleMovePointerMove(_e: PointerEvent): void {
    // Keep this handler to retain capture lifecycle symmetry.
  }

  private handleMovePointerUp(e: PointerEvent): void {
    const state = this.moveState;
    if (!state) return;

    document.removeEventListener('pointermove', this.onMovePointerMove);
    document.removeEventListener('pointerup', this.onMovePointerUp);

    this.moveState = null;
    const deltaX = e.clientX - state.startX;
    const deltaY = e.clientY - state.startY;
    this.options.onMoveTable?.(deltaX, deltaY);
  }

  private applyBorderToSelection(borderPatch: Partial<TableEditorCellBorder>): void {
    if (!this.selection) return;
    const range = normalizeRange(this.selection);
    let nextData = this.data;

    for (let rowIndex = range.start.row; rowIndex <= range.end.row; rowIndex++) {
      for (let colIndex = range.start.col; colIndex <= range.end.col; colIndex++) {
        const cell = nextData.rows[rowIndex]?.cells[colIndex];
        if (!cell || cell.hidden) continue;

        const nextBorder = {
          ...nextData.rows[rowIndex].cells[colIndex].borders,
          top: { ...(nextData.rows[rowIndex].cells[colIndex].borders.top ?? {}), ...borderPatch },
          bottom: { ...(nextData.rows[rowIndex].cells[colIndex].borders.bottom ?? {}), ...borderPatch },
          left: { ...(nextData.rows[rowIndex].cells[colIndex].borders.left ?? {}), ...borderPatch },
          right: { ...(nextData.rows[rowIndex].cells[colIndex].borders.right ?? {}), ...borderPatch },
        };

        nextData = updateCell(nextData, { row: rowIndex, col: colIndex }, { borders: nextBorder });
      }
    }

    this.applyChange(nextData);
  }

  // ── Selection ─────────────────────────────────────────────────────────────────

  private setSelection(start: CellCoord, end?: CellCoord): void {
    const raw: SelectionRange = { start, end: end ?? start };
    // Auto-expand to include fully merged regions
    this.selection = expandSelectionToMergedRegions(this.data, raw);
    this.refreshSelectionHighlight();
    this.syncMiniToolbarState();
    this.emitSelectionChange();
  }

  private emitSelectionChange(): void {
    const { onSelectionChange } = this.options;
    if (!onSelectionChange) return;

    if (!this.selection) {
      onSelectionChange({ selection: null, isMultiCell: false, anchorIsMerged: false });
      return;
    }

    const multi = isMultiCellSelection(this.selection);
    const anchorCell = this.data.rows[this.selection.start.row]?.cells[this.selection.start.col];
    const anchorIsMerged = anchorCell
      ? anchorCell.colSpan > 1 || anchorCell.rowSpan > 1
      : false;

    onSelectionChange({ selection: this.selection, isMultiCell: multi, anchorIsMerged });
  }

  private refreshSelectionHighlight(): void {
    if (!this.gridEl) return;
    const cells = this.gridEl.querySelectorAll<HTMLElement>('.te-grid-cell');
    cells.forEach(el => {
      const r = Number(el.dataset['row']);
      const c = Number(el.dataset['col']);
      const selected =
        this.selection !== null && coordInRange({ row: r, col: c }, this.selection);
      el.classList.toggle('te-grid-cell--selected', selected);
    });
  }

  private getAnchorCell(): TableEditorCell | null {
    if (!this.selection) return null;
    return this.data.rows[this.selection.start.row]?.cells[this.selection.start.col] ?? null;
  }

  private getPaddingPreset(cell: TableEditorCell | null): 'compact' | 'normal' | 'spacious' {
    const top = cell?.padding?.top ?? 8;
    if (top <= 2) return 'compact';
    if (top >= 12) return 'spacious';
    return 'normal';
  }

  private syncMiniToolbarState(): void {
    if (!this.miniToolbarEl) return;

    const anchorCell = this.getAnchorCell();
    const textAlign = this.miniToolbarEl.querySelector<HTMLSelectElement>('[data-toolbar-control="text-align"]');
    const verticalAlign = this.miniToolbarEl.querySelector<HTMLSelectElement>('[data-toolbar-control="vertical-align"]');
    const padding = this.miniToolbarEl.querySelector<HTMLSelectElement>('[data-toolbar-control="padding"]');
    const fontWeight = this.miniToolbarEl.querySelector<HTMLButtonElement>('[data-toolbar-control="font-weight"]');

    if (textAlign) {
      textAlign.value = anchorCell?.textAlign ?? 'left';
      textAlign.disabled = !anchorCell;
    }
    if (verticalAlign) {
      verticalAlign.value = anchorCell?.verticalAlign ?? 'middle';
      verticalAlign.disabled = !anchorCell;
    }
    if (padding) {
      padding.value = this.getPaddingPreset(anchorCell);
      padding.disabled = !anchorCell;
    }
    if (fontWeight) {
      const isBold = anchorCell?.fontWeight === 'bold';
      fontWeight.setAttribute('aria-pressed', isBold ? 'true' : 'false');
      fontWeight.disabled = !anchorCell;
    }
  }

  // ── Cell event handlers ───────────────────────────────────────────────────────

  private handleCellFocus(coord: CellCoord): void {
    if (!this.isDragging) {
      this.setSelection(coord);
      this.editingCoord = coord; // Mark as editing when focused (Phase 1)
    }
  }

  private handleCellBlur(e: FocusEvent, coord: CellCoord, editableEl: HTMLElement): void {
    const newContent = editableEl.textContent ?? '';
    const cell = this.data.rows[coord.row]?.cells[coord.col];
    this.editingCoord = null; // Clear editing flag before committing blur changes

    // Remove --editing CSS class when exiting edit mode (Phase 2)
    const cellEl = this.gridEl?.querySelector<HTMLElement>(
      `.te-grid-cell[data-row="${coord.row}"][data-col="${coord.col}"]`,
    );
    if (cellEl) {
      cellEl.classList.remove('te-grid-cell--editing');
    }

    if (cell && cell.content !== newContent) {
      this.applyChange(updateCell(this.data, coord, { content: newContent }));
    }
  }

  private handleCellMouseDown(e: MouseEvent, coord: CellCoord): void {
    if (e.button !== 0) return;
    this.isDragging = true;
    this.setSelection(coord);
    this.editingCoord = null; // Exit edit mode on mouse down (Phase 1)
  }

  private focusEditableCell(editableEl: HTMLElement | null, coord: CellCoord): void {
    if (!editableEl || !this.options.editable) return;
    this.setSelection(coord);
    this.editingCoord = coord; // Mark as editing (Phase 1)
    
    // Add --editing CSS class to highlight edit mode (Phase 2)
    const cellEl = this.gridEl?.querySelector<HTMLElement>(
      `.te-grid-cell[data-row="${coord.row}"][data-col="${coord.col}"]`,
    );
    if (cellEl) {
      cellEl.classList.add('te-grid-cell--editing');
    }
    
    editableEl.focus();

    const selection = window.getSelection();
    if (!selection) return;
    if (selection.rangeCount > 0 && editableEl.contains(selection.anchorNode)) {
      return;
    }

    const range = document.createRange();
    range.selectNodeContents(editableEl);
    range.collapse(false);
    selection.removeAllRanges();
    selection.addRange(range);
  }

  private handleCellMouseOver(_e: MouseEvent, coord: CellCoord): void {
    if (!this.isDragging || !this.selection) return;
    this.selection.end = coord;
    this.refreshSelectionHighlight();
    this.emitSelectionChange();
  }

  private handleCellClick(coord: CellCoord): void {
    const cell = this.data.rows[coord.row]?.cells[coord.col];
    if (!cell) return;
    this.options.onCellClick?.({ coord, cell });
  }

  /**
   * Navigate to an adjacent cell (used by keyboard navigation).
   * Moves selection to the target cell without entering edit mode. (Phase 1)
   */
  private navigateToCell(coord: CellCoord): void {
    const maxRow = this.data.rows.length - 1;
    const maxCol = this.data.columns.length - 1;
    const clamped: CellCoord = {
      row: Math.max(0, Math.min(coord.row, maxRow)),
      col: Math.max(0, Math.min(coord.col, maxCol)),
    };
    this.setSelection(clamped);
    this.editingCoord = null; // Exit edit mode when navigating
  }

  /**
   * Toggle edit mode for the current selection.
   * If not in edit mode, enters it. If in edit mode, exits it. (Phase 1)
   */
  private toggleEditMode(): void {
    if (!this.options.editable || !this.selection) return;

    if (this.editingCoord) {
      // Already editing — exit edit mode
      const coord = this.editingCoord;
      this.editingCoord = null;
      
      // Remove --editing CSS class (Phase 2)
      const cellEl = this.gridEl?.querySelector<HTMLElement>(
        `.te-grid-cell[data-row="${coord.row}"][data-col="${coord.col}"]`,
      );
      if (cellEl) {
        cellEl.classList.remove('te-grid-cell--editing');
      }
      
      // Blur the currently focused cell to save content
      const active = document.activeElement;
      if (active instanceof HTMLElement && active !== this.root && this.root.contains(active)) {
        active.blur();
      }
    } else {
      // Not editing — enter edit mode on the selected cell
      const coord = this.selection.start;
      const cellEl = this.gridEl?.querySelector<HTMLElement>(
        `.te-grid-cell[data-row="${coord.row}"][data-col="${coord.col}"]`,
      );
      if (cellEl) {
        const editableEl = cellEl.querySelector<HTMLElement>('.te-content-text') ??
          (cellEl.contentEditable === 'true' ? cellEl : null);
        this.focusEditableCell(editableEl, coord);
      }
    }
  }

  // ── Context menu ──────────────────────────────────────────────────────────────

  private handleContextMenu(e: MouseEvent, coord: CellCoord): void {
    e.preventDefault();
    this.setSelection(coord);
    this.showContextMenu(e.clientX, e.clientY, coord);
  }

  private showContextMenu(x: number, y: number, coord: CellCoord): void {
    this.closeContextMenu();

    const menu = document.createElement('div');
    menu.className = 'te-context-menu';
    menu.style.left = `${x}px`;
    menu.style.top = `${y}px`;

    const hasMultiSel = this.selection !== null && isMultiCellSelection(this.selection);

    const requiredItems: Array<{ label: string; action: () => void; disabled?: boolean; danger?: boolean }> = [
      { label: 'Insert row before', action: () => this.doAddRow(coord.row - 1) },
      { label: 'Insert row after', action: () => this.doAddRow(coord.row) },
      { label: 'Insert column before', action: () => this.doAddColumn(coord.col - 1) },
      { label: 'Insert column after', action: () => this.doAddColumn(coord.col) },
      { label: 'Delete column', action: () => this.doDeleteColumn(coord.col) },
      { label: 'Delete row', action: () => this.doDeleteRow(coord.row) },
      {
        label: 'Delete table',
        action: () => this.options.onDeleteTable?.(),
        disabled: !this.options.onDeleteTable,
        danger: true,
      },
    ];

    const items = hasMultiSel
      ? [{ label: 'Merge cells', action: () => this.doMerge() }, ...requiredItems]
      : requiredItems;

    for (const item of items) {
      if (item.label === '─') {
        const sep = document.createElement('div');
        sep.className = 'te-context-menu__sep';
        menu.appendChild(sep);
        continue;
      }
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'te-context-menu__item';
      if (item.danger) btn.classList.add('te-context-menu__item--danger');
      btn.textContent = item.label;
      if (item.disabled) btn.disabled = true;
      btn.addEventListener('click', () => {
        this.closeContextMenu();
        item.action();
      });
      menu.appendChild(btn);
    }

    document.body.appendChild(menu);
    this.contextMenuEl = menu;

    // Clamp to viewport
    const rect = menu.getBoundingClientRect();
    if (rect.right > window.innerWidth) menu.style.left = `${x - rect.width}px`;
    if (rect.bottom > window.innerHeight) menu.style.top = `${y - rect.height}px`;
  }

  private closeContextMenu(): void {
    this.contextMenuEl?.remove();
    this.contextMenuEl = null;
  }

  // ── Column dialog ─────────────────────────────────────────────────────────────

  private openColumnDialog(colIndex?: number): void {
    this.closeColumnDialog();

    const col = colIndex ?? this.selection?.start.col ?? 0;
    const colDef = this.data.columns[col];
    if (!colDef) return;

    const overlay = document.createElement('div');
    overlay.className = 'dialog-overlay te-dialog-overlay';

    const dialog = document.createElement('div');
    dialog.className = 'dialog te-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Edit column');

    dialog.innerHTML = `
      <h3 class="te-dialog__title">Edit column ${col + 1}</h3>
      <label class="te-dialog__label">
        Width
        <input class="te-dialog__input" type="text" id="te-col-width" value="${colDef.width}" placeholder="e.g. 150px or 20%" />
      </label>
      <label class="te-dialog__label">
        Label (optional)
        <input class="te-dialog__input" type="text" id="te-col-label" value="${colDef.label ?? ''}" placeholder="Column label" />
      </label>
      <div class="te-dialog__actions">
        <button type="button" class="te-dialog__btn te-dialog__btn--primary" id="te-col-save">Save</button>
        <button type="button" class="te-dialog__btn" id="te-col-cancel">Cancel</button>
      </div>
    `;

    overlay.appendChild(dialog);
    document.body.appendChild(overlay);
    this.columnDialogEl = overlay;

    dialog.querySelector<HTMLButtonElement>('#te-col-save')!.addEventListener('click', () => {
      const width =
        dialog.querySelector<HTMLInputElement>('#te-col-width')!.value.trim() || colDef.width;
      const label =
        dialog.querySelector<HTMLInputElement>('#te-col-label')!.value.trim() || undefined;
      this.applyChange(updateColumn(this.data, col, { width, label }));
      this.closeColumnDialog();
    });

    dialog.querySelector<HTMLButtonElement>('#te-col-cancel')!.addEventListener('click', () => {
      this.closeColumnDialog();
    });

    overlay.addEventListener('click', e => {
      if (e.target === overlay) this.closeColumnDialog();
    });

    dialog.querySelector<HTMLInputElement>('#te-col-width')!.focus();
  }

  private closeColumnDialog(): void {
    this.columnDialogEl?.remove();
    this.columnDialogEl = null;
  }

  // ── Style picker ──────────────────────────────────────────────────────────────

  private toggleStylePicker(): void {
    if (this.stylePickerEl) {
      this.closeStylePicker();
      return;
    }

    const container = document.createElement('div');
    container.className = 'te-style-picker-panel';
    this.root.appendChild(container);
    this.stylePickerEl = container;

    this.stylePicker = new TableStylePicker(container, {
      onSelect: preset => {
        this.applyChange(applyPreset(this.data, preset));
        this.closeStylePicker();
      },
      onToggle: (flags: TableStylePickerFlags) => {
        const cloned = cloneData(this.data);
        cloned.hasHeaderRow = flags.hasHeaderRow;
        cloned.hasFooterRow = flags.hasFooterRow;
        cloned.showBandedRows = flags.showBandedRows;
        cloned.showBandedColumns = flags.showBandedColumns;
        cloned.hasFirstColumn = flags.hasFirstColumn;
        cloned.hasLastColumn = flags.hasLastColumn;
        this.applyChange(cloned);
      },
      themeColors: this.options.themeColors,
      activePresetId: this.data.presetId,
      flags: {
        hasHeaderRow: this.data.hasHeaderRow ?? false,
        hasFooterRow: this.data.hasFooterRow ?? false,
        showBandedRows: this.data.showBandedRows ?? false,
        showBandedColumns: this.data.showBandedColumns ?? false,
        hasFirstColumn: this.data.hasFirstColumn ?? false,
        hasLastColumn: this.data.hasLastColumn ?? false,
      },
    });
  }

  private closeStylePicker(): void {
    this.stylePicker?.destroy();
    this.stylePicker = null;
    this.stylePickerEl?.remove();
    this.stylePickerEl = null;
  }

  // ── Data mutation helpers ─────────────────────────────────────────────────────

  private doAddRow(afterIndex?: number): void {
    const row = afterIndex ?? this.selection?.end.row ?? this.data.rows.length - 1;
    this.applyChange(addRow(this.data, row));
  }

  private doDeleteRow(rowIndex?: number): void {
    const row = rowIndex ?? this.selection?.start.row ?? 0;
    this.applyChange(deleteRow(this.data, row));
  }

  private doAddColumn(afterIndex?: number): void {
    const col = afterIndex ?? this.selection?.end.col ?? this.data.columns.length - 1;
    this.applyChange(addColumn(this.data, col));
  }

  private doDeleteColumn(colIndex?: number): void {
    const col = colIndex ?? this.selection?.start.col ?? 0;
    this.applyChange(deleteColumn(this.data, col));
  }

  private doMerge(): void {
    if (!this.selection) return;
    if (!canMergeCells(this.data, this.selection)) return;
    this.applyChange(mergeCells(this.data, this.selection));
    this.selection = null;
  }

  private doUnmerge(coord?: CellCoord): void {
    const c = coord ?? this.selection?.start;
    if (!c) return;
    this.applyChange(unmergeCells(this.data, c));
  }

  // ── Content insertion ─────────────────────────────────────────────────────────

  private doInsertImage(coord: CellCoord): void {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.addEventListener('change', () => {
      const file = input.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const content: CellContent = {
          type: 'image',
          src: reader.result as string,
          width: '100%',
          height: 'auto',
          alt: file.name,
        };
        this.applyChange(insertCellContent(this.data, coord, content));
      };
      reader.readAsDataURL(file);
    });
    input.click();
  }

  private doInsertShape(coord: CellCoord): void {
    // Insert a default rectangle shape — apps can customize via the CellContentToolbar
    const content: CellContent = {
      type: 'shape',
      shapeType: 'rect',
      svg: '<svg viewBox="0 0 100 60" xmlns="http://www.w3.org/2000/svg"><rect width="100" height="60" fill="var(--color-primary, #3b82f6)" rx="4"/></svg>',
      width: '100px',
      height: '60px',
    };
    this.applyChange(insertCellContent(this.data, coord, content));
  }

  // ── Apply change & re-render ─────────────────────────────────────────────────

  private applyChange(newData: TableEditorData): void {
    const previousData = cloneData(this.data);
    const nextData = cloneData(newData);

    this.captureEditingSelection();

    if (!this.isApplyingHistory) {
      this.history.push({
        undo: () => this.applyHistoryState(previousData),
        redo: () => this.applyHistoryState(nextData),
      });
    }

    this.data = nextData;
    this.render();
    this.options.onChange?.({ data: cloneData(this.data) });
  }

  private applyHistoryState(data: TableEditorData): void {
    this.isApplyingHistory = true;
    this.data = cloneData(data);
    this.render();
    this.options.onChange?.({ data: cloneData(this.data) });
    this.isApplyingHistory = false;
  }

  // ── Global event handlers ─────────────────────────────────────────────────────

  private handleDocumentClick(e: MouseEvent): void {
    if (this.contextMenuEl && !this.contextMenuEl.contains(e.target as Node)) {
      this.closeContextMenu();
    }
  }

  private handleDocumentKeyDown(e: KeyboardEvent): void {
    const active = document.activeElement;
    const insideTable = active instanceof HTMLElement && this.root.contains(active);
    const insideEditable =
      active instanceof HTMLElement &&
      (active.contentEditable === 'true' || active.classList.contains('te-content-text')) &&
      insideTable;
    const hasModifier = e.ctrlKey || e.metaKey;

    if (hasModifier && this.options.editable) {
      switch (e.key.toLowerCase()) {
        case 'c':
          if (this.selection && !insideEditable) {
            e.preventDefault();
            this.copyCells();
          }
          return;

        case 'v':
          if (this.selection && !insideEditable && this.clipboard) {
            e.preventDefault();
            this.pasteCells();
          }
          return;

        case 'b':
          if (!this.selection) return;
          e.preventDefault();
          if (insideEditable) {
            this.toggleRichTextFormat('bold');
          } else {
            const anchorCell = this.getAnchorCell();
            this.applyStyleToSelection({
              fontWeight: anchorCell?.fontWeight === 'bold' ? 'normal' : 'bold',
            });
          }
          return;

        case 'z':
          if (insideEditable) break;
          e.preventDefault();
          if (e.shiftKey) {
            this.redo();
          } else {
            this.undo();
          }
          return;

        case 'y':
          if (insideEditable) break;
          e.preventDefault();
          this.redo();
          return;
      }
    }

    switch (e.key) {
      case 'Escape':
        if (this.editingCoord) {
          e.preventDefault();
          this.toggleEditMode();
          break;
        }
        this.closeContextMenu();
        this.closeColumnDialog();
        this.closeStylePicker();
        break;

      case 'Tab': {
        if (!this.selection || !this.options.editable || !insideTable) break;
        e.preventDefault();

        const direction = e.shiftKey ? -1 : 1;
        const next = { ...this.selection.end };

        next.col += direction;
        if (next.col >= this.data.columns.length) {
          next.col = 0;
          next.row += 1;
        } else if (next.col < 0) {
          next.col = this.data.columns.length - 1;
          next.row -= 1;
        }

        this.navigateToCell(next);
        break;
      }

      case 'Enter':
        if (!this.selection || !this.options.editable || !insideTable || insideEditable) break;
        e.preventDefault();
        this.toggleEditMode();
        break;

      case 'ArrowUp':
      case 'ArrowDown':
      case 'ArrowLeft':
      case 'ArrowRight': {
        if (!this.selection || !this.options.editable || insideEditable) break;

        e.preventDefault();
        const maxRow = this.data.rows.length - 1;
        const maxCol = this.data.columns.length - 1;

        if (e.shiftKey) {
          const end = { ...this.selection.end };

          if (e.key === 'ArrowUp' && end.row > 0) end.row--;
          if (e.key === 'ArrowDown' && end.row < maxRow) end.row++;
          if (e.key === 'ArrowLeft' && end.col > 0) end.col--;
          if (e.key === 'ArrowRight' && end.col < maxCol) end.col++;

          const expanded = expandSelectionToMergedRegions(this.data, {
            start: this.selection.start,
            end,
          });
          this.selection = expanded;
          this.refreshSelectionHighlight();
          this.syncMiniToolbarState();
          this.emitSelectionChange();
          break;
        }

        const next = { ...this.selection.end };
        if (e.key === 'ArrowUp' && next.row > 0) next.row--;
        if (e.key === 'ArrowDown' && next.row < maxRow) next.row++;
        if (e.key === 'ArrowLeft' && next.col > 0) next.col--;
        if (e.key === 'ArrowRight' && next.col < maxCol) next.col++;

        this.navigateToCell(next);
        break;
      }

      case 'Delete':
      case 'Backspace': {
        // Only act when the focus is on the table wrapper (not inside a contenteditable cell)
        const active = document.activeElement;
        const insideCell =
          active instanceof HTMLElement &&
          (active.contentEditable === 'true' || active.tagName === 'INPUT') &&
          this.root.contains(active);
        if (insideCell) break; // let the browser handle normal cell editing

        // Clear content of all currently selected cells
        if (this.selection && this.options.editable) {
          e.preventDefault();
          this.applyChange(clearSelectedCells(this.data, this.selection));
        }
        break;
      }
    }
  }
}

