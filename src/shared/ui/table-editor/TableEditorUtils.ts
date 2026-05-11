// TableEditorUtils.ts — Pure utility functions for TableEditor data manipulation.

import type {
  TableEditorData,
  TableEditorCell,
  TableEditorRow,
  TableEditorColumn,
  TableEditorThemeStyle,
  TableStylePreset,
  CellContent,
  CellCoord,
  SelectionRange,
} from './types.js';

// ── Factory helpers ───────────────────────────────────────────────────────────

export function createEmptyCell(isHeader = false): TableEditorCell {
  return {
    content: '',
    children: [],
    colSpan: 1,
    rowSpan: 1,
    isHeader,
    backgroundColor: null,
    textColor: null,
    fontWeight: 'normal',
    fontStyle: 'normal',
    textDecoration: 'none',
    fontFamily: null,
    fontSize: null,
    textAlign: 'left',
    verticalAlign: 'top',
    borders: {},
    hidden: false,
  };
}

export function createEmptyRow(columnCount: number, isHeader = false): TableEditorRow {
  return {
    cells: Array.from({ length: columnCount }, () => createEmptyCell(isHeader)),
    height: null,
  };
}

export function createEmptyColumn(): TableEditorColumn {
  return { width: '120px' };
}

export function createEmptyTable(rows: number, cols: number): TableEditorData {
  const columns: TableEditorColumn[] = Array.from({ length: cols }, createEmptyColumn);
  const tableRows: TableEditorRow[] = Array.from({ length: rows }, (_, i) =>
    createEmptyRow(cols, i === 0),
  );
  return { rows: tableRows, columns };
}

// ── Deep clone ────────────────────────────────────────────────────────────────

export function cloneData(data: TableEditorData): TableEditorData {
  return JSON.parse(JSON.stringify(data)) as TableEditorData;
}

// ── Row operations ────────────────────────────────────────────────────────────

export function addRow(data: TableEditorData, afterIndex: number): TableEditorData {
  const cloned = cloneData(data);
  const newRow = createEmptyRow(cloned.columns.length);
  cloned.rows.splice(afterIndex + 1, 0, newRow);
  return cloned;
}

export function deleteRow(data: TableEditorData, rowIndex: number): TableEditorData {
  if (data.rows.length <= 1) return data; // keep at least one row
  const cloned = cloneData(data);
  // Before removing, reset any cells that rowSpan into adjacent rows
  clearRowSpansBeforeDelete(cloned, rowIndex);
  cloned.rows.splice(rowIndex, 1);
  return cloned;
}

/** Clears rowSpan values that span across the deleted row to avoid orphan spans. */
function clearRowSpansBeforeDelete(data: TableEditorData, rowIndex: number): void {
  for (let r = 0; r < data.rows.length; r++) {
    for (const cell of data.rows[r].cells) {
      if (!cell.hidden && cell.rowSpan > 1) {
        const spannedEnd = r + cell.rowSpan - 1;
        if (r < rowIndex && spannedEnd >= rowIndex) {
          cell.rowSpan -= 1;
        }
      }
    }
  }
}

// ── Column operations ─────────────────────────────────────────────────────────

export function addColumn(data: TableEditorData, afterIndex: number): TableEditorData {
  const cloned = cloneData(data);
  cloned.columns.splice(afterIndex + 1, 0, createEmptyColumn());
  for (let r = 0; r < cloned.rows.length; r++) {
    const isHeader = cloned.rows[r].cells.every(c => c.isHeader);
    cloned.rows[r].cells.splice(afterIndex + 1, 0, createEmptyCell(isHeader));
  }
  return cloned;
}

export function deleteColumn(data: TableEditorData, colIndex: number): TableEditorData {
  if (data.columns.length <= 1) return data; // keep at least one column
  const cloned = cloneData(data);
  clearColSpansBeforeDelete(cloned, colIndex);
  cloned.columns.splice(colIndex, 1);
  for (const row of cloned.rows) {
    row.cells.splice(colIndex, 1);
  }
  return cloned;
}

/** Clears colSpan values that span across the deleted column. */
function clearColSpansBeforeDelete(data: TableEditorData, colIndex: number): void {
  for (const row of data.rows) {
    let col = 0;
    for (const cell of row.cells) {
      if (!cell.hidden && cell.colSpan > 1) {
        const spannedEnd = col + cell.colSpan - 1;
        if (col < colIndex && spannedEnd >= colIndex) {
          cell.colSpan -= 1;
        }
      }
      col++;
    }
  }
}

export function updateColumn(
  data: TableEditorData,
  colIndex: number,
  patch: Partial<TableEditorColumn>,
): TableEditorData {
  const cloned = cloneData(data);
  cloned.columns[colIndex] = { ...cloned.columns[colIndex], ...patch };
  return cloned;
}

// ── Cell operations ───────────────────────────────────────────────────────────

export function updateCell(
  data: TableEditorData,
  coord: CellCoord,
  patch: Partial<TableEditorCell>,
): TableEditorData {
  const cloned = cloneData(data);
  const cell = cloned.rows[coord.row]?.cells[coord.col];
  if (cell) Object.assign(cell, patch);
  return cloned;
}

// ── Merge / unmerge ───────────────────────────────────────────────────────────

/**
 * Merges all cells in the given selection into the top-left cell.
 * Collapsed content of merged cells is appended to the anchor cell.
 */
export function mergeCells(data: TableEditorData, selection: SelectionRange): TableEditorData {
  const { start, end } = normalizeRange(selection);
  const rowSpan = end.row - start.row + 1;
  const colSpan = end.col - start.col + 1;

  if (rowSpan === 1 && colSpan === 1) return data; // nothing to merge

  const cloned = cloneData(data);
  const anchorCell = cloned.rows[start.row].cells[start.col];

  const contentParts: string[] = [anchorCell.content];

  for (let r = start.row; r <= end.row; r++) {
    for (let c = start.col; c <= end.col; c++) {
      if (r === start.row && c === start.col) continue;
      const cell = cloned.rows[r].cells[c];
      if (cell.content) contentParts.push(cell.content);
      cell.hidden = true;
      cell.colSpan = 1;
      cell.rowSpan = 1;
    }
  }

  anchorCell.colSpan = colSpan;
  anchorCell.rowSpan = rowSpan;
  anchorCell.content = contentParts.filter(Boolean).join(' ');
  anchorCell.hidden = false;

  return cloned;
}

/**
 * Splits a merged cell back into individual cells.
 */
export function unmergeCells(data: TableEditorData, coord: CellCoord): TableEditorData {
  const cloned = cloneData(data);
  const cell = cloned.rows[coord.row]?.cells[coord.col];
  if (!cell || (cell.colSpan === 1 && cell.rowSpan === 1)) return data;

  const { rowSpan, colSpan } = cell;
  cell.colSpan = 1;
  cell.rowSpan = 1;

  for (let r = coord.row; r < coord.row + rowSpan; r++) {
    for (let c = coord.col; c < coord.col + colSpan; c++) {
      if (r === coord.row && c === coord.col) continue;
      const target = cloned.rows[r]?.cells[c];
      if (target) {
        target.hidden = false;
        target.colSpan = 1;
        target.rowSpan = 1;
      }
    }
  }

  return cloned;
}

/**
 * Merges all cells across the given consecutive row indices by spanning the
 * entire table width. Row indices must be consecutive.
 */
export function mergeRows(data: TableEditorData, rowIndices: number[]): TableEditorData {
  if (rowIndices.length < 2) return data;
  const sorted = [...new Set(rowIndices)].sort((a, b) => a - b);
  // Only proceed if consecutive
  const allConsecutive = sorted.every((r, i) => i === 0 || r === sorted[i - 1] + 1);
  if (!allConsecutive) return data;
  const firstRow = sorted[0];
  const lastRow = sorted[sorted.length - 1];
  const lastCol = data.columns.length - 1;
  return mergeCells(data, { start: { row: firstRow, col: 0 }, end: { row: lastRow, col: lastCol } });
}

/**
 * Merges all cells across the given consecutive column indices by spanning the
 * entire table height. Column indices must be consecutive.
 */
export function mergeColumns(data: TableEditorData, colIndices: number[]): TableEditorData {
  if (colIndices.length < 2) return data;
  const sorted = [...new Set(colIndices)].sort((a, b) => a - b);
  const allConsecutive = sorted.every((c, i) => i === 0 || c === sorted[i - 1] + 1);
  if (!allConsecutive) return data;
  const firstCol = sorted[0];
  const lastCol = sorted[sorted.length - 1];
  const lastRow = data.rows.length - 1;
  return mergeCells(data, { start: { row: 0, col: firstCol }, end: { row: lastRow, col: lastCol } });
}

// ── Selection helpers ─────────────────────────────────────────────────────────

export function normalizeRange(range: SelectionRange): SelectionRange {
  return {
    start: {
      row: Math.min(range.start.row, range.end.row),
      col: Math.min(range.start.col, range.end.col),
    },
    end: {
      row: Math.max(range.start.row, range.end.row),
      col: Math.max(range.start.col, range.end.col),
    },
  };
}

export function isSingleCell(range: SelectionRange): boolean {
  return range.start.row === range.end.row && range.start.col === range.end.col;
}

export function isMultiCellSelection(range: SelectionRange): boolean {
  return !isSingleCell(range);
}

export function coordInRange(coord: CellCoord, range: SelectionRange): boolean {
  const n = normalizeRange(range);
  return (
    coord.row >= n.start.row &&
    coord.row <= n.end.row &&
    coord.col >= n.start.col &&
    coord.col <= n.end.col
  );
}

// ── Resize operations ─────────────────────────────────────────────────────────

/** Update a column's CSS width (e.g. '120px', '20%'). */
export function resizeColumn(
  data: TableEditorData,
  colIndex: number,
  newWidth: string,
): TableEditorData {
  return updateColumn(data, colIndex, { width: newWidth });
}

/** Update a row's CSS height (e.g. '48px'). Pass null to restore auto height. */
export function resizeRow(
  data: TableEditorData,
  rowIndex: number,
  newHeight: string | null,
): TableEditorData {
  const cloned = cloneData(data);
  if (cloned.rows[rowIndex]) {
    cloned.rows[rowIndex].height = newHeight;
  }
  return cloned;
}

// ── Clear selection ───────────────────────────────────────────────────────────

/** Clear the content of all cells within a selection range. */
export function clearSelectedCells(
  data: TableEditorData,
  selection: SelectionRange,
): TableEditorData {
  const { start, end } = normalizeRange(selection);
  const cloned = cloneData(data);
  for (let r = start.row; r <= end.row; r++) {
    for (let c = start.col; c <= end.col; c++) {
      const cell = cloned.rows[r]?.cells[c];
      if (cell && !cell.hidden) {
        cell.content = '';
        cell.children = [];
      }
    }
  }
  return cloned;
}

// ── Theme resolution ──────────────────────────────────────────────────────────

/** @internal Apply a theme style slab onto running accumulators. */
function mergeThemeStyle(
  slab: TableEditorThemeStyle | undefined,
  acc: { bg: string | null; textColor: string | null; fontWeight: 'normal' | 'bold' },
): void {
  if (!slab) return;
  if (slab.backgroundColor !== undefined) acc.bg = slab.backgroundColor;
  if (slab.textColor !== undefined) acc.textColor = slab.textColor;
  if (slab.fontWeight) acc.fontWeight = slab.fontWeight;
}

/**
 * Resolves the effective visual style for a cell by layering the table theme
 * (lowest priority) with per-cell overrides (highest priority).
 *
 * Priority (lowest → highest):
 *   theme.whole → banding → region (headerRow / footerRow / firstColumn / lastColumn)
 *   → cell.backgroundColor / textColor / fontWeight
 */
export function resolveEffectiveCellStyle(
  data: TableEditorData,
  rowIdx: number,
  colIdx: number,
): { backgroundColor: string | null; textColor: string | null; fontWeight: 'normal' | 'bold' } {
  const cell = data.rows[rowIdx]?.cells[colIdx];
  const theme = data.theme;
  const totalRows = data.rows.length;
  const totalCols = data.columns.length;

  const acc = {
    bg: theme?.whole?.backgroundColor ?? null,
    textColor: theme?.whole?.textColor ?? null,
    fontWeight: (theme?.whole?.fontWeight ?? 'normal') as 'normal' | 'bold',
  };

  // Banded rows: applied before region overrides so regions win
  if (data.showBandedRows && theme) {
    const isHeaderRow = data.hasHeaderRow && rowIdx === 0;
    const isFooterRow = data.hasFooterRow && rowIdx === totalRows - 1;
    if (!isHeaderRow && !isFooterRow) {
      const bodyIdx = data.hasHeaderRow ? rowIdx - 1 : rowIdx;
      mergeThemeStyle(bodyIdx % 2 === 0 ? theme.bandedRowOdd : theme.bandedRowEven, acc);
    }
  }

  // Banded columns
  if (data.showBandedColumns && theme) {
    const isFirstCol = data.hasFirstColumn && colIdx === 0;
    const isLastCol = data.hasLastColumn && colIdx === totalCols - 1;
    if (!isFirstCol && !isLastCol) {
      const bodyColIdx = data.hasFirstColumn ? colIdx - 1 : colIdx;
      mergeThemeStyle(bodyColIdx % 2 === 0 ? theme.bandedRowOdd : theme.bandedRowEven, acc);
    }
  }

  // Region overrides
  if (data.hasHeaderRow && rowIdx === 0) mergeThemeStyle(theme?.headerRow, acc);
  if (data.hasFooterRow && rowIdx === totalRows - 1) mergeThemeStyle(theme?.footerRow, acc);
  if (data.hasFirstColumn && colIdx === 0) mergeThemeStyle(theme?.firstColumn, acc);
  if (data.hasLastColumn && colIdx === totalCols - 1) mergeThemeStyle(theme?.lastColumn, acc);

  // Cell-level overrides (highest priority).
  // backgroundColor and textColor: null means "inherit from theme".
  // fontWeight: 'normal' is the default value — only 'bold' counts as an explicit override.
  if (cell?.backgroundColor) acc.bg = cell.backgroundColor;
  if (cell?.textColor) acc.textColor = cell.textColor;
  if (cell?.fontWeight === 'bold') acc.fontWeight = 'bold';

  return { backgroundColor: acc.bg, textColor: acc.textColor, fontWeight: acc.fontWeight };
}

// ── Cell content operations ───────────────────────────────────────────────────

/** Insert a content item into a cell's children array at the given position. */
export function insertCellContent(
  data: TableEditorData,
  coord: CellCoord,
  content: CellContent,
  index?: number,
): TableEditorData {
  const cloned = cloneData(data);
  const cell = cloned.rows[coord.row]?.cells[coord.col];
  if (!cell) return data;
  const insertAt = index ?? cell.children.length;
  cell.children.splice(insertAt, 0, content);
  return cloned;
}

/** Remove a content item from a cell's children array by index. */
export function removeCellContent(
  data: TableEditorData,
  coord: CellCoord,
  contentIndex: number,
): TableEditorData {
  const cloned = cloneData(data);
  const cell = cloned.rows[coord.row]?.cells[coord.col];
  if (!cell || contentIndex < 0 || contentIndex >= cell.children.length) return data;
  cell.children.splice(contentIndex, 1);
  return cloned;
}

// ── Style preset application ──────────────────────────────────────────────────

/** Apply a style preset to the table, replacing the current theme and flags. */
export function applyPreset(data: TableEditorData, preset: TableStylePreset): TableEditorData {
  const cloned = cloneData(data);
  cloned.presetId = preset.id;
  cloned.theme = JSON.parse(JSON.stringify(preset.theme));
  cloned.hasHeaderRow = preset.hasHeaderRow;
  cloned.hasFooterRow = preset.hasFooterRow;
  cloned.showBandedRows = preset.showBandedRows;
  cloned.showBandedColumns = preset.showBandedColumns;
  cloned.hasFirstColumn = preset.hasFirstColumn;
  cloned.hasLastColumn = preset.hasLastColumn;
  return cloned;
}

// ── Merge validation ──────────────────────────────────────────────────────────

/**
 * Checks whether the given selection can be merged.
 * Returns false if the selection is a single cell or if it overlaps
 * with an existing merged region that is not fully contained in the selection.
 */
export function canMergeCells(data: TableEditorData, selection: SelectionRange): boolean {
  const { start, end } = normalizeRange(selection);
  const rowSpan = end.row - start.row + 1;
  const colSpan = end.col - start.col + 1;

  if (rowSpan === 1 && colSpan === 1) return false;

  // Check for partially overlapping merged regions
  for (let r = start.row; r <= end.row; r++) {
    for (let c = start.col; c <= end.col; c++) {
      const cell = data.rows[r]?.cells[c];
      if (!cell) return false;

      // If the cell is the anchor of a merged region, check if it's fully inside
      if (!cell.hidden && (cell.colSpan > 1 || cell.rowSpan > 1)) {
        const mergedEndRow = r + cell.rowSpan - 1;
        const mergedEndCol = c + cell.colSpan - 1;
        if (mergedEndRow > end.row || mergedEndCol > end.col) return false;
      }

      // If the cell is hidden (covered by a merge), find the anchor
      if (cell.hidden) {
        const anchor = findMergeAnchor(data, r, c);
        if (!anchor) return false;
        // The anchor must be within the selection
        if (
          anchor.row < start.row ||
          anchor.col < start.col ||
          anchor.row > end.row ||
          anchor.col > end.col
        ) {
          return false;
        }
        // And the anchor's full span must be within the selection
        const anchorCell = data.rows[anchor.row].cells[anchor.col];
        const anchorEndRow = anchor.row + anchorCell.rowSpan - 1;
        const anchorEndCol = anchor.col + anchorCell.colSpan - 1;
        if (anchorEndRow > end.row || anchorEndCol > end.col) return false;
      }
    }
  }

  return true;
}

/** Find the anchor cell that spans over the given hidden cell. */
function findMergeAnchor(
  data: TableEditorData,
  row: number,
  col: number,
): CellCoord | null {
  for (let r = row; r >= 0; r--) {
    for (let c = col; c >= 0; c--) {
      const cell = data.rows[r]?.cells[c];
      if (!cell || cell.hidden) continue;
      if (cell.colSpan > 1 || cell.rowSpan > 1) {
        const spansRow = r + cell.rowSpan - 1 >= row;
        const spansCol = c + cell.colSpan - 1 >= col;
        if (spansRow && spansCol) return { row: r, col: c };
      }
    }
  }
  return null;
}

// ── Selection expansion ───────────────────────────────────────────────────────

/**
 * Expands a selection range to fully include all merged regions it touches.
 * This prevents partial selections of merged cells.
 */
export function expandSelectionToMergedRegions(
  data: TableEditorData,
  selection: SelectionRange,
): SelectionRange {
  let { start, end } = normalizeRange(selection);
  let changed = true;

  // Iterate until stable (expanding may reveal new overlapping merges)
  while (changed) {
    changed = false;
    for (let r = start.row; r <= end.row; r++) {
      for (let c = start.col; c <= end.col; c++) {
        const cell = data.rows[r]?.cells[c];
        if (!cell) continue;

        if (cell.hidden) {
          const anchor = findMergeAnchor(data, r, c);
          if (anchor) {
            const anchorCell = data.rows[anchor.row].cells[anchor.col];
            const newStartRow = Math.min(start.row, anchor.row);
            const newStartCol = Math.min(start.col, anchor.col);
            const newEndRow = Math.max(end.row, anchor.row + anchorCell.rowSpan - 1);
            const newEndCol = Math.max(end.col, anchor.col + anchorCell.colSpan - 1);
            if (
              newStartRow !== start.row ||
              newStartCol !== start.col ||
              newEndRow !== end.row ||
              newEndCol !== end.col
            ) {
              start = { row: newStartRow, col: newStartCol };
              end = { row: newEndRow, col: newEndCol };
              changed = true;
            }
          }
        } else if (cell.colSpan > 1 || cell.rowSpan > 1) {
          const mergedEndRow = r + cell.rowSpan - 1;
          const mergedEndCol = c + cell.colSpan - 1;
          const newEndRow = Math.max(end.row, mergedEndRow);
          const newEndCol = Math.max(end.col, mergedEndCol);
          if (newEndRow !== end.row || newEndCol !== end.col) {
            end = { row: newEndRow, col: newEndCol };
            changed = true;
          }
        }
      }
    }
  }

  return { start, end };
}
