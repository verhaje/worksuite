// VisibilityManager.ts - Manages hidden rows and columns for spreadsheet sheets
//
// Tracks which rows and columns are hidden per sheet.
// Provides methods to hide/unhide rows and columns and query visibility state.

export interface VisibilityState {
  /** Set of hidden row indices (1-based) */
  hiddenRows: Set<number>;
  /** Set of hidden column indices (1-based) */
  hiddenColumns: Set<number>;
}

/**
 * VisibilityManager maintains row and column visibility state for a single sheet.
 */
export class VisibilityManager {
  /** Set of hidden row indices (1-based) */
  private hiddenRows = new Set<number>();

  /** Set of hidden column indices (1-based) */
  private hiddenColumns = new Set<number>();

  /**
   * Hide one or more rows.
   * @param rows Array of row indices to hide (1-based)
   */
  hideRows(rows: number[]): void {
    for (const row of rows) {
      this.hiddenRows.add(row);
    }
  }

  /**
   * Hide one or more columns.
   * @param cols Array of column indices to hide (1-based)
   */
  hideColumns(cols: number[]): void {
    for (const col of cols) {
      this.hiddenColumns.add(col);
    }
  }

  /**
   * Unhide one or more rows.
   * @param rows Array of row indices to unhide (1-based)
   */
  unhideRows(rows: number[]): void {
    for (const row of rows) {
      this.hiddenRows.delete(row);
    }
  }

  /**
   * Unhide one or more columns.
   * @param cols Array of column indices to unhide (1-based)
   */
  unhideColumns(cols: number[]): void {
    for (const col of cols) {
      this.hiddenColumns.delete(col);
    }
  }

  /**
   * Unhide all rows in a range.
   * @param startRow First row to unhide (1-based)
   * @param endRow Last row to unhide (1-based)
   */
  unhideRowRange(startRow: number, endRow: number): void {
    for (let row = startRow; row <= endRow; row++) {
      this.hiddenRows.delete(row);
    }
  }

  /**
   * Unhide all columns in a range.
   * @param startCol First column to unhide (1-based)
   * @param endCol Last column to unhide (1-based)
   */
  unhideColumnRange(startCol: number, endCol: number): void {
    for (let col = startCol; col <= endCol; col++) {
      this.hiddenColumns.delete(col);
    }
  }

  /**
   * Check if a row is hidden.
   */
  isRowHidden(row: number): boolean {
    return this.hiddenRows.has(row);
  }

  /**
   * Check if a column is hidden.
   */
  isColumnHidden(col: number): boolean {
    return this.hiddenColumns.has(col);
  }

  /**
   * Get all hidden rows.
   */
  getHiddenRows(): number[] {
    return Array.from(this.hiddenRows).sort((a, b) => a - b);
  }

  /**
   * Get all hidden columns.
   */
  getHiddenColumns(): number[] {
    return Array.from(this.hiddenColumns).sort((a, b) => a - b);
  }

  /**
   * Check if any rows are hidden.
   */
  hasHiddenRows(): boolean {
    return this.hiddenRows.size > 0;
  }

  /**
   * Check if any columns are hidden.
   */
  hasHiddenColumns(): boolean {
    return this.hiddenColumns.size > 0;
  }

  /**
   * Clear all hidden rows and columns.
   */
  clearAll(): void {
    this.hiddenRows.clear();
    this.hiddenColumns.clear();
  }

  /**
   * Find consecutive hidden rows around a given position.
   * Returns the range [startRow, endRow] of consecutive hidden rows.
   */
  findHiddenRowRange(nearRow: number): { startRow: number; endRow: number } | null {
    if (!this.hiddenRows.has(nearRow)) return null;

    let startRow = nearRow;
    let endRow = nearRow;

    // Find start of hidden range
    while (this.hiddenRows.has(startRow - 1)) {
      startRow--;
    }

    // Find end of hidden range
    while (this.hiddenRows.has(endRow + 1)) {
      endRow++;
    }

    return { startRow, endRow };
  }

  /**
   * Find consecutive hidden columns around a given position.
   * Returns the range [startCol, endCol] of consecutive hidden columns.
   */
  findHiddenColumnRange(nearCol: number): { startCol: number; endCol: number } | null {
    if (!this.hiddenColumns.has(nearCol)) return null;

    let startCol = nearCol;
    let endCol = nearCol;

    // Find start of hidden range
    while (this.hiddenColumns.has(startCol - 1)) {
      startCol--;
    }

    // Find end of hidden range
    while (this.hiddenColumns.has(endCol + 1)) {
      endCol++;
    }

    return { startCol, endCol };
  }

  /**
   * Check if there are hidden rows between two positions.
   * Used to determine if unhide indicator should be shown.
   */
  hasHiddenRowsBetween(row1: number, row2: number): boolean {
    const start = Math.min(row1, row2);
    const end = Math.max(row1, row2);
    for (let row = start; row <= end; row++) {
      if (this.hiddenRows.has(row)) return true;
    }
    return false;
  }

  /**
   * Check if there are hidden columns between two positions.
   * Used to determine if unhide indicator should be shown.
   */
  hasHiddenColumnsBetween(col1: number, col2: number): boolean {
    const start = Math.min(col1, col2);
    const end = Math.max(col1, col2);
    for (let col = start; col <= end; col++) {
      if (this.hiddenColumns.has(col)) return true;
    }
    return false;
  }

  /**
   * Serialize visibility state to JSON.
   */
  toJSON(): any {
    return {
      hiddenRows: Array.from(this.hiddenRows),
      hiddenColumns: Array.from(this.hiddenColumns),
    };
  }

  /**
   * Restore visibility state from JSON.
   */
  fromJSON(data: any): void {
    this.hiddenRows.clear();
    this.hiddenColumns.clear();

    if (data.hiddenRows) {
      for (const row of data.hiddenRows) {
        this.hiddenRows.add(row);
      }
    }

    if (data.hiddenColumns) {
      for (const col of data.hiddenColumns) {
        this.hiddenColumns.add(col);
      }
    }
  }
}
