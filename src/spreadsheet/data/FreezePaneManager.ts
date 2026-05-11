// FreezePaneManager.ts - Manages freeze panes state for spreadsheet sheets
//
// Tracks freeze pane position (row and column) per sheet.
// Provides methods to set, clear, and query freeze pane state.

export interface FreezePane {
  /** Row at which to freeze (rows above this are frozen, 0 = no row freeze) */
  frozenRows: number;
  /** Column at which to freeze (columns before this are frozen, 0 = no column freeze) */
  frozenCols: number;
}

/**
 * FreezePaneManager maintains freeze pane state for a single sheet.
 */
export class FreezePaneManager {
  /** Current freeze pane setting */
  private freezePane: FreezePane | null = null;

  /**
   * Set freeze panes.
   * @param frozenRows Number of rows to freeze (0 = none)
   * @param frozenCols Number of columns to freeze (0 = none)
   */
  setFreezePane(frozenRows: number, frozenCols: number): void {
    // Normalize negative values to 0
    const normalizedRows = Math.max(0, frozenRows);
    const normalizedCols = Math.max(0, frozenCols);

    if (normalizedRows === 0 && normalizedCols === 0) {
      this.freezePane = null;
    } else {
      this.freezePane = {
        frozenRows: normalizedRows,
        frozenCols: normalizedCols,
      };
    }
  }

  /**
   * Clear freeze panes.
   */
  clearFreezePane(): void {
    this.freezePane = null;
  }

  /**
   * Get current freeze pane setting.
   */
  getFreezePane(): FreezePane | null {
    return this.freezePane;
  }

  /**
   * Check if freeze panes is enabled.
   */
  isFrozen(): boolean {
    return this.freezePane !== null;
  }

  /**
   * Check if rows are frozen.
   */
  hasRowFreeze(): boolean {
    return this.freezePane !== null && this.freezePane.frozenRows > 0;
  }

  /**
   * Check if columns are frozen.
   */
  hasColFreeze(): boolean {
    return this.freezePane !== null && this.freezePane.frozenCols > 0;
  }

  /**
   * Freeze top row (common preset).
   */
  freezeTopRow(): void {
    this.setFreezePane(1, 0);
  }

  /**
   * Freeze first column (common preset).
   */
  freezeFirstColumn(): void {
    this.setFreezePane(0, 1);
  }

  /**
   * Freeze top row and first column (common preset).
   */
  freezeTopRowAndFirstColumn(): void {
    this.setFreezePane(1, 1);
  }

  /**
   * Serialize freeze pane state to JSON.
   */
  toJSON(): any {
    if (!this.freezePane) return null;
    return {
      frozenRows: this.freezePane.frozenRows,
      frozenCols: this.freezePane.frozenCols,
    };
  }

  /**
   * Restore freeze pane state from JSON.
   */
  fromJSON(data: any): void {
    if (!data || (data.frozenRows === 0 && data.frozenCols === 0)) {
      this.freezePane = null;
    } else {
      this.freezePane = {
        frozenRows: data.frozenRows || 0,
        frozenCols: data.frozenCols || 0,
      };
    }
  }
}
