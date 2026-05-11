// FilterManager.ts - Manages AutoFilter state for spreadsheet columns
//
// Tracks which columns have filters enabled and which values are selected.
// Provides methods to apply filters and determine which rows should be visible.

export type FilterType = 'values' | 'text' | 'number';
export type TextCondition = 'equals' | 'notEquals' | 'contains' | 'notContains' | 'beginsWith' | 'endsWith';
export type NumberCondition = 'equals' | 'notEquals' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual' | 'between';

export interface TextFilterCondition {
  condition: TextCondition;
  value: string;
  caseSensitive?: boolean;
}

export interface NumberFilterCondition {
  condition: NumberCondition;
  value: number;
  value2?: number; // For 'between' condition
}

export interface ColumnFilter {
  /** Column index (1-based) */
  col: number;
  /** Filter type */
  filterType: FilterType;
  /** Set of selected values (for value-based filtering) */
  selectedValues: Set<string>;
  /** True when "Select All" is checked (all values visible) */
  showAll: boolean;
  /** True when (Blanks) checkbox is checked */
  showBlanks: boolean;
  /** Text filter condition (when filterType is 'text') */
  textCondition?: TextFilterCondition;
  /** Number filter condition (when filterType is 'number') */
  numberCondition?: NumberFilterCondition;
}

export interface FilterRange {
  /** First row of the filter range (usually 1, the header row) */
  startRow: number;
  /** Last row of the filter range */
  endRow: number;
  /** First column */
  startCol: number;
  /** Last column */
  endCol: number;
}

/**
 * FilterManager maintains filter state for a single sheet.
 */
export class FilterManager {
  /** The range where AutoFilter is applied */
  private filterRange: FilterRange | null = null;

  /** Map of column index → filter settings */
  private columnFilters = new Map<number, ColumnFilter>();

  /** Cached set of visible row indices (updated when filters change) */
  private visibleRows: Set<number> | null = null;

  /**
   * Enable AutoFilter for the specified range.
   */
  enableAutoFilter(range: FilterRange): void {
    this.filterRange = range;
    this.columnFilters.clear();
    this.visibleRows = null;
  }

  /**
   * Disable AutoFilter (clear all filters and range).
   */
  disableAutoFilter(): void {
    this.filterRange = null;
    this.columnFilters.clear();
    this.visibleRows = null;
  }

  /**
   * Check if AutoFilter is enabled.
   */
  isAutoFilterEnabled(): boolean {
    return this.filterRange !== null;
  }

  /**
   * Get the current filter range.
   */
  getFilterRange(): FilterRange | null {
    return this.filterRange;
  }

  /**
   * Check if a specific column has an active filter (i.e., not showing all values).
   */
  hasActiveFilter(col: number): boolean {
    const filter = this.columnFilters.get(col);
    if (!filter) return false;
    return !filter.showAll;
  }

  /**
   * Get the filter for a specific column (or undefined if no filter exists).
   */
  getColumnFilter(col: number): ColumnFilter | undefined {
    return this.columnFilters.get(col);
  }

  /**
   * Set filter values for a column (value-based filtering).
   * @param col Column index (1-based)
   * @param selectedValues Set of values to show (pass all values for "Select All")
   * @param allValues All unique values in the column (for determining showAll)
   * @param showBlanks Whether to show blank cells
   */
  setColumnFilter(col: number, selectedValues: Set<string>, allValues: Set<string>, showBlanks: boolean): void {
    // Determine if all values are selected
    const showAll = selectedValues.size === allValues.size && 
                    [...allValues].every(v => selectedValues.has(v));

    this.columnFilters.set(col, {
      col,
      filterType: 'values',
      selectedValues,
      showAll,
      showBlanks,
    });

    // Invalidate cached visible rows
    this.visibleRows = null;
  }

  /**
   * Set text filter condition for a column.
   */
  setTextFilter(col: number, condition: TextCondition, value: string, caseSensitive = false): void {
    this.columnFilters.set(col, {
      col,
      filterType: 'text',
      selectedValues: new Set(),
      showAll: false,
      showBlanks: false,
      textCondition: { condition, value, caseSensitive },
    });

    this.visibleRows = null;
  }

  /**
   * Set number filter condition for a column.
   */
  setNumberFilter(col: number, condition: NumberCondition, value: number, value2?: number): void {
    this.columnFilters.set(col, {
      col,
      filterType: 'number',
      selectedValues: new Set(),
      showAll: false,
      showBlanks: false,
      numberCondition: { condition, value, value2 },
    });

    this.visibleRows = null;
  }

  /**
   * Clear the filter for a specific column.
   */
  clearColumnFilter(col: number): void {
    this.columnFilters.delete(col);
    this.visibleRows = null;
  }

  /**
   * Clear all filters but keep AutoFilter enabled.
   */
  clearAllFilters(): void {
    this.columnFilters.clear();
    this.visibleRows = null;
  }

  /**
   * Compute which rows are visible given current filters.
   * @param getCellValue Function to get cell value by (row, col)
   * @returns Set of visible row indices
   */
  computeVisibleRows(getCellValue: (row: number, col: number) => string): Set<number> {
    if (!this.filterRange) {
      // No filter enabled, all rows visible
      return new Set();
    }

    // If we have no active filters, all rows are visible
    const activeFilters = Array.from(this.columnFilters.values()).filter(f => !f.showAll);
    if (activeFilters.length === 0) {
      this.visibleRows = new Set();
      return this.visibleRows;
    }

    const visible = new Set<number>();

    // Start from the row after the header
    for (let row = this.filterRange.startRow + 1; row <= this.filterRange.endRow; row++) {
      let include = true;

      // Check each active filter
      for (const filter of activeFilters) {
        const cellValue = getCellValue(row, filter.col);
        const isEmpty = cellValue === '' || cellValue === null || cellValue === undefined;

        // Handle blank values
        if (isEmpty) {
          if (!filter.showBlanks) {
            include = false;
            break;
          }
          continue; // Blank passes, check next filter
        }

        // Apply filter based on type
        if (filter.filterType === 'values') {
          // Value-based filtering
          if (!filter.selectedValues.has(cellValue)) {
            include = false;
            break;
          }
        } else if (filter.filterType === 'text' && filter.textCondition) {
          // Text condition filtering
          if (!this.matchesTextCondition(cellValue, filter.textCondition)) {
            include = false;
            break;
          }
        } else if (filter.filterType === 'number' && filter.numberCondition) {
          // Number condition filtering
          const numValue = Number(cellValue);
          if (Number.isNaN(numValue) || !this.matchesNumberCondition(numValue, filter.numberCondition)) {
            include = false;
            break;
          }
        }
      }

      if (include) {
        visible.add(row);
      }
    }

    this.visibleRows = visible;
    return visible;
  }

  /**
   * Check if a value matches a text filter condition.
   */
  private matchesTextCondition(value: string, condition: TextFilterCondition): boolean {
    const compareValue = condition.caseSensitive ? value : value.toLowerCase();
    const targetValue = condition.caseSensitive ? condition.value : condition.value.toLowerCase();

    switch (condition.condition) {
      case 'equals':
        return compareValue === targetValue;
      case 'notEquals':
        return compareValue !== targetValue;
      case 'contains':
        return compareValue.includes(targetValue);
      case 'notContains':
        return !compareValue.includes(targetValue);
      case 'beginsWith':
        return compareValue.startsWith(targetValue);
      case 'endsWith':
        return compareValue.endsWith(targetValue);
      default:
        return true;
    }
  }

  /**
   * Check if a number matches a number filter condition.
   */
  private matchesNumberCondition(value: number, condition: NumberFilterCondition): boolean {
    switch (condition.condition) {
      case 'equals':
        return value === condition.value;
      case 'notEquals':
        return value !== condition.value;
      case 'greaterThan':
        return value > condition.value;
      case 'greaterThanOrEqual':
        return value >= condition.value;
      case 'lessThan':
        return value < condition.value;
      case 'lessThanOrEqual':
        return value <= condition.value;
      case 'between':
        return condition.value2 !== undefined && 
               value >= condition.value && 
               value <= condition.value2;
      default:
        return true;
    }
  }

  /**
   * Check if a specific row is visible (cached).
   */
  isRowVisible(row: number): boolean {
    if (!this.filterRange) return true;
    
    // Header row is always visible
    if (row === this.filterRange.startRow) return true;

    // If no filters are active, all rows are visible
    const hasActiveFilters = Array.from(this.columnFilters.values()).some(f => !f.showAll);
    if (!hasActiveFilters) return true;

    // Use cached visible rows if available
    if (this.visibleRows !== null) {
      return this.visibleRows.has(row);
    }

    return true;
  }

  /**
   * Get all active column filter indices.
   */
  getActiveFilterColumns(): number[] {
    return Array.from(this.columnFilters.keys()).filter(col => this.hasActiveFilter(col));
  }

  /**
   * Serialize filter state to JSON.
   */
  toJSON(): any {
    return {
      filterRange: this.filterRange,
      columnFilters: Array.from(this.columnFilters.entries()).map(([col, filter]) => ({
        col,
        filterType: filter.filterType,
        selectedValues: Array.from(filter.selectedValues),
        showAll: filter.showAll,
        showBlanks: filter.showBlanks,
        textCondition: filter.textCondition,
        numberCondition: filter.numberCondition,
      })),
    };
  }

  /**
   * Restore filter state from JSON.
   */
  fromJSON(data: any): void {
    this.filterRange = data.filterRange;
    this.columnFilters.clear();
    if (data.columnFilters) {
      for (const item of data.columnFilters) {
        this.columnFilters.set(item.col, {
          col: item.col,
          filterType: item.filterType || 'values',
          selectedValues: new Set(item.selectedValues),
          showAll: item.showAll,
          showBlanks: item.showBlanks,
          textCondition: item.textCondition,
          numberCondition: item.numberCondition,
        });
      }
    }
    this.visibleRows = null;
  }
}
