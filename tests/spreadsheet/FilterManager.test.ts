/**
 * FilterManager.test.ts
 * 
 * Unit tests for the FilterManager class.
 * Tests filter state management, row visibility computation, and filter operations.
 */

import { describe, it, expect, beforeEach } from 'vitest';
import { FilterManager } from '../../src/spreadsheet/data/FilterManager';

describe('FilterManager', () => {
  let filterManager: FilterManager;

  beforeEach(() => {
    filterManager = new FilterManager();
  });

  describe('AutoFilter enable/disable', () => {
    it('should start with AutoFilter disabled', () => {
      expect(filterManager.isAutoFilterEnabled()).toBe(false);
    });

    it('should enable AutoFilter with a range', () => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 5 });
      expect(filterManager.isAutoFilterEnabled()).toBe(true);
    });

    it('should disable AutoFilter', () => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 5 });
      filterManager.disableAutoFilter();
      expect(filterManager.isAutoFilterEnabled()).toBe(false);
    });

    it('should clear filters when disabling AutoFilter', () => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 5 });
      filterManager.setColumnFilter(1, new Set(['value1']), new Set(['value1', 'value2']), false);
      filterManager.disableAutoFilter();
      expect(filterManager.hasActiveFilter(1)).toBe(false);
    });
  });

  describe('Filter range', () => {
    it('should return null when no filter is enabled', () => {
      expect(filterManager.getFilterRange()).toBeNull();
    });

    it('should return the filter range when enabled', () => {
      const range = { startRow: 1, endRow: 10, startCol: 1, endCol: 5 };
      filterManager.enableAutoFilter(range);
      expect(filterManager.getFilterRange()).toEqual(range);
    });
  });

  describe('Column filters', () => {
    beforeEach(() => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 3 });
    });

    it('should not have active filter initially', () => {
      expect(filterManager.hasActiveFilter(1)).toBe(false);
    });

    it('should detect active filter when not all values are selected', () => {
      const allValues = new Set(['Apple', 'Banana', 'Cherry']);
      const selectedValues = new Set(['Apple', 'Banana']);
      filterManager.setColumnFilter(1, selectedValues, allValues, false);
      expect(filterManager.hasActiveFilter(1)).toBe(true);
    });

    it('should not have active filter when all values are selected', () => {
      const allValues = new Set(['Apple', 'Banana', 'Cherry']);
      const selectedValues = new Set(['Apple', 'Banana', 'Cherry']);
      filterManager.setColumnFilter(1, selectedValues, allValues, true);
      expect(filterManager.hasActiveFilter(1)).toBe(false);
    });

    it('should clear a column filter', () => {
      const allValues = new Set(['Apple', 'Banana']);
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues, false);
      expect(filterManager.hasActiveFilter(1)).toBe(true);
      filterManager.clearColumnFilter(1);
      expect(filterManager.hasActiveFilter(1)).toBe(false);
    });

    it('should clear all filters', () => {
      const allValues = new Set(['value1', 'value2']);
      filterManager.setColumnFilter(1, new Set(['value1']), allValues, false);
      filterManager.setColumnFilter(2, new Set(['value2']), allValues, false);
      filterManager.clearAllFilters();
      expect(filterManager.hasActiveFilter(1)).toBe(false);
      expect(filterManager.hasActiveFilter(2)).toBe(false);
    });

    it('should get active filter columns', () => {
      const allValues = new Set(['val1', 'val2']);
      filterManager.setColumnFilter(1, new Set(['val1']), allValues, false);
      filterManager.setColumnFilter(2, new Set(['val1', 'val2']), allValues, true); // Not active (all selected)
      filterManager.setColumnFilter(3, new Set(['val2']), allValues, false);
      const activeCols = filterManager.getActiveFilterColumns();
      expect(activeCols).toContain(1);
      expect(activeCols).not.toContain(2);
      expect(activeCols).toContain(3);
    });
  });

  describe('Row visibility computation', () => {
    beforeEach(() => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 5, startCol: 1, endCol: 2 });
    });

    it('should show all rows when no filters are active', () => {
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return col === 1 ? 'Apple' : '10';
        if (row === 3) return col === 1 ? 'Banana' : '20';
        return '';
      };

      const allValues1 = new Set(['Apple', 'Banana']);
      const allValues2 = new Set(['10', '20']);
      filterManager.setColumnFilter(1, new Set(['Apple', 'Banana']), allValues1, true);
      filterManager.setColumnFilter(2, new Set(['10', '20']), allValues2, true);

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.size).toBe(0); // No active filters means all rows visible
    });

    it('should hide rows that do not match filter', () => {
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'Banana';
        if (row === 4) return 'Apple';
        if (row === 5) return 'Cherry';
        return '';
      };

      const allValues = new Set(['Apple', 'Banana', 'Cherry']);
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues, false);

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(false);
      expect(visibleRows.has(4)).toBe(true);
      expect(visibleRows.has(5)).toBe(false);
    });

    it('should handle blank values correctly', () => {
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return ''; // Blank
        if (row === 4) return 'Banana';
        return '';
      };

      const allValues = new Set(['Apple', 'Banana']);
      // Show blanks
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues, true);

      let visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(true); // Blank shown
      expect(visibleRows.has(4)).toBe(false);

      // Hide blanks
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues, false);
      visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(false); // Blank hidden
      expect(visibleRows.has(4)).toBe(false);
    });

    it('should combine multiple column filters with AND logic', () => {
      const getCellValue = (row: number, col: number) => {
        const data: Record<number, Record<number, string>> = {
          2: { 1: 'Apple', 2: 'Red' },
          3: { 1: 'Banana', 2: 'Yellow' },
          4: { 1: 'Apple', 2: 'Green' },
          5: { 1: 'Cherry', 2: 'Red' },
        };
        return data[row]?.[col] ?? '';
      };

      const allValues1 = new Set(['Apple', 'Banana', 'Cherry']);
      const allValues2 = new Set(['Red', 'Yellow', 'Green']);

      // Filter: Show only "Apple" AND "Red"
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues1, false);
      filterManager.setColumnFilter(2, new Set(['Red']), allValues2, false);

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true); // Apple + Red
      expect(visibleRows.has(3)).toBe(false); // Banana + Yellow
      expect(visibleRows.has(4)).toBe(false); // Apple + Green
      expect(visibleRows.has(5)).toBe(false); // Cherry + Red
    });

    it('should always show header row as visible', () => {
      const getCellValue = () => '';
      filterManager.setColumnFilter(1, new Set(['Apple']), new Set(['Apple', 'Banana']), false);
      
      expect(filterManager.isRowVisible(1)).toBe(true); // Header row
    });

    it('should show all rows when no active filters', () => {
      const getCellValue = () => '';
      expect(filterManager.isRowVisible(2)).toBe(true);
      expect(filterManager.isRowVisible(10)).toBe(true);
    });
  });

  describe('Serialization', () => {
    it('should serialize and restore filter state', () => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 3 });
      const allValues = new Set(['Apple', 'Banana']);
      filterManager.setColumnFilter(1, new Set(['Apple']), allValues, false);
      filterManager.setColumnFilter(2, new Set(['Banana']), allValues, false);

      const json = filterManager.toJSON();

      const newManager = new FilterManager();
      newManager.fromJSON(json);

      expect(newManager.isAutoFilterEnabled()).toBe(true);
      expect(newManager.getFilterRange()).toEqual({ startRow: 1, endRow: 10, startCol: 1, endCol: 3 });
      expect(newManager.hasActiveFilter(1)).toBe(true);
      expect(newManager.hasActiveFilter(2)).toBe(true);

      const filter1 = newManager.getColumnFilter(1);
      expect(filter1?.selectedValues.has('Apple')).toBe(true);
      expect(filter1?.selectedValues.has('Banana')).toBe(false);
    });
  });

  describe('Text Filters', () => {
    beforeEach(() => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 3 });
    });

    it('should filter by equals condition', () => {
      filterManager.setTextFilter(1, 'equals', 'Apple', false);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'apple';
        if (row === 4) return 'Banana';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(true); // Case insensitive by default
      expect(visibleRows.has(4)).toBe(false);
    });

    it('should filter by contains condition', () => {
      filterManager.setTextFilter(1, 'contains', 'app', false);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'Pineapple';
        if (row === 4) return 'Banana';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(true);
      expect(visibleRows.has(4)).toBe(false);
    });

    it('should filter by beginsWith condition', () => {
      filterManager.setTextFilter(1, 'beginsWith', 'Ban', false);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'Banana';
        if (row === 4) return 'banana split';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(false);
      expect(visibleRows.has(3)).toBe(true);
      expect(visibleRows.has(4)).toBe(true);
    });

    it('should filter by endsWith condition', () => {
      filterManager.setTextFilter(1, 'endsWith', 'ana', false);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'Banana';
        if (row === 4) return 'Montana';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(false);
      expect(visibleRows.has(3)).toBe(true);
      expect(visibleRows.has(4)).toBe(true);
    });

    it('should respect case sensitivity', () => {
      filterManager.setTextFilter(1, 'equals', 'Apple', true);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'Apple';
        if (row === 3) return 'apple';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(false);
    });
  });

  describe('Number Filters', () => {
    beforeEach(() => {
      filterManager.enableAutoFilter({ startRow: 1, endRow: 10, startCol: 1, endCol: 3 });
    });

    it('should filter by equals condition', () => {
      filterManager.setNumberFilter(1, 'equals', 100);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return '100';
        if (row === 3) return '200';
        if (row === 4) return '100';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(false);
      expect(visibleRows.has(4)).toBe(true);
    });

    it('should filter by greaterThan condition', () => {
      filterManager.setNumberFilter(1, 'greaterThan', 100);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return '50';
        if (row === 3) return '100';
        if (row === 4) return '150';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(false);
      expect(visibleRows.has(3)).toBe(false);
      expect(visibleRows.has(4)).toBe(true);
    });

    it('should filter by lessThan condition', () => {
      filterManager.setNumberFilter(1, 'lessThan', 100);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return '50';
        if (row === 3) return '100';
        if (row === 4) return '150';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(true);
      expect(visibleRows.has(3)).toBe(false);
      expect(visibleRows.has(4)).toBe(false);
    });

    it('should filter by between condition', () => {
      filterManager.setNumberFilter(1, 'between', 50, 150);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return '25';
        if (row === 3) return '100';
        if (row === 4) return '175';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(false);
      expect(visibleRows.has(3)).toBe(true);
      expect(visibleRows.has(4)).toBe(false);
    });

    it('should handle non-numeric values', () => {
      filterManager.setNumberFilter(1, 'greaterThan', 100);
      
      const getCellValue = (row: number, col: number) => {
        if (row === 2) return 'not a number';
        if (row === 3) return '150';
        return '';
      };

      const visibleRows = filterManager.computeVisibleRows(getCellValue);
      expect(visibleRows.has(2)).toBe(false); // Non-numeric filtered out
      expect(visibleRows.has(3)).toBe(true);
    });
  });
});
