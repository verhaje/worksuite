// VisibilityManager.test.ts - Unit tests for row/column visibility management

import { describe, it, expect, beforeEach } from 'vitest';
import { VisibilityManager } from '../../src/spreadsheet/data/VisibilityManager';

describe('VisibilityManager', () => {
  let manager: VisibilityManager;

  beforeEach(() => {
    manager = new VisibilityManager();
  });

  describe('Hide/Unhide Rows', () => {
    it('should start with no hidden rows', () => {
      expect(manager.hasHiddenRows()).toBe(false);
      expect(manager.getHiddenRows()).toEqual([]);
    });

    it('should hide rows', () => {
      manager.hideRows([2, 4, 6]);
      expect(manager.isRowHidden(2)).toBe(true);
      expect(manager.isRowHidden(4)).toBe(true);
      expect(manager.isRowHidden(6)).toBe(true);
      expect(manager.isRowHidden(3)).toBe(false);
      expect(manager.hasHiddenRows()).toBe(true);
    });

    it('should unhide rows', () => {
      manager.hideRows([2, 4, 6]);
      manager.unhideRows([2, 6]);
      expect(manager.isRowHidden(2)).toBe(false);
      expect(manager.isRowHidden(4)).toBe(true);
      expect(manager.isRowHidden(6)).toBe(false);
    });

    it('should unhide row range', () => {
      manager.hideRows([2, 3, 4, 5, 6]);
      manager.unhideRowRange(3, 5);
      expect(manager.isRowHidden(2)).toBe(true);
      expect(manager.isRowHidden(3)).toBe(false);
      expect(manager.isRowHidden(4)).toBe(false);
      expect(manager.isRowHidden(5)).toBe(false);
      expect(manager.isRowHidden(6)).toBe(true);
    });

    it('should get sorted hidden rows', () => {
      manager.hideRows([6, 2, 4]);
      expect(manager.getHiddenRows()).toEqual([2, 4, 6]);
    });

    it('should find consecutive hidden row range', () => {
      manager.hideRows([5, 6, 7, 8, 10, 11]);
      const range1 = manager.findHiddenRowRange(6);
      expect(range1).toEqual({ startRow: 5, endRow: 8 });
      
      const range2 = manager.findHiddenRowRange(11);
      expect(range2).toEqual({ startRow: 10, endRow: 11 });
      
      const range3 = manager.findHiddenRowRange(9);
      expect(range3).toBeNull();
    });

    it('should check if hidden rows exist between positions', () => {
      manager.hideRows([3, 4, 5]);
      expect(manager.hasHiddenRowsBetween(2, 6)).toBe(true);
      expect(manager.hasHiddenRowsBetween(1, 2)).toBe(false);
      expect(manager.hasHiddenRowsBetween(6, 10)).toBe(false);
    });
  });

  describe('Hide/Unhide Columns', () => {
    it('should start with no hidden columns', () => {
      expect(manager.hasHiddenColumns()).toBe(false);
      expect(manager.getHiddenColumns()).toEqual([]);
    });

    it('should hide columns', () => {
      manager.hideColumns([2, 4, 6]);
      expect(manager.isColumnHidden(2)).toBe(true);
      expect(manager.isColumnHidden(4)).toBe(true);
      expect(manager.isColumnHidden(6)).toBe(true);
      expect(manager.isColumnHidden(3)).toBe(false);
      expect(manager.hasHiddenColumns()).toBe(true);
    });

    it('should unhide columns', () => {
      manager.hideColumns([2, 4, 6]);
      manager.unhideColumns([2, 6]);
      expect(manager.isColumnHidden(2)).toBe(false);
      expect(manager.isColumnHidden(4)).toBe(true);
      expect(manager.isColumnHidden(6)).toBe(false);
    });

    it('should unhide column range', () => {
      manager.hideColumns([2, 3, 4, 5, 6]);
      manager.unhideColumnRange(3, 5);
      expect(manager.isColumnHidden(2)).toBe(true);
      expect(manager.isColumnHidden(3)).toBe(false);
      expect(manager.isColumnHidden(4)).toBe(false);
      expect(manager.isColumnHidden(5)).toBe(false);
      expect(manager.isColumnHidden(6)).toBe(true);
    });

    it('should get sorted hidden columns', () => {
      manager.hideColumns([6, 2, 4]);
      expect(manager.getHiddenColumns()).toEqual([2, 4, 6]);
    });

    it('should find consecutive hidden column range', () => {
      manager.hideColumns([5, 6, 7, 8, 10, 11]);
      const range1 = manager.findHiddenColumnRange(6);
      expect(range1).toEqual({ startCol: 5, endCol: 8 });
      
      const range2 = manager.findHiddenColumnRange(11);
      expect(range2).toEqual({ startCol: 10, endCol: 11 });
      
      const range3 = manager.findHiddenColumnRange(9);
      expect(range3).toBeNull();
    });

    it('should check if hidden columns exist between positions', () => {
      manager.hideColumns([3, 4, 5]);
      expect(manager.hasHiddenColumnsBetween(2, 6)).toBe(true);
      expect(manager.hasHiddenColumnsBetween(1, 2)).toBe(false);
      expect(manager.hasHiddenColumnsBetween(6, 10)).toBe(false);
    });
  });

  describe('Clear All', () => {
    it('should clear all hidden rows and columns', () => {
      manager.hideRows([2, 3, 4]);
      manager.hideColumns([5, 6, 7]);
      expect(manager.hasHiddenRows()).toBe(true);
      expect(manager.hasHiddenColumns()).toBe(true);
      
      manager.clearAll();
      expect(manager.hasHiddenRows()).toBe(false);
      expect(manager.hasHiddenColumns()).toBe(false);
      expect(manager.getHiddenRows()).toEqual([]);
      expect(manager.getHiddenColumns()).toEqual([]);
    });
  });

  describe('Serialization', () => {
    it('should serialize to JSON', () => {
      manager.hideRows([2, 4, 6]);
      manager.hideColumns([3, 5]);
      const json = manager.toJSON();
      expect(json).toEqual({
        hiddenRows: [2, 4, 6],
        hiddenColumns: [3, 5],
      });
    });

    it('should restore from JSON', () => {
      const data = {
        hiddenRows: [2, 4, 6],
        hiddenColumns: [3, 5],
      };
      manager.fromJSON(data);
      expect(manager.getHiddenRows()).toEqual([2, 4, 6]);
      expect(manager.getHiddenColumns()).toEqual([3, 5]);
      expect(manager.isRowHidden(4)).toBe(true);
      expect(manager.isColumnHidden(5)).toBe(true);
    });

    it('should handle empty JSON', () => {
      manager.hideRows([1, 2]);
      manager.fromJSON({});
      expect(manager.getHiddenRows()).toEqual([]);
      expect(manager.getHiddenColumns()).toEqual([]);
    });
  });
});
