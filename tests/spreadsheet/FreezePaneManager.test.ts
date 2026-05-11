// FreezePaneManager.test.ts - Unit tests for freeze panes management

import { describe, it, expect, beforeEach } from 'vitest';
import { FreezePaneManager } from '../../src/spreadsheet/data/FreezePaneManager';

describe('FreezePaneManager', () => {
  let manager: FreezePaneManager;

  beforeEach(() => {
    manager = new FreezePaneManager();
  });

  describe('Basic Freeze Operations', () => {
    it('should start with no freeze pane', () => {
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
      expect(manager.hasRowFreeze()).toBe(false);
      expect(manager.hasColFreeze()).toBe(false);
    });

    it('should set freeze pane for rows and columns', () => {
      manager.setFreezePane(2, 3);
      expect(manager.isFrozen()).toBe(true);
      expect(manager.hasRowFreeze()).toBe(true);
      expect(manager.hasColFreeze()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 2, frozenCols: 3 });
    });

    it('should set freeze pane for rows only', () => {
      manager.setFreezePane(2, 0);
      expect(manager.isFrozen()).toBe(true);
      expect(manager.hasRowFreeze()).toBe(true);
      expect(manager.hasColFreeze()).toBe(false);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 2, frozenCols: 0 });
    });

    it('should set freeze pane for columns only', () => {
      manager.setFreezePane(0, 3);
      expect(manager.isFrozen()).toBe(true);
      expect(manager.hasRowFreeze()).toBe(false);
      expect(manager.hasColFreeze()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 0, frozenCols: 3 });
    });

    it('should clear freeze pane when setting 0, 0', () => {
      manager.setFreezePane(2, 3);
      manager.setFreezePane(0, 0);
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
    });

    it('should clear freeze pane', () => {
      manager.setFreezePane(2, 3);
      manager.clearFreezePane();
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
    });

    it('should handle negative values by treating them as 0', () => {
      manager.setFreezePane(-1, -2);
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
    });
  });

  describe('Preset Freezes', () => {
    it('should freeze top row', () => {
      manager.freezeTopRow();
      expect(manager.isFrozen()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 1, frozenCols: 0 });
    });

    it('should freeze first column', () => {
      manager.freezeFirstColumn();
      expect(manager.isFrozen()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 0, frozenCols: 1 });
    });

    it('should freeze top row and first column', () => {
      manager.freezeTopRowAndFirstColumn();
      expect(manager.isFrozen()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 1, frozenCols: 1 });
    });
  });

  describe('Serialization', () => {
    it('should serialize to JSON', () => {
      manager.setFreezePane(2, 3);
      const json = manager.toJSON();
      expect(json).toEqual({ frozenRows: 2, frozenCols: 3 });
    });

    it('should serialize null when no freeze pane', () => {
      const json = manager.toJSON();
      expect(json).toBeNull();
    });

    it('should restore from JSON', () => {
      const data = { frozenRows: 2, frozenCols: 3 };
      manager.fromJSON(data);
      expect(manager.isFrozen()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 2, frozenCols: 3 });
    });

    it('should handle null JSON', () => {
      manager.setFreezePane(2, 3);
      manager.fromJSON(null);
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
    });

    it('should handle zero values in JSON', () => {
      const data = { frozenRows: 0, frozenCols: 0 };
      manager.fromJSON(data);
      expect(manager.isFrozen()).toBe(false);
      expect(manager.getFreezePane()).toBeNull();
    });

    it('should handle partial JSON', () => {
      const data = { frozenRows: 2 };
      manager.fromJSON(data);
      expect(manager.isFrozen()).toBe(true);
      const pane = manager.getFreezePane();
      expect(pane).toEqual({ frozenRows: 2, frozenCols: 0 });
    });
  });
});
