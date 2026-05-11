import { describe, it, expect, vi, beforeEach } from 'vitest';
import { UndoRedoManager } from '@/shared/UndoRedoManager';

describe('UndoRedoManager', () => {
  let manager: UndoRedoManager;

  beforeEach(() => {
    manager = new UndoRedoManager();
  });

  it('starts with empty stacks', () => {
    expect(manager.canUndo()).toBe(false);
    expect(manager.canRedo()).toBe(false);
  });

  it('canUndo after pushing a command', () => {
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    expect(manager.canUndo()).toBe(true);
    expect(manager.canRedo()).toBe(false);
  });

  it('calls undo when undoing', () => {
    const undoFn = vi.fn();
    manager.push({ undo: undoFn, redo: vi.fn() });
    manager.undo();
    expect(undoFn).toHaveBeenCalledOnce();
  });

  it('moves command to redo stack after undo', () => {
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    manager.undo();
    expect(manager.canUndo()).toBe(false);
    expect(manager.canRedo()).toBe(true);
  });

  it('calls redo when redoing', () => {
    const redoFn = vi.fn();
    manager.push({ undo: vi.fn(), redo: redoFn });
    manager.undo();
    manager.redo();
    expect(redoFn).toHaveBeenCalledOnce();
  });

  it('moves command back to undo stack after redo', () => {
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    manager.undo();
    manager.redo();
    expect(manager.canUndo()).toBe(true);
    expect(manager.canRedo()).toBe(false);
  });

  it('clears redo stack when a new command is pushed', () => {
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    manager.undo();
    expect(manager.canRedo()).toBe(true);

    manager.push({ undo: vi.fn(), redo: vi.fn() });
    expect(manager.canRedo()).toBe(false);
  });

  it('maintains correct order for multiple commands', () => {
    const order: number[] = [];
    manager.push({ undo: () => order.push(11), redo: () => order.push(1) });
    manager.push({ undo: () => order.push(22), redo: () => order.push(2) });
    manager.push({ undo: () => order.push(33), redo: () => order.push(3) });

    manager.undo(); // last in → first out
    manager.undo();
    manager.redo();

    expect(order).toEqual([33, 22, 2]);
  });

  it('does nothing when undoing with empty stack', () => {
    expect(() => manager.undo()).not.toThrow();
    expect(manager.canUndo()).toBe(false);
  });

  it('does nothing when redoing with empty stack', () => {
    expect(() => manager.redo()).not.toThrow();
    expect(manager.canRedo()).toBe(false);
  });

  it('clears both stacks', () => {
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    manager.push({ undo: vi.fn(), redo: vi.fn() });
    manager.undo();
    manager.clear();
    expect(manager.canUndo()).toBe(false);
    expect(manager.canRedo()).toBe(false);
  });

  it('respects maxHistory limit', () => {
    const small = new UndoRedoManager(3);
    for (let i = 0; i < 5; i++) {
      small.push({ undo: vi.fn(), redo: vi.fn() });
    }
    // Only 3 commands should be kept
    let count = 0;
    while (small.canUndo()) {
      small.undo();
      count++;
    }
    expect(count).toBe(3);
  });

  it('fires onChange callback on push, undo, redo, and clear', () => {
    const onChange = vi.fn();
    manager.onChange = onChange;

    manager.push({ undo: vi.fn(), redo: vi.fn() });
    expect(onChange).toHaveBeenCalledTimes(1);

    manager.undo();
    expect(onChange).toHaveBeenCalledTimes(2);

    manager.redo();
    expect(onChange).toHaveBeenCalledTimes(3);

    manager.clear();
    expect(onChange).toHaveBeenCalledTimes(4);
  });
});
