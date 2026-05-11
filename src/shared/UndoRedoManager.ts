/**
 * Represents a reversible user action.
 */
export interface UndoRedoCommand {
  undo(): void;
  redo(): void;
}

/**
 * Manages an undo/redo history stack for any app.
 *
 * Usage:
 *   const manager = new UndoRedoManager();
 *   manager.push({ undo: () => restore(prev), redo: () => apply(next) });
 *   manager.undo();
 *   manager.redo();
 */
export class UndoRedoManager {
  private readonly undoStack: UndoRedoCommand[] = [];
  private readonly redoStack: UndoRedoCommand[] = [];
  private readonly maxHistory: number;

  /** Fired after every push/undo/redo so callers can refresh button states. */
  onChange: (() => void) | null = null;

  constructor(maxHistory = 100) {
    this.maxHistory = maxHistory;
  }

  /**
   * Record a new command. Clears the redo stack.
   * The caller is responsible for having already applied the change to the model.
   */
  push(command: UndoRedoCommand): void {
    this.undoStack.push(command);
    if (this.undoStack.length > this.maxHistory) {
      this.undoStack.shift();
    }
    this.redoStack.length = 0;
    this.onChange?.();
  }

  undo(): void {
    const command = this.undoStack.pop();
    if (!command) return;
    command.undo();
    this.redoStack.push(command);
    this.onChange?.();
  }

  redo(): void {
    const command = this.redoStack.pop();
    if (!command) return;
    command.redo();
    this.undoStack.push(command);
    this.onChange?.();
  }

  canUndo(): boolean {
    return this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.redoStack.length > 0;
  }

  /** Drop all history, e.g. when a new document is loaded. */
  clear(): void {
    this.undoStack.length = 0;
    this.redoStack.length = 0;
    this.onChange?.();
  }
}
