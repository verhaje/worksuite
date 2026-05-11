import { IDocumentModel } from './IDocumentModel';
import { IEditCommand } from './IEditCommand';
import { IEditHistory } from './IEditHistory';
import { IEditHistoryEntry } from './IEditHistory';

export interface IDocumentEditSession {
  getModel(): IDocumentModel;
  execute(command: IEditCommand): IDocumentModel;
  /** Apply multiple commands as one atomic undo entry. */
  executeBatch(commands: readonly IEditCommand[]): IDocumentModel;
  canUndo(): boolean;
  canRedo(): boolean;
  undo(): IDocumentModel;
  redo(): IDocumentModel;
  isDirty(): boolean;
  getHistory(): IEditHistory;
  getAppliedHistory(): readonly IEditHistoryEntry[];
  getSourceFile(): File | null;
}
