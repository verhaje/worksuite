import { IEditCommand } from './IEditCommand';

export interface IEditHistoryEntry {
  readonly command: IEditCommand;
  readonly timestamp: number;
}

export interface IEditHistory {
  readonly undoStackSize: number;
  readonly redoStackSize: number;
  readonly entries: readonly IEditHistoryEntry[];
}
