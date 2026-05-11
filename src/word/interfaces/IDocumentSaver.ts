import { IDocumentEditSession } from './IDocumentEditSession';
import { IDocumentSaveOptions } from './IDocumentSaveOptions';

export interface IDocumentSaver {
  save(session: IDocumentEditSession, fileName?: string, options?: IDocumentSaveOptions): Promise<File>;
}
