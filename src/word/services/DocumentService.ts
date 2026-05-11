import {
  IDocumentParser,
  IDocumentRenderer,
  IDocumentModel,
  IDocumentEditSession,
  IDocumentSaver,
  IDocumentSaveOptions,
} from '../interfaces';
import { DocumentEditSession } from './DocumentEditSession';

/**
 * Single Responsibility: orchestrates parsing and rendering — the application service.
 * Dependency Inversion: depends on IDocumentParser and IDocumentRenderer abstractions.
 */
export class DocumentService {
  constructor(
    private readonly parser: IDocumentParser,
    private readonly renderer: IDocumentRenderer,
    private readonly saver: IDocumentSaver,
  ) {}

  async openDocument(file: File): Promise<HTMLElement> {
    const model = await this.parser.parse(file);
    return this.renderer.render(model);
  }

  async parseDocument(file: File): Promise<IDocumentModel> {
    return this.parser.parse(file);
  }

  async createEditSession(file: File): Promise<IDocumentEditSession> {
    const model = await this.parseDocument(file);
    return new DocumentEditSession(model, file);
  }

  getEditableFileName(fileName: string): string {
    return fileName.toLowerCase().endsWith('.dotx')
      ? fileName.replace(/\.dotx$/i, '.docx')
      : fileName;
  }

  createEditSessionFromModel(model: IDocumentModel): IDocumentEditSession {
    return new DocumentEditSession(model);
  }

  renderDocument(model: IDocumentModel): HTMLElement {
    return this.renderer.render(model);
  }

  async saveDocument(session: IDocumentEditSession, fileName?: string, options?: IDocumentSaveOptions): Promise<File> {
    return this.saver.save(session, fileName, options);
  }
}
