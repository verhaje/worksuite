import { IDocumentModel } from './IDocumentModel';

/**
 * Single Responsibility: orchestrates parsing of a .docx file into a model.
 * Dependency Inversion: depends on abstractions (IZipExtractor, IXmlParser, etc.).
 */
export interface IDocumentParser {
  parse(file: File): Promise<IDocumentModel>;
}
