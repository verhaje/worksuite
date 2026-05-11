import { IDocumentElement } from './IDocumentElement';

/**
 * Represents the set of header or footer variants for a document section.
 * Supports different content for default, first page, and even pages.
 */
export interface IHeaderFooterSet {
  readonly default: IDocumentElement[];
  readonly first?: IDocumentElement[];
  readonly even?: IDocumentElement[];
}
