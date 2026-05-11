import { IDocumentModel } from './IDocumentModel';

/**
 * Single Responsibility: renders an entire document model to an HTML element.
 */
export interface IDocumentRenderer {
  render(model: IDocumentModel): HTMLElement;
}
