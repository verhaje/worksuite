import { IDocumentElement } from './IDocumentElement';

/**
 * Single Responsibility: renders a specific element type to HTML.
 * Open/Closed: add new renderers without modifying existing ones.
 */
export interface IElementRenderer {
  canRender(element: IDocumentElement): boolean;
  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement | Text;
}
