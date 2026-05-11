import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { HyperlinkElement } from '../models';

/**
 * Single Responsibility: renders HyperlinkElement to <a>.
 */
export class HyperlinkRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Hyperlink;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const hyperlink = element as HyperlinkElement;
    const anchor = document.createElement('a');
    anchor.href = hyperlink.href;
    anchor.target = '_blank';
    anchor.rel = 'noopener noreferrer';

    if (hyperlink.style.color) anchor.style.color = hyperlink.style.color;
    if (hyperlink.style.textDecoration) anchor.style.textDecoration = hyperlink.style.textDecoration;

    hyperlink.children.forEach((child, childIndex) => {
      anchor.appendChild(renderChild(child, childIndex));
    });

    return anchor;
  }
}
