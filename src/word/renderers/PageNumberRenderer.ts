import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { PageNumberElement } from '../models';

/**
 * Single Responsibility: renders PageNumberElement as a placeholder span.
 * The actual page number is injected by HtmlDocumentRenderer after page assignment.
 */
export class PageNumberRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.PageNumber;
  }

  render(element: IDocumentElement): HTMLElement {
    const pageNum = element as PageNumberElement;
    const span = document.createElement('span');
    if (pageNum.numberType === 'total') {
      span.setAttribute('data-total-pages', '');
    } else {
      span.setAttribute('data-page-number', '');
    }
    span.textContent = '•';
    return span;
  }
}
