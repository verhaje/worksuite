import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';

/**
 * Single Responsibility: renders LineBreak and Tab elements.
 */
export class InlineRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.LineBreak
      || element.type === ElementType.PageBreak
      || element.type === ElementType.ColumnBreak
      || element.type === ElementType.Tab;
  }

  render(
    element: IDocumentElement,
    _renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement | Text {
    if (element.type === ElementType.LineBreak) {
      return document.createElement('br');
    }

    if (element.type === ElementType.PageBreak) {
      const marker = document.createElement('span');
      marker.dataset.docxBreakType = 'page';
      marker.style.display = 'block';
      marker.style.height = '0';
      marker.style.breakAfter = 'page';
      marker.style.pageBreakAfter = 'always';
      return marker;
    }

    if (element.type === ElementType.ColumnBreak) {
      const marker = document.createElement('span');
      marker.dataset.docxBreakType = 'column';
      marker.style.display = 'block';
      marker.style.height = '0';
      marker.style.breakAfter = 'column';
      marker.style.pageBreakAfter = 'always';
      return marker;
    }

    // Tab — render as a span with tab-like spacing
    const span = document.createElement('span');
    span.dataset.docxTab = 'true';
    span.innerHTML = '&emsp;';
    return span;
  }
}
