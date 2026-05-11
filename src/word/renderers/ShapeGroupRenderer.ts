import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { ShapeGroupElement } from '../models/ShapeGroupElement';

/**
 * Renders a ShapeGroupElement as a relatively-positioned container with
 * each child shape absolutely positioned inside it.
 */
export class ShapeGroupRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.ShapeGroup;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const group = element as ShapeGroupElement;

    const container = document.createElement('div');
    container.className = 'docx-shape-group';
    container.style.position = group.style.position ?? 'relative';
    container.style.display = 'block';
    container.style.width = `${group.width}px`;
    container.style.height = `${group.height}px`;
    container.style.overflow = 'hidden';

    if (group.style.left) container.style.left = group.style.left;
    if (group.style.top) container.style.top = group.style.top;
    if (group.style.right) container.style.right = group.style.right;
    if (group.style.bottom) container.style.bottom = group.style.bottom;
    if (group.style.marginTop) container.style.marginTop = group.style.marginTop;
    if (group.style.marginRight) container.style.marginRight = group.style.marginRight;
    if (group.style.marginBottom) container.style.marginBottom = group.style.marginBottom;
    if (group.style.marginLeft) container.style.marginLeft = group.style.marginLeft;
    if (group.style.paddingTop) container.style.paddingTop = group.style.paddingTop;
    if (group.style.paddingRight) container.style.paddingRight = group.style.paddingRight;
    if (group.style.paddingBottom) container.style.paddingBottom = group.style.paddingBottom;
    if (group.style.paddingLeft) container.style.paddingLeft = group.style.paddingLeft;
    if (group.style.transform) container.style.transform = group.style.transform;
    if (group.style.zIndex) container.style.zIndex = group.style.zIndex;

    // Mark page-relative groups so HtmlDocumentRenderer can hoist them to the page container,
    // preventing clipping by intermediate overflow:hidden elements (e.g. docx-page-body).
    if (group.style.isPageRelative) {
      container.dataset.pageAnchor = 'true';
    }

    group.children.forEach((child, index) => {
      const rendered = renderChild(child, index);
      if (rendered instanceof HTMLElement) {
        rendered.style.position = 'absolute';
      }
      container.appendChild(rendered);
    });

    return container;
  }
}
