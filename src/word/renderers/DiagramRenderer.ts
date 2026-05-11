import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { DiagramElement } from '../models';

export class DiagramRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Diagram;
  }

  render(
    element: IDocumentElement,
    _renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const diagram = element as DiagramElement;
    const container = document.createElement('div');
    container.className = 'docx-diagram';

    if (diagram.style.width) container.style.width = diagram.style.width;
    if (diagram.style.height) container.style.height = diagram.style.height;
    if (diagram.style.backgroundColor) container.style.backgroundColor = diagram.style.backgroundColor;
    if (diagram.style.borderTop) container.style.borderTop = diagram.style.borderTop;
    if (diagram.style.borderRight) container.style.borderRight = diagram.style.borderRight;
    if (diagram.style.borderBottom) container.style.borderBottom = diagram.style.borderBottom;
    if (diagram.style.borderLeft) container.style.borderLeft = diagram.style.borderLeft;
    if (diagram.style.paddingTop) container.style.paddingTop = diagram.style.paddingTop;
    if (diagram.style.paddingBottom) container.style.paddingBottom = diagram.style.paddingBottom;
    if (diagram.style.paddingLeft) container.style.paddingLeft = diagram.style.paddingLeft;
    if (diagram.style.paddingRight) container.style.paddingRight = diagram.style.paddingRight;
    if (diagram.style.marginTop) container.style.marginTop = diagram.style.marginTop;
    if (diagram.style.marginBottom) container.style.marginBottom = diagram.style.marginBottom;

    const title = document.createElement('div');
    title.className = 'docx-diagram__title';
    title.textContent = diagram.title;
    container.appendChild(title);

    if (diagram.items.length > 0) {
      const items = document.createElement('div');
      items.className = 'docx-diagram__items';

      for (const itemText of diagram.items) {
        const chip = document.createElement('span');
        chip.className = 'docx-diagram__item';
        chip.textContent = itemText;
        items.appendChild(chip);
      }

      container.appendChild(items);
    }

    return container;
  }
}