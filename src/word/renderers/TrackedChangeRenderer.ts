import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { TrackedChangeElement } from '../models';

/**
 * Single Responsibility: renders tracked insertions and deletions.
 * Insertions: green underline. Deletions: red strikethrough.
 */
export class TrackedChangeRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.TrackedInsert || element.type === ElementType.TrackedDelete;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const change = element as TrackedChangeElement;
    const span = document.createElement('span');

    if (change.changeType === 'insert') {
      span.className = 'docx-tracked-insert';
    } else {
      span.className = 'docx-tracked-delete';
    }

    if (change.author) {
      span.title = `${change.author}${change.date ? ` — ${change.date}` : ''}`;
    }

    change.children.forEach((child, childIndex) => {
      span.appendChild(renderChild(child, childIndex));
    });

    return span;
  }
}
