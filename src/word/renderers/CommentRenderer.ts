import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { CommentRefElement } from '../models';

/**
 * Single Responsibility: renders inline comment reference anchors.
 * Shows a superscript [N] badge. The full comment content appears in a
 * CSS-driven popover on hover, keeping the markup accessible.
 */
export class CommentRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.CommentRef;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const ref = element as CommentRefElement;

    const anchor = document.createElement('span');
    anchor.className = 'docx-comment-anchor';

    const badge = document.createElement('sup');
    badge.className = 'docx-comment-badge';
    badge.textContent = `[${ref.commentIndex || ref.commentId}]`;
    if (ref.author) {
      badge.setAttribute('aria-label', `Comment by ${ref.author}`);
    }

    const popup = document.createElement('span');
    popup.className = 'docx-comment-popup';
    popup.setAttribute('role', 'tooltip');

    if (ref.author) {
      const meta = document.createElement('span');
      meta.className = 'docx-comment-meta';
      meta.textContent = `${ref.author}${ref.date ? ` · ${ref.date.slice(0, 10)}` : ''}`;
      popup.appendChild(meta);
    }

    const body = document.createElement('span');
    body.className = 'docx-comment-body';
    ref.commentContent.forEach((child, idx) => {
      body.appendChild(renderChild(child, idx));
    });
    popup.appendChild(body);

    anchor.appendChild(badge);
    anchor.appendChild(popup);
    return anchor;
  }
}
