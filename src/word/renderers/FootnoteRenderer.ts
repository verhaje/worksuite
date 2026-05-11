import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { FootnoteRefElement } from '../models';

/**
 * Single Responsibility: renders inline footnote/endnote reference anchors.
 *
 * Inline: a superscript number.
 * Page-bottom collection: an element with data-footnote-content is embedded
 * (hidden) so HtmlDocumentRenderer can hoist it into a per-page footnote
 * section after pagination is complete.
 */
export class FootnoteRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.FootnoteRef;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const ref = element as FootnoteRefElement;

    const wrapper = document.createElement('span');
    wrapper.className = 'docx-footnote-anchor';

    // Inline superscript
    const sup = document.createElement('sup');
    sup.className = ref.noteType === 'endnote' ? 'docx-endnote-ref' : 'docx-footnote-ref';
    sup.textContent = String(ref.noteIndex);
    sup.dataset.noteId = ref.refId;
    sup.dataset.noteType = ref.noteType;

    // Hidden note content — HtmlDocumentRenderer will move this to the page footer zone
    const detail = document.createElement('span');
    detail.className = 'docx-footnote-content';
    detail.dataset.noteId = ref.refId;
    detail.dataset.noteIndex = String(ref.noteIndex);
    detail.dataset.noteType = ref.noteType;
    detail.hidden = true;

    const label = document.createElement('sup');
    label.className = 'docx-footnote-content-label';
    label.textContent = String(ref.noteIndex);
    detail.appendChild(label);

    ref.noteContent.forEach((child, idx) => {
      detail.appendChild(renderChild(child, idx));
    });

    wrapper.appendChild(sup);
    wrapper.appendChild(detail);
    return wrapper;
  }
}
