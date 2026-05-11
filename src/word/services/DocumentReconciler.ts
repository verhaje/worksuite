import { ElementType, IDocumentElement, IDocumentModel } from '../interfaces';
import { ParagraphElement, RunElement } from '../models';

interface CaretState {
  path: number[];
  offset: number;
}

/**
 * Performs targeted DOM patches when the document model changes,
 * instead of rebuilding the entire DOM tree.
 *
 * For structural changes (paragraph insert/delete/reorder), falls back to
 * a full re-render. For content-only changes (run text, styles), patches
 * only the affected DOM nodes and preserves the browser's caret position.
 */
export class DocumentReconciler {
  /**
   * Compare two model snapshots and determine if a targeted patch is possible.
   * Returns true if only content changed (no structural changes), false if
   * a full re-render is needed.
   */
  canPatch(oldModel: IDocumentModel, newModel: IDocumentModel): boolean {
    if (oldModel.body.length !== newModel.body.length) {
      return false;
    }

    for (let i = 0; i < oldModel.body.length; i++) {
      if (!this.isSameStructure(oldModel.body[i], newModel.body[i])) {
        return false;
      }
    }

    return true;
  }

  /**
   * Patch the rendered DOM to reflect the new model, preserving caret position.
   * Should only be called when canPatch() returns true.
   */
  patch(renderedDocument: HTMLElement, oldModel: IDocumentModel, newModel: IDocumentModel): void {
    const caretState = this.saveCaretState(renderedDocument);

    for (let bodyIndex = 0; bodyIndex < newModel.body.length; bodyIndex++) {
      this.patchElement(renderedDocument, oldModel.body[bodyIndex], newModel.body[bodyIndex], [bodyIndex]);
    }

    if (caretState) {
      this.restoreCaretState(renderedDocument, caretState);
    }
  }

  private isSameStructure(oldEl: IDocumentElement, newEl: IDocumentElement): boolean {
    if (oldEl.type !== newEl.type) {
      return false;
    }

    // Fast-path patching currently supports text runs and paragraph style only.
    // For all other element types (chart/image/shape/table/etc), require a full
    // re-render when the model node reference changed so visual updates are not missed.
    if (oldEl.type !== ElementType.Paragraph && oldEl.type !== ElementType.Run && oldEl !== newEl) {
      return false;
    }

    if (oldEl.children.length !== newEl.children.length) {
      return false;
    }

    for (let i = 0; i < oldEl.children.length; i++) {
      if (!this.isSameStructure(oldEl.children[i], newEl.children[i])) {
        return false;
      }
    }

    return true;
  }

  private patchElement(
    renderedDocument: HTMLElement,
    oldEl: IDocumentElement,
    newEl: IDocumentElement,
    path: number[],
  ): void {
    if (oldEl === newEl) {
      return; // Same reference, no change
    }

    const pathStr = path.join('.');
    const domNode = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${pathStr}"]`);
    if (!domNode) {
      return;
    }

    // Patch run text content
    if (newEl.type === ElementType.Run && oldEl.type === ElementType.Run) {
      const oldRun = oldEl as RunElement;
      const newRun = newEl as RunElement;

      if (oldRun.text !== newRun.text) {
        // Only update if the DOM text doesn't already match (avoid clobbering in-flight edits)
        if (domNode.textContent !== newRun.text) {
          domNode.textContent = newRun.text;
        }
      }

      this.patchStyles(domNode, oldRun, newRun);
      return;
    }

    // Patch paragraph styles
    if (newEl.type === ElementType.Paragraph && oldEl.type === ElementType.Paragraph) {
      this.patchParagraphStyles(domNode, oldEl as ParagraphElement, newEl as ParagraphElement);
    }

    // Recursively patch children
    for (let i = 0; i < newEl.children.length; i++) {
      this.patchElement(renderedDocument, oldEl.children[i], newEl.children[i], [...path, i]);
    }
  }

  private patchStyles(domNode: HTMLElement, oldRun: RunElement, newRun: RunElement): void {
    const oldStyle = oldRun.style;
    const newStyle = newRun.style;

    this.patchStyleProp(domNode, 'fontFamily', oldStyle.fontFamily, newStyle.fontFamily);
    this.patchStyleProp(domNode, 'fontSize', oldStyle.fontSize, newStyle.fontSize);
    this.patchStyleProp(domNode, 'fontWeight', oldStyle.fontWeight, newStyle.fontWeight);
    this.patchStyleProp(domNode, 'fontStyle', oldStyle.fontStyle, newStyle.fontStyle);
    this.patchStyleProp(domNode, 'textDecoration', oldStyle.textDecoration, newStyle.textDecoration);
    this.patchStyleProp(domNode, 'color', oldStyle.color, newStyle.color);
    this.patchStyleProp(domNode, 'backgroundColor', oldStyle.backgroundColor, newStyle.backgroundColor);
    this.patchStyleProp(domNode, 'verticalAlign', oldStyle.verticalAlign, newStyle.verticalAlign);
    this.patchStyleProp(domNode, 'letterSpacing', oldStyle.letterSpacing, newStyle.letterSpacing);
    this.patchStyleProp(domNode, 'textTransform', oldStyle.textTransform, newStyle.textTransform);
  }

  private patchParagraphStyles(
    domNode: HTMLElement,
    oldParagraph: ParagraphElement,
    newParagraph: ParagraphElement,
  ): void {
    const oldStyle = oldParagraph.style;
    const newStyle = newParagraph.style;

    this.patchStyleProp(domNode, 'textAlign', oldStyle.textAlign, newStyle.textAlign);
    this.patchStyleProp(domNode, 'marginTop', oldStyle.marginTop, newStyle.marginTop);
    this.patchStyleProp(domNode, 'marginBottom', oldStyle.marginBottom, newStyle.marginBottom);
    this.patchStyleProp(domNode, 'marginLeft', oldStyle.marginLeft, newStyle.marginLeft);
    this.patchStyleProp(domNode, 'marginRight', oldStyle.marginRight, newStyle.marginRight);
    this.patchStyleProp(domNode, 'lineHeight', oldStyle.lineHeight, newStyle.lineHeight);
    this.patchStyleProp(domNode, 'textIndent', oldStyle.textIndent, newStyle.textIndent);
    this.patchStyleProp(domNode, 'backgroundColor', oldStyle.backgroundColor, newStyle.backgroundColor);

    // Sync the data-word-style-id attribute when the named style changes
    if (oldParagraph.styleId !== newParagraph.styleId) {
      if (newParagraph.styleId) {
        domNode.dataset.wordStyleId = newParagraph.styleId;
      } else {
        delete domNode.dataset.wordStyleId;
      }
    }
  }

  private patchStyleProp(
    el: HTMLElement,
    prop: string,
    oldValue: string | undefined,
    newValue: string | undefined,
  ): void {
    if (oldValue === newValue) return;

    if (newValue) {
      (el.style as unknown as Record<string, unknown>)[prop] = newValue;
    } else {
      el.style.removeProperty(this.camelToKebab(prop));
    }
  }

  private camelToKebab(prop: string): string {
    return prop.replace(/([A-Z])/g, '-$1').toLowerCase();
  }

  private saveCaretState(renderedDocument: HTMLElement): CaretState | null {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) {
      return null;
    }

    const anchorNode = selection.anchorNode;
    const anchorEl = anchorNode instanceof HTMLElement
      ? anchorNode
      : anchorNode?.parentElement ?? null;

    if (!anchorEl || !renderedDocument.contains(anchorEl)) {
      return null;
    }

    const runEl = anchorEl.closest<HTMLElement>('[data-doc-type="run"]');
    if (!runEl?.dataset.docPath) {
      return null;
    }

    const pathParts = runEl.dataset.docPath.split('.').map(Number);
    const offset = anchorNode?.nodeType === Node.TEXT_NODE ? selection.anchorOffset : 0;

    return { path: pathParts, offset };
  }

  private restoreCaretState(renderedDocument: HTMLElement, state: CaretState): void {
    const pathStr = state.path.join('.');
    const runEl = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${pathStr}"]`);
    if (!runEl) return;

    const textNode = this.findTextNode(runEl);
    if (!textNode) return;

    const clampedOffset = Math.min(state.offset, textNode.length);

    try {
      const selection = window.getSelection();
      if (!selection) return;
      const range = document.createRange();
      range.setStart(textNode, clampedOffset);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
    } catch {
      // If caret restoration fails, the user simply loses their caret position
      // but no data is lost.
    }
  }

  private findTextNode(el: HTMLElement): Text | null {
    for (let i = 0; i < el.childNodes.length; i++) {
      if (el.childNodes[i].nodeType === Node.TEXT_NODE) {
        return el.childNodes[i] as Text;
      }
    }
    return null;
  }
}
