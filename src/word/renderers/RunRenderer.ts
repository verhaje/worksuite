import { IElementRenderer, IDocumentElement, ElementType, IStyleProperties } from '../interfaces';
import { RunElement } from '../models';

/**
 * Single Responsibility: renders RunElement to <span> with text.
 */
export class RunRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Run;
  }

  render(
    element: IDocumentElement,
    _renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const run = element as RunElement;
    const span = document.createElement('span');
    span.textContent = run.text;

    // Preserve intentional multi-space text runs (e.g. pseudo-column text in reports).
    if (/\s{2,}|^\s|\s$/.test(run.text)) {
      span.style.whiteSpace = 'break-spaces';
    }

    this.applyStyles(span, run.style);

    return span;
  }

  private applyStyles(el: HTMLElement, style: IStyleProperties): void {
    if (style.fontFamily) el.style.fontFamily = style.fontFamily;
    if (style.fontSize) el.style.fontSize = style.fontSize;
    if (style.fontWeight) el.style.fontWeight = style.fontWeight;
    if (style.fontStyle) el.style.fontStyle = style.fontStyle;
    if (style.textDecoration) el.style.textDecoration = style.textDecoration;
    if (style.color) el.style.color = style.color;
    if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
    if (style.verticalAlign) el.style.verticalAlign = style.verticalAlign;
    if (style.letterSpacing) el.style.letterSpacing = style.letterSpacing;
    if (style.textTransform) el.style.textTransform = style.textTransform;
    if (style.fontVariant) el.style.fontVariant = style.fontVariant;
    if (style.direction) el.style.direction = style.direction;
    if (style.unicodeBidi) el.style.unicodeBidi = style.unicodeBidi;
    if (style.display) el.style.display = style.display;
  }
}
