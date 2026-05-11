import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { MathElement } from '../models';

/**
 * Single Responsibility: renders MathElement as native MathML markup.
 *
 * Modern browsers (Chrome 109+, Firefox, Safari) render MathML natively.
 * The MathML string is set via innerHTML so the parser creates the correct
 * MathML DOM nodes rather than plain text.
 */
export class MathRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Math;
  }

  render(element: IDocumentElement): HTMLElement {
    const math = element as MathElement;

    const wrapper = document.createElement(math.isDisplay ? 'div' : 'span');
    wrapper.className = math.isDisplay
      ? 'docx-math docx-math--display'
      : 'docx-math';

    // innerHTML parses the MathML string into proper DOM nodes
    wrapper.innerHTML = math.mathml;

    return wrapper;
  }
}
