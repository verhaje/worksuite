import { IElementParser, IParseContext, IDocumentElement } from '../interfaces';
import { MathElement } from '../models';
import { NAMESPACES } from './namespaces';
import { ommlToMathML } from './OmmlConverter';

/**
 * Single Responsibility: parses OMML math elements (`m:oMath`, `m:oMathPara`)
 * into {@link MathElement} instances carrying a ready-to-use MathML string.
 *
 * `m:oMathPara` is a display-math wrapper that contains one or more `m:oMath`.
 * `m:oMath` appearing directly in a paragraph is treated as inline math.
 */
export class MathParser implements IElementParser {
  canParse(node: Element): boolean {
    return (
      (node.localName === 'oMath' || node.localName === 'oMathPara') &&
      node.namespaceURI === NAMESPACES.m
    );
  }

  parse(node: Element, _context: IParseContext): IDocumentElement | null {
    if (node.localName === 'oMathPara') {
      return this.parseOMathPara(node);
    }
    // Inline m:oMath
    return this.parseOMath(node, false);
  }

  private parseOMathPara(para: Element): MathElement | null {
    // Collect all m:oMath children; combine into a single block
    const oMaths = Array.from(para.childNodes).filter(
      (n): n is Element =>
        n.nodeType === 1 &&
        (n as Element).localName === 'oMath' &&
        (n as Element).namespaceURI === NAMESPACES.m,
    );

    if (oMaths.length === 0) return null;

    // Multiple oMath → join inside a single block math element
    const combined = oMaths.map((m) => ommlToMathML(m, true)).join('');
    return new MathElement(combined, true);
  }

  private parseOMath(node: Element, isDisplay: boolean): MathElement {
    const mathml = ommlToMathML(node, isDisplay);
    return new MathElement(mathml, isDisplay);
  }
}
