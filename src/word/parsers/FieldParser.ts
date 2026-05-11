import { IElementParser, IParseContext, IDocumentElement } from '../interfaces';
import { PageNumberElement } from '../models';
import { NAMESPACES, getAttributeNS } from './namespaces';

/**
 * Single Responsibility: parses <w:fldSimple> (simple field) elements.
 * Handles PAGE and NUMPAGES field codes by producing a PageNumberElement.
 */
export class FieldParser implements IElementParser {
  canParse(node: Element): boolean {
    return node.localName === 'fldSimple' && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const instruction = getAttributeNS(node, 'instr') ?? '';

    if (this.isPageField(instruction)) {
      return new PageNumberElement('current');
    }

    if (this.isTotalPagesField(instruction)) {
      return new PageNumberElement('total');
    }

    // For non-PAGE fields, render the display text (child runs)
    const children = context.parseChildren(node);
    return children.length > 0 ? children[0] : null;
  }

  private isPageField(instruction: string): boolean {
    return /\bPAGE\b/i.test(instruction.trim());
  }

  private isTotalPagesField(instruction: string): boolean {
    return /\bNUMPAGES\b|\bSECTIONPAGES\b/i.test(instruction.trim());
  }
}
