import { IElementParser, IParseContext, IDocumentElement } from '../interfaces';
import { FootnoteRefElement } from '../models';
import { NAMESPACES, getAttributeNS } from './namespaces';

/**
 * Single Responsibility: parses <w:footnoteReference> and <w:endnoteReference> run children.
 * The note content is resolved from IParseContext.footnoteMap / endnoteMap.
 */
export class FootnoteRefParser implements IElementParser {
  canParse(node: Element): boolean {
    return (
      (node.localName === 'footnoteReference' || node.localName === 'endnoteReference')
      && node.namespaceURI === NAMESPACES.w
    );
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const isEndnote = node.localName === 'endnoteReference';
    const refId = getAttributeNS(node, 'id') ?? '';

    // Skip Word's special separator / continuation footnotes (id 0 and -1)
    const idNum = parseInt(refId, 10);
    if (idNum <= 0) return null;

    const content = isEndnote
      ? (context.endnoteMap?.get(refId) ?? [])
      : (context.footnoteMap?.get(refId) ?? []);

    const counter = isEndnote ? context.endnoteCounter : context.footnoteCounter;
    const index = counter ? ++counter.value : idNum;

    return new FootnoteRefElement(refId, isEndnote ? 'endnote' : 'footnote', index, content);
  }
}
