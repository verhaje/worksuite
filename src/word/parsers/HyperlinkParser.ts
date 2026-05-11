import { IElementParser, IParseContext, IDocumentElement } from '../interfaces';
import { HyperlinkElement } from '../models';
import { NAMESPACES, getAttributeNS } from './namespaces';
import { FieldCodeResolver } from './FieldCodeResolver';

/**
 * Single Responsibility: parses <w:hyperlink> elements.
 */
export class HyperlinkParser implements IElementParser {
  private readonly relMap: Map<string, string>;
  private readonly fieldCodeResolver = new FieldCodeResolver();

  constructor(relMap: Map<string, string>) {
    this.relMap = relMap;
  }

  canParse(node: Element): boolean {
    return node.localName === 'hyperlink' && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const rId = getAttributeNS(node, 'id', NAMESPACES.r);
    const anchor = getAttributeNS(node, 'anchor', NAMESPACES.w);
    let href = '#';

    if (rId) {
      href = this.relMap.get(rId) ?? '#';
    } else if (anchor) {
      href = `#${encodeURIComponent(anchor)}`;
    }

    const rawChildren = context.parseChildren(node);
    const children = this.fieldCodeResolver.resolve(rawChildren);
    return new HyperlinkElement(href, children, {
      color: '#0563C1',
      textDecoration: 'underline',
    });
  }
}
