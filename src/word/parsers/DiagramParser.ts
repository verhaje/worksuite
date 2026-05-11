import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { DiagramElement } from '../models';
import { NAMESPACES } from './namespaces';

export class DiagramParser implements IElementParser {
  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    const graphicData = node.getElementsByTagNameNS(NAMESPACES.a, 'graphicData').item(0);
    const uri = graphicData?.getAttribute('uri') ?? '';
    return uri.includes('/diagram');
  }

  parse(node: Element, _context: IParseContext): IDocumentElement | null {
    const graphicData = node.getElementsByTagNameNS(NAMESPACES.a, 'graphicData').item(0);
    const uri = graphicData?.getAttribute('uri') ?? '';
    if (!uri.includes('/diagram')) {
      return null;
    }

    const style: IStyleProperties = {
      backgroundColor: '#f8fafc',
      borderTop: '1px solid #94a3b8',
      borderRight: '1px solid #94a3b8',
      borderBottom: '1px solid #94a3b8',
      borderLeft: '1px solid #94a3b8',
      paddingTop: '8px',
      paddingBottom: '8px',
      paddingLeft: '10px',
      paddingRight: '10px',
      marginTop: '6px',
      marginBottom: '6px',
    };

    const extent = node.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (extent) {
      const cx = extent.getAttribute('cx');
      const cy = extent.getAttribute('cy');
      if (cx) style.width = `${Math.round(parseInt(cx, 10) / 9525)}px`;
      if (cy) style.height = `${Math.round(parseInt(cy, 10) / 9525)}px`;
    }

    const docPr = node.getElementsByTagNameNS(NAMESPACES.wp, 'docPr').item(0);
    const title = docPr?.getAttribute('name') ?? 'Diagram';

    const items = Array.from(node.getElementsByTagNameNS(NAMESPACES.a, 't'))
      .map((entry) => entry.textContent?.trim() ?? '')
      .filter((entry) => entry.length > 0)
      .slice(0, 8);

    return new DiagramElement(title, items, style);
  }
}