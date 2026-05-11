import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { ShapeElement } from '../models';
import { NAMESPACES } from './namespaces';

/**
 * Parses legacy VML fallback content inside <w:pict>.
 * Supports geometry/fill/line mapping for VML fallback shapes, with optional
 * textbox body content when present.
 */
export class VmlPictParser implements IElementParser {
  canParse(node: Element): boolean {
    return node.localName === 'pict' && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const shape = node.getElementsByTagNameNS(NAMESPACES.v, 'shape').item(0);
    if (!shape) {
      return null;
    }

    const style: IStyleProperties = {};
    this.extractShapeStyle(shape, style);
    const lineMeta = this.extractLineStyle(shape, style);

    const geometry = this.extractGeometry(node, shape);
    const textContent = shape.getElementsByTagNameNS(NAMESPACES.w, 'txbxContent').item(0);
    const richText = textContent ? context.parseChildren(textContent) : [];

    return new ShapeElement(
      richText,
      style,
      geometry,
      lineMeta.hasArrowHead,
      lineMeta.hasArrowTail,
      0,
      false,
      false,
      lineMeta.arrowHeadType,
      lineMeta.arrowTailType,
    );
  }

  private extractShapeStyle(shape: Element, style: IStyleProperties): void {
    const styleAttr = shape.getAttribute('style') ?? '';
    if (styleAttr) {
      const declarations = styleAttr
        .split(';')
        .map(part => part.trim())
        .filter(Boolean);

      for (const decl of declarations) {
        const sep = decl.indexOf(':');
        if (sep <= 0) continue;

        const key = decl.slice(0, sep).trim().toLowerCase();
        const value = decl.slice(sep + 1).trim();

        if (key === 'position') {
          style.position = value;
          continue;
        }

        if (key === 'width') {
          style.width = value;
          continue;
        }

        if (key === 'height') {
          style.height = value;
          continue;
        }

        if (key === 'margin-left') {
          style.left = value;
          continue;
        }

        if (key === 'margin-top') {
          style.top = value;
          continue;
        }
      }
    }

    const fillColor =
      shape.getAttribute('fillcolor')
      ?? shape.getElementsByTagNameNS(NAMESPACES.v, 'fill').item(0)?.getAttribute('color');
    if (fillColor) {
      style.backgroundColor = this.normalizeColor(fillColor);
    }
  }

  private extractLineStyle(
    shape: Element,
    style: IStyleProperties,
  ): { hasArrowHead: boolean; hasArrowTail: boolean; arrowHeadType: string | null; arrowTailType: string | null } {
    const stroked = (shape.getAttribute('stroked') ?? '').toLowerCase();
    if (stroked === 'f' || stroked === 'false') {
      const border = '0px solid transparent';
      style.borderTop = border;
      style.borderRight = border;
      style.borderBottom = border;
      style.borderLeft = border;
      return { hasArrowHead: false, hasArrowTail: false, arrowHeadType: null, arrowTailType: null };
    }

    const strokeEl = shape.getElementsByTagNameNS(NAMESPACES.v, 'stroke').item(0);
    const color = this.normalizeColor(
      strokeEl?.getAttribute('color')
      ?? shape.getAttribute('strokecolor')
      ?? '#000000',
    );

    const width = this.parseStrokeWidthToPx(
      strokeEl?.getAttribute('weight')
      ?? shape.getAttribute('strokeweight')
      ?? '1px',
    );

    const dashStyle = (strokeEl?.getAttribute('dashstyle') ?? '').toLowerCase();
    const borderStyle = dashStyle.includes('dot') ? 'dotted' : (dashStyle.includes('dash') ? 'dashed' : 'solid');
    const border = `${width}px ${borderStyle} ${color}`;

    style.borderTop = border;
    style.borderRight = border;
    style.borderBottom = border;
    style.borderLeft = border;
    if (dashStyle) {
      style.borderDash = dashStyle;
    }

    const rawEndArrow = (strokeEl?.getAttribute('endarrow') ?? '').trim();
    const rawStartArrow = (strokeEl?.getAttribute('startarrow') ?? '').trim();
    const arrowHeadType = this.normalizeArrowType(rawEndArrow);
    const arrowTailType = this.normalizeArrowType(rawStartArrow);

    return {
      hasArrowHead: arrowHeadType !== null,
      hasArrowTail: arrowTailType !== null,
      arrowHeadType,
      arrowTailType,
    };
  }

  private extractGeometry(container: Element, shape: Element): string {
    const typeRef = shape.getAttribute('type');
    if (!typeRef) {
      return 'rect';
    }

    const typeId = typeRef.startsWith('#') ? typeRef.slice(1) : typeRef;
    const shapeTypes = Array.from(container.getElementsByTagNameNS(NAMESPACES.v, 'shapetype'));
    const matchedType = shapeTypes.find((candidate) => {
      const id = candidate.getAttribute('id');
      return id === typeId;
    });

    if (!matchedType) {
      return 'rect';
    }

    const spt =
      matchedType.getAttributeNS(NAMESPACES.o, 'spt')
      ?? matchedType.getAttribute('o:spt')
      ?? matchedType.getAttribute('spt');
    if (!spt) {
      return 'rect';
    }

    return this.mapSptToGeometry(spt);
  }

  private mapSptToGeometry(spt: string): string {
    const numeric = Number.parseInt(spt, 10);
    if (!Number.isFinite(numeric)) {
      return 'rect';
    }

    switch (numeric) {
      case 1: return 'rect';
      case 2: return 'roundRect';
      case 3: return 'ellipse';
      case 4: return 'diamond';
      case 5: return 'triangle';
      case 6: return 'rtTriangle';
      case 7: return 'parallelogram';
      case 8: return 'trapezoid';
      case 9: return 'hexagon';
      case 10: return 'octagon';
      case 20: return 'line';
      case 32: return 'straightConnector1';
      case 33: return 'bentConnector2';
      case 34: return 'bentConnector3';
      case 35: return 'bentConnector4';
      case 36: return 'bentConnector5';
      case 37: return 'curvedConnector2';
      case 38: return 'curvedConnector3';
      case 39: return 'curvedConnector4';
      case 40: return 'curvedConnector5';
      default:
        return 'rect';
    }
  }

  private normalizeArrowType(raw: string): string | null {
    const value = raw.trim().toLowerCase();
    if (!value || value === 'none') {
      return null;
    }

    switch (value) {
      case 'block':
      case 'classic':
      case 'triangle':
        return 'triangle';
      case 'open':
      case 'arrow':
        return 'arrow';
      case 'diamond':
      case 'diamondthin':
        return 'diamond';
      case 'oval':
        return 'oval';
      case 'stealth':
        return 'stealth';
      default:
        return 'triangle';
    }
  }

  private normalizeColor(value: string): string {
    const trimmed = value.trim();
    if (trimmed.startsWith('#')) {
      return trimmed;
    }

    if (/^[0-9a-fA-F]{6}$/.test(trimmed)) {
      return `#${trimmed}`;
    }

    return trimmed;
  }

  private parseStrokeWidthToPx(value: string): number {
    const trimmed = value.trim().toLowerCase();
    const numeric = Number.parseFloat(trimmed);
    if (!Number.isFinite(numeric)) {
      return 1;
    }

    if (trimmed.endsWith('pt')) {
      return Math.max(1, Math.round((numeric / 72) * 96));
    }

    if (trimmed.endsWith('px')) {
      return Math.max(1, Math.round(numeric));
    }

    return Math.max(1, Math.round(numeric));
  }
}
