import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { ShapeGroupElement } from '../models/ShapeGroupElement';
import { NAMESPACES } from './namespaces';
import { ShapeParser } from './ShapeParser';

/**
 * Parses <w:drawing> elements that contain a <wpg:wgp> wordprocessing group.
 * A group contains multiple <wps:wsp> shapes that are each absolutely positioned
 * within the group's coordinate space.
 */
export class WordprocessingGroupParser extends ShapeParser implements IElementParser {
  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    return node.getElementsByTagNameNS(NAMESPACES.wpg, 'wgp').length > 0;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    this.currentThemeColorMap = context.themeColorMap;
    this.currentThemeFormatScheme = context.themeFormatScheme;

    const wgp = node.getElementsByTagNameNS(NAMESPACES.wpg, 'wgp').item(0);
    if (!wgp) return null;

    // Overall group dimensions from the anchor extent
    const extent = node.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    let groupWidthPx = this.emuToPx(extent?.getAttribute('cx') ?? '0');
    let groupHeightPx = this.emuToPx(extent?.getAttribute('cy') ?? '0');

    // Extract page-relative anchor position (same logic as ShapeParser.extractSpacing)
    const groupStyle: IStyleProperties = {};
    const anchor = node.getElementsByTagNameNS(NAMESPACES.wp, 'anchor').item(0);
    if (anchor) {
      const distTop = anchor.getAttribute('distT');
      const distRight = anchor.getAttribute('distR');
      const distBottom = anchor.getAttribute('distB');
      const distLeft = anchor.getAttribute('distL');
      if (distTop) groupStyle.marginTop = `${this.emuToPx(distTop)}px`;
      if (distRight) groupStyle.marginRight = `${this.emuToPx(distRight)}px`;
      if (distBottom) groupStyle.marginBottom = `${this.emuToPx(distBottom)}px`;
      if (distLeft) groupStyle.marginLeft = `${this.emuToPx(distLeft)}px`;

      const posH = this.getAnchorPositionElement(anchor, 'positionH');
      const posV = this.getAnchorPositionElement(anchor, 'positionV');
      const relH = posH?.getAttribute('relativeFrom');
      const relV = posV?.getAttribute('relativeFrom');

      if (relH === 'page' || relV === 'page') {
        groupStyle.position = 'absolute';
        groupStyle.isPageRelative = true;
        const behindDoc = anchor.getAttribute('behindDoc');
        groupStyle.zIndex = (behindDoc === '1') ? '-1' : '1';

        if (posH) {
          const pctOffset = posH.getElementsByTagNameNS(NAMESPACES.wp14, 'pctPosHOffset').item(0);
          const posOffset = posH.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0);
          const align = posH.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0);
          if (pctOffset?.textContent) {
            const pct = Number.parseInt(pctOffset.textContent.trim(), 10);
            if (Number.isFinite(pct)) {
              groupStyle.left = `${pct / 1000}%`;
            }
          } else if (posOffset?.textContent) {
            groupStyle.left = `${this.emuToPx(posOffset.textContent)}px`;
          } else if (align?.textContent) {
            const a = align.textContent.trim();
            if (a === 'right') groupStyle.right = '0';
            else if (a === 'center') {
              groupStyle.left = '50%';
              groupStyle.transform = 'translateX(-50%)';
            } else groupStyle.left = '0';
          }
        }
        if (posV) {
          const pctOffset = posV.getElementsByTagNameNS(NAMESPACES.wp14, 'pctPosVOffset').item(0);
          const posOffset = posV.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0);
          const align = posV.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0);
          if (pctOffset?.textContent) {
            const pct = Number.parseInt(pctOffset.textContent.trim(), 10);
            if (Number.isFinite(pct)) {
              groupStyle.top = `${pct / 1000}%`;
            }
          } else if (posOffset?.textContent) {
            groupStyle.top = `${this.emuToPx(posOffset.textContent)}px`;
          } else if (align?.textContent) {
            const a = align.textContent.trim();
            if (a === 'bottom') groupStyle.bottom = '0';
            else if (a === 'center') {
              groupStyle.top = '50%';
              groupStyle.transform = (groupStyle.transform ?? '') + ' translateY(-50%)';
            } else groupStyle.top = '0';
          }
        }
      }
    }

    // Group's child coordinate space origin (chOff) — shapes are positioned relative to this
    const grpSpPr = wgp.getElementsByTagNameNS(NAMESPACES.wpg, 'grpSpPr').item(0);
    const grpXfrm = grpSpPr?.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0);
    const chOff = grpXfrm?.getElementsByTagNameNS(NAMESPACES.a, 'chOff').item(0);
    const chExt = grpXfrm?.getElementsByTagNameNS(NAMESPACES.a, 'chExt').item(0);
    const grpExt = grpXfrm?.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);
    const chOffX = Number(chOff?.getAttribute('x') ?? '0');
    const chOffY = Number(chOff?.getAttribute('y') ?? '0');
    const chExtX = Number(chExt?.getAttribute('cx') ?? '0');
    const chExtY = Number(chExt?.getAttribute('cy') ?? '0');
    const grpExtX = Number(grpExt?.getAttribute('cx') ?? '0');
    const grpExtY = Number(grpExt?.getAttribute('cy') ?? '0');

    // Fallback: when wp:extent is absent/zero, use group transform extent.
    if (groupWidthPx <= 0 && grpExtX > 0) groupWidthPx = this.emuToPx(String(grpExtX));
    if (groupHeightPx <= 0 && grpExtY > 0) groupHeightPx = this.emuToPx(String(grpExtY));

    const scaleX = chExtX > 0 && grpExtX > 0 ? grpExtX / chExtX : 1;
    const scaleY = chExtY > 0 && grpExtY > 0 ? grpExtY / chExtY : 1;

    // Parse each child wps:wsp shape with its absolute position within the group
    const childWsps = Array.from(wgp.getElementsByTagNameNS(NAMESPACES.wps, 'wsp'));
    const shapes = childWsps.map((wsp) => {
      const xfrm =
        wsp.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0) ??
        wsp.getElementsByTagNameNS(NAMESPACES.wps, 'xfrm').item(0);
      const off = xfrm?.getElementsByTagNameNS(NAMESPACES.a, 'off').item(0);
      const ext = xfrm?.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);

      const offX = Number(off?.getAttribute('x') ?? '0');
      const offY = Number(off?.getAttribute('y') ?? '0');
      const childCx = Number(ext?.getAttribute('cx') ?? '0');
      const childCy = Number(ext?.getAttribute('cy') ?? '0');

      const positionStyle = off
        ? {
            left: `${this.emuToPx(String((offX - chOffX) * scaleX))}px`,
            top: `${this.emuToPx(String((offY - chOffY) * scaleY))}px`,
            ...(childCx > 0 ? { width: `${this.emuToPx(String(childCx * scaleX))}px` } : {}),
            ...(childCy > 0 ? { height: `${this.emuToPx(String(childCy * scaleY))}px` } : {}),
          }
        : undefined;

      return this.parseWsp(wsp, context, positionStyle);
    });

    return new ShapeGroupElement(shapes, groupWidthPx, groupHeightPx, groupStyle);
  }
}
