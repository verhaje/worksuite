import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { TextBoxElement } from '../models';
import { NAMESPACES } from './namespaces';

/**
 * Single Responsibility: parses <w:drawing> nodes containing a <wps:txbx> text box.
 * Must be registered before ShapeParser in the element parsers list so it takes
 * priority over generic shape handling for text-box drawings.
 */
export class TextBoxParser implements IElementParser {
  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    const wsp = node.getElementsByTagNameNS(NAMESPACES.wps, 'wsp').item(0);
    if (!wsp || wsp.getElementsByTagNameNS(NAMESPACES.wps, 'txbx').length === 0) {
      return false;
    }

    // ShapeParser should handle geometric callouts/arrows with text so the frame geometry is preserved.
    const prstGeom = wsp
      .getElementsByTagNameNS(NAMESPACES.wps, 'spPr')
      .item(0)
      ?.getElementsByTagNameNS(NAMESPACES.a, 'prstGeom')
      .item(0)
      ?? wsp
        .getElementsByTagNameNS(NAMESPACES.a, 'spPr')
        .item(0)
        ?.getElementsByTagNameNS(NAMESPACES.a, 'prstGeom')
        .item(0);

    const prst = prstGeom?.getAttribute('prst')?.toLowerCase();
    if (prst && prst !== 'rect' && prst !== 'roundrect') {
      return false;
    }

    return true;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const wsp = node.getElementsByTagNameNS(NAMESPACES.wps, 'wsp').item(0);
    if (!wsp) return null;

    const txbx = wsp.getElementsByTagNameNS(NAMESPACES.wps, 'txbx').item(0);
    if (!txbx) return null;

    const style: IStyleProperties = {};
    this.extractSize(node, wsp, style);
    this.extractPosition(node, style);
    this.extractFrame(wsp, style);
    this.extractBodyProperties(wsp, style);

    // Parse body content (paragraphs, tables …) inside the text box
    const txbxContent = txbx.getElementsByTagNameNS(NAMESPACES.w, 'txbxContent').item(0) ?? txbx;
    const children = context.parseChildren(txbxContent);

    return new TextBoxElement(children, style);
  }

  private extractSize(drawingNode: Element, wsp: Element, style: IStyleProperties): void {
    const extent = drawingNode.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (extent) {
      const cx = extent.getAttribute('cx');
      const cy = extent.getAttribute('cy');
      if (cx) style.width = `${this.emuToPx(cx)}px`;
      if (cy) style.height = `${this.emuToPx(cy)}px`;
      this.applyRelativeSize(drawingNode, style);
      return;
    }

    const spPr = wsp.getElementsByTagNameNS(NAMESPACES.wps, 'spPr').item(0)
      ?? wsp.getElementsByTagNameNS(NAMESPACES.a, 'spPr').item(0);
    const xfrm = spPr?.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0);
    const ext = xfrm?.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);
    if (ext) {
      const cx = ext.getAttribute('cx');
      const cy = ext.getAttribute('cy');
      if (cx) style.width = `${this.emuToPx(cx)}px`;
      if (cy) style.height = `${this.emuToPx(cy)}px`;
    }

    this.applyRelativeSize(drawingNode, style);
  }

  private applyRelativeSize(drawingNode: Element, style: IStyleProperties): void {
    const sizeRelH = drawingNode.getElementsByTagNameNS(NAMESPACES.wp14, 'sizeRelH').item(0);
    const sizeRelV = drawingNode.getElementsByTagNameNS(NAMESPACES.wp14, 'sizeRelV').item(0);

    const pctWidthRaw = sizeRelH
      ?.getElementsByTagNameNS(NAMESPACES.wp14, 'pctWidth')
      .item(0)
      ?.textContent
      ?.trim();
    const pctHeightRaw = sizeRelV
      ?.getElementsByTagNameNS(NAMESPACES.wp14, 'pctHeight')
      .item(0)
      ?.textContent
      ?.trim();

    const pctWidth = pctWidthRaw ? Number.parseInt(pctWidthRaw, 10) : Number.NaN;
    const pctHeight = pctHeightRaw ? Number.parseInt(pctHeightRaw, 10) : Number.NaN;

    // OOXML wp14 pctWidth/pctHeight are stored in 1/1000 percent units.
    if (Number.isFinite(pctWidth) && pctWidth > 0) {
      style.width = `${pctWidth / 1000}%`;
    }

    if (Number.isFinite(pctHeight) && pctHeight > 0) {
      style.height = `${pctHeight / 1000}%`;
    }
  }

  private extractPosition(drawingNode: Element, style: IStyleProperties): void {
    const anchor = drawingNode.getElementsByTagNameNS(NAMESPACES.wp, 'anchor').item(0);
    if (!anchor) return;

    const posH = this.getPositionElement(anchor, 'positionH');
    const posV = this.getPositionElement(anchor, 'positionV');

    const relativeFromH = posH?.getAttribute('relativeFrom');
    const relativeFromV = posV?.getAttribute('relativeFrom');
    const isPageRelative = relativeFromH === 'page' || relativeFromV === 'page';

    if (isPageRelative) {
      style.position = 'absolute';
      style.isPageRelative = true;
      const behindDoc = anchor.getAttribute('behindDoc');
      style.zIndex = (behindDoc === '1') ? '-1' : '1';
    }

    if (posH) {
      const pctOffset = posH.getElementsByTagNameNS(NAMESPACES.wp14, 'pctPosHOffset').item(0);
      const posOffset = posH.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0);
      const align = posH.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0);
      if (pctOffset?.textContent) {
        const pct = Number.parseInt(pctOffset.textContent.trim(), 10);
        if (Number.isFinite(pct)) {
          style.left = `${pct / 1000}%`;
        }
      } else if (posOffset?.textContent) {
        style.left = `${this.emuToPx(posOffset.textContent)}px`;
      } else if (align?.textContent) {
        const alignVal = align.textContent.trim();
        if (alignVal === 'right') style.right = '0';
        else if (alignVal === 'center') {
          style.left = '50%';
          style.transform = 'translateX(-50%)';
        }
        else style.left = '0';
      }
    }

    if (posV) {
      const pctOffset = posV.getElementsByTagNameNS(NAMESPACES.wp14, 'pctPosVOffset').item(0);
      const posOffset = posV.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0);
      const align = posV.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0);
      if (pctOffset?.textContent) {
        const pct = Number.parseInt(pctOffset.textContent.trim(), 10);
        if (Number.isFinite(pct)) {
          style.top = `${pct / 1000}%`;
        }
      } else if (posOffset?.textContent) {
        style.top = `${this.emuToPx(posOffset.textContent)}px`;
      } else if (align?.textContent) {
        const alignVal = align.textContent.trim();
        if (alignVal === 'bottom') style.bottom = '0';
        else if (alignVal === 'center') {
          style.top = '50%';
          style.transform = (style.transform ?? '') + ' translateY(-50%)';
        }
        else style.top = '0';
      }
    }

    const distTop = anchor.getAttribute('distT');
    const distRight = anchor.getAttribute('distR');
    const distBottom = anchor.getAttribute('distB');
    const distLeft = anchor.getAttribute('distL');
    if (distTop) style.marginTop = `${this.emuToPx(distTop)}px`;
    if (distRight) style.marginRight = `${this.emuToPx(distRight)}px`;
    if (distBottom) style.marginBottom = `${this.emuToPx(distBottom)}px`;
    if (distLeft) style.marginLeft = `${this.emuToPx(distLeft)}px`;
  }

  /**
   * Find a wp: position element within an anchor, skipping mc:Choice alternatives
   * and preferring the mc:Fallback (or non-alternating) version when available.
   */
  private getPositionElement(anchor: Element, localName: string): Element | null {
    const all = Array.from(anchor.getElementsByTagNameNS(NAMESPACES.wp, localName));
    const notInChoice = all.filter(el => !this.isInsideMcChoice(el));
    return notInChoice[0] ?? all[0] ?? null;
  }

  private isInsideMcChoice(el: Element): boolean {
    let parent = el.parentElement;
    while (parent && parent !== el.ownerDocument?.documentElement) {
      if (parent.localName === 'Choice' && parent.namespaceURI === NAMESPACES.mc) {
        return true;
      }
      parent = parent.parentElement;
    }
    return false;
  }

  private extractFrame(wsp: Element, style: IStyleProperties): void {
    const spPr = wsp.getElementsByTagNameNS(NAMESPACES.wps, 'spPr').item(0)
      ?? wsp.getElementsByTagNameNS(NAMESPACES.a, 'spPr').item(0);
    if (!spPr) return;

    const solidFill = spPr.getElementsByTagNameNS(NAMESPACES.a, 'solidFill').item(0);
    if (solidFill) {
      const srgb = solidFill.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0);
      const val = srgb?.getAttribute('val');
      if (val) style.backgroundColor = `#${val}`;
    } else if (spPr.getElementsByTagNameNS(NAMESPACES.a, 'noFill').item(0)) {
      style.backgroundColor = 'transparent';
    }

    const ln = spPr.getElementsByTagNameNS(NAMESPACES.a, 'ln').item(0);
    if (ln) {
      const wAttr = ln.getAttribute('w');
      if (wAttr) style.borderWidth = `${this.emuToPx(wAttr)}px`;
      const lnSolidFill = ln.getElementsByTagNameNS(NAMESPACES.a, 'solidFill').item(0);
      const lnSrgb = lnSolidFill?.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0);
      const lnVal = lnSrgb?.getAttribute('val');
      if (lnVal) style.borderColor = `#${lnVal}`;
      style.borderStyle = 'solid';
    }
  }

  private extractBodyProperties(wsp: Element, style: IStyleProperties): void {
    const bodyPr = wsp.getElementsByTagNameNS(NAMESPACES.wps, 'bodyPr').item(0);
    if (!bodyPr) return;

    // Text insets (padding)
    const lIns = bodyPr.getAttribute('lIns');
    const tIns = bodyPr.getAttribute('tIns');
    const rIns = bodyPr.getAttribute('rIns');
    const bIns = bodyPr.getAttribute('bIns');
    if (lIns) style.paddingLeft = `${this.emuToPx(lIns)}px`;
    if (tIns) style.paddingTop = `${this.emuToPx(tIns)}px`;
    if (rIns) style.paddingRight = `${this.emuToPx(rIns)}px`;
    if (bIns) style.paddingBottom = `${this.emuToPx(bIns)}px`;

    // Vertical anchor (text alignment within the box)
    const anchor = bodyPr.getAttribute('anchor');
    if (anchor === 'b') {
      style.display = 'flex';
      style.flexDirection = 'column';
      style.justifyContent = 'flex-end';
    } else if (anchor === 'ctr') {
      style.display = 'flex';
      style.flexDirection = 'column';
      style.justifyContent = 'center';
    }
  }

  private emuToPx(emu: string | number): number {
    return Math.round(Number(emu) / 914400 * 96);
  }
}
