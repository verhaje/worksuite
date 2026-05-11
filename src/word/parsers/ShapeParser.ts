import { IElementParser, IParseContext, IDocumentElement, IStyleProperties, IThemeFillStyle, IThemeLineStyle } from '../interfaces';
import { ShapeElement, ParagraphElement, RunElement } from '../models';
import { mapOoxmlPresetShape } from '../../shared/shapes/ShapeGeometry';
import { NAMESPACES } from './namespaces';
import { RunParser } from './RunParser';
import { FieldCodeResolver } from './FieldCodeResolver';

export class ShapeParser implements IElementParser {
  protected currentThemeColorMap?: Map<string, string>;
  protected currentThemeFormatScheme?: IParseContext['themeFormatScheme'];
  private readonly runParser = new RunParser();
  private readonly fieldCodeResolver = new FieldCodeResolver();

  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    // Wordprocessing groups are handled by WordprocessingGroupParser — skip them here.
    if (node.getElementsByTagNameNS(NAMESPACES.wpg, 'wgp').length > 0) return false;
    return (
      node.getElementsByTagNameNS(NAMESPACES.wps, 'wsp').length > 0 ||
      node.getElementsByTagNameNS(NAMESPACES.a, 'sp').length > 0
    );
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    this.currentThemeColorMap = context.themeColorMap;
    this.currentThemeFormatScheme = context.themeFormatScheme;

    const shape =
      node.getElementsByTagNameNS(NAMESPACES.wps, 'wsp').item(0) ??
      node.getElementsByTagNameNS(NAMESPACES.a, 'sp').item(0);

    if (!shape) {
      return null;
    }

    const style: IStyleProperties = {};
    const { geometry, customPath, adjustValues } = this.extractGeometryInfo(shape);
    const arrowMeta = this.extractArrowMetadata(shape);

    this.extractSize(node, shape, style);
    this.extractSpacing(node, shape, style);
    this.extractFrame(shape, style, context);
    this.extractTextStyle(shape, style);

    const richText = this.extractShapeRichText(shape, context);
    const transform = this.extractTransform(shape);
    return new ShapeElement(
      richText,
      style,
      geometry,
      arrowMeta.hasArrowHead,
      arrowMeta.hasArrowTail,
      transform.rotation,
      transform.flipH,
      transform.flipV,
      arrowMeta.arrowHeadType,
      arrowMeta.arrowTailType,
      customPath,
      adjustValues,
    );
  }

  /**
   * Parse a single <wps:wsp> element that is a child of a wpg:wgp group.
   * Size is taken from the shape's own a:xfrm; left/top are set by the caller.
   */
  parseWsp(wsp: Element, context: IParseContext, extraStyle?: IStyleProperties): ShapeElement {
    this.currentThemeColorMap = context.themeColorMap;
    this.currentThemeFormatScheme = context.themeFormatScheme;

    const style: IStyleProperties = {};
    const { geometry, customPath, adjustValues } = this.extractGeometryInfo(wsp);
    const arrowMeta = this.extractArrowMetadata(wsp);

    // Size from the wsp's own xfrm (no outer drawing/anchor element)
    const xfrm =
      wsp.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0) ??
      wsp.getElementsByTagNameNS(NAMESPACES.wps, 'xfrm').item(0);
    const ext = xfrm?.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);
    if (ext) {
      const cx = ext.getAttribute('cx');
      const cy = ext.getAttribute('cy');
      if (cx) style.width = `${this.emuToPx(cx)}px`;
      if (cy) style.height = `${this.emuToPx(cy)}px`;
    }

    this.extractFrame(wsp, style, context);
    this.extractTextStyle(wsp, style);

    const richText = this.extractShapeRichText(wsp, context);
    const transform = this.extractTransform(wsp);
    const mergedStyle: IStyleProperties = extraStyle ? { ...style, ...extraStyle } : style;
    return new ShapeElement(
      richText,
      mergedStyle,
      geometry,
      arrowMeta.hasArrowHead,
      arrowMeta.hasArrowTail,
      transform.rotation,
      transform.flipH,
      transform.flipV,
      arrowMeta.arrowHeadType,
      arrowMeta.arrowTailType,
      customPath,
      adjustValues,
    );
  }

  private extractSize(node: Element, shape: Element, style: IStyleProperties): void {
    const extent = node.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (extent) {
      const cx = extent.getAttribute('cx');
      const cy = extent.getAttribute('cy');
      if (cx) style.width = `${this.emuToPx(cx)}px`;
      if (cy) style.height = `${this.emuToPx(cy)}px`;
      this.applyRelativeSize(node, style);
      return;
    }

    const xfrm =
      shape.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0) ??
      shape.getElementsByTagNameNS(NAMESPACES.wps, 'xfrm').item(0);
    const ext = xfrm?.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);
    if (!ext) {
      return;
    }

    const cx = ext.getAttribute('cx');
    const cy = ext.getAttribute('cy');
    if (cx) style.width = `${this.emuToPx(cx)}px`;
    if (cy) style.height = `${this.emuToPx(cy)}px`;

    this.applyRelativeSize(node, style);
  }

  private applyRelativeSize(node: Element, style: IStyleProperties): void {
    const sizeRelH = node.getElementsByTagNameNS(NAMESPACES.wp14, 'sizeRelH').item(0);
    const sizeRelV = node.getElementsByTagNameNS(NAMESPACES.wp14, 'sizeRelV').item(0);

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

  private extractSpacing(node: Element, shape: Element, style: IStyleProperties): void {
    const anchor = node.getElementsByTagNameNS(NAMESPACES.wp, 'anchor').item(0);
    if (anchor) {
      const distTop = anchor.getAttribute('distT');
      const distRight = anchor.getAttribute('distR');
      const distBottom = anchor.getAttribute('distB');
      const distLeft = anchor.getAttribute('distL');

      if (distTop) style.marginTop = `${this.emuToPx(distTop)}px`;
      if (distRight) style.marginRight = `${this.emuToPx(distRight)}px`;
      if (distBottom) style.marginBottom = `${this.emuToPx(distBottom)}px`;
      if (distLeft) style.marginLeft = `${this.emuToPx(distLeft)}px`;

      // Extract page-relative anchor position (wp:positionH/V with relativeFrom="page")
      const posH = this.getAnchorPositionElement(anchor, 'positionH');
      const posV = this.getAnchorPositionElement(anchor, 'positionV');
      const relH = posH?.getAttribute('relativeFrom');
      const relV = posV?.getAttribute('relativeFrom');

      if (relH === 'page' || relV === 'page') {
        style.position = 'absolute';
        style.isPageRelative = true;
        // behindDoc="0" → in front of document text (Word default for floating shapes)
        const behindDoc = anchor.getAttribute('behindDoc');
        style.zIndex = (behindDoc === '1') ? '-1' : '1';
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
            const a = align.textContent.trim();
            if (a === 'right') style.right = '0';
            else if (a === 'center') {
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
            const a = align.textContent.trim();
            if (a === 'bottom') style.bottom = '0';
            else if (a === 'center') {
              style.top = '50%';
              style.transform = (style.transform ?? '') + ' translateY(-50%)';
            }
            else style.top = '0';
          }
        }
      }
    }

    const bodyPr =
      shape.getElementsByTagNameNS(NAMESPACES.a, 'bodyPr').item(0) ??
      shape.getElementsByTagNameNS(NAMESPACES.wps, 'bodyPr').item(0);
    if (!bodyPr) {
      return;
    }

    const lIns = bodyPr.getAttribute('lIns');
    const tIns = bodyPr.getAttribute('tIns');
    const rIns = bodyPr.getAttribute('rIns');
    const bIns = bodyPr.getAttribute('bIns');

    if (lIns) style.paddingLeft = `${this.emuToPx(lIns)}px`;
    if (tIns) style.paddingTop = `${this.emuToPx(tIns)}px`;
    if (rIns) style.paddingRight = `${this.emuToPx(rIns)}px`;
    if (bIns) style.paddingBottom = `${this.emuToPx(bIns)}px`;

    const verticalAnchor = bodyPr.getAttribute('anchor');
    if (verticalAnchor) {
      style.verticalAlign = this.mapVerticalAlign(verticalAnchor);
    }
  }

  /**
   * Gets a wp:positionH or wp:positionV element from an anchor, preferring
   * elements NOT inside mc:Choice (AlternateContent) to use the fallback version.
   */
  protected getAnchorPositionElement(anchor: Element, localName: string): Element | null {
    const all = Array.from(anchor.getElementsByTagNameNS(NAMESPACES.wp, localName));
    const notInChoice = all.filter(el => !this.isInsideMcChoice(el));
    return notInChoice[0] ?? all[0] ?? null;
  }

  protected isInsideMcChoice(el: Element): boolean {
    let parent = el.parentElement;
    while (parent) {
      if (parent.localName === 'Choice' && parent.namespaceURI === NAMESPACES.mc) {
        return true;
      }
      parent = parent.parentElement;
    }
    return false;
  }

  private extractFrame(shape: Element, style: IStyleProperties, context?: IParseContext): void {
    const shapeProps =
      shape.getElementsByTagNameNS(NAMESPACES.wps, 'spPr').item(0) ??
      shape.getElementsByTagNameNS(NAMESPACES.a, 'spPr').item(0);

    if (!shapeProps) {
      return;
    }

    let hasFill = false;
    // Only check for noFill as a DIRECT child of shapeProps — getElementsByTagNameNS
    // would also find <a:noFill> inside <a:ln> (line/stroke properties), which must
    // not be interpreted as "shape fill is transparent".
    const noFill = this.findDirectDrawingChild(shapeProps, 'noFill');
    if (noFill) {
      style.backgroundColor = 'transparent';
      hasFill = true;
    } else {
      const gradientFill = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'gradFill').item(0);
      const gradient = gradientFill ? this.extractGradient(gradientFill) : null;
      if (gradient) {
        style.gradientStartColor = gradient.startColor;
        style.gradientEndColor = gradient.endColor;
        style.gradientAngle = `${gradient.angle}`;
        hasFill = true;
      }

      const fill = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'solidFill').item(0);
      const fillColor = fill ? this.extractColor(fill) : null;
      if (fillColor && !gradient) {
        style.backgroundColor = fillColor;
        hasFill = true;
      }

      // Image fill (a:blipFill)
      if (!hasFill) {
        const blipFill = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'blipFill').item(0);
        const blip = blipFill?.getElementsByTagNameNS(NAMESPACES.a, 'blip').item(0);
        const embedId = blip?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
        if (embedId && context?.imageMap) {
          const imageData = context.imageMap.get(embedId);
          if (imageData) {
            style.backgroundImage = imageData;
            hasFill = true;
          }
        }
      }
    }

    const line = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'ln').item(0);
    let hasLine = false;
    if (line) {
      const lineNoFill = line.getElementsByTagNameNS(NAMESPACES.a, 'noFill').item(0);
      if (lineNoFill) {
        style.borderStyle = 'none';
        hasLine = true;
      } else {
        const width = line.getAttribute('w');
        const borderColor = this.extractColor(line.getElementsByTagNameNS(NAMESPACES.a, 'solidFill').item(0) ?? line) ?? '#000000';
        const borderWidth = width ? Math.max(0.25, this.emuToPx(width)) : 1;
        const borderDash = this.extractBorderDashPreset(line);
        const borderStyle = this.extractBorderStyle(line);
        const border = `${borderWidth}px ${borderStyle} ${borderColor}`;

        style.borderTop = border;
        style.borderRight = border;
        style.borderBottom = border;
        style.borderLeft = border;
        style.borderDash = borderDash;
        hasLine = true;
      }
    }

    let hasShadow = false;
    const directShadow = this.extractShadowStyle(shapeProps);
    if (directShadow) {
      Object.assign(style, directShadow);
      hasShadow = true;
    }

    const styleRef = this.findDirectDrawingChild(shapeProps, 'style');
    if (styleRef) {
      if (!hasFill) {
        this.applyThemeFillReference(styleRef, style);
      }
      if (!hasLine) {
        this.applyThemeLineReference(styleRef, style);
      }
      if (!hasShadow) {
        this.applyThemeEffectReference(styleRef, style);
      }
    }
  }

  private applyThemeFillReference(styleRef: Element, style: IStyleProperties): void {
    const fillRef = this.findDirectDrawingChild(styleRef, 'fillRef');
    if (!fillRef) {
      return;
    }

    const referencedFill = this.resolveReferencedFillStyle(fillRef);
    if (!referencedFill) {
      return;
    }

    if (referencedFill.type === 'none') {
      style.backgroundColor = 'transparent';
      return;
    }

    if (referencedFill.type === 'solid' && referencedFill.color) {
      style.backgroundColor = referencedFill.color;
      return;
    }

    if (referencedFill.type === 'gradient' && referencedFill.gradientStartColor && referencedFill.gradientEndColor) {
      style.gradientStartColor = referencedFill.gradientStartColor;
      style.gradientEndColor = referencedFill.gradientEndColor;
      style.gradientAngle = `${referencedFill.gradientAngle ?? 0}`;
    }
  }

  private applyThemeLineReference(styleRef: Element, style: IStyleProperties): void {
    const lineRef = this.findDirectDrawingChild(styleRef, 'lnRef');
    if (!lineRef) {
      return;
    }

    const referencedLine = this.resolveReferencedLineStyle(lineRef);
    if (!referencedLine) {
      return;
    }

    const border = `${referencedLine.widthPx ?? 1}px ${referencedLine.borderStyle ?? 'solid'} ${referencedLine.color ?? '#000000'}`;
    style.borderTop = border;
    style.borderRight = border;
    style.borderBottom = border;
    style.borderLeft = border;
    style.borderDash = referencedLine.dashPreset ?? 'solid';
  }

  private applyThemeEffectReference(styleRef: Element, style: IStyleProperties): void {
    const effectRef = this.findDirectDrawingChild(styleRef, 'effectRef');
    if (!effectRef) {
      return;
    }

    const idx = Number.parseInt(effectRef.getAttribute('idx') ?? '', 10);
    const referencedEffect = Number.isFinite(idx)
      ? this.currentThemeFormatScheme?.effectStyles[idx - 1]
      : undefined;
    if (!referencedEffect) {
      return;
    }

    const overrideColor = this.extractColor(effectRef);
    if (overrideColor) {
      style.shadowColor = overrideColor;
    } else if (referencedEffect.shadowColor) {
      style.shadowColor = referencedEffect.shadowColor;
    }

    if (referencedEffect.shadowOpacity !== undefined) style.shadowOpacity = `${referencedEffect.shadowOpacity}`;
    if (referencedEffect.shadowOffsetX !== undefined) style.shadowOffsetX = `${referencedEffect.shadowOffsetX}px`;
    if (referencedEffect.shadowOffsetY !== undefined) style.shadowOffsetY = `${referencedEffect.shadowOffsetY}px`;
    if (referencedEffect.shadowBlurPx !== undefined) style.shadowBlur = `${referencedEffect.shadowBlurPx}px`;
  }

  private resolveReferencedFillStyle(fillRef: Element): IThemeFillStyle | null {
    const idx = Number.parseInt(fillRef.getAttribute('idx') ?? '', 10);
    const fromScheme = Number.isFinite(idx)
      ? this.currentThemeFormatScheme?.fillStyles[idx - 1]
      : undefined;
    if (!fromScheme) {
      return null;
    }

    const overrideColor = this.extractColor(fillRef);
    if (!overrideColor) {
      return fromScheme;
    }

    if (fromScheme.type === 'gradient') {
      return {
        ...fromScheme,
        gradientStartColor: overrideColor,
      };
    }

    return {
      ...fromScheme,
      color: overrideColor,
    };
  }

  private resolveReferencedLineStyle(lineRef: Element): IThemeLineStyle | null {
    const idx = Number.parseInt(lineRef.getAttribute('idx') ?? '', 10);
    const fromScheme = Number.isFinite(idx)
      ? this.currentThemeFormatScheme?.lineStyles[idx - 1]
      : undefined;
    if (!fromScheme) {
      return null;
    }

    const overrideColor = this.extractColor(lineRef);
    if (!overrideColor) {
      return fromScheme;
    }

    return {
      ...fromScheme,
      color: overrideColor,
    };
  }

  private findDirectDrawingChild(parent: Element, localName: string): Element | null {
    for (const child of Array.from(parent.childNodes)) {
      if (child instanceof Element && child.namespaceURI === NAMESPACES.a && child.localName === localName) {
        return child;
      }
    }
    return null;
  }

  private extractTransform(shape: Element): { rotation: number; flipH: boolean; flipV: boolean } {
    const xfrm =
      shape.getElementsByTagNameNS(NAMESPACES.a, 'xfrm').item(0) ??
      shape.getElementsByTagNameNS(NAMESPACES.wps, 'xfrm').item(0);
    if (!xfrm) return { rotation: 0, flipH: false, flipV: false };
    const rot = xfrm.getAttribute('rot');
    const flipH = xfrm.getAttribute('flipH') === '1' || xfrm.getAttribute('flipH') === 'true';
    const flipV = xfrm.getAttribute('flipV') === '1' || xfrm.getAttribute('flipV') === 'true';
    const rotation = rot ? Math.round(Number.parseInt(rot, 10) / 60000) : 0;
    return { rotation, flipH, flipV };
  }

  private extractGeometryInfo(shape: Element): { geometry: string; customPath: string | null; adjustValues: Record<string, number> } {
    const spPr =
      shape.getElementsByTagNameNS(NAMESPACES.wps, 'spPr').item(0) ??
      shape.getElementsByTagNameNS(NAMESPACES.a, 'spPr').item(0);

    // ---- Custom geometry (a:custGeom) ----
    const custGeom = spPr?.getElementsByTagNameNS(NAMESPACES.a, 'custGeom').item(0);
    if (custGeom) {
      const customPath = this.extractCustomPath(custGeom);
      return { geometry: 'custom', customPath, adjustValues: {} };
    }

    // ---- Preset geometry (a:prstGeom) ----
    const prstGeom = shape.getElementsByTagNameNS(NAMESPACES.a, 'prstGeom').item(0);
    const prst = prstGeom?.getAttribute('prst') ?? 'rect';
    const adjustValues = this.extractAdjustValues(prstGeom);
    return { geometry: mapOoxmlPresetShape(prst), customPath: null, adjustValues };
  }

  /**
   * Converts an OOXML <a:custGeom> pathLst into an SVG path `d` string.
   * Handles moveTo, lnTo, cubicBezTo, quadBezTo, arcTo, and close elements.
   */
  private extractCustomPath(custGeom: Element): string | null {
    const pathList = custGeom.getElementsByTagNameNS(NAMESPACES.a, 'pathLst').item(0);
    if (!pathList) return null;

    const pathEl = pathList.getElementsByTagNameNS(NAMESPACES.a, 'path').item(0);
    if (!pathEl) return null;

    const pathW = Number(pathEl.getAttribute('w') || '1');
    const pathH = Number(pathEl.getAttribute('h') || '1');
    if (pathW <= 0 || pathH <= 0) return null;

    const segments: string[] = [];
    for (const child of Array.from(pathEl.childNodes)) {
      if (!(child instanceof Element) || child.namespaceURI !== NAMESPACES.a) continue;

      const pts = Array.from(child.getElementsByTagNameNS(NAMESPACES.a, 'pt'));
      switch (child.localName) {
        case 'moveTo': {
          const pt = pts[0];
          if (pt) {
            const x = (Number(pt.getAttribute('x') || '0') / pathW).toFixed(6);
            const y = (Number(pt.getAttribute('y') || '0') / pathH).toFixed(6);
            segments.push(`M ${x} ${y}`);
          }
          break;
        }
        case 'lnTo': {
          const pt = pts[0];
          if (pt) {
            const x = (Number(pt.getAttribute('x') || '0') / pathW).toFixed(6);
            const y = (Number(pt.getAttribute('y') || '0') / pathH).toFixed(6);
            segments.push(`L ${x} ${y}`);
          }
          break;
        }
        case 'cubicBezTo': {
          if (pts.length >= 3) {
            const coords = pts.map(pt => {
              const x = (Number(pt.getAttribute('x') || '0') / pathW).toFixed(6);
              const y = (Number(pt.getAttribute('y') || '0') / pathH).toFixed(6);
              return `${x} ${y}`;
            });
            segments.push(`C ${coords.join(' ')}`);
          }
          break;
        }
        case 'quadBezTo': {
          if (pts.length >= 2) {
            const coords = pts.map(pt => {
              const x = (Number(pt.getAttribute('x') || '0') / pathW).toFixed(6);
              const y = (Number(pt.getAttribute('y') || '0') / pathH).toFixed(6);
              return `${x} ${y}`;
            });
            segments.push(`Q ${coords.join(' ')}`);
          }
          break;
        }
        case 'close':
          segments.push('Z');
          break;
      }
    }

    return segments.length > 0 ? segments.join(' ') : null;
  }

  /** Extracts adjust values (a:gd elements inside a:avLst). */
  private extractAdjustValues(prstGeom: Element | null): Record<string, number> {
    if (!prstGeom) return {};
    const avLst = prstGeom.getElementsByTagNameNS(NAMESPACES.a, 'avLst').item(0);
    if (!avLst) return {};
    const result: Record<string, number> = {};
    const guides = Array.from(avLst.getElementsByTagNameNS(NAMESPACES.a, 'gd'));
    for (const gd of guides) {
      const name = gd.getAttribute('name');
      const fmla = gd.getAttribute('fmla');
      if (name && fmla) {
        const match = fmla.match(/val\s+(\d+)/);
        if (match) {
          result[name] = Number(match[1]);
        }
      }
    }
    return result;
  }

  private extractArrowMetadata(shape: Element): { hasArrowHead: boolean; hasArrowTail: boolean; arrowHeadType: string | null; arrowTailType: string | null } {
    const line = shape
      .getElementsByTagNameNS(NAMESPACES.wps, 'spPr')
      .item(0)
      ?.getElementsByTagNameNS(NAMESPACES.a, 'ln')
      .item(0)
      ?? shape
        .getElementsByTagNameNS(NAMESPACES.a, 'spPr')
        .item(0)
        ?.getElementsByTagNameNS(NAMESPACES.a, 'ln')
        .item(0);

    const rawHeadType = line?.getElementsByTagNameNS(NAMESPACES.a, 'headEnd').item(0)?.getAttribute('type');
    const rawTailType = line?.getElementsByTagNameNS(NAMESPACES.a, 'tailEnd').item(0)?.getAttribute('type');
    const headType = rawHeadType && rawHeadType !== 'none' ? rawHeadType : null;
    const tailType = rawTailType && rawTailType !== 'none' ? rawTailType : null;

    return {
      hasArrowHead: !!headType,
      hasArrowTail: !!tailType,
      arrowHeadType: headType,
      arrowTailType: tailType,
    };
  }

  private extractGradient(gradFill: Element): { startColor: string; endColor: string; angle: number } | null {
    const gradientStops = Array.from(gradFill.getElementsByTagNameNS(NAMESPACES.a, 'gs'));
    if (gradientStops.length < 2) {
      return null;
    }

    const sortedStops = gradientStops
      .map((stop) => ({
        stop,
        position: Number.parseInt(stop.getAttribute('pos') ?? '0', 10),
      }))
      .sort((a, b) => a.position - b.position);

    const startColor = this.extractColor(sortedStops[0].stop);
    const endColor = this.extractColor(sortedStops[sortedStops.length - 1].stop);
    if (!startColor || !endColor) {
      return null;
    }

    const linear = gradFill.getElementsByTagNameNS(NAMESPACES.a, 'lin').item(0);
    const angleUnits = Number.parseInt(linear?.getAttribute('ang') ?? '0', 10);
    const angle = Number.isFinite(angleUnits) ? Math.round(angleUnits / 60000) : 0;

    return {
      startColor,
      endColor,
      angle,
    };
  }

  private extractColor(node: Element): string | null {
    const colorNode = node.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)
      ?? node.getElementsByTagNameNS(NAMESPACES.a, 'schemeClr').item(0)
      ?? node.getElementsByTagNameNS(NAMESPACES.a, 'prstClr').item(0);
    return colorNode ? this.resolveColorNode(colorNode) : null;
  }

  private resolveColorNode(colorNode: Element): string | null {
    let baseHex: string | null = null;

    if (colorNode.localName === 'srgbClr') {
      const srgb = colorNode.getAttribute('val');
      if (srgb) {
        baseHex = srgb;
      }
    } else if (colorNode.localName === 'schemeClr') {
      const scheme = colorNode.getAttribute('val');
      if (scheme) {
        const themed = this.currentThemeColorMap?.get(scheme);
        if (themed) {
          baseHex = themed;
        } else {
          const schemeMap: Record<string, string> = {
            bg1: '#FFFFFF',
            tx1: '#000000',
            bg2: '#EEECE1',
            tx2: '#1F497D',
            accent1: '#4F81BD',
            accent2: '#C0504D',
            accent3: '#9BBB59',
            accent4: '#8064A2',
            accent5: '#4BACC6',
            accent6: '#F79646',
          };
          baseHex = schemeMap[scheme] ?? null;
        }
      }
    } else if (colorNode.localName === 'prstClr') {
      const preset = colorNode.getAttribute('val')?.toLowerCase();
      const presetMap: Record<string, string> = {
        black: '#000000',
        white: '#FFFFFF',
        red: '#FF0000',
        green: '#008000',
        blue: '#0000FF',
        yellow: '#FFFF00',
        cyan: '#00FFFF',
        magenta: '#FF00FF',
        gray: '#808080',
        ltgray: '#D3D3D3',
        dkgray: '#A9A9A9',
      };
      if (preset) {
        baseHex = presetMap[preset] ?? null;
      }
    }

    return this.applyColorTransforms(baseHex, colorNode);
  }

  private applyColorTransforms(baseHex: string | null, colorNode: Element): string | null {
    const rgb = this.hexToRgb(baseHex);
    if (!rgb) {
      return baseHex;
    }

    let alpha = 1;

    for (const child of Array.from(colorNode.childNodes)) {
      if (!(child instanceof Element) || child.namespaceURI !== NAMESPACES.a) {
        continue;
      }

      const value = Number.parseInt(child.getAttribute('val') ?? '', 10);
      if (!Number.isFinite(value)) {
        continue;
      }

      if (child.localName === 'tint') {
        const factor = value / 100000;
        rgb.r = Math.round(rgb.r + (255 - rgb.r) * factor);
        rgb.g = Math.round(rgb.g + (255 - rgb.g) * factor);
        rgb.b = Math.round(rgb.b + (255 - rgb.b) * factor);
      } else if (child.localName === 'shade') {
        const factor = value / 100000;
        rgb.r = Math.round(rgb.r * factor);
        rgb.g = Math.round(rgb.g * factor);
        rgb.b = Math.round(rgb.b * factor);
      } else if (child.localName === 'lumMod') {
        const factor = value / 100000;
        rgb.r = Math.round(rgb.r * factor);
        rgb.g = Math.round(rgb.g * factor);
        rgb.b = Math.round(rgb.b * factor);
      } else if (child.localName === 'lumOff') {
        const offset = Math.round((255 * value) / 100000);
        rgb.r += offset;
        rgb.g += offset;
        rgb.b += offset;
      } else if (child.localName === 'alpha') {
        alpha = value / 100000;
      }

      rgb.r = this.clampChannel(rgb.r);
      rgb.g = this.clampChannel(rgb.g);
      rgb.b = this.clampChannel(rgb.b);
    }

    if (alpha < 1) {
      return `rgba(${rgb.r}, ${rgb.g}, ${rgb.b}, ${alpha.toFixed(3)})`;
    }

    return this.rgbToHex(rgb.r, rgb.g, rgb.b);
  }

  private hexToRgb(hexColor: string | null): { r: number; g: number; b: number } | null {
    if (!hexColor) {
      return null;
    }

    const normalized = hexColor.replace('#', '').trim();
    if (!/^[0-9a-fA-F]{6}$/.test(normalized)) {
      return null;
    }

    return {
      r: Number.parseInt(normalized.slice(0, 2), 16),
      g: Number.parseInt(normalized.slice(2, 4), 16),
      b: Number.parseInt(normalized.slice(4, 6), 16),
    };
  }

  private rgbToHex(r: number, g: number, b: number): string {
    return `#${this.channelToHex(r)}${this.channelToHex(g)}${this.channelToHex(b)}`;
  }

  private channelToHex(value: number): string {
    return this.clampChannel(value).toString(16).padStart(2, '0').toUpperCase();
  }

  private clampChannel(value: number): number {
    return Math.min(255, Math.max(0, Math.round(value)));
  }

  private extractBorderStyle(line: Element): 'solid' | 'dashed' | 'dotted' | 'double' {
    const cmpd = line.getAttribute('cmpd');
    if (cmpd === 'dbl') {
      return 'double';
    }

    const dash = line.getElementsByTagNameNS(NAMESPACES.a, 'prstDash').item(0)?.getAttribute('val');
    if (!dash || dash === 'solid') {
      return 'solid';
    }

    if (dash.toLowerCase().includes('dot')) {
      return 'dotted';
    }

    return 'dashed';
  }

  private extractBorderDashPreset(line: Element): string {
    return line.getElementsByTagNameNS(NAMESPACES.a, 'prstDash').item(0)?.getAttribute('val') ?? 'solid';
  }

  private extractShadowStyle(shapeProps: Element): IStyleProperties | null {
    const effectProps = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'effectLst').item(0)
      ?? shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'effectDag').item(0);
    const shadow = effectProps?.getElementsByTagNameNS(NAMESPACES.a, 'outerShdw').item(0);
    if (!shadow) {
      return null;
    }

    const style: IStyleProperties = {};
    const shadowColor = this.extractColor(shadow);
    if (shadowColor) {
      const rgbaMatch = shadowColor.match(/^rgba\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d*\.?\d+)\s*\)$/i);
      if (rgbaMatch) {
        style.shadowColor = this.rgbToHex(
          Number.parseInt(rgbaMatch[1], 10),
          Number.parseInt(rgbaMatch[2], 10),
          Number.parseInt(rgbaMatch[3], 10),
        );

        const rgbaAlpha = Number.parseFloat(rgbaMatch[4]);
        if (Number.isFinite(rgbaAlpha)) {
          style.shadowOpacity = `${Math.max(0, Math.min(1, rgbaAlpha))}`;
        }
      } else {
        style.shadowColor = shadowColor;
      }
    }

    const alphaValue = shadow.getElementsByTagNameNS(NAMESPACES.a, 'alpha').item(0)?.getAttribute('val');
    const parsedAlpha = alphaValue ? Number.parseInt(alphaValue, 10) : NaN;
    if (Number.isFinite(parsedAlpha)) {
      style.shadowOpacity = `${Math.max(0, Math.min(1, parsedAlpha / 100000))}`;
    }

    const distanceEmu = Number.parseInt(shadow.getAttribute('dist') ?? '0', 10);
    const directionUnits = Number.parseInt(shadow.getAttribute('dir') ?? '0', 10);
    const blurEmu = Number.parseInt(shadow.getAttribute('blurRad') ?? '0', 10);
    const distancePx = Number.isFinite(distanceEmu) ? Math.round(distanceEmu / 9525) : 0;
    const direction = Number.isFinite(directionUnits) ? (directionUnits / 60000) * (Math.PI / 180) : 0;

    style.shadowOffsetX = `${Math.round(distancePx * Math.cos(direction))}px`;
    style.shadowOffsetY = `${Math.round(distancePx * Math.sin(direction))}px`;
    style.shadowBlur = `${Number.isFinite(blurEmu) ? Math.round(blurEmu / 9525) : 0}px`;
    return style;
  }

  private extractTextStyle(shape: Element, style: IStyleProperties): void {
    const firstParagraph = shape.getElementsByTagNameNS(NAMESPACES.a, 'p').item(0);
    if (firstParagraph) {
      const pPr = firstParagraph.getElementsByTagNameNS(NAMESPACES.a, 'pPr').item(0);
      const paragraphAlign = pPr?.getAttribute('algn');
      if (paragraphAlign) {
        style.textAlign = this.mapTextAlign(paragraphAlign);
      }
    }

    const runProperties = shape.getElementsByTagNameNS(NAMESPACES.a, 'rPr').item(0)
      ?? shape.getElementsByTagNameNS(NAMESPACES.a, 'endParaRPr').item(0);
    if (!runProperties) {
      return;
    }

    const size = runProperties.getAttribute('sz');
    if (size) {
      const points = Number.parseInt(size, 10) / 100;
      if (Number.isFinite(points) && points > 0) {
        style.fontSize = `${points}pt`;
      }
    }

    const color = this.extractColor(runProperties);
    if (color) {
      style.color = color;
    }

    const latin = runProperties.getElementsByTagNameNS(NAMESPACES.a, 'latin').item(0)?.getAttribute('typeface');
    if (latin) {
      style.fontFamily = latin;
    }

    const bold = runProperties.getAttribute('b');
    if (bold === '1' || bold === 'true') {
      style.fontWeight = '700';
    }

    const italic = runProperties.getAttribute('i');
    if (italic === '1' || italic === 'true') {
      style.fontStyle = 'italic';
    }

    const underline = runProperties.getAttribute('u');
    if (underline && underline !== 'none') {
      style.textDecoration = 'underline';
    }
  }

  private mapTextAlign(value: string): 'left' | 'center' | 'right' | 'justify' {
    switch (value.toLowerCase()) {
      case 'ctr':
      case 'center':
        return 'center';
      case 'r':
      case 'right':
        return 'right';
      case 'just':
      case 'dist':
      case 'thaiDist':
      case 'justify':
        return 'justify';
      case 'l':
      case 'left':
      default:
        return 'left';
    }
  }

  private mapVerticalAlign(value: string): 'top' | 'middle' | 'bottom' {
    switch (value.toLowerCase()) {
      case 'b':
      case 'bottom':
        return 'bottom';
      case 'ctr':
      case 'center':
      case 'just':
      case 'dist':
        return 'middle';
      case 't':
      case 'top':
      default:
        return 'top';
    }
  }

  /**
   * Parses DrawingML paragraphs inside a shape body into Word model elements,
   * preserving per-run text formatting (bold, italic, color, font size, etc.).
   */
  private extractShapeRichText(shape: Element, context: IParseContext): IDocumentElement[] {
    const txBody = shape.getElementsByTagNameNS(NAMESPACES.a, 'txBody').item(0);
    const txbxContent = shape.getElementsByTagNameNS(NAMESPACES.w, 'txbxContent').item(0);
    const textContainer = txBody ?? txbxContent;
    if (!textContainer) return [];

    const result: IDocumentElement[] = [];
    const paragraphs = Array.from(textContainer.getElementsByTagNameNS(NAMESPACES.a, 'p'));

    for (const para of paragraphs) {
      const paraStyle = this.extractDrawingMLParagraphStyle(para);
      const runs = this.extractDrawingMLRuns(para);
      result.push(new ParagraphElement(runs, paraStyle));
    }

    // Some documents put text directly in a:t without explicit a:p wrappers.
    if (result.length === 0) {
      const tNodes = Array.from(textContainer.getElementsByTagNameNS(NAMESPACES.a, 't'));
      if (tNodes.length > 0) {
        const runs = tNodes
          .map((t) => t.textContent ?? '')
          .filter((t) => t.length > 0)
          .map((t) => new RunElement(t, {}));
        if (runs.length > 0) {
          result.push(new ParagraphElement(runs, {}));
        }
      }
    }

    // Wordprocessing text boxes often embed w:p/w:r/w:t inside w:txbxContent.
    if (result.length === 0) {
      const wordParagraphs = Array.from(textContainer.getElementsByTagNameNS(NAMESPACES.w, 'p'));
      for (const para of wordParagraphs) {
        const runs = this.extractWordprocessingRuns(para, context);
        if (runs.length > 0) {
          result.push(new ParagraphElement(runs, this.extractWordprocessingParagraphStyle(para)));
        }
      }
    }

    return result;
  }

  private extractWordprocessingRuns(paragraph: Element, context: IParseContext): IDocumentElement[] {
    const runs: IDocumentElement[] = [];

    for (const child of Array.from(paragraph.childNodes)) {
      if (!(child instanceof Element)) {
        continue;
      }

      if (child.localName === 'r' && child.namespaceURI === NAMESPACES.w) {
        const parsedRun = this.runParser.parse(child, context);
        if (parsedRun) {
          runs.push(parsedRun);
        }
        continue;
      }

      if (
        (child.localName === 'hyperlink' || child.localName === 'fldSimple')
        && child.namespaceURI === NAMESPACES.w
      ) {
        for (const parser of context.elementParsers) {
          if (parser.canParse(child)) {
            const parsed = parser.parse(child, context);
            if (parsed) {
              runs.push(parsed);
            }
            break;
          }
        }
      }
    }

    return this.fieldCodeResolver.resolve(runs);
  }

  private extractWordprocessingParagraphStyle(paragraph: Element): IStyleProperties {
    const style: IStyleProperties = {};
    const pPr = paragraph.getElementsByTagNameNS(NAMESPACES.w, 'pPr').item(0);
    if (!pPr) {
      return style;
    }

    const jc = pPr.getElementsByTagNameNS(NAMESPACES.w, 'jc').item(0)?.getAttribute('val')?.toLowerCase();
    if (jc) {
      if (jc === 'center') {
        style.textAlign = 'center';
      } else if (jc === 'right' || jc === 'end') {
        style.textAlign = 'right';
      } else if (jc === 'both' || jc === 'distribute' || jc === 'thaiDistribute' || jc === 'justify') {
        style.textAlign = 'justify';
      } else {
        style.textAlign = 'left';
      }
    }

    return style;
  }

  private extractDrawingMLParagraphStyle(para: Element): IStyleProperties {
    const style: IStyleProperties = {};
    const pPr = para.getElementsByTagNameNS(NAMESPACES.a, 'pPr').item(0);
    if (!pPr) return style;

    const algn = pPr.getAttribute('algn');
    if (algn) style.textAlign = this.mapTextAlign(algn);

    const spcBef = pPr.getElementsByTagNameNS(NAMESPACES.a, 'spcBef').item(0);
    const spcAft = pPr.getElementsByTagNameNS(NAMESPACES.a, 'spcAft').item(0);
    const spcBefPts = spcBef?.getElementsByTagNameNS(NAMESPACES.a, 'spcPts').item(0);
    const spcAftPts = spcAft?.getElementsByTagNameNS(NAMESPACES.a, 'spcPts').item(0);
    if (spcBefPts?.getAttribute('val')) {
      style.marginTop = `${Number.parseInt(spcBefPts.getAttribute('val')!, 10) / 100}pt`;
    }
    if (spcAftPts?.getAttribute('val')) {
      style.marginBottom = `${Number.parseInt(spcAftPts.getAttribute('val')!, 10) / 100}pt`;
    }

    const lnSpc = pPr.getElementsByTagNameNS(NAMESPACES.a, 'lnSpc').item(0);
    const lnSpcPct = lnSpc?.getElementsByTagNameNS(NAMESPACES.a, 'spcPct').item(0);
    if (lnSpcPct?.getAttribute('val')) {
      style.lineHeight = `${Number.parseInt(lnSpcPct.getAttribute('val')!, 10) / 100000}`;
    }

    return style;
  }

  private extractDrawingMLRuns(para: Element): IDocumentElement[] {
    const runs: IDocumentElement[] = [];

    // Collect the paragraph-level default run properties for inheritance
    const pPr = para.getElementsByTagNameNS(NAMESPACES.a, 'pPr').item(0);
    const defRPr = pPr?.getElementsByTagNameNS(NAMESPACES.a, 'defRPr').item(0) ?? null;

    for (const child of Array.from(para.childNodes)) {
      if (!(child instanceof Element)) continue;

      if (child.localName === 'r' && child.namespaceURI === NAMESPACES.a) {
        const tEl = child.getElementsByTagNameNS(NAMESPACES.a, 't').item(0);
        const text = tEl?.textContent ?? '';
        const rPr = child.getElementsByTagNameNS(NAMESPACES.a, 'rPr').item(0) ?? null;
        const style = this.extractDrawingMLRunStyle(rPr, defRPr);
        runs.push(new RunElement(text, style));
      } else if (child.localName === 'br' && child.namespaceURI === NAMESPACES.a) {
        // Line break inside a shape paragraph
        runs.push(new RunElement('\n', {}));
      }
    }

    return runs;
  }

  private extractDrawingMLRunStyle(rPr: Element | null, defRPr: Element | null = null): IStyleProperties {
    const style: IStyleProperties = {};
    // Resolve in order: direct rPr overrides defRPr
    const sources = [defRPr, rPr].filter((s): s is Element => s !== null);

    for (const src of sources) {
      const sz = src.getAttribute('sz');
      if (sz) {
        const pts = Number.parseInt(sz, 10) / 100;
        if (Number.isFinite(pts) && pts > 0) style.fontSize = `${pts}pt`;
      }

      const color = this.extractColor(src);
      if (color) style.color = color;

      const latin = src.getElementsByTagNameNS(NAMESPACES.a, 'latin').item(0)?.getAttribute('typeface');
      if (latin && !latin.startsWith('+')) style.fontFamily = latin;

      const b = src.getAttribute('b');
      if (b === '1' || b === 'true') style.fontWeight = '700';
      else if (b === '0' || b === 'false') style.fontWeight = 'normal';

      const i = src.getAttribute('i');
      if (i === '1' || i === 'true') style.fontStyle = 'italic';
      else if (i === '0' || i === 'false') style.fontStyle = 'normal';

      const u = src.getAttribute('u');
      if (u && u !== 'none') style.textDecoration = 'underline';
      else if (u === 'none') style.textDecoration = 'none';

      const strike = src.getAttribute('strike');
      if (strike && strike !== 'noStrike') {
        style.textDecoration = style.textDecoration ? `${style.textDecoration} line-through` : 'line-through';
      }
    }

    return style;
  }

  protected emuToPx(value: string): number {
    return Math.max(0, Math.round(Number.parseInt(value, 10) / 9525));
  }
}