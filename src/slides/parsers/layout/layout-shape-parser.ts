import type {
  ShapeFill, Shadow, CustomGeometry, TextContent, TextInsetsEMU, ShapeBase, TextAutoFitMode,
} from '../../types';
import type { BackgroundExtractor } from '../background-extractor';
import type { ThemeExtractor } from '../theme-extractor';
import type { LayoutTextStyleParser } from './layout-text-style-parser';

export interface LayoutShape {
  type: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fill: ShapeFill;
  stroke: string | null;
  strokeWidth: number;
  strokeDash?: ShapeBase['strokeDash'];
  rotation: number;
  text: TextContent | null;
  isPlaceholder: boolean;
  placeholderType: string | null;
  placeholderIdx: string | null;
  fromLayout: true;
  shadow: Shadow | null;
  cornerRadius: number | null;
  customGeometry: CustomGeometry | null;
  shapeId: number | null;
  _hasExplicitTransform?: boolean;
  _treeOrder?: number;
  _groupIsBackground?: boolean;
  textVAlign?: 'top' | 'middle' | 'bottom';
  textWrap?: boolean;
  textAutoFit?: TextAutoFitMode;
  textInsetsEMU?: TextInsetsEMU;
  textVertical?: string;
  textColumns?: number;
  textColumnSpacingEMU?: number;
  textBodyRotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  arrowHead?: string;
  arrowTail?: string;
  src?: string | null;
  startCxn?: { shapeId: number; idx: number } | null;
  endCxn?: { shapeId: number; idx: number } | null;
  zIndex?: number;
}

export class LayoutShapeParser {
  static SLIDE_WIDTH_EMU = 9144000;
  static SLIDE_HEIGHT_EMU = 5143500;

  private backgroundExtractor: BackgroundExtractor;
  private themeExtractor: ThemeExtractor;
  private images: Record<string, string>;

  constructor(
    backgroundExtractor: BackgroundExtractor,
    themeExtractor: ThemeExtractor,
    images: Record<string, string>,
  ) {
    this.backgroundExtractor = backgroundExtractor;
    this.themeExtractor = themeExtractor;
    this.images = images;
  }

  private resolveRelationshipImage(rels: Element[], relId: string | null): string | null {
    if (!relId) return null;
    const rel = rels.find(r => r.getAttribute('Id') === relId);
    if (!rel) return null;

    const rawTarget = rel.getAttribute('Target') ?? '';
    const normalized = rawTarget
      .replace(/\\/g, '/')
      .split('?')[0]
      .split('#')[0]
      .trim();

    const decoded = (() => {
      try {
        return decodeURIComponent(normalized);
      } catch {
        return normalized;
      }
    })();

    const imageName = decoded.split('/').pop() ?? '';
    return this.images[imageName] ?? null;
  }

  parseLayoutShape(
    sp: Element,
    rels: Element[],
    textStyleParser: LayoutTextStyleParser | null = null,
  ): LayoutShape {
    const cNvPr = sp.getElementsByTagName('p:cNvPr')[0];
    const shapeIdAttr = cNvPr ? cNvPr.getAttribute('id') : null;

    const shape: LayoutShape = {
      type: 'rect',
      x: 0, y: 0, width: 100, height: 100,
      fill: null, stroke: null, strokeWidth: 1, rotation: 0,
      text: null,
      isPlaceholder: false, placeholderType: null, placeholderIdx: null,
      fromLayout: true,
      shadow: null, cornerRadius: null, customGeometry: null,
      shapeId: shapeIdAttr ? parseInt(shapeIdAttr, 10) : null,
    };

    const nvSpPr = sp.getElementsByTagName('p:nvSpPr')[0];
    if (nvSpPr) {
      const nvPr = nvSpPr.getElementsByTagName('p:nvPr')[0];
      if (nvPr) {
        const ph = nvPr.getElementsByTagName('p:ph')[0];
        if (ph) {
          shape.isPlaceholder = true;
          shape.placeholderType = ph.getAttribute('type') ?? 'body';
          shape.placeholderIdx = ph.getAttribute('idx');
        }
      }
    }

    const spPr = sp.getElementsByTagName('p:spPr')[0];
    if (!spPr) return shape;

    const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
    if (xfrm) {
      shape._hasExplicitTransform = true;
      const off = xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm.getElementsByTagName('a:ext')[0];
      if (off) {
        shape.x = (parseInt(off.getAttribute('x') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.y = (parseInt(off.getAttribute('y') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      if (ext) {
        shape.width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      const rot = xfrm.getAttribute('rot');
      if (rot) shape.rotation = parseInt(rot, 10) / 60000;
    } else {
      shape._hasExplicitTransform = false;
    }

    const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
    if (prstGeom) {
      shape.type = this.mapShapeType(prstGeom.getAttribute('prst') ?? 'rect');
    }

    const custGeom = spPr.getElementsByTagName('a:custGeom')[0];
    if (custGeom) {
      const geom = this.extractCustomGeometry(custGeom);
      if (geom) { shape.customGeometry = geom; shape.type = 'custom'; }
    }

    shape.shadow = this.extractShadow(spPr);
    shape.cornerRadius = this.extractCornerRadius(spPr);

    // Fill — only direct children, to avoid matching children of <a:ln>
    const directChildren = Array.from(spPr.children);
    const solidFill = directChildren.find(c => c.tagName === 'a:solidFill');
    const gradFill = directChildren.find(c => c.tagName === 'a:gradFill');
    const blipFill = directChildren.find(c => c.tagName === 'a:blipFill');
    const noFill = directChildren.find(c => c.tagName === 'a:noFill');

    if (noFill) {
      shape.fill = 'none';
    } else if (solidFill) {
      const colorWithOpacity = this.backgroundExtractor.extractColorWithOpacity(solidFill);
      if (colorWithOpacity) {
        shape.fill = colorWithOpacity.opacity < 1
          ? { type: 'solid', color: colorWithOpacity.color, opacity: colorWithOpacity.opacity }
          : colorWithOpacity.color;
      }
    } else if (gradFill) {
      shape.fill = { type: 'gradient', gradient: this.backgroundExtractor.extractGradient(gradFill) };
    } else if (blipFill) {
      const blip = blipFill.getElementsByTagName('a:blip')[0];
      if (blip) {
          const resolveRel = (embedId: string | null): string | null => {
            return this.resolveRelationshipImage(rels, embedId);
          };
        const svgBlip = blip.getElementsByTagName('asvg:svgBlip')[0];
        const svgUrl = resolveRel(svgBlip?.getAttribute('r:embed') ?? null);
        const pngUrl = resolveRel(blip.getAttribute('r:embed'));
        const chosen = svgUrl ?? pngUrl;
        if (chosen) shape.fill = { type: 'image', url: chosen };
      }
    }

    if (!shape.fill) shape.fill = this.extractStyleFill(sp, rels);

    const ln = spPr.getElementsByTagName('a:ln')[0];
    if (ln) {
      const w = ln.getAttribute('w');
      if (w) shape.strokeWidth = parseInt(w, 10) / 914400 * 96;

      const lnSolidFill = ln.getElementsByTagName('a:solidFill')[0];
      const lnNoFill = ln.getElementsByTagName('a:noFill')[0];
      if (lnNoFill) shape.stroke = 'none';
      else if (lnSolidFill) shape.stroke = this.backgroundExtractor.extractColor(lnSolidFill);
      const prstDash = ln.getElementsByTagName('a:prstDash')[0];
      if (prstDash) shape.strokeDash = (prstDash.getAttribute('val') ?? 'solid') as ShapeBase['strokeDash'];
    }

    if (shape.stroke === null) shape.stroke = this.extractStyleStroke(sp);

    const txBody = sp.getElementsByTagName('p:txBody')[0];
    const placeholderType = (shape.placeholderType ?? '').toLowerCase();
    const shouldParsePlaceholderText =
      shape.isPlaceholder && (placeholderType === 'ftr' || placeholderType === 'dt' || placeholderType === 'sldnum' || placeholderType === 'hdr');
    if ((shouldParsePlaceholderText || !shape.isPlaceholder) && txBody && textStyleParser) {
      shape.text = textStyleParser.extractShapeText(txBody) as unknown as TextContent;
    }

    if (txBody) {
      const bodyPr = txBody.getElementsByTagName('a:bodyPr')[0];
      if (bodyPr) {
        const anchor = bodyPr.getAttribute('anchor');
        if (anchor === 'b') shape.textVAlign = 'bottom';
        else if (anchor === 'ctr') shape.textVAlign = 'middle';
        else if (anchor === 't') shape.textVAlign = 'top';

        if (bodyPr.hasAttribute('wrap')) {
          shape.textWrap = bodyPr.getAttribute('wrap') !== 'none';
        }

        const textVertical = bodyPr.getAttribute('vert');
        if (textVertical) shape.textVertical = textVertical;

        const numCol = bodyPr.getAttribute('numCol');
        if (numCol) {
          const parsedColumns = parseInt(numCol, 10);
          if (!Number.isNaN(parsedColumns) && parsedColumns > 0) shape.textColumns = parsedColumns;
        }

        const spcCol = bodyPr.getAttribute('spcCol');
        if (spcCol) {
          const parsedSpacing = parseInt(spcCol, 10);
          if (!Number.isNaN(parsedSpacing)) shape.textColumnSpacingEMU = parsedSpacing;
        }

        const textBodyRotation = bodyPr.getAttribute('rot');
        if (textBodyRotation) {
          const parsedRotation = parseInt(textBodyRotation, 10);
          if (!Number.isNaN(parsedRotation)) shape.textBodyRotation = parsedRotation / 60000;
        }

        const textAutoFit = this.parseTextAutoFit(bodyPr);
        if (textAutoFit) shape.textAutoFit = textAutoFit;

        const defaultInsetEMU = 91440;
        shape.textInsetsEMU = {
          left: parseInt(bodyPr.getAttribute('lIns') ?? String(defaultInsetEMU), 10),
          right: parseInt(bodyPr.getAttribute('rIns') ?? String(defaultInsetEMU), 10),
          top: parseInt(bodyPr.getAttribute('tIns') ?? String(defaultInsetEMU), 10),
          bottom: parseInt(bodyPr.getAttribute('bIns') ?? String(defaultInsetEMU), 10),
        };
      }
    }

    return shape;
  }

  private parseTextAutoFit(bodyPr: Element): TextAutoFitMode | null {
    if (bodyPr.getElementsByTagName('a:normAutofit')[0]) return 'norm';
    if (bodyPr.getElementsByTagName('a:spAutoFit')[0]) return 'shape';
    if (bodyPr.getElementsByTagName('a:noAutofit')[0]) return 'none';
    return null;
  }

  parseLayoutPicture(picEl: Element, rels: Element[]): LayoutShape | null {
    const picture: LayoutShape = {
      type: 'picture',
      x: 0, y: 0, width: 100, height: 100,
      fill: null, stroke: null, strokeWidth: 1, rotation: 0,
      text: null,
      isPlaceholder: false, placeholderType: null, placeholderIdx: null,
      fromLayout: true,
      shadow: null, cornerRadius: null, customGeometry: null,
      shapeId: null,
      src: null,
    };

    try {
      const blipFill = picEl.getElementsByTagName('p:blipFill')[0];
      if (blipFill) {
        const blip = blipFill.getElementsByTagName('a:blip')[0];
        if (blip) {
          const embedId = blip.getAttribute('r:embed');
          const linkId = blip.getAttribute('r:link');

          const resolveImage = (relId: string | null): string | null => {
            return this.resolveRelationshipImage(rels, relId);
          };

          picture.src = resolveImage(embedId) ?? resolveImage(linkId);
        }
      }

      const spPr = picEl.getElementsByTagName('p:spPr')[0];
      if (spPr) {
        const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
        if (xfrm) {
          const off = xfrm.getElementsByTagName('a:off')[0];
          const ext = xfrm.getElementsByTagName('a:ext')[0];
          if (off) {
            picture.x = (parseInt(off.getAttribute('x') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
            picture.y = (parseInt(off.getAttribute('y') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
          }
          if (ext) {
            picture.width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
            picture.height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
          }
        }
      }

      return picture.src ? picture : null;
    } catch {
      return null;
    }
  }

  parseGroupShape(
    grpSp: Element,
    rels: Element[],
    textStyleParser: LayoutTextStyleParser | null = null,
  ): LayoutShape[] {
    const shapes: LayoutShape[] = [];

    const grpSpPr = grpSp.getElementsByTagName('p:grpSpPr')[0];
    let groupOffsetX = 0, groupOffsetY = 0;
    let groupScaleX = 1, groupScaleY = 1;

    if (grpSpPr) {
      const xfrm = grpSpPr.getElementsByTagName('a:xfrm')[0];
      if (xfrm) {
        const off = xfrm.getElementsByTagName('a:off')[0];
        const chOff = xfrm.getElementsByTagName('a:chOff')[0];
        const ext = xfrm.getElementsByTagName('a:ext')[0];
        const chExt = xfrm.getElementsByTagName('a:chExt')[0];

        if (off && chOff) {
          groupOffsetX = (parseInt(off.getAttribute('x') ?? '0', 10) - parseInt(chOff.getAttribute('x') ?? '0', 10))
            / LayoutShapeParser.SLIDE_WIDTH_EMU * 100;
          groupOffsetY = (parseInt(off.getAttribute('y') ?? '0', 10) - parseInt(chOff.getAttribute('y') ?? '0', 10))
            / LayoutShapeParser.SLIDE_HEIGHT_EMU * 100;
        }
        if (ext && chExt) {
          const extCx = parseInt(ext.getAttribute('cx') ?? '1', 10);
          const chExtCx = parseInt(chExt.getAttribute('cx') ?? '1', 10);
          const extCy = parseInt(ext.getAttribute('cy') ?? '1', 10);
          const chExtCy = parseInt(chExt.getAttribute('cy') ?? '1', 10);
          if (chExtCx > 0) groupScaleX = extCx / chExtCx;
          if (chExtCy > 0) groupScaleY = extCy / chExtCy;
        }
      }
    }

    for (const child of Array.from(grpSp.children)) {
      const tagName = child.tagName;
      let shapeData: LayoutShape | null = null;

      if (tagName === 'p:sp') {
        shapeData = this.parseLayoutShape(child, rels, textStyleParser);
      } else if (tagName === 'p:pic') {
        shapeData = this.parseLayoutPicture(child, rels);
      } else if (tagName === 'p:cxnSp') {
        shapeData = this.parseConnectionShape(child);
      } else if (tagName === 'p:grpSp') {
        const nestedShapes = this.parseGroupShape(child, rels, textStyleParser);
        for (const nested of nestedShapes) {
          nested.x = nested.x * groupScaleX + groupOffsetX;
          nested.y = nested.y * groupScaleY + groupOffsetY;
          nested.width = nested.width * groupScaleX;
          nested.height = nested.height * groupScaleY;
          shapes.push(nested);
        }
        continue;
      }

      if (shapeData && !shapeData.isPlaceholder) {
        shapeData.x = shapeData.x * groupScaleX + groupOffsetX;
        shapeData.y = shapeData.y * groupScaleY + groupOffsetY;
        shapeData.width = shapeData.width * groupScaleX;
        shapeData.height = shapeData.height * groupScaleY;
        shapes.push(shapeData);
      }
    }

    return shapes;
  }

  parseConnectionShape(cxnSp: Element): LayoutShape {
    const cNvPr = cxnSp.getElementsByTagName('p:cNvPr')[0];
    const shapeIdAttr = cNvPr ? cNvPr.getAttribute('id') : null;

    const cNvCxnSpPr = cxnSp.getElementsByTagName('p:cNvCxnSpPr')[0];
    const stCxn = cNvCxnSpPr?.getElementsByTagName('a:stCxn')[0];
    const endCxn = cNvCxnSpPr?.getElementsByTagName('a:endCxn')[0];

    const shape: LayoutShape = {
      type: 'line',
      x: 0, y: 0, width: 0, height: 0,
      fill: 'none', stroke: null, strokeWidth: 1, rotation: 0,
      text: null,
      isPlaceholder: false, placeholderType: null, placeholderIdx: null,
      fromLayout: true,
      shadow: null, cornerRadius: null, customGeometry: null,
      shapeId: shapeIdAttr ? parseInt(shapeIdAttr, 10) : null,
      startCxn: stCxn
        ? { shapeId: parseInt(stCxn.getAttribute('id') ?? '-1', 10), idx: parseInt(stCxn.getAttribute('idx') ?? '-1', 10) }
        : null,
      endCxn: endCxn
        ? { shapeId: parseInt(endCxn.getAttribute('id') ?? '-1', 10), idx: parseInt(endCxn.getAttribute('idx') ?? '-1', 10) }
        : null,
    };

    const spPr = cxnSp.getElementsByTagName('p:spPr')[0];
    if (!spPr) return shape;

    const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
    if (xfrm) {
      const off = xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm.getElementsByTagName('a:ext')[0];
      if (off) {
        shape.x = (parseInt(off.getAttribute('x') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.y = (parseInt(off.getAttribute('y') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      if (ext) {
        shape.width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / LayoutShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / LayoutShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      const rot = xfrm.getAttribute('rot');
      if (rot) shape.rotation = parseInt(rot, 10) / 60000;
      if (xfrm.getAttribute('flipH') === '1') shape.flipH = true;
      if (xfrm.getAttribute('flipV') === '1') shape.flipV = true;
    }

    const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
    if (prstGeom) shape.type = prstGeom.getAttribute('prst') ?? 'line';

    const ln = spPr.getElementsByTagName('a:ln')[0];
    if (ln) {
      const w = ln.getAttribute('w');
      if (w) shape.strokeWidth = parseInt(w, 10) / 914400 * 96;

      const lnSolidFill = ln.getElementsByTagName('a:solidFill')[0];
      if (lnSolidFill) shape.stroke = this.backgroundExtractor.extractColor(lnSolidFill);
      const prstDash = ln.getElementsByTagName('a:prstDash')[0];
      if (prstDash) shape.strokeDash = (prstDash.getAttribute('val') ?? 'solid') as ShapeBase['strokeDash'];

      const headEnd = ln.getElementsByTagName('a:headEnd')[0];
      if (headEnd && headEnd.getAttribute('type') && headEnd.getAttribute('type') !== 'none') {
        shape.arrowHead = headEnd.getAttribute('type')!;
      }
      const tailEnd = ln.getElementsByTagName('a:tailEnd')[0];
      if (tailEnd && tailEnd.getAttribute('type') && tailEnd.getAttribute('type') !== 'none') {
        shape.arrowTail = tailEnd.getAttribute('type')!;
      }
    }

    if (!shape.stroke) {
      shape.stroke = this.themeExtractor.getDefaultTextColor();
    }

    return shape;
  }

  mapShapeType(prst: string): string {
    const shapeMap: Record<string, string> = {
      rect: 'rect', square: 'square', roundRect: 'roundRect', roundSquare: 'roundSquare',
      ellipse: 'ellipse', circle: 'circle', triangle: 'triangle',
      isoscelesTriangle: 'triangle', rtTriangle: 'rightTriangle',
      parallelogram: 'parallelogram', trapezoid: 'trapezoid', diamond: 'diamond',
      pentagon: 'pentagon', hexagon: 'hexagon', heptagon: 'heptagon', octagon: 'octagon',
      star4: 'star4', star5: 'star5', star6: 'star6',
      arrow: 'arrow', rightArrow: 'rightArrow', leftArrow: 'leftArrow',
      upArrow: 'upArrow', downArrow: 'downArrow',
      heart: 'heart', lightningBolt: 'lightning', sun: 'sun', moon: 'moon', cloud: 'cloud',
      line: 'line', straightConnector1: 'line',
      speechBubble: 'speechBubble', speechBubbleOval: 'speechBubbleOval',
      calloutRectangle: 'calloutRect', calloutRoundRect: 'calloutRoundRect', calloutOval: 'calloutOval',
      flowChartProcess: 'flowChartProcess', flowChartDecision: 'flowChartDecision',
      flowChartInputOutput: 'flowChartInputOutput', flowChartTerminator: 'flowChartTerminator',
      flowChartData: 'flowChartData', flowChartDocument: 'flowChartDocument',
      flowChartMultidocument: 'flowChartMultidocument', flowChartPredefinedProcess: 'flowChartPredefinedProcess',
      flowChartOffPageConnector: 'flowChartOffPage', flowChartMerge: 'flowChartMerge',
      flowChartExtract: 'flowChartExtract', flowChartOr: 'flowChartOr', flowChartSum: 'flowChartSum',
      flowChartSort: 'flowChartSort', flowChartManualInput: 'flowChartManualInput', flowChartDelay: 'flowChartDelay',
      cube: 'cube', cylinder: 'cylinder', sphere: 'sphere', cone: 'cone',
      pyramid: 'pyramid', tetrahedron: 'tetrahedron', octahedron: 'octahedron',
      blockArcRight: 'blockArcRight', blockArcLeft: 'blockArcLeft',
      blockArcUp: 'blockArcUp', blockArcDown: 'blockArcDown',
      quadArrow: 'quadArrow', leftRightArrow: 'leftRightArrow', upDownArrow: 'upDownArrow',
      ribbon: 'ribbon', ribbon2: 'ribbon2', doubleWave: 'doubleWave',
      chevron: 'chevron', chevronRight: 'chevronRight',
      curvedUpArrow: 'curvedUpArrow', curvedDownArrow: 'curvedDownArrow',
      curvedLeftArrow: 'curvedLeftArrow', curvedRightArrow: 'curvedRightArrow',
      actionButtonHome: 'actionHome', actionButtonHelp: 'actionHelp',
      actionButtonInformation: 'actionInfo', actionButtonSound: 'actionSound',
      actionButtonMovie: 'actionMovie', actionButtonDocument: 'actionDocument',
      actionButtonReturn: 'actionReturn', actionButtonForward: 'actionForward',
      explosion1: 'explosion16', explosion2: 'explosion32',
      star7: 'star7', star8: 'star8', star10: 'star10', star12: 'star12',
      star16: 'star16', star24: 'star24', star32: 'star32',
    };
    return shapeMap[prst] ?? prst ?? 'rect';
  }

  extractStyleFill(sp: Element, _rels: Element[]): ShapeFill {
    const style = sp.getElementsByTagName('p:style')[0];
    if (!style) return null;

    const fillRef = style.getElementsByTagName('a:fillRef')[0];
    if (!fillRef) return null;

    const idx = parseInt(fillRef.getAttribute('idx') ?? '0', 10);
    const color = this.backgroundExtractor.extractColor(fillRef);
    if (color) return color;

    if (idx > 0 && idx <= 6) {
      const accentColor = this.themeExtractor.getAccentColor(idx);
      if (accentColor) return accentColor;
    }

    if (typeof this.themeExtractor.getFillStyleNode === 'function') {
      const fillNode = this.themeExtractor.getFillStyleNode(idx);
      if (fillNode) {
        const tag = fillNode.tagName;
        if (tag === 'a:solidFill') return this.backgroundExtractor.extractColor(fillNode);
        if (tag === 'a:gradFill') return { type: 'gradient', gradient: this.backgroundExtractor.extractGradient(fillNode) };
        if (tag === 'a:pattFill') {
          const fg = fillNode.getElementsByTagName('a:fgClr')[0];
          const bg = fillNode.getElementsByTagName('a:bgClr')[0];
          return this.backgroundExtractor.extractColor(fg) ?? this.backgroundExtractor.extractColor(bg);
        }
        if (tag === 'a:blipFill') {
          const blip = fillNode.getElementsByTagName('a:blip')[0];
          const embedId = blip?.getAttribute('r:embed') ?? null;
          if (embedId && typeof this.themeExtractor.resolveThemeImageUrl === 'function') {
            const src = this.themeExtractor.resolveThemeImageUrl(embedId, this.images);
            if (src) return { type: 'image', url: src };
          }
        }
      }
    }

    return null;
  }

  extractStyleStroke(sp: Element): string | null {
    const style = sp.getElementsByTagName('p:style')[0];
    if (!style) return null;

    const lnRef = style.getElementsByTagName('a:lnRef')[0];
    if (!lnRef) return null;

    const color = this.backgroundExtractor.extractColor(lnRef);
    if (color) return color;

    const idx = parseInt(lnRef.getAttribute('idx') ?? '0', 10);
    if (idx > 0 && idx <= 6) return this.themeExtractor.getAccentColor(idx);

    return null;
  }

  extractShadow(spPr: Element): Shadow | null {
    const effectLst = spPr.getElementsByTagName('a:effectLst')[0];
    if (!effectLst) return null;

    const outerShdw = effectLst.getElementsByTagName('a:outerShdw')[0];
    if (!outerShdw) return null;

    const shadow: Partial<Shadow> = {};

    const blurRad = outerShdw.getAttribute('blurRad');
    if (blurRad) shadow.blur = (parseInt(blurRad, 10) / 914400) * 96;

    const dist = outerShdw.getAttribute('dist');
    if (dist) shadow.distance = (parseInt(dist, 10) / 914400) * 96;

    const dir = outerShdw.getAttribute('dir');
    if (dir) shadow.angle = parseInt(dir, 10) / 60000;

    const srgbClr = outerShdw.getElementsByTagName('a:srgbClr')[0];
    const schemeClr = outerShdw.getElementsByTagName('a:schemeClr')[0];
    if (srgbClr) {
      shadow.color = '#' + srgbClr.getAttribute('val');
    } else if (schemeClr) {
      shadow.color = this.themeExtractor.getSchemeColor(schemeClr.getAttribute('val')!) ?? '#000000';
    } else {
      shadow.color = '#000000';
    }

    const alpha = outerShdw.getElementsByTagName('a:alpha')[0];
    shadow.opacity = alpha ? parseInt(alpha.getAttribute('val') ?? '100000', 10) / 100000 : 1;

    return Object.keys(shadow).length > 0 ? (shadow as Shadow) : null;
  }

  extractCornerRadius(spPr: Element): number | null {
    const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
    if (!prstGeom) return null;

    const prst = prstGeom.getAttribute('prst');
    if (!prst) return null;

    const roundedShapes: Record<string, number> = {
      roundRect: 0.05, roundSquare: 0.05, round2SameRect: 0.10,
      round1Rect: 0.03, round2Rect: 0.10,
    };
    if (!roundedShapes[prst]) return null;

    const adjLst = prstGeom.getElementsByTagName('a:adjLst')[0];
    if (adjLst) {
      const adj = adjLst.getElementsByTagName('a:adj')[0];
      if (adj) {
        const val = adj.getAttribute('val');
        if (val) return (parseInt(val, 10) / 100000) * 0.5;
      }
    }

    return roundedShapes[prst];
  }

  extractCustomGeometry(custGeom: Element): CustomGeometry | null {
    if (!custGeom) return null;

    const geometry: { paths: CustomGeometry; bounds: { x: number; y: number; w: number; h: number }; guides: Array<{ name: string | null; fmla: string | null }> } = {
      paths: [],
      bounds: { x: 0, y: 0, w: 21600, h: 21600 },
      guides: [],
    };

    const gdLst = custGeom.getElementsByTagName('a:gdLst')[0];
    if (gdLst) {
      for (const gd of Array.from(gdLst.getElementsByTagName('a:gd'))) {
        geometry.guides.push({ name: gd.getAttribute('name'), fmla: gd.getAttribute('fmla') });
      }
    }

    const pathLst = custGeom.getElementsByTagName('a:pathLst')[0];
    if (pathLst) {
      for (const path of Array.from(pathLst.getElementsByTagName('a:path'))) {
        const w = parseInt(path.getAttribute('w') ?? String(geometry.bounds.w), 10);
        const h = parseInt(path.getAttribute('h') ?? String(geometry.bounds.h), 10);
        const fill = path.getAttribute('fill') ?? 'norm';
        const stroke = path.getAttribute('stroke') !== 'false';
        const d = this.extractPathData(path, w, h);
        geometry.paths.push({ d, w, h, fill: fill as string, stroke: stroke ? 'true' : 'false' });
      }
    }

    return geometry.paths.length > 0 ? geometry.paths : null;
  }

  extractPathData(pathElement: Element, width: number, height: number): string {
    const commands: string[] = [];
    const safeWidth = Number.isFinite(width) && width > 0 ? width : 21600;
    const safeHeight = Number.isFinite(height) && height > 0 ? height : 21600;
    const toPct = (raw: string | null, denom: number): number => {
      const parsed = Number(raw ?? '0');
      const value = Number.isFinite(parsed) ? parsed : 0;
      return (value / denom) * 100;
    };
    const childNodes = Array.from(pathElement.childNodes).filter(n => n.nodeType === 1) as Element[];

    for (const child of childNodes) {
      const tag = child.tagName;
      if (tag === 'a:moveTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) {
          const x = toPct(pt.getAttribute('x'), safeWidth);
          const y = toPct(pt.getAttribute('y'), safeHeight);
          commands.push(`M ${x} ${y}`);
        }
      } else if (tag === 'a:lnTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) {
          const x = toPct(pt.getAttribute('x'), safeWidth);
          const y = toPct(pt.getAttribute('y'), safeHeight);
          commands.push(`L ${x} ${y}`);
        }
      } else if (tag === 'a:quadBezTo') {
        const pts = child.getElementsByTagName('a:pt');
        if (pts.length >= 2) {
          const x1 = toPct(pts[0].getAttribute('x'), safeWidth);
          const y1 = toPct(pts[0].getAttribute('y'), safeHeight);
          const x = toPct(pts[1].getAttribute('x'), safeWidth);
          const y = toPct(pts[1].getAttribute('y'), safeHeight);
          commands.push(`Q ${x1} ${y1} ${x} ${y}`);
        }
      } else if (tag === 'a:cubicBezTo') {
        const pts = child.getElementsByTagName('a:pt');
        if (pts.length >= 3) {
          const x1 = toPct(pts[0].getAttribute('x'), safeWidth);
          const y1 = toPct(pts[0].getAttribute('y'), safeHeight);
          const x2 = toPct(pts[1].getAttribute('x'), safeWidth);
          const y2 = toPct(pts[1].getAttribute('y'), safeHeight);
          const x = toPct(pts[2].getAttribute('x'), safeWidth);
          const y = toPct(pts[2].getAttribute('y'), safeHeight);
          commands.push(`C ${x1} ${y1} ${x2} ${y2} ${x} ${y}`);
        }
      } else if (tag === 'a:arcTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) {
          const x = toPct(pt.getAttribute('x'), safeWidth);
          const y = toPct(pt.getAttribute('y'), safeHeight);
          commands.push(`L ${x} ${y}`);
        }
      } else if (tag === 'a:close') {
        commands.push('Z');
      }
    }

    return commands.join(' ');
  }
}
