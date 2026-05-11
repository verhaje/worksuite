import type {
  ShapeBase, Shadow, GlowEffect, InnerShadow, ReflectionEffect,
  CustomGeometry, TextContent, TextRun, BulletInfo, TextAutoFitMode,
  ShapeFill, HexColor, LevelFormatting, TextDefaultsProvider, Background,
} from '../types';
import type { BackgroundExtractor } from './background-extractor';
import type { ThemeExtractor } from './theme-extractor';

type HyperlinkResult = { kind: 'url'; href: string } | { kind: 'slide'; slideIndex: number } | { kind: 'internal'; target: string };

export class ShapeParser {
  static SLIDE_WIDTH_EMU = 9144000;
  static SLIDE_HEIGHT_EMU = 5143500;

  constructor(
    readonly backgroundExtractor: BackgroundExtractor,
    private readonly images: Record<string, string>,
    readonly themeExtractor: ThemeExtractor | null = null,
  ) {}

  extractShapes(doc: Document, imageRels: Element[] = []): ShapeBase[] {
    const shapes: ShapeBase[] = [];
    const spElements = doc.getElementsByTagName('p:sp');
    for (const sp of spElements) {
      const shape = this.parseShape(sp, imageRels);
      if (shape) shapes.push(shape);
    }
    return shapes;
  }

  parseShape(
    sp: Element,
    imageRels: Element[] = [],
    textDefaultsProvider: TextDefaultsProvider | null = null,
    slideNumber: number | null = null,
    slideBackground: Background | null = null,
  ): ShapeBase | null {
    const shape: ShapeBase = {
      type: 'rect',
      x: 0, y: 0, width: 0, height: 0,
      fill: null, stroke: null, strokeWidth: 1,
      rotation: 0, text: null, shadow: null, glow: null, innerShadow: null, reflection: null, cornerRadius: null,
    };

    const cNvPr = sp.getElementsByTagName('p:cNvPr')[0];
    if (cNvPr?.getAttribute('hidden') === '1') return null;
    const shapeIdAttr = cNvPr ? cNvPr.getAttribute('id') : null;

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
    if (!spPr) return null;

    const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
    if (xfrm) {
      const off = xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm.getElementsByTagName('a:ext')[0];
      if (off) {
        const xEMU = parseInt(off.getAttribute('x') ?? '0');
        const yEMU = parseInt(off.getAttribute('y') ?? '0');
        shape.xEMU = xEMU;
        shape.yEMU = yEMU;
        shape.x = (xEMU / ShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.y = (yEMU / ShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      if (ext) {
        const cxEMU = parseInt(ext.getAttribute('cx') ?? '0');
        const cyEMU = parseInt(ext.getAttribute('cy') ?? '0');
        shape.cxEMU = cxEMU;
        shape.cyEMU = cyEMU;
        shape.width = (cxEMU / ShapeParser.SLIDE_WIDTH_EMU) * 100;
        shape.height = (cyEMU / ShapeParser.SLIDE_HEIGHT_EMU) * 100;
      }
      const rot = xfrm.getAttribute('rot');
      if (rot) shape.rotation = parseInt(rot) / 60000;
      if (xfrm.getAttribute('flipH') === '1') shape.flipH = true;
      if (xfrm.getAttribute('flipV') === '1') shape.flipV = true;
    }

    const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
    if (prstGeom) {
      shape.type = this.mapShapeType(prstGeom.getAttribute('prst') ?? '');
    }

    const custGeom = spPr.getElementsByTagName('a:custGeom')[0];
    if (custGeom) {
      (shape as any).customGeometry = this.extractCustomGeometry(custGeom);
      if ((shape as any).customGeometry) shape.type = 'custom';
    }

    const useBgFill = sp.getAttribute('useBgFill') === '1';
    shape.fill = useBgFill
      ? this.backgroundToShapeFill(slideBackground)
      : this.extractFill(spPr, imageRels);
    if (!useBgFill && shape.fill === null) shape.fill = this.extractStyleFill(sp);

    const ln = spPr.getElementsByTagName('a:ln')[0];
    if (ln) {
      const w = ln.getAttribute('w');
      if (w) shape.strokeWidth = parseInt(w) / 914400 * 96;
      const lnSolidFill = ln.getElementsByTagName('a:solidFill')[0];
      const lnNoFill = ln.getElementsByTagName('a:noFill')[0];
      if (lnNoFill) shape.stroke = 'none';
      else if (lnSolidFill) shape.stroke = this.backgroundExtractor.extractColor(lnSolidFill);
      const prstDash = ln.getElementsByTagName('a:prstDash')[0];
      if (prstDash) shape.strokeDash = (prstDash.getAttribute('val') ?? 'solid') as ShapeBase['strokeDash'];
    }
    if (shape.stroke === null) shape.stroke = this.extractStyleStroke(sp);

    shape.shadow = this.extractShadow(spPr);
    const effectLstNode = spPr.getElementsByTagName('a:effectLst')[0];
    if (effectLstNode) {
      shape.glow        = this.extractGlow(effectLstNode);
      shape.innerShadow = this.extractInnerShadow(effectLstNode);
      shape.reflection  = this.extractReflection(effectLstNode);
    }
    shape.cornerRadius = this.extractCornerRadius(spPr);

    if (shapeIdAttr) {
      const parsedId = parseInt(shapeIdAttr, 10);
      if (!Number.isNaN(parsedId)) shape.shapeId = parsedId;
    }

    const txBody = sp.getElementsByTagName('p:txBody')[0];
    if (txBody) {
      const level = this.getParagraphLevel(txBody);
      const placeholderType = shape.placeholderType ?? 'body';
      const textDefaults = textDefaultsProvider
        ? textDefaultsProvider(placeholderType, level, shape.placeholderIdx ?? null)
        : null;

      const textContent = this.extractShapeText(txBody, textDefaults, imageRels, slideNumber);
      if (textContent) shape.text = { paragraphs: textContent as TextRun[][] };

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
        const lIns = bodyPr.getAttribute('lIns');
        const rIns = bodyPr.getAttribute('rIns');
        const tIns = bodyPr.getAttribute('tIns');
        const bIns = bodyPr.getAttribute('bIns');
        shape.textInsetsEMU = {
          left: lIns ? parseInt(lIns, 10) : defaultInsetEMU,
          right: rIns ? parseInt(rIns, 10) : defaultInsetEMU,
          top: tIns ? parseInt(tIns, 10) : defaultInsetEMU,
          bottom: bIns ? parseInt(bIns, 10) : defaultInsetEMU,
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

  private backgroundToShapeFill(background: Background | null): ShapeFill {
    if (!background || !background.type) return null;
    if (background.type === 'solid') return background.color;
    if (background.type === 'gradient' && background.gradient) {
      return { type: 'gradient', gradient: background.gradient };
    }
    if (background.type === 'image' && background.image) {
      return { type: 'image', url: background.image };
    }
    return background.color;
  }

  extractFill(spPr: Element, imageRels: Element[]): ShapeFill {
    const directChildren = Array.from(spPr.children).filter(n => n.nodeType === Node.ELEMENT_NODE) as Element[];
    const solidFill = directChildren.find(c => c.tagName === 'a:solidFill') ?? null;
    const gradFill = directChildren.find(c => c.tagName === 'a:gradFill') ?? null;
    const blipFill = directChildren.find(c => c.tagName === 'a:blipFill') ?? null;
    const noFill = directChildren.find(c => c.tagName === 'a:noFill') ?? null;

    if (noFill) return 'none';
    if (solidFill) {
      const colorWithOpacity = this.backgroundExtractor.extractColorWithOpacity(solidFill);
      if (colorWithOpacity) {
        if (colorWithOpacity.opacity < 1) return { type: 'solid', color: colorWithOpacity.color, opacity: colorWithOpacity.opacity };
        return colorWithOpacity.color;
      }
      return null;
    }
    if (gradFill) return { type: 'gradient', gradient: this.backgroundExtractor.extractGradient(gradFill) };
    if (blipFill) {
      const blip = blipFill.getElementsByTagName('a:blip')[0];
      if (blip) {
        const svgBlip = blip.getElementsByTagName('asvg:svgBlip')[0];
        const svgId = svgBlip ? svgBlip.getAttribute('r:embed') : null;
        const pngId = blip.getAttribute('r:embed');
        const linkId = blip.getAttribute('r:link');

        const resolveEmbed = (embedId: string | null): string | null => {
          return this.resolveRelationshipImage(imageRels, embedId);
        };

        const svgUrl = resolveEmbed(svgId);
        const pngUrl = resolveEmbed(pngId);
        const linkedUrl = resolveEmbed(linkId);
        const chosen = svgUrl ?? pngUrl ?? linkedUrl;
        if (chosen) return { type: 'image', url: chosen } as any;
      }
    }
    return null;
  }

  extractStyleFill(sp: Element): ShapeFill {
    const style = sp.getElementsByTagName('p:style')[0];
    if (!style) return null;
    const fillRef = style.getElementsByTagName('a:fillRef')[0];
    if (!fillRef) return null;

    const idx = parseInt(fillRef.getAttribute('idx') ?? '0', 10);
    const color = this.backgroundExtractor.extractColor(fillRef);
    if (color) return color;

    if (idx > 0 && idx <= 6 && this.themeExtractor) {
      const accentColor = this.themeExtractor.getAccentColor(idx);
      if (accentColor) return accentColor;
    }

    if (this.themeExtractor) {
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
          const embedId = blip ? blip.getAttribute('r:embed') : null;
          if (embedId) {
            const src = this.themeExtractor.resolveThemeImageUrl(embedId, this.images);
            if (src) return { type: 'image', url: src } as any;
          }
        }
      }
    }
    return null;
  }

  extractStyleStroke(sp: Element): HexColor | null {
    const style = sp.getElementsByTagName('p:style')[0];
    if (!style) return null;
    const lnRef = style.getElementsByTagName('a:lnRef')[0];
    if (!lnRef) return null;

    const color = this.backgroundExtractor.extractColor(lnRef);
    if (color) return color;

    const idx = parseInt(lnRef.getAttribute('idx') ?? '0', 10);
    if (idx > 0 && idx <= 6 && this.themeExtractor) {
      return this.themeExtractor.getAccentColor(idx);
    }
    return null;
  }

  extractShadow(spPr: Element): Shadow | null {
    const effectLst = spPr.getElementsByTagName('a:effectLst')[0];
    if (!effectLst) return null;
    const outerShdw = effectLst.getElementsByTagName('a:outerShdw')[0];
    if (!outerShdw) return null;

    const shadow: Partial<Shadow> = {};

    const blurRad = outerShdw.getAttribute('blurRad');
    if (blurRad) shadow.blur = (parseInt(blurRad) / 914400) * 96;

    const dist = outerShdw.getAttribute('dist');
    if (dist) shadow.distance = (parseInt(dist) / 914400) * 96;

    const dir = outerShdw.getAttribute('dir');
    if (dir) shadow.angle = parseInt(dir) / 60000;

    const srgbClr = outerShdw.getElementsByTagName('a:srgbClr')[0];
    const schemeClr = outerShdw.getElementsByTagName('a:schemeClr')[0];
    if (srgbClr) shadow.color = '#' + srgbClr.getAttribute('val');
    else if (schemeClr) {
      const schemeColorName = schemeClr.getAttribute('val') ?? '';
      shadow.color = this.themeExtractor?.getSchemeColor(schemeColorName) ?? '#000000';
    } else {
      shadow.color = '#000000';
    }

    const alpha = outerShdw.getElementsByTagName('a:alpha')[0];
    shadow.opacity = alpha ? parseInt(alpha.getAttribute('val') ?? '100000') / 100000 : 1;

    return Object.keys(shadow).length > 0 ? shadow as Shadow : null;
  }

  // ─── Shared colour helper ───────────────────────────────────────────────

  private parseColorFromEffectEl(el: Element): { color: HexColor; opacity: number } {
    const srgbClr  = el.getElementsByTagName('a:srgbClr')[0];
    const schemeClr = el.getElementsByTagName('a:schemeClr')[0];
    let color: HexColor = '#000000';
    if (srgbClr) {
      color = '#' + (srgbClr.getAttribute('val') ?? '000000');
    } else if (schemeClr) {
      color = this.themeExtractor?.getSchemeColor(schemeClr.getAttribute('val') ?? '') ?? '#000000';
    }
    const colorEl = srgbClr ?? schemeClr;
    const alphaEl = colorEl?.getElementsByTagName('a:alpha')[0];
    const opacity = alphaEl ? parseInt(alphaEl.getAttribute('val') ?? '100000', 10) / 100000 : 1;
    return { color, opacity };
  }

  // ─── EMU → px helper (96 dpi) ──────────────────────────────────────────
  private emuToPx(emu: string | null, fallback = 0): number {
    if (!emu) return fallback;
    return (parseInt(emu, 10) / 914400) * 96;
  }

  // ─── Glow ───────────────────────────────────────────────────────────────

  extractGlow(effectLst: Element): GlowEffect | null {
    const glow = effectLst.getElementsByTagName('a:glow')[0];
    if (!glow) return null;
    const radius = this.emuToPx(glow.getAttribute('rad'));
    if (!radius) return null;
    const { color, opacity } = this.parseColorFromEffectEl(glow);
    return { radius, color, opacity };
  }

  // ─── Inner shadow ────────────────────────────────────────────────────────

  extractInnerShadow(effectLst: Element): InnerShadow | null {
    const inner = effectLst.getElementsByTagName('a:innerShdw')[0];
    if (!inner) return null;
    const blur     = this.emuToPx(inner.getAttribute('blurRad'));
    const distance = this.emuToPx(inner.getAttribute('dist'));
    const angle    = parseInt(inner.getAttribute('dir') ?? '0', 10) / 60000;
    const { color, opacity } = this.parseColorFromEffectEl(inner);
    return { blur, distance, angle, color, opacity };
  }

  // ─── Reflection ──────────────────────────────────────────────────────────

  extractReflection(effectLst: Element): ReflectionEffect | null {
    const refl = effectLst.getElementsByTagName('a:reflection')[0];
    if (!refl) return null;
    const blur         = this.emuToPx(refl.getAttribute('blurRad'));
    const distance     = this.emuToPx(refl.getAttribute('dist'));
    const size         = parseInt(refl.getAttribute('endPos') ?? '34999', 10) / 100000;
    const startOpacity = parseInt(refl.getAttribute('stA')    ?? '70000',  10) / 100000;
    const endOpacity   = parseInt(refl.getAttribute('endA')   ?? '0',      10) / 100000;
    return { blur, distance, size, startOpacity, endOpacity };
  }

  extractCornerRadius(spPr: Element): number | null {
    const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
    if (!prstGeom) return null;
    const prst = prstGeom.getAttribute('prst');
    if (!prst) return null;

    const roundedShapes: Record<string, number> = {
      roundRect: 0.05, roundSquare: 0.05,
      round2SameRect: 0.10, round1Rect: 0.03, round2Rect: 0.10,
    };
    if (!roundedShapes[prst]) return null;

    const adjLst = prstGeom.getElementsByTagName('a:adjLst')[0];
    if (adjLst) {
      const adj = adjLst.getElementsByTagName('a:adj')[0];
      if (adj) {
        const val = adj.getAttribute('val');
        if (val) return (parseInt(val) / 100000) * 0.5;
      }
    }
    return roundedShapes[prst];
  }

  mapShapeType(prst: string): string {
    const shapeMap: Record<string, string> = {
      rect: 'rect', square: 'square', roundRect: 'roundRect', roundSquare: 'roundSquare',
      ellipse: 'ellipse', circle: 'circle', triangle: 'triangle',
      isoscelesTriangle: 'triangle', rtTriangle: 'rightTriangle',
      parallelogram: 'parallelogram', trapezoid: 'trapezoid', diamond: 'diamond',
      pentagon: 'pentagon', hexagon: 'hexagon', heptagon: 'heptagon', octagon: 'octagon',
      star4: 'star4', star5: 'star5', star6: 'star6',
      star7: 'star7', star8: 'star8', star10: 'star10', star12: 'star12',
      star16: 'star16', star24: 'star24', star32: 'star32',
      arrow: 'arrow', rightArrow: 'rightArrow', leftArrow: 'leftArrow',
      upArrow: 'upArrow', downArrow: 'downArrow',
      leftRightArrow: 'leftRightArrow', upDownArrow: 'upDownArrow', quadArrow: 'quadArrow',
      curvedUpArrow: 'curvedUpArrow', curvedDownArrow: 'curvedDownArrow',
      curvedLeftArrow: 'curvedLeftArrow', curvedRightArrow: 'curvedRightArrow',
      heart: 'heart', lightningBolt: 'lightning', sun: 'sun', moon: 'moon', cloud: 'cloud',
      line: 'line', straightConnector1: 'straightConnector1',
      bentConnector2: 'bentConnector2', bentConnector3: 'bentConnector3',
      bentConnector4: 'bentConnector4', bentConnector5: 'bentConnector5',
      curvedConnector2: 'curvedConnector2', curvedConnector3: 'curvedConnector3',
      curvedConnector4: 'curvedConnector4', curvedConnector5: 'curvedConnector5',
      speechBubble: 'speechBubble', speechBubbleOval: 'speechBubbleOval',
      calloutRectangle: 'calloutRect', calloutRoundRect: 'calloutRoundRect', calloutOval: 'calloutOval',
      flowChartProcess: 'flowChartProcess', flowChartDecision: 'flowChartDecision',
      flowChartInputOutput: 'flowChartInputOutput', flowChartTerminator: 'flowChartTerminator',
      flowChartData: 'flowChartData', flowChartDocument: 'flowChartDocument',
      flowChartMultidocument: 'flowChartMultidocument',
      flowChartPredefinedProcess: 'flowChartPredefinedProcess',
      flowChartOffPageConnector: 'flowChartOffPage', flowChartMerge: 'flowChartMerge',
      flowChartExtract: 'flowChartExtract', flowChartOr: 'flowChartOr',
      flowChartSum: 'flowChartSum', flowChartSort: 'flowChartSort',
      flowChartManualInput: 'flowChartManualInput', flowChartDelay: 'flowChartDelay',
      cube: 'cube', cylinder: 'cylinder', sphere: 'sphere', cone: 'cone',
      pyramid: 'pyramid', tetrahedron: 'tetrahedron', octahedron: 'octahedron',
      blockArcRight: 'blockArcRight', blockArcLeft: 'blockArcLeft',
      blockArcUp: 'blockArcUp', blockArcDown: 'blockArcDown',
      quadArrow2: 'quadArrow',
      ribbon: 'ribbon', ribbon2: 'ribbon2', doubleWave: 'doubleWave',
      chevron: 'chevron', chevronRight: 'chevronRight',
      actionButtonHome: 'actionHome', actionButtonHelp: 'actionHelp',
      actionButtonInformation: 'actionInfo', actionButtonSound: 'actionSound',
      actionButtonMovie: 'actionMovie', actionButtonDocument: 'actionDocument',
      actionButtonReturn: 'actionReturn', actionButtonForward: 'actionForward',
      explosion1: 'explosion16', explosion2: 'explosion32',
      plus: 'plus', cross: 'plus',
    };
    const mapped = shapeMap[prst];
    if (!mapped) console.warn(`[PPTX] Unmapped preset shape '${prst}', defaulting to rect`);
    return mapped ?? 'rect';
  }

  private extractBulletFromParagraphProperties(pPr: Element, rels: Element[]): BulletInfo | null {
    const buNone = pPr.getElementsByTagName('a:buNone')[0];
    if (buNone) return { type: 'none' };

    const buAutoNum = pPr.getElementsByTagName('a:buAutoNum')[0];
    const buChar = pPr.getElementsByTagName('a:buChar')[0];
    const buBlip = pPr.getElementsByTagName('a:buBlip')[0];

    let bullet: BulletInfo | null = null;
    if (buAutoNum) {
      bullet = {
        type: 'auto',
        numType: buAutoNum.getAttribute('type'),
        startAt: buAutoNum.getAttribute('startAt') ? parseInt(buAutoNum.getAttribute('startAt')!, 10) : null,
      };
    } else if (buChar) {
      bullet = { type: 'char', char: buChar.getAttribute('char') ?? '•' };
    } else if (buBlip) {
      const embedId = buBlip.getAttribute('r:embed') ?? buBlip.getAttribute('r:link');
      bullet = { type: 'picture', imageSrc: this.resolveRelationshipImage(rels, embedId) };
    }

    if (!bullet) return null;
    this.applyBulletDecorationsFromParagraphProperties(pPr, bullet);
    return bullet;
  }

  private applyBulletDecorationsFromParagraphProperties(pPr: Element, bullet: BulletInfo): void {
    const buFont = pPr.getElementsByTagName('a:buFont')[0];
    if (buFont) {
      const typeface = buFont.getAttribute('typeface');
      if (typeface) bullet.font = typeface;
    }
    if (pPr.getElementsByTagName('a:buFontTx')[0]) {
      bullet.followTextFont = true;
      bullet.font = null;
    }

    const buClr = pPr.getElementsByTagName('a:buClr')[0];
    if (buClr) {
      bullet.color = this.backgroundExtractor.extractColor(buClr);
    }
    if (pPr.getElementsByTagName('a:buClrTx')[0]) {
      bullet.followTextColor = true;
      bullet.color = null;
    }

    const buSzPct = pPr.getElementsByTagName('a:buSzPct')[0];
    if (buSzPct) {
      const pctVal = parseInt(buSzPct.getAttribute('val') ?? '0', 10);
      if (!Number.isNaN(pctVal) && pctVal > 0) bullet.sizePct = pctVal / 1000;
    }
    const buSzPts = pPr.getElementsByTagName('a:buSzPts')[0];
    if (buSzPts) {
      const ptsVal = parseInt(buSzPts.getAttribute('val') ?? '0', 10);
      if (!Number.isNaN(ptsVal) && ptsVal > 0) bullet.sizePts = ptsVal / 100;
    }
    if (pPr.getElementsByTagName('a:buSzTx')[0]) {
      bullet.followTextSize = true;
      delete bullet.sizePct;
      delete bullet.sizePts;
    }
  }

  private extractListStyleLevelFormatting(
    txBody: Element,
    lvl: number,
    rels: Element[],
    baseDefaults: LevelFormatting,
  ): Partial<LevelFormatting> {
    const lstStyle = txBody.getElementsByTagName('a:lstStyle')[0];
    if (!lstStyle) return {};

    const targetLevel = Math.max(1, Math.min(9, lvl + 1));
    const levelEl = lstStyle.getElementsByTagName(`a:lvl${targetLevel}pPr`)[0]
      ?? lstStyle.getElementsByTagName('a:defPPr')[0]
      ?? null;
    if (!levelEl) return {};

    const parsed: Partial<LevelFormatting> = {};

    const algn = levelEl.getAttribute('algn');
    if (algn === 'ctr') parsed.align = 'center';
    else if (algn === 'r') parsed.align = 'right';
    else if (algn === 'just') parsed.align = 'justify';
    else if (algn === 'l') parsed.align = 'left';

    const marLAttr = levelEl.getAttribute('marL');
    if (marLAttr !== null) {
      const marL = parseInt(marLAttr, 10);
      if (!Number.isNaN(marL)) parsed.marLEm = (marL / 12700) / 18;
    }

    const indentAttr = levelEl.getAttribute('indent');
    if (indentAttr !== null) {
      const indent = parseInt(indentAttr, 10);
      if (!Number.isNaN(indent)) parsed.indentEm = (indent / 12700) / 18;
    }

    const baseFontSizePt = (() => {
      const levelDefRPr = levelEl.getElementsByTagName('a:defRPr')[0];
      const sz = levelDefRPr?.getAttribute('sz');
      const parsedSize = sz ? parseInt(sz, 10) / 100 : NaN;
      if (Number.isFinite(parsedSize) && parsedSize > 0) return parsedSize;
      if (typeof baseDefaults.fontSize === 'number' && baseDefaults.fontSize > 0) return baseDefaults.fontSize;
      return 18;
    })();

    const parseSpacing = (node: Element | undefined): number | null => {
      if (!node) return null;
      const spcPts = node.getElementsByTagName('a:spcPts')[0];
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) return (val / 100) / baseFontSizePt;
      }
      const spcPct = node.getElementsByTagName('a:spcPct')[0];
      if (spcPct) {
        const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) return val / 100000;
      }
      return null;
    };

    const before = parseSpacing(levelEl.getElementsByTagName('a:spcBef')[0]);
    if (before !== null) parsed.spaceBeforeEm = before;
    const after = parseSpacing(levelEl.getElementsByTagName('a:spcAft')[0]);
    if (after !== null) parsed.spaceAfterEm = after;

    const lnSpc = levelEl.getElementsByTagName('a:lnSpc')[0];
    if (lnSpc) {
      const spcPts = lnSpc.getElementsByTagName('a:spcPts')[0];
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) parsed.lineHeight = (val / 100) / baseFontSizePt;
      }
      const spcPct = lnSpc.getElementsByTagName('a:spcPct')[0];
      if (spcPct) {
        const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) parsed.lineHeight = val / 100000;
      }
    }

    const defRPr = levelEl.getElementsByTagName('a:defRPr')[0];
    if (defRPr) {
      const sz = defRPr.getAttribute('sz');
      if (sz) parsed.fontSize = parseInt(sz, 10) / 100;

      const solidFill = defRPr.getElementsByTagName('a:solidFill')[0];
      const levelColor = this.backgroundExtractor.extractColor(solidFill);
      if (levelColor) parsed.color = levelColor;

      const latin = defRPr.getElementsByTagName('a:latin')[0];
      if (latin) {
        const typeface = latin.getAttribute('typeface');
        if (typeface) {
          if (typeface === '+mj-lt' && this.themeExtractor) parsed.fontFamily = this.themeExtractor.getTitleFont();
          else if (typeface === '+mn-lt' && this.themeExtractor) parsed.fontFamily = this.themeExtractor.getBodyFont();
          else if (!typeface.startsWith('+')) parsed.fontFamily = typeface;
        }
      }
    }

    const levelBullet = this.extractBulletFromParagraphProperties(levelEl, rels);
    if (levelBullet) parsed.bullet = levelBullet;
    else if (!baseDefaults.bullet && lvl > 0) parsed.bullet = { type: 'char', char: '•' };

    return parsed;
  }

  private resolveRelationshipImage(rels: Element[], embedId: string | null): string | null {
    if (!embedId) return null;
    const rel = rels.find(r => r.getAttribute('Id') === embedId);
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

  extractShapeText(
    txBody: Element,
    textDefaults: LevelFormatting | null = null,
    rels: Element[] = [],
    slideNumber: number | null = null,
  ): TextRun[][] | null {
    const paragraphs = txBody.getElementsByTagName('a:p');
    const textParts: TextRun[][] = [];

    const BASE_FONT_SIZE_PT = 18;
    const EMU_PER_POINT = 12700;
    const PERCENT_DENOM = 100000;

    const themeColor = this.themeExtractor ? this.themeExtractor.getDefaultTextColor() : '#000000';
    const themeFont = this.themeExtractor ? this.themeExtractor.getBodyFont() : 'Calibri';

    const defaultColor = textDefaults?.color ?? themeColor;
    const defaultFont = textDefaults?.fontFamily ?? themeFont;
    const defaultFontSize = textDefaults?.fontSize ?? null;
    const defaultBold = textDefaults?.bold ?? false;
    const defaultItalic = textDefaults?.italic ?? false;
    const defaultAlign = textDefaults?.align ?? 'left';

    for (const para of paragraphs) {
      const pPr = para.getElementsByTagName('a:pPr')[0];
      let align = defaultAlign;
      let paraFontSize: number | null = defaultFontSize ?? null;
      let paraColor: HexColor | null = null;
      let paraFontFamily: string | null = null;
      let spaceBeforeEm: number | null = null;
      let spaceAfterEm: number | null = null;
      let lineHeight: number | null = null;
      let lvl = 0;
      let bullet: BulletInfo | null = null;
      let marLEm: number | null = null;
      let indentEm: number | null = null;

      const lvlAttr = pPr?.getAttribute('lvl') ?? null;
      if (lvlAttr !== null) {
        const parsed = parseInt(lvlAttr, 10);
        if (!Number.isNaN(parsed)) lvl = Math.max(0, parsed);
      }

      const levelDefaults = this.extractListStyleLevelFormatting(txBody, lvl, rels, textDefaults ?? {
        fontSize: defaultFontSize,
        fontFamily: defaultFont,
        color: defaultColor,
        bold: defaultBold,
        italic: defaultItalic,
        align: defaultAlign,
        marLEm: null,
        indentEm: null,
        spaceBeforeEm: null,
        spaceAfterEm: null,
        lineHeight: null,
        bullet: null,
      });

      if (levelDefaults.align) align = levelDefaults.align;
      if (typeof levelDefaults.fontSize === 'number') paraFontSize = levelDefaults.fontSize;
      if (levelDefaults.color) paraColor = levelDefaults.color;
      if (levelDefaults.fontFamily) paraFontFamily = levelDefaults.fontFamily;
      if (typeof levelDefaults.marLEm === 'number') marLEm = levelDefaults.marLEm;
      if (typeof levelDefaults.indentEm === 'number') indentEm = levelDefaults.indentEm;
      if (typeof levelDefaults.spaceBeforeEm === 'number') spaceBeforeEm = levelDefaults.spaceBeforeEm;
      if (typeof levelDefaults.spaceAfterEm === 'number') spaceAfterEm = levelDefaults.spaceAfterEm;
      if (typeof levelDefaults.lineHeight === 'number') lineHeight = levelDefaults.lineHeight;
      if (levelDefaults.bullet) bullet = levelDefaults.bullet;

      if (pPr) {
        const algn = pPr.getAttribute('algn');
        if (algn === 'ctr') align = 'center';
        else if (algn === 'r') align = 'right';
        else if (algn === 'just') align = 'justify';
        else if (algn === 'l') align = 'left';

        const marLAttr = pPr.getAttribute('marL');
        if (marLAttr !== null) {
          const marL = parseInt(marLAttr, 10);
          if (!Number.isNaN(marL)) marLEm = (marL / EMU_PER_POINT) / BASE_FONT_SIZE_PT;
        }

        const indentAttr = pPr.getAttribute('indent');
        if (indentAttr !== null) {
          const indent = parseInt(indentAttr, 10);
          if (!Number.isNaN(indent)) indentEm = (indent / EMU_PER_POINT) / BASE_FONT_SIZE_PT;
        }

        const paragraphBullet = this.extractBulletFromParagraphProperties(pPr, rels);
        if (paragraphBullet) bullet = paragraphBullet;
        else if (!bullet && lvlAttr !== null) bullet = { type: 'char', char: '•' };

        const defRPr = pPr.getElementsByTagName('a:defRPr')[0];
        if (defRPr) {
          const sz = defRPr.getAttribute('sz');
          if (sz) paraFontSize = parseInt(sz) / 100;
          const solidFill = defRPr.getElementsByTagName('a:solidFill')[0];
          paraColor = this.backgroundExtractor.extractColor(solidFill);
          const latin = defRPr.getElementsByTagName('a:latin')[0];
          if (latin) {
            const typeface = latin.getAttribute('typeface');
            if (typeface) {
              if (typeface === '+mj-lt' && this.themeExtractor) paraFontFamily = this.themeExtractor.getTitleFont();
              else if (typeface === '+mn-lt' && this.themeExtractor) paraFontFamily = this.themeExtractor.getBodyFont();
              else if (!typeface.startsWith('+')) paraFontFamily = typeface;
            }
          }
        }

        const parseSpacing = (node: Element | undefined): number | null => {
          if (!node) return null;
          const fontSizePt = (typeof paraFontSize === 'number' && paraFontSize > 0)
            ? paraFontSize
            : BASE_FONT_SIZE_PT;
          const spcPts = node.getElementsByTagName('a:spcPts')[0];
          if (spcPts) {
            const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
            if (!Number.isNaN(val)) return (val / 100) / fontSizePt;
          }
          const spcPct = node.getElementsByTagName('a:spcPct')[0];
          if (spcPct) {
            const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
            if (!Number.isNaN(val)) return val / PERCENT_DENOM;
          }
          return null;
        };

        spaceBeforeEm = parseSpacing(pPr.getElementsByTagName('a:spcBef')[0]);
        spaceAfterEm = parseSpacing(pPr.getElementsByTagName('a:spcAft')[0]);

        const lnSpc = pPr.getElementsByTagName('a:lnSpc')[0];
        if (lnSpc) {
          const fontSizePt = (typeof paraFontSize === 'number' && paraFontSize > 0)
            ? paraFontSize
            : BASE_FONT_SIZE_PT;
          const spcPts = lnSpc.getElementsByTagName('a:spcPts')[0];
          if (spcPts) {
            const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
            if (!Number.isNaN(val)) lineHeight = (val / 100) / fontSizePt;
          }
          const spcPct = lnSpc.getElementsByTagName('a:spcPct')[0];
          if (spcPct) {
            const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
            if (!Number.isNaN(val)) lineHeight = val / PERCENT_DENOM;
          }
        }
      }

      const paraText: TextRun[] = [];
      const runNodes = Array.from(para.childNodes).filter(
        (n): n is Element => n.nodeType === Node.ELEMENT_NODE && ((n as Element).tagName === 'a:r' || (n as Element).tagName === 'a:fld'),
      );

      for (const run of runNodes) {
        const isField = run.tagName === 'a:fld';
        const textEl = run.getElementsByTagName('a:t')[0];
        let runText = textEl ? (textEl.textContent ?? '') : '';

        if (isField) {
          const fieldType = (run.getAttribute('type') ?? '').toLowerCase();
          if (fieldType.includes('slidenum') && slideNumber !== null) runText = String(slideNumber);
        }

        if (runText) {
          const rPr = run.getElementsByTagName('a:rPr')[0];
          let color: HexColor | null = null;
          let hasExplicitColor = false;
          let fontSize: number | null = null;
          let fontFamily: string | null = null;
          let bold = defaultBold as boolean;
          let italic = defaultItalic as boolean;
          let underline = false;
          let strikethrough = false;
          let superscript = false;
          let subscript = false;
          let textTransform = 'none';
          let highlight: HexColor | null = null;
          let shadow: any = null;
          let glow: import('../types').GlowEffect | null = null;
          let link: HyperlinkResult | null = null;

          if (rPr) {
            const solidFill = rPr.getElementsByTagName('a:solidFill')[0];
            color = this.backgroundExtractor.extractColor(solidFill);
            hasExplicitColor = !!color;

            const sz = rPr.getAttribute('sz');
            if (sz) fontSize = parseInt(sz) / 100;

            const latin = rPr.getElementsByTagName('a:latin')[0];
            if (latin) {
              const typeface = latin.getAttribute('typeface');
              if (typeface) {
                if (typeface === '+mj-lt' && this.themeExtractor) fontFamily = this.themeExtractor.getTitleFont();
                else if (typeface === '+mn-lt' && this.themeExtractor) fontFamily = this.themeExtractor.getBodyFont();
                else if (!typeface.startsWith('+')) fontFamily = typeface;
              }
            }

            if (rPr.hasAttribute('b')) bold = rPr.getAttribute('b') === '1';
            if (rPr.hasAttribute('i')) italic = rPr.getAttribute('i') === '1';
            const u = rPr.getAttribute('u');
            underline = !!u && u !== 'none';
            const s = rPr.getAttribute('strike');
            strikethrough = !!s && s !== 'noStrike';

            const baseline = rPr.getAttribute('baseline');
            if (baseline) {
              const val = parseInt(baseline, 10);
              if (!Number.isNaN(val)) { superscript = val > 0; subscript = val < 0; }
            }

            const cap = rPr.getAttribute('cap');
            if (cap === 'small') textTransform = 'small-caps';
            else if (cap === 'all') textTransform = 'uppercase';

            const highlightFill = rPr.getElementsByTagName('a:highlight')[0];
            if (highlightFill) highlight = this.backgroundExtractor.extractColor(highlightFill) ?? '#ffff00';

            const outerShdw = rPr.getElementsByTagName('a:outerShdw')[0];
            if (outerShdw) {
              const dist = parseInt(outerShdw.getAttribute('dist') ?? '0', 10);
              const dir = parseInt(outerShdw.getAttribute('dir') ?? '2700000', 10);
              const blur = parseInt(outerShdw.getAttribute('blurRad') ?? '0', 10);
              const rad = (dir * Math.PI) / 10800000;
              const colorEl = outerShdw.getElementsByTagName('a:srgbClr')[0];
              const colorVal = colorEl ? colorEl.getAttribute('val') : '000000';
              const alphaEl = outerShdw.getElementsByTagName('a:alpha')[0];
              const alpha = alphaEl ? parseInt(alphaEl.getAttribute('val') ?? '100000', 10) / 100000 : 1;
              shadow = {
                offsetX: (dist / EMU_PER_POINT) * Math.cos(rad),
                offsetY: (dist / EMU_PER_POINT) * Math.sin(rad),
                blur: blur / EMU_PER_POINT,
                color: `#${colorVal}`,
                opacity: alpha,
              };
            }

            const glowEl = rPr.getElementsByTagName('a:glow')[0];
            if (glowEl) {
              const radEmu = parseInt(glowEl.getAttribute('rad') ?? '0', 10);
              if (radEmu > 0) {
                const glowColor = glowEl.getElementsByTagName('a:srgbClr')[0];
                const glowScheme = glowEl.getElementsByTagName('a:schemeClr')[0];
                let gc: string = '#000000';
                if (glowColor) gc = '#' + (glowColor.getAttribute('val') ?? '000000');
                else if (glowScheme) gc = this.themeExtractor?.getSchemeColor(glowScheme.getAttribute('val') ?? '') ?? '#000000';
                const glowColorEl = glowColor ?? glowScheme;
                const glowAlphaEl = glowColorEl?.getElementsByTagName('a:alpha')[0];
                const glowOpacity = glowAlphaEl ? parseInt(glowAlphaEl.getAttribute('val') ?? '100000', 10) / 100000 : 1;
                glow = { radius: (radEmu / 914400) * 96, color: gc, opacity: glowOpacity };
              }
            }

            const hlinkClick = rPr.getElementsByTagName('a:hlinkClick')[0];
            if (hlinkClick) {
              const relId = hlinkClick.getAttribute('r:id') ?? hlinkClick.getAttribute('id');
              if (relId && Array.isArray(rels)) link = this.resolveHyperlink(rels, relId);
            }
          }

          if (!fontSize) fontSize = paraFontSize;
          if (!color) color = paraColor ?? defaultColor;
          if (link && !hasExplicitColor && !paraColor && this.themeExtractor) {
            color = this.themeExtractor.getHyperlinkColor();
          }
          if (!fontFamily) fontFamily = paraFontFamily ?? defaultFont;

          paraText.push({
            text: runText, color, fontSize, fontFamily,
            bold, italic, underline, strikethrough, superscript, subscript,
            textTransform, highlight, shadow, glow, link: link as any, align,
          });
        }
      }

      if (paraText.length === 0) {
        const directTexts = para.getElementsByTagName('a:t');
        for (const t of directTexts) {
          const txt = t?.textContent;
          if (txt?.trim()) {
            paraText.push({
              text: txt, color: paraColor ?? defaultColor,
              fontSize: paraFontSize, fontFamily: paraFontFamily ?? defaultFont,
              bold: defaultBold as boolean, italic: defaultItalic as boolean,
              underline: false, strikethrough: false, superscript: false, subscript: false,
              textTransform: 'none', highlight: null, shadow: null, glow: null, link: null, align,
            });
          }
        }
      }

      if (paraText.length > 0) {
        if (marLEm === null && textDefaults && typeof textDefaults.marLEm === 'number') marLEm = textDefaults.marLEm;
        if (indentEm === null && textDefaults && typeof textDefaults.indentEm === 'number') indentEm = textDefaults.indentEm;
        if (spaceBeforeEm === null && textDefaults && typeof textDefaults.spaceBeforeEm === 'number') spaceBeforeEm = textDefaults.spaceBeforeEm;
        if (spaceAfterEm === null && textDefaults && typeof textDefaults.spaceAfterEm === 'number') spaceAfterEm = textDefaults.spaceAfterEm;
        if (lineHeight === null && textDefaults && typeof textDefaults.lineHeight === 'number') lineHeight = textDefaults.lineHeight;

        (paraText[0] as any).lvl = lvl;
        if (!bullet && textDefaults?.bullet) bullet = textDefaults.bullet as BulletInfo;
        if (bullet) paraText[0].bullet = bullet;
        if (typeof marLEm === 'number') paraText[0].marLEm = marLEm;
        if (typeof indentEm === 'number') paraText[0].indentEm = indentEm;
        if (typeof spaceBeforeEm === 'number') paraText[0].spaceBeforeEm = spaceBeforeEm;
        if (typeof spaceAfterEm === 'number') paraText[0].spaceAfterEm = spaceAfterEm;
        if (typeof lineHeight === 'number') paraText[0].lineHeight = lineHeight;
        textParts.push(paraText);
      }
    }

    return textParts.length > 0 ? textParts : null;
  }

  resolveHyperlink(rels: Element[], relId: string): HyperlinkResult | null {
    if (!Array.isArray(rels) || !relId) return null;
    const rel = rels.find(r => r && r.getAttribute && r.getAttribute('Id') === relId);
    if (!rel) return null;

    const target = rel.getAttribute('Target') ?? '';
    const targetMode = (rel.getAttribute('TargetMode') ?? '').toLowerCase();
    const isExternal = targetMode === 'external' || /^https?:\/\//i.test(target) || /^mailto:/i.test(target);

    if (isExternal) return { kind: 'url', href: target };

    const m = target.match(/slide(\d+)\.xml$/i);
    if (m) {
      return { kind: 'slide', slideIndex: Math.max(0, parseInt(m[1], 10) - 1) };
    }
    return { kind: 'internal', target };
  }

  getParagraphLevel(txBody: Element): number {
    const firstPara = txBody.getElementsByTagName('a:p')[0];
    if (firstPara) {
      const pPr = firstPara.getElementsByTagName('a:pPr')[0];
      if (pPr) {
        const lvlAttr = pPr.getAttribute('lvl');
        const lvl = lvlAttr !== null ? parseInt(lvlAttr, 10) : NaN;
        if (!Number.isNaN(lvl)) return Math.min(9, Math.max(1, lvl + 1));
      }
    }
    return 1;
  }

  extractCustomGeometry(custGeom: Element): CustomGeometry | null {
    if (!custGeom) return null;

    const geometry: CustomGeometry = [];
    const defaultWidth = 21600;
    const defaultHeight = 21600;

    const pathLst = custGeom.getElementsByTagName('a:pathLst')[0];
    if (pathLst) {
      for (const path of pathLst.getElementsByTagName('a:path')) {
        const w = parseInt(path.getAttribute('w') ?? String(defaultWidth));
        const h = parseInt(path.getAttribute('h') ?? String(defaultHeight));
        const fill = path.getAttribute('fill') ?? 'norm';
        const stroke = path.getAttribute('stroke') !== 'false';
        geometry.push({ d: this.extractPathData(path, w, h), w, h, fill, stroke: stroke ? 'true' : 'false' });
      }
    }

    return geometry.length > 0 ? geometry : null;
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
    const childNodes = Array.from(pathElement.childNodes).filter(
      (n): n is Element => n.nodeType === Node.ELEMENT_NODE,
    );

    for (const child of childNodes) {
      const tag = child.tagName;
      if (tag === 'a:moveTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) commands.push(`M ${toPct(pt.getAttribute('x'), safeWidth)} ${toPct(pt.getAttribute('y'), safeHeight)}`);
      } else if (tag === 'a:lnTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) commands.push(`L ${toPct(pt.getAttribute('x'), safeWidth)} ${toPct(pt.getAttribute('y'), safeHeight)}`);
      } else if (tag === 'a:quadBezTo') {
        const pts = child.getElementsByTagName('a:pt');
        if (pts.length >= 2) {
          const c1 = `${toPct(pts[0].getAttribute('x'), safeWidth)} ${toPct(pts[0].getAttribute('y'), safeHeight)}`;
          const end = `${toPct(pts[1].getAttribute('x'), safeWidth)} ${toPct(pts[1].getAttribute('y'), safeHeight)}`;
          commands.push(`Q ${c1} ${end}`);
        }
      } else if (tag === 'a:cubicBezTo') {
        const pts = child.getElementsByTagName('a:pt');
        if (pts.length >= 3) {
          const coords = Array.from(pts).slice(0, 3).map(p => `${toPct(p.getAttribute('x'), safeWidth)} ${toPct(p.getAttribute('y'), safeHeight)}`);
          commands.push(`C ${coords.join(' ')}`);
        }
      } else if (tag === 'a:arcTo') {
        const pt = child.getElementsByTagName('a:pt')[0];
        if (pt) commands.push(`L ${toPct(pt.getAttribute('x'), safeWidth)} ${toPct(pt.getAttribute('y'), safeHeight)}`);
      } else if (tag === 'a:close') {
        commands.push('Z');
      }
    }
    return commands.join(' ');
  }
}
