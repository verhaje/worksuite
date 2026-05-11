import { IElementParser, IParseContext, IDocumentElement, IStyleProperties, IThemeFillStyle, IThemeLineStyle } from '../interfaces';
import { ImageElement } from '../models';
import { NAMESPACES } from './namespaces';

/**
 * Single Responsibility: parses <w:drawing> elements containing images.
 */
export class ImageParser implements IElementParser {
  private currentThemeColorMap?: Map<string, string>;
  private currentThemeFormatScheme?: IParseContext['themeFormatScheme'];

  constructor(private readonly relMap?: ReadonlyMap<string, string>) {}

  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    return node.getElementsByTagNameNS(NAMESPACES.a, 'blip').length > 0;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    this.currentThemeColorMap = context.themeColorMap;
    this.currentThemeFormatScheme = context.themeFormatScheme;

    // Look for blip element which contains the relationship ID
    const blips = node.getElementsByTagNameNS(NAMESPACES.a, 'blip');
    if (blips.length === 0) return null;

    const blip = blips[0];
    const embedId = blip.getAttributeNS(NAMESPACES.r, 'embed');
    if (!embedId) return null;

    const imageSrc = context.imageMap.get(embedId);
    if (!imageSrc) return null;

    const style: IStyleProperties = {};

    // Try to get extent for sizing
    const extents = node.getElementsByTagNameNS(NAMESPACES.wp, 'extent');
    if (extents.length > 0) {
      const cx = extents[0].getAttribute('cx');
      const cy = extents[0].getAttribute('cy');
      if (cx) style.width = `${this.emuToPx(cx)}px`;
      if (cy) style.height = `${this.emuToPx(cy)}px`;
    }

    this.applyRelativeSize(node, style);

    this.extractSpacing(node, style);
    this.extractPosition(node, style);
    this.extractFrameStyling(node, style);
    this.extractEffects(node, style);
    this.extractCrop(node, style);
    this.extractTransparency(blip, style);
    this.extractHyperlink(node, style);

    return new ImageElement(imageSrc, 'Document image', style);
  }

  private extractSpacing(node: Element, style: IStyleProperties): void {
    const anchor = node.getElementsByTagNameNS(NAMESPACES.wp, 'anchor').item(0);
    if (!anchor) return;

    const distTop = anchor.getAttribute('distT');
    const distBottom = anchor.getAttribute('distB');
    const distLeft = anchor.getAttribute('distL');
    const distRight = anchor.getAttribute('distR');

    if (distTop) style.marginTop = `${this.emuToPx(distTop)}px`;
    if (distBottom) style.marginBottom = `${this.emuToPx(distBottom)}px`;
    if (distLeft) style.marginLeft = `${this.emuToPx(distLeft)}px`;
    if (distRight) style.marginRight = `${this.emuToPx(distRight)}px`;
  }

  private extractPosition(node: Element, style: IStyleProperties): void {
    const anchor = node.getElementsByTagNameNS(NAMESPACES.wp, 'anchor').item(0);
    if (!anchor) {
      return;
    }

    style.display = 'block';

    const simplePos = anchor.getElementsByTagNameNS(NAMESPACES.wp, 'simplePos').item(0);
    const usesSimplePos = anchor.getAttribute('simplePos') === '1';
    if (usesSimplePos && simplePos) {
      const x = simplePos.getAttribute('x');
      const y = simplePos.getAttribute('y');
      style.position = 'absolute';
      if (x) style.left = `${this.emuToPx(x)}px`;
      if (y) style.top = `${this.emuToPx(y)}px`;
    }

    const horizontal = anchor.getElementsByTagNameNS(NAMESPACES.wp, 'positionH').item(0);
    const vertical = anchor.getElementsByTagNameNS(NAMESPACES.wp, 'positionV').item(0);
    const relativeFromH = horizontal?.getAttribute('relativeFrom');
    const relativeFromV = vertical?.getAttribute('relativeFrom');
    const isPageRelative = relativeFromH === 'page' || relativeFromV === 'page';

    if (isPageRelative) {
      style.position = 'absolute';
      style.isPageRelative = true;
      const behindDoc = anchor.getAttribute('behindDoc');
      style.zIndex = behindDoc === '1' ? '-1' : '1';
    }

    if (horizontal) {
      const align = horizontal.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0)?.textContent?.trim();
      const offset = horizontal.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0)?.textContent?.trim();

      if (isPageRelative) {
        if (align === 'right') {
          style.right = '0';
        } else if (align === 'center') {
          style.left = '50%';
          style.transform = (style.transform ?? '') + ' translateX(-50%)';
        } else if (align === 'left') {
          style.left = '0';
        }
      } else if (align === 'left') {
        style.marginRight = style.marginRight ?? 'auto';
        style.float = 'left';
      } else if (align === 'right') {
        style.marginLeft = style.marginLeft ?? 'auto';
        style.float = 'right';
      } else if (align === 'center') {
        style.marginLeft = 'auto';
        style.marginRight = 'auto';
        style.float = 'none';
      }

      if (offset) {
        style.position = style.position ?? 'relative';
        style.left = `${this.emuToPx(offset)}px`;
      }
    }

    if (vertical) {
      const align = vertical.getElementsByTagNameNS(NAMESPACES.wp, 'align').item(0)?.textContent?.trim();
      const offset = vertical.getElementsByTagNameNS(NAMESPACES.wp, 'posOffset').item(0)?.textContent?.trim();
      if (offset) {
        style.position = style.position ?? 'relative';
        style.top = `${this.emuToPx(offset)}px`;
      } else if (isPageRelative) {
        if (align === 'bottom') {
          style.bottom = '0';
        } else if (align === 'center') {
          style.top = '50%';
          style.transform = (style.transform ?? '') + ' translateY(-50%)';
        } else if (align === 'top') {
          style.top = '0';
        }
      }
    }

    const wrapNone = anchor.getElementsByTagNameNS(NAMESPACES.wp, 'wrapNone').item(0);
    if (wrapNone) {
      style.float = 'none';
    }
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

  private extractFrameStyling(node: Element, style: IStyleProperties): void {
    const shapeProps = node.getElementsByTagNameNS(NAMESPACES.pic, 'spPr').item(0);
    if (!shapeProps) {
      return;
    }

    let hasLine = false;
    const line = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'ln').item(0);
    if (line) {
      const widthEmu = line.getAttribute('w');
      const borderWidthPx = widthEmu ? Math.max(1, Math.round(this.emuToPx(widthEmu))) : 1;
      const borderColor = this.extractColorFromContainer(line) ?? '#000000';
      const borderStyle = this.extractBorderDashStyle(line);
      style.borderTop = `${borderWidthPx}px ${borderStyle} ${borderColor}`;
      style.borderRight = `${borderWidthPx}px ${borderStyle} ${borderColor}`;
      style.borderBottom = `${borderWidthPx}px ${borderStyle} ${borderColor}`;
      style.borderLeft = `${borderWidthPx}px ${borderStyle} ${borderColor}`;
      hasLine = true;
    }

    let hasFill = false;
    const fillColor = this.extractColorFromContainer(shapeProps);
    if (fillColor) {
      style.backgroundColor = fillColor;
      hasFill = true;
    }

    const styleRef = this.findDirectDrawingChild(shapeProps, 'style');
    if (styleRef) {
      if (!hasFill) {
        this.applyThemeFillReference(styleRef, style);
      }
      if (!hasLine) {
        this.applyThemeLineReference(styleRef, style);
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
  }

  private resolveReferencedFillStyle(fillRef: Element): IThemeFillStyle | null {
    const idx = Number.parseInt(fillRef.getAttribute('idx') ?? '', 10);
    const fromScheme = Number.isFinite(idx)
      ? this.currentThemeFormatScheme?.fillStyles[idx - 1]
      : undefined;
    if (!fromScheme) {
      return null;
    }

    const overrideColor = this.extractColorValue(fillRef);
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

    const overrideColor = this.extractColorValue(lineRef);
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

  private extractBorderDashStyle(line: Element): string {
    const presetDash = line.getElementsByTagNameNS(NAMESPACES.a, 'prstDash').item(0);
    const value = presetDash?.getAttribute('val');
    if (!value) return 'solid';
    if (value.includes('dash')) return 'dashed';
    if (value.includes('dot')) return 'dotted';
    return 'solid';
  }

  private extractColorFromContainer(container: Element): string | null {
    const solidFill = container.getElementsByTagNameNS(NAMESPACES.a, 'solidFill').item(0);
    if (solidFill) {
      const color = this.extractColorValue(solidFill);
      if (color) return color;
    }

    const lineColorNode = container.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)
      ?? container.getElementsByTagNameNS(NAMESPACES.a, 'schemeClr').item(0)
      ?? container.getElementsByTagNameNS(NAMESPACES.a, 'prstClr').item(0);
    if (lineColorNode) {
      return this.resolveColorNode(lineColorNode);
    }

    return null;
  }

  private extractColorValue(fill: Element): string | null {
    const colorNode = fill.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)
      ?? fill.getElementsByTagNameNS(NAMESPACES.a, 'schemeClr').item(0)
      ?? fill.getElementsByTagNameNS(NAMESPACES.a, 'prstClr').item(0);
    return colorNode ? this.resolveColorNode(colorNode) : null;
  }

  private resolveColorNode(colorNode: Element): string | null {
    const localName = colorNode.localName;
    let baseHex: string | null = null;

    if (localName === 'srgbClr') {
      const rgb = colorNode.getAttribute('val');
      if (rgb) {
        baseHex = rgb;
      }
    } else if (localName === 'schemeClr') {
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
    } else if (localName === 'prstClr') {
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
      }

      rgb.r = this.clampChannel(rgb.r);
      rgb.g = this.clampChannel(rgb.g);
      rgb.b = this.clampChannel(rgb.b);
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

  /**
   * Parses <a:effectLst><a:outerShdw> shadow properties from <pic:spPr>.
   */
  private extractEffects(node: Element, style: IStyleProperties): void {
    const shapeProps = node.getElementsByTagNameNS(NAMESPACES.pic, 'spPr').item(0);
    if (!shapeProps) return;

    const outerShdw = shapeProps.getElementsByTagNameNS(NAMESPACES.a, 'outerShdw').item(0);
    if (!outerShdw) return;

    const blurRad = outerShdw.getAttribute('blurRad');
    const dist = outerShdw.getAttribute('dist');
    const dir = outerShdw.getAttribute('dir');

    const blurPx = blurRad ? this.emuToPx(blurRad) : 4;
    const distPx = dist ? this.emuToPx(dist) : 4;
    // dir is in 60000ths of a degree; 0 = right, 5400000 = down (90°)
    const dirDeg = dir ? Number.parseInt(dir, 10) / 60000 : 45;
    const dirRad = (dirDeg * Math.PI) / 180;
    const offsetX = Math.round(distPx * Math.cos(dirRad));
    const offsetY = Math.round(distPx * Math.sin(dirRad));

    const shadowColorNode = outerShdw.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)
      ?? outerShdw.getElementsByTagNameNS(NAMESPACES.a, 'schemeClr').item(0)
      ?? outerShdw.getElementsByTagNameNS(NAMESPACES.a, 'prstClr').item(0);
    const shadowColor = shadowColorNode ? this.resolveColorNode(shadowColorNode) : '#000000';
    const alphaNode = outerShdw.getElementsByTagNameNS(NAMESPACES.a, 'alpha').item(0);
    const alphaVal = alphaNode ? Number.parseInt(alphaNode.getAttribute('val') ?? '40000', 10) : 40000;
    const shadowOpacity = (alphaVal / 100000).toFixed(2);

    style.shadowColor = shadowColor ?? '#000000';
    style.shadowBlur = `${Math.round(blurPx)}px`;
    style.shadowOffsetX = `${offsetX}px`;
    style.shadowOffsetY = `${offsetY}px`;
    style.shadowOpacity = shadowOpacity;
  }

  /**
   * Parses <a:srcRect> crop values from <pic:blipFill>.
   * Values in OOXML are in 1/100000 percent units (10000 = 10%).
   */
  private extractCrop(node: Element, style: IStyleProperties): void {
    const srcRect = node.getElementsByTagNameNS(NAMESPACES.a, 'srcRect').item(0);
    if (!srcRect) return;

    const l = srcRect.getAttribute('l');
    const t = srcRect.getAttribute('t');
    const r = srcRect.getAttribute('r');
    const b = srcRect.getAttribute('b');

    if (l) style.cropLeft = Number.parseInt(l, 10) / 1000;
    if (t) style.cropTop = Number.parseInt(t, 10) / 1000;
    if (r) style.cropRight = Number.parseInt(r, 10) / 1000;
    if (b) style.cropBottom = Number.parseInt(b, 10) / 1000;
  }

  /**
   * Parses <a:alphaModFix> transparency from the blip element.
   * amt in 1/1000 percent units (100000 = fully opaque).
   */
  private extractTransparency(blip: Element, style: IStyleProperties): void {
    const alphaModFix = blip.getElementsByTagNameNS(NAMESPACES.a, 'alphaModFix').item(0);
    if (!alphaModFix) return;

    const amt = alphaModFix.getAttribute('amt');
    if (!amt) return;

    const opacity = Number.parseInt(amt, 10) / 100000;
    style.opacity = opacity.toFixed(2);
  }

  /**
   * Parses <a:hlinkClick> hyperlink from <pic:nvPicPr><pic:cNvPr>.
   * Uses the relMap provided at construction to resolve relationship IDs to URLs.
   */
  private extractHyperlink(node: Element, style: IStyleProperties): void {
    if (!this.relMap) return;

    const cNvPr = node.getElementsByTagNameNS(NAMESPACES.pic, 'cNvPr').item(0);
    if (!cNvPr) return;

    const hlinkClick = cNvPr.getElementsByTagNameNS(NAMESPACES.a, 'hlinkClick').item(0);
    if (!hlinkClick) return;

    const relId = hlinkClick.getAttributeNS(NAMESPACES.r, 'id');
    if (!relId) return;

    const href = this.relMap.get(relId);
    if (href) style.hyperlinkHref = href;
  }

  private emuToPx(value: string): number {
    return parseInt(value, 10) / 9525;
  }
}
