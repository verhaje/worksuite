import type { HexColor, Background, GradientFill, GradientStop } from '../types';
import type { ThemeExtractor } from './theme-extractor';

interface RgbColor { r: number; g: number; b: number }
interface HslColor { h: number; s: number; l: number }
interface ColorWithOpacity { color: HexColor; opacity: number }

type ImageRelEl = Element | { getAttribute(name: string): string | null; id?: string; target?: string };

export class BackgroundExtractor {
  constructor(
    readonly themeExtractor: ThemeExtractor,
    private readonly images: Record<string, string>,
  ) {}

  extract(doc: Document, imageRels: (Element | ImageRelEl)[] = []): Background | null {
    const background: Background = { type: null, color: null, gradient: null, image: null };

    const bgPr = doc.getElementsByTagName('p:bgPr')[0];
    const bg = doc.getElementsByTagName('p:bg')[0];

    if (bgPr) {
      const solidFill = bgPr.getElementsByTagName('a:solidFill')[0];
      if (solidFill) {
        background.type = 'solid';
        background.color = this.extractColor(solidFill);
        return background;
      }

      const gradFill = bgPr.getElementsByTagName('a:gradFill')[0];
      if (gradFill) {
        background.type = 'gradient';
        background.gradient = this.extractGradient(gradFill);
        return background;
      }

      const blipFill = bgPr.getElementsByTagName('a:blipFill')[0];
      if (blipFill) {
        const blip = blipFill.getElementsByTagName('a:blip')[0];
        if (blip) {
          const svgBlip = blip.getElementsByTagName('asvg:svgBlip')[0];
          const svgId = svgBlip ? svgBlip.getAttribute('r:embed') : null;
          const pngId = blip.getAttribute('r:embed');

          const resolveRel = (embedId: string | null) => {
            if (!embedId) return null;
            const rel = (imageRels as Element[]).find(r => {
              const id = r.getAttribute ? r.getAttribute('Id') : (r as any).id;
              return id === embedId;
            });
            if (!rel) return null;
            const target = rel.getAttribute ? rel.getAttribute('Target') : (rel as any).target;
            if (!target) return null;
            const imageName = target.split('/').pop() ?? '';
            return this.images[imageName] ?? null;
          };

          const svgUrl = resolveRel(svgId);
          const pngUrl = resolveRel(pngId);
          const chosen = svgUrl ?? pngUrl;
          if (chosen) {
            background.type = 'image';
            background.image = chosen;
            return background;
          }
        }
      }

      const pattFill = bgPr.getElementsByTagName('a:pattFill')[0];
      if (pattFill) {
        background.type = 'pattern';
        const fgClr = pattFill.getElementsByTagName('a:fgClr')[0];
        const bgClr = pattFill.getElementsByTagName('a:bgClr')[0];
        background.color = this.extractColor(fgClr) ?? this.extractColor(bgClr);
        return background;
      }
    }

    const bgRef = bg ? bg.getElementsByTagName('p:bgRef')[0] : null;
    if (bgRef) {
      const idx = parseInt(bgRef.getAttribute('idx') ?? '', 10);
      if (!Number.isNaN(idx)) {
        const fillNode = this.themeExtractor.getFillStyleNode(idx, { background: true });
        if (fillNode) {
          const resolved = this.extractBackgroundFromFillNode(fillNode);
          if (resolved) return resolved;
        }
      }

      const schemeClr = bgRef.getElementsByTagName('a:schemeClr')[0];
      if (schemeClr) {
        background.type = 'solid';
        background.color = this.extractColor(bgRef);
        return background;
      }
    }

    return background.type ? background : null;
  }

  private extractBackgroundFromFillNode(fillNode: Element): Background | null {
    const tag = fillNode.tagName;
    if (tag === 'a:solidFill') {
      const color = this.extractColor(fillNode);
      return color ? { type: 'solid', color, gradient: null, image: null } : null;
    }

    if (tag === 'a:gradFill') {
      return {
        type: 'gradient',
        color: null,
        gradient: this.extractGradient(fillNode),
        image: null,
      };
    }

    if (tag === 'a:pattFill') {
      const fgClr = fillNode.getElementsByTagName('a:fgClr')[0];
      const bgClr = fillNode.getElementsByTagName('a:bgClr')[0];
      const color = this.extractColor(fgClr) ?? this.extractColor(bgClr);
      return color ? { type: 'pattern', color, gradient: null, image: null } : null;
    }

    if (tag === 'a:blipFill') {
      const blip = fillNode.getElementsByTagName('a:blip')[0];
      const svgBlip = blip?.getElementsByTagName('asvg:svgBlip')[0] ?? null;
      const svgId = svgBlip?.getAttribute('r:embed') ?? null;
      const pngId = blip?.getAttribute('r:embed') ?? null;
      const imageUrl =
        (svgId !== null ? this.themeExtractor.resolveThemeImageUrl(svgId, this.images) : null)
        ?? (pngId !== null ? this.themeExtractor.resolveThemeImageUrl(pngId, this.images) : null);
      return imageUrl ? { type: 'image', color: null, gradient: null, image: imageUrl } : null;
    }

    return null;
  }

  extractGradient(gradFill: Element): GradientFill {
    const gradient: GradientFill = { type: 'linear', angle: 90, stops: [] };

    const lin = gradFill.getElementsByTagName('a:lin')[0];
    if (lin) {
      const ang = lin.getAttribute('ang');
      if (ang) gradient.angle = parseInt(ang) / 60000;
    }

    const path = gradFill.getElementsByTagName('a:path')[0];
    if (path) {
      gradient.type = (path.getAttribute('path') ?? 'circle') as 'linear' | 'radial';
    }

    const gsLst = gradFill.getElementsByTagName('a:gsLst')[0];
    if (gsLst) {
      const stops = gsLst.getElementsByTagName('a:gs');
      for (const stop of stops) {
        const pos = parseInt(stop.getAttribute('pos') ?? '0') / 1000;
        const color = this.extractColor(stop);
        if (color) {
          const stopObj: GradientStop = { position: pos, color };
          const alphaEl = stop.getElementsByTagName('a:alpha')[0];
          stopObj.opacity = alphaEl
            ? parseInt(alphaEl.getAttribute('val') ?? '100000') / 100000
            : 1;
          gradient.stops.push(stopObj);
        }
      }
    }

    gradient.stops.sort((a, b) => a.position - b.position);
    return gradient;
  }

  extractColor(element: Element | null | undefined): HexColor | null {
    if (!element) return null;

    const srgbClr = element.getElementsByTagName('a:srgbClr')[0];
    if (srgbClr) {
      const srgbVal = srgbClr.getAttribute('val');
      if (!srgbVal) return null;
      return this.applyColorTransforms('#' + srgbVal, srgbClr);
    }

    const schemeClr = element.getElementsByTagName('a:schemeClr')[0];
    if (schemeClr) {
      const colorRef = schemeClr.getAttribute('val') ?? '';
      const baseColor = this.themeExtractor.getSchemeColor(colorRef);
      if (baseColor) return this.applyColorTransforms(baseColor, schemeClr);
      return null;
    }

    const sysClr = element.getElementsByTagName('a:sysClr')[0];
    if (sysClr) {
      const lastClr = sysClr.getAttribute('lastClr');
      if (lastClr) return this.applyColorTransforms('#' + lastClr, sysClr);
    }

    const prstClr = element.getElementsByTagName('a:prstClr')[0];
    if (prstClr) {
      const colorName = prstClr.getAttribute('val') ?? '';
      const baseColor = this.presetColorToHex(colorName);
      if (baseColor) return this.applyColorTransforms(baseColor, prstClr);
    }

    return null;
  }

  extractColorWithOpacity(element: Element | null | undefined): ColorWithOpacity | null {
    if (!element) return null;
    const color = this.extractColor(element);
    if (!color) return null;
    let opacity = 1;
    const alphaEl = element.getElementsByTagName('a:alpha')[0];
    if (alphaEl) {
      opacity = parseInt(alphaEl.getAttribute('val') ?? '100000') / 100000;
    }
    return { color, opacity };
  }

  applyColorTransforms(hexColor: string, colorElement: Element): HexColor {
    if (!colorElement) return hexColor;

    const { r, g, b } = this.hexToRgb(hexColor);
    let { h, s, l } = this.rgbToHsl(r, g, b);

    const lumMod = colorElement.getElementsByTagName('a:lumMod')[0];
    if (lumMod) l *= parseInt(lumMod.getAttribute('val') ?? '100000') / 100000;

    const lumOff = colorElement.getElementsByTagName('a:lumOff')[0];
    if (lumOff) l += parseInt(lumOff.getAttribute('val') ?? '0') / 100000;

    const tint = colorElement.getElementsByTagName('a:tint')[0];
    if (tint) {
      const val = parseInt(tint.getAttribute('val') ?? '100000') / 100000;
      l = l + (1 - l) * (1 - val);
    }

    const shade = colorElement.getElementsByTagName('a:shade')[0];
    if (shade) l *= parseInt(shade.getAttribute('val') ?? '100000') / 100000;

    const satMod = colorElement.getElementsByTagName('a:satMod')[0];
    if (satMod) s *= parseInt(satMod.getAttribute('val') ?? '100000') / 100000;

    l = Math.max(0, Math.min(1, l));
    s = Math.max(0, Math.min(1, s));

    const rgb = this.hslToRgb(h, s, l);
    return this.rgbToHex(rgb.r, rgb.g, rgb.b);
  }

  private hexToRgb(hex: string): RgbColor {
    const result = /^#?([a-f\d]{2})([a-f\d]{2})([a-f\d]{2})$/i.exec(hex);
    return result
      ? { r: parseInt(result[1], 16), g: parseInt(result[2], 16), b: parseInt(result[3], 16) }
      : { r: 0, g: 0, b: 0 };
  }

  private rgbToHsl(r: number, g: number, b: number): HslColor {
    r /= 255; g /= 255; b /= 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    let h = 0, s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
      const d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      switch (max) {
        case r: h = ((g - b) / d + (g < b ? 6 : 0)) / 6; break;
        case g: h = ((b - r) / d + 2) / 6; break;
        case b: h = ((r - g) / d + 4) / 6; break;
      }
    }
    return { h, s, l };
  }

  private hslToRgb(h: number, s: number, l: number): RgbColor {
    if (s === 0) {
      const v = Math.round(l * 255);
      return { r: v, g: v, b: v };
    }
    const hue2rgb = (p: number, q: number, t: number) => {
      if (t < 0) t += 1;
      if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    return {
      r: Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
      g: Math.round(hue2rgb(p, q, h) * 255),
      b: Math.round(hue2rgb(p, q, h - 1 / 3) * 255),
    };
  }

  private rgbToHex(r: number, g: number, b: number): HexColor {
    return '#' + [r, g, b].map(x => x.toString(16).padStart(2, '0')).join('');
  }

  private presetColorToHex(colorName: string): HexColor | null {
    if (!colorName) return null;
    const presetColors: Record<string, string> = {
      black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#00FF00', blue: '#0000FF',
      yellow: '#FFFF00', cyan: '#00FFFF', magenta: '#FF00FF', orange: '#FFA500', brown: '#A52A2A',
      gray: '#808080', silver: '#C0C0C0', dkGray: '#404040', ltGray: '#D3D3D3',
      darkRed: '#8B0000', darkGreen: '#006400', darkBlue: '#00008B', darkGray: '#404040',
      dkRed: '#8B0000', dkGreen: '#006400', dkBlue: '#00008B',
      lightRed: '#FFA07A', lightGreen: '#90EE90', lightBlue: '#ADD8E6', lightGray: '#D3D3D3',
      ltRed: '#FFA07A', ltBlue: '#ADD8E6',
      maroon: '#800000', olive: '#808000', navy: '#000080', purple: '#800080', teal: '#008080',
      aqua: '#00FFFF', lime: '#00FF00', fuchsia: '#FF00FF', gold: '#FFD700', coral: '#FF7F50',
      crimson: '#DC143C', indigo: '#4B0082', violet: '#EE82EE', plum: '#DDA0DD', tan: '#D2B48C',
    };
    return presetColors[colorName] ?? null;
  }
}
