import type { LevelFormatting, TextStyles, BulletInfo } from '../../types';
import type { BackgroundExtractor } from '../background-extractor';
import type { ThemeExtractor } from '../theme-extractor';

export class LayoutTextStyleParser {
  static readonly EMU_PER_POINT = 12700;
  static readonly BASE_FONT_SIZE_PT = 18;
  static readonly PERCENT_DENOM = 100000;

  private backgroundExtractor: BackgroundExtractor;
  private themeExtractor: ThemeExtractor;
  private textStylesCache: Map<string, TextStyles>;

  constructor(backgroundExtractor: BackgroundExtractor, themeExtractor: ThemeExtractor) {
    this.backgroundExtractor = backgroundExtractor;
    this.themeExtractor = themeExtractor;
    this.textStylesCache = new Map();
  }

  parseTextStyles(doc: Document): TextStyles | null {
    const txStyles = doc.getElementsByTagName('p:txStyles')[0];
    if (!txStyles) return null;

    const styles: TextStyles = {
      titleStyle: null,
      bodyStyle: null,
      otherStyle: null,
    };

    const titleStyle = txStyles.getElementsByTagName('p:titleStyle')[0];
    if (titleStyle) styles.titleStyle = this.parseLevelStyles(titleStyle);

    const bodyStyle = txStyles.getElementsByTagName('p:bodyStyle')[0];
    if (bodyStyle) styles.bodyStyle = this.parseLevelStyles(bodyStyle);

    const otherStyle = txStyles.getElementsByTagName('p:otherStyle')[0];
    if (otherStyle) styles.otherStyle = this.parseLevelStyles(otherStyle);

    return styles;
  }

  parseLevelStyles(styleEl: Element): Record<number | 'default', LevelFormatting> {
    const levels = {} as Record<number | 'default', LevelFormatting>;

    for (let i = 1; i <= 9; i++) {
      const lvlPPr = styleEl.getElementsByTagName(`a:lvl${i}pPr`)[0];
      if (lvlPPr) levels[i] = this.parseLevelFormatting(lvlPPr);
    }

    const defPPr = styleEl.getElementsByTagName('a:defPPr')[0];
    if (defPPr) levels['default'] = this.parseLevelFormatting(defPPr);

    return levels;
  }

  parseLevelFormatting(pPr: Element): LevelFormatting {
    const formatting: LevelFormatting = {
      fontSize: null,
      fontFamily: null,
      color: null,
      bold: null,
      italic: null,
      align: null,
      marLEm: null,
      indentEm: null,
      spaceBeforeEm: null,
      spaceAfterEm: null,
      lineHeight: null,
      bullet: null,
    };

    const algn = pPr.getAttribute('algn');
    if (algn === 'ctr') formatting.align = 'center';
    else if (algn === 'r') formatting.align = 'right';
    else if (algn === 'just') formatting.align = 'justify';
    else if (algn === 'l') formatting.align = 'left';

    const defRPr = pPr.getElementsByTagName('a:defRPr')[0];
    if (defRPr) {
      const sz = defRPr.getAttribute('sz');
      if (sz) formatting.fontSize = parseInt(sz, 10) / 100;

      if (defRPr.getAttribute('b') === '1') formatting.bold = true;
      if (defRPr.getAttribute('i') === '1') formatting.italic = true;

      const latin = defRPr.getElementsByTagName('a:latin')[0];
      if (latin) {
        const typeface = latin.getAttribute('typeface');
        if (typeface) {
          if (typeface === '+mj-lt') {
            formatting.fontFamily = this.themeExtractor.getTitleFont();
          } else if (typeface === '+mn-lt') {
            formatting.fontFamily = this.themeExtractor.getBodyFont();
          } else if (!typeface.startsWith('+')) {
            formatting.fontFamily = typeface;
          }
        }
      }

      const solidFill = defRPr.getElementsByTagName('a:solidFill')[0];
      if (solidFill) formatting.color = this.backgroundExtractor.extractColor(solidFill);
    }

    const buNone = pPr.getElementsByTagName('a:buNone')[0];
    if (buNone) {
      formatting.bullet = { type: 'none' };
    } else {
      let bullet: BulletInfo | null = null;
      const buAutoNum = pPr.getElementsByTagName('a:buAutoNum')[0];
      const buChar = pPr.getElementsByTagName('a:buChar')[0];
      if (buAutoNum) {
        bullet = {
          type: 'auto',
          numType: buAutoNum.getAttribute('type') ?? undefined,
          startAt: buAutoNum.getAttribute('startAt') ? parseInt(buAutoNum.getAttribute('startAt')!, 10) : undefined,
        };
      } else if (buChar) {
        bullet = { type: 'char', char: buChar.getAttribute('char') ?? '\u2022' };
      }
      if (bullet) {
        const buFont = pPr.getElementsByTagName('a:buFont')[0];
        if (buFont) bullet.font = buFont.getAttribute('typeface') ?? undefined;

        const buClr = pPr.getElementsByTagName('a:buClr')[0];
        if (buClr) bullet.color = this.backgroundExtractor.extractColor(buClr) ?? undefined;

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
        formatting.bullet = bullet;
      }
    }

    const marLAttr = pPr.getAttribute('marL');
    if (marLAttr !== null) {
      const marL = parseInt(marLAttr, 10);
      if (!Number.isNaN(marL)) {
        formatting.marLEm = (marL / LayoutTextStyleParser.EMU_PER_POINT) / LayoutTextStyleParser.BASE_FONT_SIZE_PT;
      }
    }

    const indentAttr = pPr.getAttribute('indent');
    if (indentAttr !== null) {
      const indent = parseInt(indentAttr, 10);
      if (!Number.isNaN(indent)) {
        formatting.indentEm = (indent / LayoutTextStyleParser.EMU_PER_POINT) / LayoutTextStyleParser.BASE_FONT_SIZE_PT;
      }
    }

    const parseSpacing = (node: Element | undefined): number | null => {
      if (!node) return null;
      const fontSizePt = (typeof formatting.fontSize === 'number' && formatting.fontSize > 0)
        ? formatting.fontSize
        : LayoutTextStyleParser.BASE_FONT_SIZE_PT;
      const spcPts = node.getElementsByTagName('a:spcPts')[0];
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) return (val / 100) / fontSizePt;
      }
      const spcPct = node.getElementsByTagName('a:spcPct')[0];
      if (spcPct) {
        const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) return val / LayoutTextStyleParser.PERCENT_DENOM;
      }
      return null;
    };

    formatting.spaceBeforeEm = parseSpacing(pPr.getElementsByTagName('a:spcBef')[0]);
    formatting.spaceAfterEm = parseSpacing(pPr.getElementsByTagName('a:spcAft')[0]);

    const lnSpc = pPr.getElementsByTagName('a:lnSpc')[0];
    if (lnSpc) {
      const fontSizePt = (typeof formatting.fontSize === 'number' && formatting.fontSize > 0)
        ? formatting.fontSize
        : LayoutTextStyleParser.BASE_FONT_SIZE_PT;
      const spcPts = lnSpc.getElementsByTagName('a:spcPts')[0];
      if (spcPts) {
        const val = parseInt(spcPts.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) formatting.lineHeight = (val / 100) / fontSizePt;
      }
      const spcPct = lnSpc.getElementsByTagName('a:spcPct')[0];
      if (spcPct) {
        const val = parseInt(spcPct.getAttribute('val') ?? '0', 10);
        if (!Number.isNaN(val)) formatting.lineHeight = val / LayoutTextStyleParser.PERCENT_DENOM;
      }
    }

    return formatting;
  }

  cacheTextStyles(masterPath: string, textStyles: TextStyles): void {
    if (textStyles) this.textStylesCache.set(masterPath, textStyles);
  }

  getTextStyleForPlaceholder(
    masterPath: string,
    placeholderType: string,
    level = 1,
  ): LevelFormatting | null {
    const textStyles = this.textStylesCache.get(masterPath);
    if (!textStyles) return null;

    let style: Record<number | 'default', LevelFormatting> | null = null;
    if (placeholderType === 'title' || placeholderType === 'ctrTitle' || placeholderType === 'subTitle') {
      style = textStyles.titleStyle ?? null;
    } else if (placeholderType === 'body' || placeholderType === 'obj' || placeholderType === 'content') {
      style = textStyles.bodyStyle ?? null;
    } else {
      style = textStyles.otherStyle ?? textStyles.bodyStyle ?? null;
    }

    if (!style) return null;
    return style[level] ?? style[1] ?? style['default'] ?? null;
  }

  getTextDefaults(masterPath: string, placeholderType: string, level = 1): LevelFormatting {
    const defaults: LevelFormatting = {
      fontSize: null,
      fontFamily: this.themeExtractor.getBodyFont(),
      color: this.themeExtractor.getDefaultTextColor(),
      bold: false,
      italic: false,
      align: 'left',
      marLEm: null,
      indentEm: null,
      spaceBeforeEm: null,
      spaceAfterEm: null,
      lineHeight: null,
      bullet: null,
    };

    if (placeholderType === 'title' || placeholderType === 'ctrTitle' || placeholderType === 'subTitle') {
      defaults.fontFamily = this.themeExtractor.getTitleFont();
    }

    const styleFromMaster = this.getTextStyleForPlaceholder(masterPath, placeholderType, level);
    if (styleFromMaster) {
      if (styleFromMaster.fontSize) defaults.fontSize = styleFromMaster.fontSize;
      if (styleFromMaster.fontFamily) defaults.fontFamily = styleFromMaster.fontFamily;
      if (styleFromMaster.color) defaults.color = styleFromMaster.color;
      if (styleFromMaster.bold !== null) defaults.bold = styleFromMaster.bold;
      if (styleFromMaster.italic !== null) defaults.italic = styleFromMaster.italic;
      if (styleFromMaster.align) defaults.align = styleFromMaster.align;
      if (styleFromMaster.marLEm != null) defaults.marLEm = styleFromMaster.marLEm;
      if (styleFromMaster.indentEm != null) defaults.indentEm = styleFromMaster.indentEm;
      if (styleFromMaster.spaceBeforeEm != null) defaults.spaceBeforeEm = styleFromMaster.spaceBeforeEm;
      if (styleFromMaster.spaceAfterEm != null) defaults.spaceAfterEm = styleFromMaster.spaceAfterEm;
      if (styleFromMaster.lineHeight != null) defaults.lineHeight = styleFromMaster.lineHeight;
      if (styleFromMaster.bullet) defaults.bullet = styleFromMaster.bullet;
    }

    return defaults;
  }

  extractShapeText(txBody: Element): Array<{ text: string; align: string; fontSize: number | null; color: string | null; fontFamily: string | null; bold: boolean; italic: boolean }> | null {
    const paragraphs = txBody.getElementsByTagName('a:p');
    const textParts: Array<{ text: string; align: string; fontSize: number | null; color: string | null; fontFamily: string | null; bold: boolean; italic: boolean }> = [];

    const themeColor = this.themeExtractor.getDefaultTextColor();
    const themeFont = this.themeExtractor.getBodyFont();

    for (const para of Array.from(paragraphs)) {
      const pPr = para.getElementsByTagName('a:pPr')[0];
      let align = 'left';
      let defFontSize: number | null = null;
      let defColor: string | null = null;
      let defFontFamily: string | null = null;
      let defBold = false;
      let defItalic = false;

      if (pPr) {
        const algn = pPr.getAttribute('algn');
        if (algn === 'ctr') align = 'center';
        else if (algn === 'r') align = 'right';
        else if (algn === 'just') align = 'justify';
        else if (algn === 'l') align = 'left';

        const defRPr = pPr.getElementsByTagName('a:defRPr')[0];
        if (defRPr) {
          const defSz = defRPr.getAttribute('sz');
          if (defSz) defFontSize = parseInt(defSz, 10) / 100;

          const defSolidFill = defRPr.getElementsByTagName('a:solidFill')[0];
          defColor = this.backgroundExtractor.extractColor(defSolidFill) ?? null;

          const defLatin = defRPr.getElementsByTagName('a:latin')[0];
          if (defLatin) {
            const typeface = defLatin.getAttribute('typeface');
            if (typeface) {
              if (typeface === '+mj-lt') defFontFamily = this.themeExtractor.getTitleFont();
              else if (typeface === '+mn-lt') defFontFamily = this.themeExtractor.getBodyFont();
              else if (!typeface.startsWith('+')) defFontFamily = typeface;
            }
          }

          if (defRPr.getAttribute('b') === '1') defBold = true;
          if (defRPr.getAttribute('i') === '1') defItalic = true;
        }
      }

      const runs = para.getElementsByTagName('a:r');
      const paraTexts: typeof textParts = [];

      for (const run of Array.from(runs)) {
        const textEl = run.getElementsByTagName('a:t')[0];
        if (textEl?.textContent) {
          const rPr = run.getElementsByTagName('a:rPr')[0];
          let fontSize = defFontSize;
          let color = defColor ?? themeColor;
          let fontFamily = defFontFamily ?? themeFont;
          let bold = defBold;
          let italic = defItalic;

          if (rPr) {
            const sz = rPr.getAttribute('sz');
            if (sz) fontSize = parseInt(sz, 10) / 100;
            if (rPr.getAttribute('b') === '1') bold = true;
            else if (rPr.getAttribute('b') === '0') bold = false;
            if (rPr.getAttribute('i') === '1') italic = true;
            else if (rPr.getAttribute('i') === '0') italic = false;

            const solidFill = rPr.getElementsByTagName('a:solidFill')[0];
            if (solidFill) color = this.backgroundExtractor.extractColor(solidFill) ?? color;

            const latin = rPr.getElementsByTagName('a:latin')[0];
            if (latin) {
              const typeface = latin.getAttribute('typeface');
              if (typeface) {
                if (typeface === '+mj-lt') fontFamily = this.themeExtractor.getTitleFont();
                else if (typeface === '+mn-lt') fontFamily = this.themeExtractor.getBodyFont();
                else if (!typeface.startsWith('+')) fontFamily = typeface;
              }
            }
          }

          paraTexts.push({ text: textEl.textContent, align, fontSize, color, fontFamily, bold, italic });
        }
      }

      textParts.push(...paraTexts);
    }

    return textParts.length > 0 ? textParts : null;
  }

  clearCache(): void {
    this.textStylesCache.clear();
  }

  parseLayoutPlaceholderStyles(doc: Document): Map<string, Record<number | 'default', LevelFormatting>> | null {
    if (!doc) return null;
    const map = new Map<string, Record<number | 'default', LevelFormatting>>();

    const spTree = doc.getElementsByTagName('p:cSld')[0]
      ?.getElementsByTagName('p:spTree')[0];
    if (!spTree) return null;

    const shapes = Array.from(spTree.getElementsByTagName('p:sp'));
    for (const sp of shapes) {
      const ph = sp.getElementsByTagName('p:ph')[0];
      const placeholderType = ph?.getAttribute('type') ?? null;
      const placeholderIdx = ph?.getAttribute('idx') ?? null;
      if (!placeholderType && !placeholderIdx) continue;

      const resolvedType = placeholderType ?? 'body';

      const txBody = sp.getElementsByTagName('p:txBody')[0];
      const lstStyle = txBody?.getElementsByTagName('a:lstStyle')[0];
      if (!lstStyle) continue;

      const levels = {} as Record<number | 'default', LevelFormatting>;
      for (let i = 1; i <= 9; i++) {
        const lvlPPr = lstStyle.getElementsByTagName(`a:lvl${i}pPr`)[0];
        if (lvlPPr) levels[i] = this.parseLevelFormatting(lvlPPr);
      }

      const defPPr = lstStyle.getElementsByTagName('a:defPPr')[0];
      if (defPPr) levels['default'] = this.parseLevelFormatting(defPPr);

      if (Object.keys(levels).length > 0) {
        if (placeholderIdx !== null) {
          map.set(`${resolvedType}:${placeholderIdx}`, levels);
        } else {
          map.set(resolvedType, levels);
        }
      }
    }

    return map.size > 0 ? map : null;
  }
}
