import type { HexColor, TextRun, TextContent } from '../types';
import type { ThemeExtractor } from './theme-extractor';
import type { BackgroundExtractor } from './background-extractor';

export class TextExtractor {
  constructor(
    private readonly themeExtractor: ThemeExtractor,
    private readonly backgroundExtractor: BackgroundExtractor,
  ) {}

  extractTextElements(doc: Document): TextContent[] {
    const textElements: TextContent[] = [];
    const shapes = doc.getElementsByTagName('p:sp');
    for (const shape of shapes) {
      const isTitle = this.isTitlePlaceholder(shape);
      const textBody = shape.getElementsByTagName('p:txBody')[0];
      if (textBody) {
        const shapeText = this.extractTextFromBody(textBody, isTitle);
        if (shapeText) textElements.push(shapeText);
      }
    }
    return textElements;
  }

  isTitlePlaceholder(shape: Element): boolean {
    const nvSpPr = shape.getElementsByTagName('p:nvSpPr')[0];
    if (nvSpPr) {
      const nvPr = nvSpPr.getElementsByTagName('p:nvPr')[0];
      if (nvPr) {
        const ph = nvPr.getElementsByTagName('p:ph')[0];
        if (ph) {
          const phType = ph.getAttribute('type');
          return phType === 'title' || phType === 'ctrTitle' || phType === 'subTitle';
        }
      }
    }
    return false;
  }

  extractTextFromBody(textBody: Element, isTitle = false): TextContent | null {
    const paragraphs = textBody.getElementsByTagName('a:p');
    const shapeTextParts: TextRun[][] = [];
    for (const para of paragraphs) {
      const paraContent = this.extractParagraph(para, isTitle);
      if (paraContent.length > 0) shapeTextParts.push(paraContent);
    }
    return shapeTextParts.length > 0 ? { paragraphs: shapeTextParts } : null;
  }

  extractParagraph(para: Element, isTitle = false): TextRun[] {
    const pPr = para.getElementsByTagName('a:pPr')[0];
    let paragraphAlign = 'left';
    let defaultFontSize: number | null = null;
    let defaultColor: HexColor | null = null;
    let defaultFontFamily: string | null = null;

    if (pPr) {
      const algn = pPr.getAttribute('algn');
      if (algn === 'ctr') paragraphAlign = 'center';
      else if (algn === 'r') paragraphAlign = 'right';
      else if (algn === 'just') paragraphAlign = 'justify';

      const defRPr = pPr.getElementsByTagName('a:defRPr')[0];
      if (defRPr) {
        const sz = defRPr.getAttribute('sz');
        if (sz) defaultFontSize = parseInt(sz) / 100;

        const solidFill = defRPr.getElementsByTagName('a:solidFill')[0];
        defaultColor = this.backgroundExtractor.extractColor(solidFill);

        const latin = defRPr.getElementsByTagName('a:latin')[0];
        if (latin) {
          const typeface = latin.getAttribute('typeface');
          if (typeface) {
            const themeFonts = this.themeExtractor.getFonts();
            if (typeface === '+mj-lt') defaultFontFamily = themeFonts.majorFont;
            else if (typeface === '+mn-lt') defaultFontFamily = themeFonts.minorFont;
            else if (!typeface.startsWith('+')) defaultFontFamily = typeface;
          }
        }
      }
    }

    const runs = para.getElementsByTagName('a:r');
    const paraContent: TextRun[] = [];
    for (const run of runs) {
      const textRun = this.extractTextRun(run, paragraphAlign, isTitle, defaultFontSize, defaultColor, defaultFontFamily);
      if (textRun) paraContent.push(textRun);
    }

    if (paraContent.length === 0) {
      const directTexts = para.getElementsByTagName('a:t');
      for (const t of directTexts) {
        if (t.textContent?.trim()) {
          paraContent.push({
            text: t.textContent,
            color: defaultColor ?? this.themeExtractor.getDefaultTextColor(),
            bold: false,
            italic: false,
            underline: false,
            strikethrough: false,
            superscript: false,
            subscript: false,
            textTransform: 'none',
            fontSize: defaultFontSize,
            fontFamily: defaultFontFamily ?? (isTitle ? this.themeExtractor.getTitleFont() : this.themeExtractor.getBodyFont()),
            align: paragraphAlign,
            highlight: null,
            shadow: null,
          });
        }
      }
    }

    return paraContent;
  }

  extractTextRun(
    run: Element,
    paragraphAlign: string,
    isTitle = false,
    defaultFontSize: number | null = null,
    defaultColor: HexColor | null = null,
    defaultFontFamily: string | null = null,
  ): TextRun | null {
    const textEl = run.getElementsByTagName('a:t')[0];
    if (!textEl?.textContent) return null;

    const text = textEl.textContent;
    const rPr = run.getElementsByTagName('a:rPr')[0];

    let color: HexColor | null = null;
    let bold = false;
    let italic = false;
    let underline = false;
    let strikethrough = false;
    let fontSize: number | null = null;
    let fontFamily: string | null = null;
    let highlight: HexColor | null = null;
    let superscript = false;
    let subscript = false;
    let textTransform = 'none';
    let shadow: TextRun['shadow'] = null;

    if (rPr) {
      bold = rPr.getAttribute('b') === '1';
      italic = rPr.getAttribute('i') === '1';
      const u = rPr.getAttribute('u');
      underline = !!u && u !== 'none';
      const strike = rPr.getAttribute('strike');
      strikethrough = !!strike && strike !== 'noStrike';

      const baseline = rPr.getAttribute('baseline');
      if (baseline) {
        const val = parseInt(baseline, 10);
        if (!Number.isNaN(val)) { superscript = val > 0; subscript = val < 0; }
      }

      const cap = rPr.getAttribute('cap');
      if (cap === 'small') textTransform = 'small-caps';
      else if (cap === 'all') textTransform = 'uppercase';

      const sz = rPr.getAttribute('sz');
      if (sz) fontSize = parseInt(sz) / 100;

      fontFamily = this.extractFontFamily(rPr);

      const solidFill = rPr.getElementsByTagName('a:solidFill')[0];
      color = this.backgroundExtractor.extractColor(solidFill);

      const highlightFill = rPr.getElementsByTagName('a:highlight')[0];
      if (highlightFill) {
        highlight = this.backgroundExtractor.extractColor(highlightFill) ?? '#ffff00';
      }

      const outerShdw = rPr.getElementsByTagName('a:outerShdw')[0];
      if (outerShdw) {
        const dist = parseInt(outerShdw.getAttribute('dist') ?? '0', 10);
        const dir = parseInt(outerShdw.getAttribute('dir') ?? '2700000', 10);
        const blur = parseInt(outerShdw.getAttribute('blur') ?? '0', 10);
        const rad = (dir * Math.PI) / 10800000;
        const colorEl = outerShdw.getElementsByTagName('a:srgbClr')[0];
        const colorVal = colorEl ? colorEl.getAttribute('val') : '000000';
        const alphaEl = outerShdw.getElementsByTagName('a:alpha')[0];
        const alpha = alphaEl ? parseInt(alphaEl.getAttribute('val') ?? '100000', 10) / 100000 : 1;
        shadow = {
          blur: blur / 12700,
          distance: dist / 12700,
          angle: (dir / 60000),
          color: `#${colorVal}`,
          opacity: alpha,
        } as any;
        // Store offsetX/offsetY for text shadow rendering
        (shadow as any).offsetX = (dist / 12700) * Math.cos(rad);
        (shadow as any).offsetY = (dist / 12700) * Math.sin(rad);
      }
    }

    if (!fontSize && defaultFontSize) fontSize = defaultFontSize;
    if (!color && defaultColor) color = defaultColor;
    if (!fontFamily && defaultFontFamily) fontFamily = defaultFontFamily;

    if (!color) color = this.themeExtractor.getDefaultTextColor();
    if (!fontFamily) fontFamily = isTitle ? this.themeExtractor.getTitleFont() : this.themeExtractor.getBodyFont();

    return { text, color, bold, italic, underline, strikethrough, superscript, subscript, textTransform, fontSize, fontFamily, align: paragraphAlign, highlight, shadow };
  }

  extractFontFamily(rPr: Element): string | null {
    const themeFonts = this.themeExtractor.getFonts();

    const latin = rPr.getElementsByTagName('a:latin')[0];
    if (latin) {
      const typeface = latin.getAttribute('typeface');
      if (typeface) {
        if (typeface === '+mj-lt') return themeFonts.majorFont;
        if (typeface === '+mn-lt') return themeFonts.minorFont;
        return typeface;
      }
    }

    const ea = rPr.getElementsByTagName('a:ea')[0];
    if (ea) {
      const typeface = ea.getAttribute('typeface');
      if (typeface && !typeface.startsWith('+')) return typeface;
    }

    const cs = rPr.getElementsByTagName('a:cs')[0];
    if (cs) {
      const typeface = cs.getAttribute('typeface');
      if (typeface && !typeface.startsWith('+')) return typeface;
    }

    return null;
  }
}
