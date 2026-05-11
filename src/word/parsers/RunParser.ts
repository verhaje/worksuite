import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import {
  RunElement,
  LineBreakElement,
  PageBreakElement,
  ColumnBreakElement,
  TabElement,
  PageNumberElement,
} from '../models';
import { NAMESPACES, getFirstElement, getAttributeNS, getElements } from './namespaces';
import { resolveShading, resolveWordColorFull } from './colorUtils';

/**
 * Marker element used internally during parsing to track complex field code boundaries.
 * Not part of the public model — consumed by ParagraphParser to build PageNumberElements.
 */
export class FieldCharMarker extends RunElement {
  constructor(public readonly fieldCharType: 'begin' | 'separate' | 'end') {
    super('');
  }
}

export class InstrTextMarker extends RunElement {
  constructor(public readonly instruction: string) {
    super('');
  }
}

/**
 * Single Responsibility: parses <w:r> (run) elements.
 */
export class RunParser implements IElementParser {
  canParse(node: Element): boolean {
    return node.localName === 'r' && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, _context: IParseContext): IDocumentElement | null {
    // Check for breaks, tabs, or text
    const children = Array.from(node.childNodes);
    const style = this.extractStyle(node, _context);

    for (const child of children) {
      if (!(child instanceof Element)) continue;

      if (child.localName === 'fldChar' && child.namespaceURI === NAMESPACES.w) {
        const fldCharType = getAttributeNS(child, 'fldCharType');
        if (fldCharType === 'begin' || fldCharType === 'separate' || fldCharType === 'end') {
          return new FieldCharMarker(fldCharType);
        }
      }

      if (child.localName === 'instrText' && child.namespaceURI === NAMESPACES.w) {
        return new InstrTextMarker(child.textContent ?? '');
      }

      if (child.localName === 'br' && child.namespaceURI === NAMESPACES.w) {
        const breakType = getAttributeNS(child, 'type');
        if (breakType === 'page') {
          return new PageBreakElement();
        }

        if (breakType === 'column') {
          return new ColumnBreakElement();
        }

        return new LineBreakElement();
      }

      if (child.localName === 'tab' && child.namespaceURI === NAMESPACES.w) {
        return new TabElement();
      }

      if (child.localName === 'sym' && child.namespaceURI === NAMESPACES.w) {
        const symbolRun = this.parseSymbolRun(child, style);
        if (symbolRun) {
          return symbolRun;
        }
      }

      if (child.localName === 't' && child.namespaceURI === NAMESPACES.w) {
        const text = child.textContent ?? '';
        return new RunElement(text, style);
      }

      // Delegate footnote/endnote references and comment references to registered parsers
      if (
        (child.localName === 'footnoteReference'
          || child.localName === 'endnoteReference'
          || child.localName === 'commentReference'
          || child.localName === 'pict')
        && child.namespaceURI === NAMESPACES.w
      ) {
        for (const parser of _context.elementParsers) {
          if (parser === this) continue;
          if (parser.canParse(child)) {
            const element = parser.parse(child, _context);
            if (element) return element;
          }
        }
      }
    }

    // If no text or special element found, try drawing
    const drawing = getFirstElement(node, 'drawing');
    if (drawing) {
      for (const parser of _context.elementParsers) {
        if (parser === this) continue;
        if (parser.canParse(drawing)) {
          const element = parser.parse(drawing, _context);
          if (element) return element;
        }
      }
    }

    return null;
  }

  private parseSymbolRun(node: Element, inheritedStyle: IStyleProperties): RunElement | null {
    const charValue = getAttributeNS(node, 'char');
    if (!charValue) {
      return null;
    }

    const codePoint = Number.parseInt(charValue, 16);
    if (!Number.isFinite(codePoint) || codePoint <= 0) {
      return null;
    }

    const text = String.fromCodePoint(codePoint);
    const symbolStyle: IStyleProperties = { ...inheritedStyle };
    const symbolFont = getAttributeNS(node, 'font');
    if (symbolFont && !symbolStyle.fontFamily) {
      symbolStyle.fontFamily = symbolFont;
    }

    return new RunElement(text, symbolStyle);
  }

  private extractStyle(node: Element, context: IParseContext): IStyleProperties {
    const style: IStyleProperties = {};
    const rPr = getFirstElement(node, 'rPr');
    if (!rPr) return style;

    // Resolve named run style (rStyle) — acts as base that direct formatting overrides
    const rStyle = getFirstElement(rPr, 'rStyle');
    if (rStyle) {
      const styleId = getAttributeNS(rStyle, 'val');
      if (styleId) {
        const resolved = context.styleResolver.resolveRunStyle(styleId);
        Object.assign(style, resolved);
      }
    }

    // Direct formatting overrides below

    // Bold
    const bold = getFirstElement(rPr, 'b');
    if (bold) {
      const val = getAttributeNS(bold, 'val');
      if (val !== '0' && val !== 'false') {
        style.fontWeight = 'bold';
      }
    }

    // Italic
    const italic = getFirstElement(rPr, 'i');
    if (italic) {
      const val = getAttributeNS(italic, 'val');
      if (val !== '0' && val !== 'false') {
        style.fontStyle = 'italic';
      }
    }

    // Underline
    const underline = getFirstElement(rPr, 'u');
    if (underline) {
      const val = getAttributeNS(underline, 'val');
      if (val && val !== 'none') {
        style.textDecoration = 'underline';
      }
    }

    // Strike-through
    const strike = getFirstElement(rPr, 'strike');
    if (strike) {
      const val = getAttributeNS(strike, 'val');
      if (val !== '0' && val !== 'false') {
        style.textDecoration = (style.textDecoration ? style.textDecoration + ' ' : '') + 'line-through';
      }
    }

    // Font size (half-points)
    const sz = getFirstElement(rPr, 'sz');
    if (sz) {
      const val = getAttributeNS(sz, 'val');
      if (val) style.fontSize = `${parseInt(val) / 2}pt`;
    }

    // Font color
    const color = getFirstElement(rPr, 'color');
    if (color) {
      const resolvedColor = this.resolveWordColor(color, context.themeColorMap);
      if (resolvedColor) {
        style.color = resolvedColor;
      }
    }

    // Font family
    const rFonts = getFirstElement(rPr, 'rFonts');
    if (rFonts) {
      const fontFamily = this.resolveRunFontFamily(rFonts, context.themeFontMap);
      if (fontFamily) style.fontFamily = fontFamily;
    }

    // Highlight / shading
    const highlight = getFirstElement(rPr, 'highlight');
    if (highlight) {
      const val = getAttributeNS(highlight, 'val');
      if (val) style.backgroundColor = val;
    }

    // Shading (w:shd) — theme color takes precedence over fill, overrides if no highlight
    const shd = getFirstElement(rPr, 'shd');
    if (shd && !style.backgroundColor) {
      const resolved = resolveShading(shd, context.themeColorMap);
      if (resolved) style.backgroundColor = resolved;
    }

    // Vertical align (superscript / subscript)
    const vertAlign = getFirstElement(rPr, 'vertAlign');
    if (vertAlign) {
      const val = getAttributeNS(vertAlign, 'val');
      if (val === 'superscript') style.verticalAlign = 'super';
      if (val === 'subscript') style.verticalAlign = 'sub';
    }

    // Letter spacing
    const spacing = getFirstElement(rPr, 'spacing');
    if (spacing) {
      const val = getAttributeNS(spacing, 'val');
      if (val) {
        const twips = parseInt(val);
        if (!isNaN(twips) && twips !== 0) {
          style.letterSpacing = `${twips / 20}pt`;
        }
      }
    }

    // All caps
    const caps = getFirstElement(rPr, 'caps');
    if (caps) {
      const val = getAttributeNS(caps, 'val');
      if (val !== '0' && val !== 'false') {
        style.textTransform = 'uppercase';
      }
    }

    // Small caps
    const smallCaps = getFirstElement(rPr, 'smallCaps');
    if (smallCaps) {
      const val = getAttributeNS(smallCaps, 'val');
      if (val !== '0' && val !== 'false') {
        style.fontVariant = 'small-caps';
      }
    }

    // RTL run direction
    const rtl = getFirstElement(rPr, 'rtl');
    if (rtl) {
      const val = getAttributeNS(rtl, 'val');
      if (val !== '0' && val !== 'false') {
        style.direction = 'rtl';
        style.unicodeBidi = 'embed';
      }
    }

    // Vanish / hidden — run should not be visible
    const vanish = getFirstElement(rPr, 'vanish');
    if (vanish) {
      const val = getAttributeNS(vanish, 'val');
      if (val !== '0' && val !== 'false') {
        style.display = 'none';
      }
    }

    return style;
  }

  private resolveWordColor(color: Element, themeColorMap?: ReadonlyMap<string, string>): string | undefined {
    return resolveWordColorFull(color, themeColorMap);
  }

  private resolveRunFontFamily(rFonts: Element, themeFontMap?: ReadonlyMap<string, string>): string | undefined {
    const explicitFont =
      getAttributeNS(rFonts, 'ascii') ??
      getAttributeNS(rFonts, 'hAnsi') ??
      getAttributeNS(rFonts, 'eastAsia') ??
      getAttributeNS(rFonts, 'cs');
    if (explicitFont) {
      return this.resolveThemeFontToken(explicitFont, themeFontMap) ?? explicitFont;
    }

    const themeFontKey =
      getAttributeNS(rFonts, 'asciiTheme') ??
      getAttributeNS(rFonts, 'hAnsiTheme') ??
      getAttributeNS(rFonts, 'eastAsiaTheme') ??
      getAttributeNS(rFonts, 'csTheme') ??
      getAttributeNS(rFonts, 'cstheme');
    if (!themeFontKey) {
      return undefined;
    }

    return this.resolveThemeFontToken(themeFontKey, themeFontMap) ?? themeFontMap?.get(themeFontKey);
  }

  private resolveThemeFontToken(token: string, themeFontMap?: ReadonlyMap<string, string>): string | undefined {
    const normalized = token.trim();
    const lookupMap: Record<string, string> = {
      '+mj-lt': 'majorAscii',
      '+mj-ea': 'majorEastAsia',
      '+mj-cs': 'majorCs',
      '+mj-bi': 'majorBidi',
      '+mn-lt': 'minorAscii',
      '+mn-ea': 'minorEastAsia',
      '+mn-cs': 'minorCs',
      '+mn-bi': 'minorBidi',
    };

    const mappedKey = lookupMap[normalized];
    if (mappedKey) {
      return themeFontMap?.get(mappedKey);
    }

    return themeFontMap?.get(normalized);
  }
}
