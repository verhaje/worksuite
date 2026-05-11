import { IStyleResolver, IStyleProperties, ITableStyleDefinition, ITableConditionalFormat } from '../interfaces';
import type { INamedStyle } from '../interfaces/INamedStyle';
import { NAMESPACES, getFirstElement, getAttributeNS, getElements } from './namespaces';
import { parseBorderElement } from './borderUtils';
import { resolveShading, resolveWordColorFull } from './colorUtils';

/** Internal raw storage for a single table style level (not inheritance-resolved). */
interface RawTableStyleData {
  borders: Partial<IStyleProperties>;
  backgroundColor?: string;
  cellMargins: Partial<IStyleProperties>;
  conditionalFormats: Map<string, { borders: Partial<IStyleProperties>; backgroundColor?: string }>;
}

/**
 * Single Responsibility: resolves named styles from styles.xml with full
 * inheritance chain (basedOn) and document default properties (docDefaults).
 *
 * Word's style resolution order (lowest to highest priority):
 *   1. docDefaults (rPrDefault / pPrDefault)
 *   2. basedOn ancestor chain (walking up to root)
 *   3. The style's own properties
 *   4. Direct formatting on the element (handled by element parsers)
 */
export class StyleResolver implements IStyleResolver {
  private static readonly MAX_CHAIN_DEPTH = 50;

  private readonly rawRunProps = new Map<string, Record<string, string>>();
  private readonly rawParagraphProps = new Map<string, Record<string, string>>();
  private readonly rawTableStyles = new Map<string, RawTableStyleData>();
  private readonly basedOnMap = new Map<string, string>();
  private readonly styleTypeMap = new Map<string, string>();
  /** Maps styleId -> human-readable name (w:name/@w:val), in document order. */
  private readonly rawStyleNames = new Map<string, string>();
  private readonly styleOrder: string[] = [];

  private docDefaultRunProps: Record<string, string> = {};
  private docDefaultParagraphProps: Record<string, string> = {};
  private themeColorMap?: ReadonlyMap<string, string>;
  private themeFontMap?: ReadonlyMap<string, string>;

  private readonly resolvedRunCache = new Map<string, Record<string, string>>();
  private readonly resolvedParagraphCache = new Map<string, Record<string, string>>();
  private readonly resolvedTableCache = new Map<string, ITableStyleDefinition | null>();

  load(
    stylesXml: Document,
    themeColorMap?: ReadonlyMap<string, string>,
    themeFontMap?: ReadonlyMap<string, string>,
  ): void {
    this.clear();
    this.themeColorMap = themeColorMap;
    this.themeFontMap = themeFontMap;
    this.parseDocDefaults(stylesXml);
    this.parseStyleDefinitions(stylesXml);
  }

  resolveRunStyle(styleId: string): Record<string, string> {
    const cached = this.resolvedRunCache.get(styleId);
    if (cached) return { ...cached };
    const resolved = this.buildRunChain(styleId, new Set());
    this.resolvedRunCache.set(styleId, resolved);
    return { ...resolved };
  }

  resolveParagraphStyle(styleId: string): Record<string, string> {
    const cached = this.resolvedParagraphCache.get(styleId);
    if (cached) return { ...cached };
    const resolved = this.buildParagraphChain(styleId, new Set());
    this.resolvedParagraphCache.set(styleId, resolved);
    return { ...resolved };
  }

  getDocDefaultRunProps(): Record<string, string> {
    return { ...this.docDefaultRunProps };
  }

  getDocDefaultParagraphProps(): Record<string, string> {
    return { ...this.docDefaultParagraphProps };
  }

  /**
   * Returns run properties defined on a paragraph style (for inheritance
   * from paragraph style down to child runs that don't override them).
   */
  getDefaultRunPropsForParagraphStyle(styleId: string): Record<string, string> {
    return this.buildRunChainForParagraphStyle(styleId, new Set());
  }

  getNamedStyles(): INamedStyle[] {
    return this.styleOrder.map((styleId) => {
      const type = this.styleTypeMap.get(styleId) ?? 'paragraph';
      const name = this.rawStyleNames.get(styleId) ?? styleId;
      const basedOn = this.basedOnMap.get(styleId);
      return { id: styleId, name, type, basedOn } satisfies INamedStyle;
    });
  }

  private clear(): void {
    this.rawRunProps.clear();
    this.rawParagraphProps.clear();
    this.rawTableStyles.clear();
    this.basedOnMap.clear();
    this.styleTypeMap.clear();
    this.rawStyleNames.clear();
    this.styleOrder.length = 0;
    this.resolvedRunCache.clear();
    this.resolvedParagraphCache.clear();
    this.resolvedTableCache.clear();
    this.docDefaultRunProps = {};
    this.docDefaultParagraphProps = {};
    this.themeColorMap = undefined;
    this.themeFontMap = undefined;
  }

  private parseDocDefaults(doc: Document): void {
    const docDefaults = doc.getElementsByTagNameNS(NAMESPACES.w, 'docDefaults').item(0);
    if (!docDefaults) return;

    const rPrDefault = getFirstElement(docDefaults, 'rPrDefault');
    if (rPrDefault) {
      const rPr = getFirstElement(rPrDefault, 'rPr');
      if (rPr) {
        this.docDefaultRunProps = this.extractRunProps(rPr);
      }
    }

    const pPrDefault = getFirstElement(docDefaults, 'pPrDefault');
    if (pPrDefault) {
      const pPr = getFirstElement(pPrDefault, 'pPr');
      if (pPr) {
        this.docDefaultParagraphProps = this.extractParagraphProps(pPr);
      }
    }
  }

  private parseStyleDefinitions(doc: Document): void {
    const styles = doc.getElementsByTagNameNS(NAMESPACES.w, 'style');

    for (let i = 0; i < styles.length; i++) {
      const styleEl = styles[i];
      const styleId = styleEl.getAttributeNS(NAMESPACES.w, 'styleId')
        ?? styleEl.getAttribute('w:styleId');
      if (!styleId) continue;

      const styleType = styleEl.getAttributeNS(NAMESPACES.w, 'type')
        ?? styleEl.getAttribute('w:type')
        ?? '';
      this.styleTypeMap.set(styleId, styleType);

      const nameEl = getFirstElement(styleEl, 'name');
      const styleName = nameEl
        ? (getAttributeNS(nameEl, 'val') ?? styleId)
        : styleId;
      this.rawStyleNames.set(styleId, styleName);
      this.styleOrder.push(styleId);

      const basedOn = getFirstElement(styleEl, 'basedOn');
      if (basedOn) {
        const parentId = getAttributeNS(basedOn, 'val');
        if (parentId) {
          this.basedOnMap.set(styleId, parentId);
        }
      }

      const pPr = getFirstElement(styleEl, 'pPr');
      if (pPr) {
        this.rawParagraphProps.set(styleId, this.extractParagraphProps(pPr));
      }

      const rPr = getFirstElement(styleEl, 'rPr');
      if (rPr) {
        this.rawRunProps.set(styleId, this.extractRunProps(rPr));
      }

      if (styleType === 'table') {
        this.parseTableStyle(styleEl, styleId);
      }
    }
  }

  resolveTableStyle(styleId: string): ITableStyleDefinition | null {
    if (this.resolvedTableCache.has(styleId)) {
      return this.resolvedTableCache.get(styleId) ?? null;
    }
    const result = this.buildTableStyleChain(styleId, new Set());
    this.resolvedTableCache.set(styleId, result);
    return result;
  }

  /**
   * Builds the fully-resolved table style by walking the basedOn chain.
   * Parent values are overridden by own values (per-property).
   */
  private buildTableStyleChain(
    styleId: string,
    visited: Set<string>,
  ): ITableStyleDefinition | null {
    if (visited.has(styleId) || visited.size >= StyleResolver.MAX_CHAIN_DEPTH) return null;
    visited.add(styleId);

    const raw = this.rawTableStyles.get(styleId);
    if (!raw) return null;

    const parentId = this.basedOnMap.get(styleId);
    const parent = parentId ? this.buildTableStyleChain(parentId, visited) : null;

    // Merge borders per-side: parent is base, own values win
    const borders: Partial<IStyleProperties> = { ...parent?.borders, ...raw.borders };
    const cellMargins: Partial<IStyleProperties> = { ...parent?.cellMargins, ...raw.cellMargins };
    const backgroundColor = raw.backgroundColor ?? parent?.backgroundColor;

    // Merge conditional format slots: parent is base, own slot values win per-property
    const conditionalFormats = new Map<string, ITableConditionalFormat>();
    if (parent) {
      for (const [type, slot] of parent.conditionalFormats) {
        conditionalFormats.set(type, slot);
      }
    }
    for (const [type, slot] of raw.conditionalFormats) {
      const parentSlot = conditionalFormats.get(type);
      conditionalFormats.set(type, {
        borders: { ...parentSlot?.borders, ...slot.borders },
        backgroundColor: slot.backgroundColor ?? parentSlot?.backgroundColor,
      });
    }

    return { borders, backgroundColor, cellMargins, conditionalFormats };
  }

  /**
   * Parses a <w:style type="table"> element and stores raw data.
   * Called during style definition loading.
   */
  private parseTableStyle(styleEl: Element, styleId: string): void {
    const borders: Partial<IStyleProperties> = {};
    const cellMargins: Partial<IStyleProperties> = {};
    let backgroundColor: string | undefined;
    const conditionalFormats = new Map<string, { borders: Partial<IStyleProperties>; backgroundColor?: string }>();

    const tblPr = getFirstElement(styleEl, 'tblPr');
    if (tblPr) {
      const tblBorders = getFirstElement(tblPr, 'tblBorders');
      if (tblBorders) {
        this.extractBordersIntoStyle(tblBorders, borders);
      }

      const shd = getFirstElement(tblPr, 'shd');
      if (shd) {
        const resolved = resolveShading(shd, this.themeColorMap);
        if (resolved) backgroundColor = resolved;
      }

      const tblCellMar = getFirstElement(tblPr, 'tblCellMar');
      if (tblCellMar) {
        this.extractCellMarginsIntoStyle(tblCellMar, cellMargins);
      }
    }

    // Parse conditional format slots (w:tblStylePr)
    const slots = getElements(styleEl, 'tblStylePr');
    for (const slot of slots) {
      const type = getAttributeNS(slot, 'type');
      if (!type) continue;

      const slotBorders: Partial<IStyleProperties> = {};
      let slotBackground: string | undefined;

      // tcPr: cell-level borders and background for cells in this slot
      const tcPr = getFirstElement(slot, 'tcPr');
      if (tcPr) {
        const tcBorders = getFirstElement(tcPr, 'tcBorders');
        if (tcBorders) this.extractBordersIntoStyle(tcBorders, slotBorders);

        const shd = getFirstElement(tcPr, 'shd');
        if (shd) {
          const resolved = resolveShading(shd, this.themeColorMap);
          if (resolved) slotBackground = resolved;
        }
      }

      // tblPr/tblBorders: interior border overrides for this slot (insideH/V)
      const slotTblPr = getFirstElement(slot, 'tblPr');
      if (slotTblPr) {
        const slotTblBorders = getFirstElement(slotTblPr, 'tblBorders');
        if (slotTblBorders) {
          const insideH = parseBorderElement(getFirstElement(slotTblBorders, 'insideH'));
          const insideV = parseBorderElement(getFirstElement(slotTblBorders, 'insideV'));
          if (insideH !== null) slotBorders.borderInsideH = insideH;
          if (insideV !== null) slotBorders.borderInsideV = insideV;
        }
      }

      conditionalFormats.set(type, { borders: slotBorders, backgroundColor: slotBackground });
    }

    this.rawTableStyles.set(styleId, { borders, backgroundColor, cellMargins, conditionalFormats });
  }

  /** Parses a tblBorders or tcBorders element and writes CSS values into the target style object. */
  private extractBordersIntoStyle(bordersEl: Element, target: Partial<IStyleProperties>): void {
    const top = parseBorderElement(getFirstElement(bordersEl, 'top'));
    const bottom = parseBorderElement(getFirstElement(bordersEl, 'bottom'));
    const left = parseBorderElement(getFirstElement(bordersEl, 'left') ?? getFirstElement(bordersEl, 'start'));
    const right = parseBorderElement(getFirstElement(bordersEl, 'right') ?? getFirstElement(bordersEl, 'end'));
    const insideH = parseBorderElement(getFirstElement(bordersEl, 'insideH'));
    const insideV = parseBorderElement(getFirstElement(bordersEl, 'insideV'));
    if (top !== null) target.borderTop = top;
    if (bottom !== null) target.borderBottom = bottom;
    if (left !== null) target.borderLeft = left;
    if (right !== null) target.borderRight = right;
    if (insideH !== null) target.borderInsideH = insideH;
    if (insideV !== null) target.borderInsideV = insideV;
  }

  /** Parses a tblCellMar element and writes padding CSS values into the target style object. */
  private extractCellMarginsIntoStyle(tblCellMar: Element, target: Partial<IStyleProperties>): void {
    const sides = [
      { el: getFirstElement(tblCellMar, 'top'), key: 'paddingTop' as const },
      { el: getFirstElement(tblCellMar, 'bottom'), key: 'paddingBottom' as const },
      { el: getFirstElement(tblCellMar, 'left') ?? getFirstElement(tblCellMar, 'start'), key: 'paddingLeft' as const },
      { el: getFirstElement(tblCellMar, 'right') ?? getFirstElement(tblCellMar, 'end'), key: 'paddingRight' as const },
    ];
    for (const { el, key } of sides) {
      if (!el) continue;
      const w = getAttributeNS(el, 'w');
      if (!w) continue;
      const parsed = parseInt(w, 10);
      if (Number.isFinite(parsed) && parsed >= 0) target[key] = `${parsed / 20}pt`;
    }
  }

  /**
   * Builds the fully-resolved run property set for a character/run style,
   * walking up the basedOn chain and starting from docDefaults.
   */
  private buildRunChain(styleId: string, visited: Set<string>): Record<string, string> {
    if (visited.has(styleId) || visited.size >= StyleResolver.MAX_CHAIN_DEPTH) return {};
    visited.add(styleId);

    const parentId = this.basedOnMap.get(styleId);
    const parentProps = parentId ? this.buildRunChain(parentId, visited) : {};
    const ownProps = this.rawRunProps.get(styleId) ?? {};

    return { ...this.docDefaultRunProps, ...parentProps, ...ownProps };
  }

  /**
   * Builds the fully-resolved paragraph property set for a paragraph style,
   * walking up the basedOn chain and starting from docDefaults.
   */
  private buildParagraphChain(styleId: string, visited: Set<string>): Record<string, string> {
    if (visited.has(styleId) || visited.size >= StyleResolver.MAX_CHAIN_DEPTH) return {};
    visited.add(styleId);

    const parentId = this.basedOnMap.get(styleId);
    const parentProps = parentId ? this.buildParagraphChain(parentId, visited) : {};
    const ownProps = this.rawParagraphProps.get(styleId) ?? {};

    return { ...this.docDefaultParagraphProps, ...parentProps, ...ownProps };
  }

  /**
   * For a paragraph style, returns the run properties that should be inherited
   * by child runs (walking up the basedOn chain for rPr defined inside paragraph styles).
   */
  private buildRunChainForParagraphStyle(styleId: string, visited: Set<string>): Record<string, string> {
    if (visited.has(styleId) || visited.size >= StyleResolver.MAX_CHAIN_DEPTH) return {};
    visited.add(styleId);

    const parentId = this.basedOnMap.get(styleId);
    const parentProps = parentId ? this.buildRunChainForParagraphStyle(parentId, visited) : {};
    const ownProps = this.rawRunProps.get(styleId) ?? {};

    // Only include doc defaults for paragraph styles that define run props
    return { ...this.docDefaultRunProps, ...parentProps, ...ownProps };
  }

  private extractRunProps(rPr: Element): Record<string, string> {
    const props: Record<string, string> = {};

    // Bold
    const bold = getFirstElement(rPr, 'b');
    if (bold) {
      const val = getAttributeNS(bold, 'val');
      props.fontWeight = (val === '0' || val === 'false') ? 'normal' : 'bold';
    }

    // Italic
    const italic = getFirstElement(rPr, 'i');
    if (italic) {
      const val = getAttributeNS(italic, 'val');
      props.fontStyle = (val === '0' || val === 'false') ? 'normal' : 'italic';
    }

    // Underline
    const underline = getFirstElement(rPr, 'u');
    if (underline) {
      const val = getAttributeNS(underline, 'val');
      if (val && val !== 'none') {
        props.textDecoration = 'underline';
      }
    }

    // Strikethrough
    const strike = getFirstElement(rPr, 'strike');
    if (strike) {
      const val = getAttributeNS(strike, 'val');
      if (val !== '0' && val !== 'false') {
        props.textDecoration = (props.textDecoration ? props.textDecoration + ' ' : '') + 'line-through';
      }
    }

    // Font size (half-points)
    const sz = getFirstElement(rPr, 'sz');
    if (sz) {
      const val = getAttributeNS(sz, 'val');
      if (val) props.fontSize = `${parseInt(val) / 2}pt`;
    }

    // Font color
    const color = getFirstElement(rPr, 'color');
    if (color) {
      const resolvedColor = this.resolveWordColor(color);
      if (resolvedColor) {
        props.color = resolvedColor;
      }
    }

    // Font family
    const rFonts = getFirstElement(rPr, 'rFonts');
    if (rFonts) {
      props.fontFamily = this.resolveRunFontFamily(rFonts) ?? '';
      if (!props.fontFamily) delete props.fontFamily;
    }

    // Highlight
    const highlight = getFirstElement(rPr, 'highlight');
    if (highlight) {
      const val = getAttributeNS(highlight, 'val');
      if (val) props.backgroundColor = val;
    }

    // Shading (w:shd) — theme color takes precedence over fill
    const shd = getFirstElement(rPr, 'shd');
    if (shd && !props.backgroundColor) {
      const resolved = resolveShading(shd, this.themeColorMap);
      if (resolved) props.backgroundColor = resolved;
    }

    // Vertical alignment (superscript/subscript)
    const vertAlign = getFirstElement(rPr, 'vertAlign');
    if (vertAlign) {
      const val = getAttributeNS(vertAlign, 'val');
      if (val === 'superscript') props.verticalAlign = 'super';
      if (val === 'subscript') props.verticalAlign = 'sub';
    }

    // Letter spacing (w:spacing val is in half-points for run spacing)
    const spacing = getFirstElement(rPr, 'spacing');
    if (spacing) {
      const val = getAttributeNS(spacing, 'val');
      if (val) {
        const twips = parseInt(val);
        if (!isNaN(twips) && twips !== 0) {
          props.letterSpacing = `${twips / 20}pt`;
        }
      }
    }

    // All caps / small caps
    const caps = getFirstElement(rPr, 'caps');
    if (caps) {
      const val = getAttributeNS(caps, 'val');
      if (val !== '0' && val !== 'false') {
        props.textTransform = 'uppercase';
      }
    }

    const smallCaps = getFirstElement(rPr, 'smallCaps');
    if (smallCaps) {
      const val = getAttributeNS(smallCaps, 'val');
      if (val !== '0' && val !== 'false') {
        props.fontVariant = 'small-caps';
      }
    }

    // Vanish / hidden
    const vanish = getFirstElement(rPr, 'vanish');
    if (vanish) {
      const val = getAttributeNS(vanish, 'val');
      if (val !== '0' && val !== 'false') {
        props.display = 'none';
      }
    }

    return props;
  }

  private resolveWordColor(color: Element): string | undefined {
    return resolveWordColorFull(color, this.themeColorMap);
  }

  private resolveRunFontFamily(rFonts: Element): string | undefined {
    const explicitFont =
      getAttributeNS(rFonts, 'ascii') ??
      getAttributeNS(rFonts, 'hAnsi') ??
      getAttributeNS(rFonts, 'eastAsia') ??
      getAttributeNS(rFonts, 'cs');
    if (explicitFont) {
      return this.resolveThemeFontToken(explicitFont) ?? explicitFont;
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

    return this.resolveThemeFontToken(themeFontKey) ?? this.themeFontMap?.get(themeFontKey);
  }

  private resolveThemeFontToken(token: string): string | undefined {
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
      return this.themeFontMap?.get(mappedKey);
    }

    return this.themeFontMap?.get(normalized);
  }

  private extractParagraphProps(pPr: Element): Record<string, string> {
    const props: Record<string, string> = {};

    const jc = getFirstElement(pPr, 'jc');
    if (jc) {
      const val = getAttributeNS(jc, 'val');
      if (val) {
        const alignMap: Record<string, string> = {
          left: 'left', center: 'center', right: 'right', both: 'justify', justify: 'justify',
        };
        props.textAlign = alignMap[val] ?? 'left';
      }
    }

    const spacing = getFirstElement(pPr, 'spacing');
    if (spacing) {
      const before = getAttributeNS(spacing, 'before');
      const after = getAttributeNS(spacing, 'after');
      const line = getAttributeNS(spacing, 'line');
      if (before) props.marginTop = `${parseInt(before, 10) / 20}pt`;
      if (after) props.marginBottom = `${parseInt(after, 10) / 20}pt`;
      if (line) props.lineHeight = `${parseInt(line, 10) / 240}`;
    }

    const ind = getFirstElement(pPr, 'ind');
    if (ind) {
      const left = getAttributeNS(ind, 'left') ?? getAttributeNS(ind, 'start');
      const right = getAttributeNS(ind, 'right') ?? getAttributeNS(ind, 'end');
      const firstLine = getAttributeNS(ind, 'firstLine');
      const hanging = getAttributeNS(ind, 'hanging');
      if (left) props.marginLeft = `${parseInt(left, 10) / 20}pt`;
      if (right) props.marginRight = `${parseInt(right, 10) / 20}pt`;
      if (firstLine) props.textIndent = `${parseInt(firstLine, 10) / 20}pt`;
      if (hanging) props.textIndent = `-${parseInt(hanging, 10) / 20}pt`;
    }

    const pBdr = getFirstElement(pPr, 'pBdr');
    if (pBdr) {
      this.applyParagraphBorderProps(pBdr, 'top', 'borderTop', 'paddingTop', props);
      this.applyParagraphBorderProps(pBdr, 'right', 'borderRight', 'paddingRight', props);
      this.applyParagraphBorderProps(pBdr, 'bottom', 'borderBottom', 'paddingBottom', props);
      this.applyParagraphBorderProps(pBdr, 'left', 'borderLeft', 'paddingLeft', props);
    }

    // Paragraph shading
    const shd = getFirstElement(pPr, 'shd');
    if (shd) {
      const fill = getAttributeNS(shd, 'fill');
      if (fill && fill !== 'auto') {
        props.backgroundColor = `#${fill}`;
      }
    }

    return props;
  }

  private applyParagraphBorderProps(
    pBdr: Element,
    side: 'top' | 'right' | 'bottom' | 'left',
    borderKey: 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft',
    paddingKey: 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft',
    props: Record<string, string>,
  ): void {
    const borderEl = getFirstElement(pBdr, side);
    if (!borderEl) {
      return;
    }

    const padding = getAttributeNS(borderEl, 'space');
    if (padding) {
      props[paddingKey] = `${parseInt(padding, 10)}pt`;
    }

    const val = getAttributeNS(borderEl, 'val');
    if (!val || val === 'none' || val === 'nil') {
      return;
    }

    const size = parseInt(getAttributeNS(borderEl, 'sz') ?? '0', 10);
    const color = getAttributeNS(borderEl, 'color');
    const borderColor = color && color !== 'auto' ? `#${color}` : '#000000';
    const borderWidth = size > 0 ? `${size / 8}pt` : '1pt';
    props[borderKey] = `${borderWidth} ${this.mapWordBorderStyle(val)} ${borderColor}`;
  }

  private mapWordBorderStyle(value: string): string {
    const borderStyleMap: Record<string, string> = {
      dashed: 'dashed',
      dashSmallGap: 'dashed',
      dotDash: 'dashed',
      dotDotDash: 'dashed',
      dotted: 'dotted',
      double: 'double',
      single: 'solid',
      thick: 'solid',
      triple: 'double',
    };

    return borderStyleMap[value] ?? 'solid';
  }
}
