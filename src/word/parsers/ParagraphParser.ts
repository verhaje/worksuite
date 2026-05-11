import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { ParagraphElement, RunElement, ITabStop } from '../models';
import { NAMESPACES, getFirstElement, getAttributeNS, getElements } from './namespaces';
import { FieldCodeResolver } from './FieldCodeResolver';
import { resolveShading } from './colorUtils';

/**
 * Single Responsibility: parses <w:p> (paragraph) elements.
 */
export class ParagraphParser implements IElementParser {
  canParse(node: Element): boolean {
    return node.localName === 'p' && node.namespaceURI === NAMESPACES.w;
  }

  private readonly fieldCodeResolver = new FieldCodeResolver();

  parse(node: Element, context: IParseContext): ParagraphElement {
    const style = this.extractStyle(node, context);
    const styleId = this.extractStyleId(node, context);
    const { numId, level, format, text, start, bulletFont } = this.extractNumbering(node, context);
    const tabStops = this.extractTabStops(node);
    const bookmarkNames = this.extractBookmarkNames(node);
    const children = this.fieldCodeResolver.resolve(context.parseChildren(node));
    const { keepNext, keepLines } = this.extractPaginationHints(node);

    // Inherit run properties from paragraph style to child runs
    const inheritedRunProps = this.getInheritedRunProps(node, context);
    if (Object.keys(inheritedRunProps).length > 0) {
      this.applyInheritedRunProps(children, inheritedRunProps);
    }

    return new ParagraphElement(
      children, style, numId, level, format, text, start,
      tabStops.length > 0 ? tabStops : undefined,
      bookmarkNames.length > 0 ? bookmarkNames : undefined,
      bulletFont,
      styleId ?? undefined,
      keepNext || undefined,
      keepLines || undefined,
    );
  }

  /** Parses w:keepNext and w:keepLines flags from paragraph properties. */
  private extractPaginationHints(node: Element): { keepNext: boolean; keepLines: boolean } {
    const pPr = getFirstElement(node, 'pPr');
    if (!pPr) return { keepNext: false, keepLines: false };

    const keepNextEl = getFirstElement(pPr, 'keepNext');
    const keepLinesEl = getFirstElement(pPr, 'keepLines');

    const isEnabled = (el: Element | null): boolean => {
      if (!el) return false;
      const val = getAttributeNS(el, 'val');
      return val !== '0' && val !== 'false';
    };

    return {
      keepNext: isEnabled(keepNextEl),
      keepLines: isEnabled(keepLinesEl),
    };
  }

  /** Extract bookmark names from w:bookmarkStart elements within the paragraph. */
  private extractBookmarkNames(node: Element): string[] {
    const bookmarks: string[] = [];
    const bookmarkStarts = node.getElementsByTagNameNS(NAMESPACES.w, 'bookmarkStart');
    for (let i = 0; i < bookmarkStarts.length; i++) {
      const name = getAttributeNS(bookmarkStarts[i], 'name');
      if (name) bookmarks.push(name);
    }
    return bookmarks;
  }

  private extractTabStops(node: Element): ITabStop[] {
    const pPr = getFirstElement(node, 'pPr');
    if (!pPr) return [];
    const tabs = getFirstElement(pPr, 'tabs');
    if (!tabs) return [];

    const tabElements = getElements(tabs, 'tab');
    return tabElements.map((tab) => {
      const pos = parseInt(getAttributeNS(tab, 'pos') ?? '0', 10);
      const val = (getAttributeNS(tab, 'val') ?? 'left') as ITabStop['alignment'];
      const leader = (getAttributeNS(tab, 'leader') ?? 'none') as ITabStop['leader'];
      return { position: pos, alignment: val, leader };
    });
  }

  /** Returns the w:styleId of the named paragraph style on this paragraph, or null. */
  private extractStyleId(node: Element, context: IParseContext): string | null {
    const pPr = getFirstElement(node, 'pPr');
    const pStyle = pPr ? getFirstElement(pPr, 'pStyle') : null;
    return (pStyle ? getAttributeNS(pStyle, 'val') : null) ?? null;
  }

  private extractStyle(node: Element, context: IParseContext): IStyleProperties {
    const style: IStyleProperties = {};
    const pPr = getFirstElement(node, 'pPr');

    // Resolve named paragraph style with full inheritance.
    // Fall back to the context's default (e.g. 'Header' / 'Footer') when no
    // explicit w:pStyle element is present in the paragraph properties.
    const pStyle = pPr ? getFirstElement(pPr, 'pStyle') : null;
    const styleId = (pStyle ? getAttributeNS(pStyle, 'val') : null)
      ?? context.defaultParagraphStyleId
      ?? null;
    if (styleId) {
      const resolved = context.styleResolver.resolveParagraphStyle(styleId);
      Object.assign(style, this.mapCssProperties(resolved));
    }

    if (!pPr) return style;

    // Direct formatting overrides
    const jc = getFirstElement(pPr, 'jc');
    if (jc) {
      const val = getAttributeNS(jc, 'val');
      if (val) style.textAlign = this.mapAlignment(val);
    }

    const spacing = getFirstElement(pPr, 'spacing');
    if (spacing) {
      const before = getAttributeNS(spacing, 'before');
      const after = getAttributeNS(spacing, 'after');
      const line = getAttributeNS(spacing, 'line');
      if (before) style.marginTop = `${parseInt(before, 10) / 20}pt`;
      if (after) style.marginBottom = `${parseInt(after, 10) / 20}pt`;
      if (line) style.lineHeight = `${parseInt(line, 10) / 240}`;
    }

    const ind = getFirstElement(pPr, 'ind');
    if (ind) {
      const left = getAttributeNS(ind, 'left') ?? getAttributeNS(ind, 'start');
      const right = getAttributeNS(ind, 'right') ?? getAttributeNS(ind, 'end');
      const firstLine = getAttributeNS(ind, 'firstLine');
      const hanging = getAttributeNS(ind, 'hanging');
      if (left) style.marginLeft = `${parseInt(left, 10) / 20}pt`;
      if (right) style.marginRight = `${parseInt(right, 10) / 20}pt`;
      if (firstLine) style.textIndent = `${parseInt(firstLine, 10) / 20}pt`;
      if (hanging) style.textIndent = `-${parseInt(hanging, 10) / 20}pt`;
    }

    const pBdr = getFirstElement(pPr, 'pBdr');
    if (pBdr) {
      this.applyParagraphBorderStyle(pBdr, 'top', 'borderTop', 'paddingTop', style);
      this.applyParagraphBorderStyle(pBdr, 'right', 'borderRight', 'paddingRight', style);
      this.applyParagraphBorderStyle(pBdr, 'bottom', 'borderBottom', 'paddingBottom', style);
      this.applyParagraphBorderStyle(pBdr, 'left', 'borderLeft', 'paddingLeft', style);
    }

    // Paragraph shading
    const shd = getFirstElement(pPr, 'shd');
    if (shd) {
      const resolved = resolveShading(shd, context.themeColorMap);
      if (resolved) style.backgroundColor = resolved;
    }

    // BiDi / RTL paragraph direction
    const bidi = getFirstElement(pPr, 'bidi');
    if (bidi) {
      const val = getAttributeNS(bidi, 'val');
      // w:bidi with no val, val="1", or val="true" means RTL
      if (val !== '0' && val !== 'false') {
        style.direction = 'rtl';
        // Invert logical text alignment for RTL context:
        // Word's "right" / "end" in RTL paragraphs is the visual left (start)
        if (!style.textAlign || style.textAlign === 'right') {
          style.textAlign = 'right';
        }
      }
    }

    return style;
  }

  private getInheritedRunProps(node: Element, context: IParseContext): IStyleProperties {
    const pPr = getFirstElement(node, 'pPr');
    const pStyle = pPr ? getFirstElement(pPr, 'pStyle') : null;
    const styleId = (pStyle ? getAttributeNS(pStyle, 'val') : null)
      ?? context.defaultParagraphStyleId
      ?? null;
    if (!styleId) return {};

    const resolved = context.styleResolver.getDefaultRunPropsForParagraphStyle(styleId);
    return this.mapCssProperties(resolved);
  }

  /**
   * For each child RunElement that has no direct override for a property,
   * applies the inherited value from the paragraph style's run properties.
   */
  private applyInheritedRunProps(children: IDocumentElement[], inherited: IStyleProperties): void {
    for (const child of children) {
      if (child instanceof RunElement) {
        const runStyle = child.style;
        for (const [key, value] of Object.entries(inherited)) {
          if (value && !(key in runStyle)) {
            (runStyle as Record<string, string>)[key] = value;
          }
        }
      }
    }
  }

  private extractNumbering(
    node: Element,
    context: IParseContext,
  ): { numId?: string; level?: number; format?: string; text?: string; start?: number; bulletFont?: string } {
    const pPr = getFirstElement(node, 'pPr');
    if (!pPr) return {};
    const numPr = getFirstElement(pPr, 'numPr');
    if (!numPr) return {};

    const numIdEl = getFirstElement(numPr, 'numId');
    const ilvlEl = getFirstElement(numPr, 'ilvl');

    const numId = numIdEl ? getAttributeNS(numIdEl, 'val') ?? undefined : undefined;
    const level = ilvlEl ? parseInt(getAttributeNS(ilvlEl, 'val') ?? '0') : undefined;

    if (!numId) {
      return { numId, level };
    }

    const levels = context.numberingMap.get(numId) ?? [];
    const levelInfo = levels.find((entry) => entry.level === (level ?? 0));

    if (!levelInfo) {
      return { numId, level };
    }

    return {
      numId,
      level,
      format: levelInfo.format,
      text: levelInfo.text,
      start: levelInfo.start,
      bulletFont: levelInfo.bulletFont,
    };
  }

  private mapAlignment(val: string): string {
    const map: Record<string, string> = {
      left: 'left',
      center: 'center',
      right: 'right',
      both: 'justify',
      justify: 'justify',
    };
    return map[val] ?? 'left';
  }

  private mapCssProperties(props: Record<string, string>): IStyleProperties {
    const style: IStyleProperties = {};
    for (const [key, value] of Object.entries(props)) {
      if (key in style || this.isCssProperty(key)) {
        (style as Record<string, string>)[key] = value;
      }
    }
    return style;
  }

  private isCssProperty(key: string): boolean {
    const validKeys: (keyof IStyleProperties)[] = [
      'fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'fontVariant', 'textDecoration',
      'color', 'backgroundColor', 'textAlign', 'lineHeight',
      'marginTop', 'marginBottom', 'marginLeft', 'marginRight',
      'paddingTop', 'paddingRight', 'paddingBottom', 'paddingLeft',
      'borderTop', 'borderRight', 'borderBottom', 'borderLeft',
      'textIndent', 'display',
    ];
    return validKeys.includes(key as keyof IStyleProperties);
  }

  private applyParagraphBorderStyle(
    pBdr: Element,
    side: 'top' | 'right' | 'bottom' | 'left',
    borderKey: 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft',
    paddingKey: 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft',
    style: IStyleProperties,
  ): void {
    const borderEl = getFirstElement(pBdr, side);
    if (!borderEl) {
      return;
    }

    const padding = getAttributeNS(borderEl, 'space');
    if (padding) {
      style[paddingKey] = `${parseInt(padding, 10)}pt`;
    }

    const value = getAttributeNS(borderEl, 'val');
    if (!value || value === 'none' || value === 'nil') {
      return;
    }

    const size = parseInt(getAttributeNS(borderEl, 'sz') ?? '0', 10);
    const color = getAttributeNS(borderEl, 'color');
    const borderStyle = this.mapWordBorderStyle(value);
    const borderWidth = size > 0 ? `${size / 8}pt` : '1pt';
    const borderColor = color && color !== 'auto' ? `#${color}` : '#000000';
    style[borderKey] = `${borderWidth} ${borderStyle} ${borderColor}`;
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
