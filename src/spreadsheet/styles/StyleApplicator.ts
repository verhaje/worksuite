// StyleApplicator.ts - Generate CSS objects from style definitions

import type {
  FontInfo, CellXf, DxfStyle, FillInfo, BorderDef, BorderSide,
  CssProperties, CellStyleResult, ColorObject, RichTextRun, CellStyleRuns,
} from '../types';
import { ColorResolver } from './ColorResolver';
import { StyleParser } from './StyleParser';

/**
 * Generates CSS property objects from parsed Excel style data and applies them to DOM elements.
 */
export class StyleApplicator {
  /**
   * Convert a FontInfo to a CssProperties object.
   */
  static fontToCss(font: FontInfo | null | undefined, themeColors: Record<number, string>): CssProperties {
    const css: CssProperties = {};
    if (!font) return css;
    if (font.name) css['fontFamily'] = font.name;
    if (font.pt) css['fontSize'] = `${(font.pt * 96) / 72}px`;
    if (font.bold) css['fontWeight'] = 'bold';
    if (font.italic) css['fontStyle'] = 'italic';
    const decorations: string[] = [];
    if (font.underline) decorations.push('underline');
    if (font.strike) decorations.push('line-through');
    if (decorations.length) css['textDecoration'] = decorations.join(' ');
    const fontColor = ColorResolver.resolveColor(
      { rgb: font.rgb, theme: font.theme, indexed: font.indexed, tint: font.tint },
      themeColors
    );
    if (fontColor) css.color = fontColor;
    return css;
  }

  /**
   * Convert a DxfStyle to a CssProperties object.
   */
  static dxfToCss(dxf: DxfStyle, themeColors: Record<number, string>): CssProperties {
    const css: CssProperties = {};
    if (dxf.font) Object.assign(css, StyleApplicator.fontToCss(dxf.font, themeColors));
    if (dxf.fill) {
      const resolved = ColorResolver.resolveColor(dxf.fill, themeColors);
      if (resolved) css.backgroundColor = resolved;
    }
    if (dxf.border) Object.assign(css, StyleApplicator.borderDefToCss(dxf.border, themeColors));
    return css;
  }

  /**
   * Convert border style strings to CSS pixel widths.
   */
  static borderStyleToPx(style: string | null | undefined): string {
    if (!style) return '1px';
    const s = style.toLowerCase();
    if (s === 'thin' || s === 'hair') return '1px';
    if (s === 'medium') return '2px';
    if (s === 'thick') return '3px';
    return '1px';
  }

  /**
   * Convert a border definition to CSS border properties.
   */
  static borderDefToCss(borderDef: BorderDef | null | undefined, themeColors: Record<number, string>): CssProperties {
    if (!borderDef) return {};
    const css: CssProperties = {};
    const sides: Array<'top' | 'right' | 'bottom' | 'left'> = ['top', 'right', 'bottom', 'left'];
    sides.forEach((side) => {
      const sideObj = borderDef[side];
      if (!sideObj) return;
      const px = StyleApplicator.borderStyleToPx(sideObj.style);
      let color = '#000';
      const resolved = ColorResolver.resolveColor(sideObj as ColorObject, themeColors);
      if (resolved) color = resolved;
      const cssKey = `border${side.charAt(0).toUpperCase()}${side.slice(1)}`;
      css[cssKey] = `${px} solid ${color}`;
    });
    return css;
  }

  /**
   * Cache for base style objects keyed by style index.
   * Avoids recomputing the same CSS properties for every cell that shares a style.
   */
  private static baseStyleCache = new Map<number, CssProperties>();

  /**
   * Cache mapping style index → injected CSS class name (e.g. "ws-s5").
   * Populated lazily by getStyleClass(); cleared on workbook load.
   */
  private static classNameCache = new Map<number, string>();

  /** The <style> element that holds the per-workbook cell-style rules. */
  private static styleSheetEl: HTMLStyleElement | null = null;

  /**
   * Clear the base-style cache and CSS class cache (call when loading a new workbook).
   */
  static clearStyleCache(): void {
    StyleApplicator.baseStyleCache.clear();
    StyleApplicator.classNameCache.clear();
    if (StyleApplicator.styleSheetEl?.isConnected) {
      StyleApplicator.styleSheetEl.remove();
    }
    StyleApplicator.styleSheetEl = null;
  }

  /**
   * Lazily create (or return) the <style> element that holds cell-style rules.
   */
  private static ensureStyleSheet(): CSSStyleSheet {
    if (!StyleApplicator.styleSheetEl || !StyleApplicator.styleSheetEl.isConnected) {
      const el = document.createElement('style');
      el.id = 'ws-cell-styles';
      document.head.appendChild(el);
      StyleApplicator.styleSheetEl = el;
    }
    return StyleApplicator.styleSheetEl.sheet as CSSStyleSheet;
  }

  /**
   * Return the CSS class name for a numeric style index, creating and injecting
   * the CSS rule on first call.  Apply the returned name with classList.add()
   * instead of setting inline styles — this reduces per-cell DOM memory
   * significantly for sheets with many repeated styles.
   */
  static getStyleClass(styleIndex: number, cssObject: CssProperties): string {
    const cached = StyleApplicator.classNameCache.get(styleIndex);
    if (cached) return cached;

    const className = `ws-s${styleIndex}`;
    const cssText = Object.entries(cssObject)
      .filter(([, v]) => v != null)
      .map(([k, v]) => `${StyleApplicator.toKebab(k)}:${v}`)
      .join(';');
    if (cssText) {
      try {
        const sheet = StyleApplicator.ensureStyleSheet();
        sheet.insertRule(`.${className}{${cssText}}`, sheet.cssRules.length);
      } catch {
        // Ignore any invalid CSS rules — cell will just use default styles.
      }
    }
    StyleApplicator.classNameCache.set(styleIndex, className);
    return className;
  }

  /**
   * Get the full cell style (single value or rich-text runs) for a cell.
   */
  static getCellStyle(
    cellNode: Element | null,
    cellXfs: CellXf[],
    fonts: FontInfo[],
    themeColors: Record<number, string>,
    fills: FillInfo[],
    borders: BorderDef[],
    cellStyleXfs: CellXf[],
    fallbackStyleIndex?: string | null
  ): CellStyleResult {
    let styleIndex: number | null = null;

    if (cellNode?.getAttribute) {
      const s = cellNode.getAttribute('s');
      if (s != null) {
        const idx = parseInt(s, 10);
        if (!Number.isNaN(idx)) styleIndex = idx;
      }
    }

    if (styleIndex == null && fallbackStyleIndex != null) {
      const idx = parseInt(fallbackStyleIndex, 10);
      if (!Number.isNaN(idx)) styleIndex = idx;
    }

    // Use cached base style when the same style index is reused across cells
    let baseStyle: CssProperties;
    if (styleIndex != null && StyleApplicator.baseStyleCache.has(styleIndex)) {
      baseStyle = StyleApplicator.baseStyleCache.get(styleIndex)!;
    } else {
      baseStyle = {};
      if (styleIndex != null && cellXfs) {
        const xf = cellXfs[styleIndex];
        if (xf) {
          if (xf.xfId != null && cellStyleXfs) {
            const baseIdx = parseInt(xf.xfId, 10);
            if (!Number.isNaN(baseIdx) && cellStyleXfs[baseIdx]) {
              StyleApplicator.applyXfStyle(baseStyle, cellStyleXfs[baseIdx], fonts, themeColors, fills, borders);
            }
          }
          StyleApplicator.applyXfStyle(baseStyle, xf, fonts, themeColors, fills, borders);
        }
      }
      if (styleIndex != null) {
        StyleApplicator.baseStyleCache.set(styleIndex, baseStyle);
      }
    }

    if (!cellNode) return { type: 'single', style: baseStyle };

    const inlineNode = cellNode.getElementsByTagName('is')[0];
    if (inlineNode) {
      const runs = Array.from(inlineNode.getElementsByTagName('r')).map((r) => {
        const rPr = r.getElementsByTagName('rPr')[0];
        let runStyle: CssProperties = { ...baseStyle };
        if (rPr) {
          const runFont = StyleParser.parseFontFromRunPr(rPr);
          runStyle = StyleApplicator.fontToCss(runFont, themeColors || {});
        }
        const textNode = r.getElementsByTagName('t')[0];
        return { text: textNode ? textNode.textContent || '' : '', style: runStyle };
      });
      return { type: 'runs', runs, baseline: baseStyle };
    }

    return { type: 'single', style: baseStyle };
  }

  /**
   * Convert a `RichTextRun[]` array into a `CellStyleRuns` that can be passed
   * directly to `applyCellContent`.  Used by the store-based rendering path and
   * by callers that have already extracted rich-text data from CellStore.
   *
   * @param runs      The rich-text runs from `CellData.richText`.
   * @param baseline  The base cell CSS (cell-level XF style).
   * @param themeColors  Theme colour map (same as used for XF styles).
   */
  static richRunsToCellStyle(
    runs: RichTextRun[],
    baseline: CssProperties,
    themeColors: Record<number, string> = {},
  ): CellStyleRuns {
    const raw = runs.map((run) => ({
      text: run.text,
      style: StyleApplicator.richRunToCss(run, baseline, themeColors),
    }));

    // Coalesce adjacent runs with identical styles into one entry.
    // This reduces DOM node count for cells where Excel unnecessarily splits
    // uniform text into many <r> elements (common in auto-generated sheets).
    const coalesced: Array<{ text: string; style: CssProperties }> = [];
    for (const run of raw) {
      const prev = coalesced[coalesced.length - 1];
      if (prev && StyleApplicator.cssEqual(prev.style, run.style)) {
        prev.text += run.text;
      } else {
        coalesced.push({ text: run.text, style: run.style });
      }
    }

    return { type: 'runs', runs: coalesced, baseline };
  }

  /**
   * Shallow equality check for two CssProperties objects.
   * Uses key count + value comparison rather than JSON.stringify to avoid
   * allocating intermediate strings for every cell.
   */
  static cssEqual(a: CssProperties, b: CssProperties): boolean {
    const aKeys = Object.keys(a);
    const bKeys = Object.keys(b);
    if (aKeys.length !== bKeys.length) return false;
    for (const k of aKeys) {
      if ((a as any)[k] !== (b as any)[k]) return false;
    }
    return true;
  }

  // ---- Private helpers ----

  /**
   * Convert a single RichTextRun to a CssProperties object, inheriting from `baseline`.
   */
  private static richRunToCss(
    run: RichTextRun,
    baseline: CssProperties,
    themeColors: Record<number, string>,
  ): CssProperties {
    const css: CssProperties = { ...baseline };
    if (run.bold !== undefined) css.fontWeight = run.bold ? 'bold' : 'normal';
    if (run.italic !== undefined) css.fontStyle = run.italic ? 'italic' : 'normal';
    const decorations: string[] = [];
    if (run.underline) decorations.push('underline');
    if (run.strike) decorations.push('line-through');
    if (decorations.length) css.textDecoration = decorations.join(' ');
    if (run.fontSize) css.fontSize = `${(run.fontSize * 96) / 72}px`;
    if (run.fontName) css.fontFamily = run.fontName;
    if (run.color) {
      // Strip leading alpha channel from ARGB (e.g. "FF112233" → "#112233")
      const hex = run.color.length === 8 ? run.color.slice(2) : run.color;
      css.color = `#${hex}`;
    }
    return css;
  }

  /**
   * Convert a camelCase CSS property name to kebab-case.
   */
  static toKebab(prop: string): string {
    return prop.replace(/[A-Z]/g, (m) => '-' + m.toLowerCase());
  }

  /**
   * Apply CSS properties object to an element's inline style.
   * Uses cssText for bulk application to avoid repeated style recalculations.
   */
  static applyCssToElement(element: HTMLElement, cssObject: CssProperties | null | undefined): void {
    if (!cssObject) return;
    const entries = Object.entries(cssObject);
    if (entries.length === 0) return;

    // Build a single cssText string and apply at once to minimise style recalcs
    const parts: string[] = [];
    if (element.style.cssText) parts.push(element.style.cssText);
    for (const [key, value] of entries) {
      if (value != null) parts.push(`${StyleApplicator.toKebab(key)}:${value}`);
    }
    element.style.cssText = parts.join(';');
  }

  // ---- Private helpers ----

  private static shouldApply(xf: CellXf | null | undefined, key: string): boolean {
    if (!xf) return false;
    const raw = (xf as any)[key];
    if (raw == null) return true;
    return raw === '1';
  }

  private static applyXfStyle(
    target: CssProperties,
    xf: CellXf,
    fonts: FontInfo[],
    themeColors: Record<number, string>,
    fills: FillInfo[],
    borders: BorderDef[]
  ): void {
    if (!xf) return;

    if (xf.fontId != null && StyleApplicator.shouldApply(xf, 'applyFont')) {
      const fontIdx = parseInt(xf.fontId, 10);
      if (!Number.isNaN(fontIdx) && fonts && fonts[fontIdx]) {
        Object.assign(target, StyleApplicator.fontToCss(fonts[fontIdx], themeColors || {}));
      }
    }

    if (xf.fillId != null && StyleApplicator.shouldApply(xf, 'applyFill') && fills) {
      const fid = parseInt(xf.fillId, 10);
      if (!Number.isNaN(fid) && fills[fid]) {
        const f = fills[fid];
        if (f && f.patternType !== 'none' && f.fg) {
          const resolved = ColorResolver.resolveColor(f.fg, themeColors);
          if (resolved) target.backgroundColor = resolved;
        }
      }
    }

    if (xf.borderId != null && StyleApplicator.shouldApply(xf, 'applyBorder') && borders) {
      const bid = parseInt(xf.borderId, 10);
      if (!Number.isNaN(bid) && borders[bid]) {
        const borderDef = borders[bid];
        const sides: Array<'top' | 'right' | 'bottom' | 'left'> = ['top', 'right', 'bottom', 'left'];
        sides.forEach((side) => {
          const sideObj = borderDef[side];
          if (!sideObj) return;
          const px = StyleApplicator.borderStyleToPx(sideObj.style);
          let color = '#000';
          const resolved = ColorResolver.resolveColor(sideObj as ColorObject, themeColors);
          if (resolved) color = resolved;
          const cssKey = `border${side.charAt(0).toUpperCase()}${side.slice(1)}`;
          target[cssKey] = `${px} solid ${color}`;
        });
      }
    }

    // Alignment
    const applyAlign = xf.applyAlignment == null || xf.applyAlignment === '1';
    if (applyAlign && xf.alignment) {
      const a = xf.alignment;
      if (a.horizontal) {
        const hMap: Record<string, string> = {
          left: 'left', center: 'center', right: 'right',
          fill: 'left', justify: 'justify',
          centerContinuous: 'center', distributed: 'justify',
          general: 'left',
        };
        target.textAlign = hMap[a.horizontal] ?? a.horizontal;
      }
      if (a.vertical) {
        const vMap: Record<string, string> = {
          top: 'top', center: 'middle', middle: 'middle',
          bottom: 'bottom', justify: 'middle', distributed: 'middle',
        };
        target.verticalAlign = vMap[a.vertical] ?? 'bottom';
      }
      if (a.wrapText) {
        target.whiteSpace = 'normal';
        target.wordWrap = 'break-word';
        target.overflowWrap = 'break-word';
      }
      if (a.indent && a.indent > 0) {
        target.paddingLeft = `${a.indent * 12}px`;
      }
      if (a.textRotation && a.textRotation !== 0) {
        // Excel: 0-90 = counter-clockwise, 91-180 = 90+(val-90) clockwise
        const deg = a.textRotation > 90
          ? (a.textRotation - 90)
          : -a.textRotation;
        target.transform = `rotate(${deg}deg)`;
        target.display = 'inline-block';
      }
    }
  }
}
