import type { ThemeColors, ThemeFonts, HexColor, Relationship } from '../types';

export class ThemeExtractor {
  themeColors: ThemeColors = {};
  themeFonts: ThemeFonts = { majorFont: 'Calibri Light', minorFont: 'Calibri' };
  private clrMapStack: Array<Record<string, string>> = [];

  private readonly defaultThemeColors: ThemeColors = {
    dk1: '#000000',
    lt1: '#FFFFFF',
    dk2: '#1F497D',
    lt2: '#EEECE1',
    accent1: '#5B9BD5',
    accent2: '#ED7D31',
    accent3: '#A5A5A5',
    accent4: '#FFC000',
    accent5: '#4472C4',
    accent6: '#70AD47',
    hlink: '#0563C1',
    folHlink: '#954F72',
  };

  fillStyleNodes: Element[] = [];
  bgFillStyleNodes: Element[] = [];

  private themeRelationships: Relationship[] = [];

  setThemeRelationships(relationships: Relationship[]): void {
    this.themeRelationships = Array.isArray(relationships) ? relationships : [];
  }

  getThemeRelationshipTarget(relId: string): string | null {
    if (!relId || !Array.isArray(this.themeRelationships)) return null;
    const rel = this.themeRelationships.find(r => r && r.id === relId);
    return rel && typeof rel.target === 'string' ? rel.target : null;
  }

  resolveThemeImageUrl(relId: string, images: Record<string, string>): string | null {
    const target = this.getThemeRelationshipTarget(relId);
    if (!target || !images) return null;
    const imageName = target.split('/').pop();
    if (!imageName) return null;
    return images[imageName] ?? null;
  }

  async extract(doc: Document | null): Promise<null> {
    if (!doc) return null;
    this.extractColorScheme(doc);
    this.extractFontScheme(doc);
    this.extractFormatScheme(doc);
    return null;
  }

  extractFormatScheme(doc: Document): void {
    const fmtScheme = doc.getElementsByTagName('a:fmtScheme')[0];
    if (!fmtScheme) return;

    const toElementChildren = (parent: Element | undefined): Element[] => {
      if (!parent) return [];
      return Array.from(parent.childNodes).filter(
        (n): n is Element => n.nodeType === Node.ELEMENT_NODE,
      );
    };

    const fillStyleLst = fmtScheme.getElementsByTagName('a:fillStyleLst')[0];
    const bgFillStyleLst = fmtScheme.getElementsByTagName('a:bgFillStyleLst')[0];

    this.fillStyleNodes = toElementChildren(fillStyleLst);
    this.bgFillStyleNodes = toElementChildren(bgFillStyleLst);
  }

  getFillStyleNode(idx: number, { background = false } = {}): Element | null {
    const list = background ? this.bgFillStyleNodes : this.fillStyleNodes;
    if (!Array.isArray(list) || list.length === 0) return null;
    if (!Number.isFinite(idx)) return null;
    if (background && idx >= 1001) {
      const bgStyleIdx = idx - 1001;
      if (bgStyleIdx >= 0 && bgStyleIdx < list.length) return list[bgStyleIdx];
    }
    if (idx >= 0 && idx < list.length) return list[idx];
    const oneBased = idx - 1;
    if (oneBased >= 0 && oneBased < list.length) return list[oneBased];
    return null;
  }

  extractColorScheme(doc: Document): void {
    const colorScheme = doc.getElementsByTagName('a:clrScheme')[0];
    if (!colorScheme) return;

    const colorNames = [
      'dk1', 'lt1', 'dk2', 'lt2',
      'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
      'hlink', 'folHlink',
    ];

    for (const colorName of colorNames) {
      const colorEl = colorScheme.getElementsByTagName('a:' + colorName)[0];
      if (colorEl) {
        const srgbClr = colorEl.getElementsByTagName('a:srgbClr')[0];
        const sysClr = colorEl.getElementsByTagName('a:sysClr')[0];
        if (srgbClr) {
          const srgbVal = srgbClr.getAttribute('val');
          if (srgbVal) this.themeColors[colorName] = '#' + srgbVal;
        } else if (sysClr) {
          const lastClr = sysClr.getAttribute('lastClr');
          if (lastClr) {
            this.themeColors[colorName] = '#' + lastClr;
          }
        }
      }
    }
  }

  extractFontScheme(doc: Document): void {
    const fontScheme = doc.getElementsByTagName('a:fontScheme')[0];
    if (!fontScheme) return;

    const majorFont = fontScheme.getElementsByTagName('a:majorFont')[0];
    if (majorFont) {
      const latin = majorFont.getElementsByTagName('a:latin')[0];
      if (latin) {
        this.themeFonts.majorFont = latin.getAttribute('typeface') ?? 'Calibri Light';
      }
    }

    const minorFont = fontScheme.getElementsByTagName('a:minorFont')[0];
    if (minorFont) {
      const latin = minorFont.getElementsByTagName('a:latin')[0];
      if (latin) {
        this.themeFonts.minorFont = latin.getAttribute('typeface') ?? 'Calibri';
      }
    }
  }

  getSchemeColor(colorRef: string): HexColor | null {
    const mappedRef = this.mapSchemeColorRef(colorRef);
    const schemeMap: Record<string, string> = {
      tx1: 'dk1', tx2: 'dk2',
      bg1: 'lt1', bg2: 'lt2',
      accent1: 'accent1', accent2: 'accent2',
      accent3: 'accent3', accent4: 'accent4',
      accent5: 'accent5', accent6: 'accent6',
      hlink: 'hlink', folHlink: 'folHlink',
      dk1: 'dk1', dk2: 'dk2',
      lt1: 'lt1', lt2: 'lt2',
    };
    const themeKey = schemeMap[mappedRef] ?? mappedRef;
    return this.themeColors[themeKey] ?? this.defaultThemeColors[themeKey] ?? null;
  }

  private mapSchemeColorRef(colorRef: string): string {
    if (!colorRef) return colorRef;
    for (let index = this.clrMapStack.length - 1; index >= 0; index--) {
      const map = this.clrMapStack[index];
      const mapped = map?.[colorRef];
      if (mapped) return mapped;
    }
    return colorRef;
  }

  parseClrMap(doc: Document | null): Record<string, string> {
    if (!doc) return {};
    const clrMap = doc.getElementsByTagName('p:clrMap')[0]
      ?? doc.getElementsByTagName('a:clrMap')[0]
      ?? null;
    if (!clrMap) return {};

    const keys = [
      'bg1', 'tx1', 'bg2', 'tx2',
      'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
      'hlink', 'folHlink',
    ];
    const result: Record<string, string> = {};
    for (const key of keys) {
      const mapped = clrMap.getAttribute(key);
      if (mapped) result[key] = mapped;
    }
    return result;
  }

  pushClrMap(map: Record<string, string> | null | undefined): void {
    if (!map || Object.keys(map).length === 0) return;
    this.clrMapStack.push({ ...map });
  }

  popClrMap(): void {
    if (this.clrMapStack.length > 0) this.clrMapStack.pop();
  }

  getColors(): ThemeColors {
    return this.themeColors;
  }

  getFonts(): ThemeFonts {
    return this.themeFonts;
  }

  getDefaultTextColor(): HexColor {
    return this.themeColors['dk1'] ?? '#000000';
  }

  getTitleFont(): string {
    return this.themeFonts.majorFont ?? 'Calibri Light';
  }

  getBodyFont(): string {
    return this.themeFonts.minorFont ?? 'Calibri';
  }

  getAccentColor(index: number): HexColor | null {
    const key = `accent${index}`;
    return this.themeColors[key] ?? this.defaultThemeColors[key] ?? null;
  }

  getBackgroundColor(): HexColor {
    return this.themeColors['lt1'] ?? '#FFFFFF';
  }

  getSecondaryTextColor(): HexColor {
    return this.themeColors['dk2'] ?? '#444444';
  }

  getHyperlinkColor(): HexColor {
    return this.themeColors['hlink'] ?? '#0563C1';
  }

  reset(): void {
    this.themeColors = {};
    this.themeFonts = { majorFont: 'Calibri Light', minorFont: 'Calibri' };
    this.fillStyleNodes = [];
    this.bgFillStyleNodes = [];
    this.clrMapStack = [];
  }
}
