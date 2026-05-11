import type JSZip from 'jszip';
import type { LevelFormatting, TextStyles } from '../../types';
import type { BackgroundExtractor } from '../background-extractor';
import type { ThemeExtractor } from '../theme-extractor';
import { LayoutTextStyleParser } from './layout-text-style-parser';
import { LayoutShapeParser, type LayoutShape } from './layout-shape-parser';
import { ShapeParser } from '../shape-parser';

interface LayoutData {
  shapes: LayoutShape[];
  placeholders: Map<string, LayoutShape | LayoutShape[]>;
  textStyles: Map<string, Record<number | 'default', LevelFormatting>> | TextStyles | null;
  masterPath: string | null;
  _placeholderMaxOrder: number;
}

interface MasterData {
  shapes: LayoutShape[];
  placeholders: Map<string, LayoutShape | LayoutShape[]>;
  textStyles: TextStyles | null;
  _placeholderMaxOrder: number;
}

interface MergedResult {
  shapes: LayoutShape[];
  textStyles: TextStyles | null;
  masterPath: string | null;
}

export class LayoutParser {
  static SLIDE_WIDTH_EMU = 9144000;
  static SLIDE_HEIGHT_EMU = 5143500;

  private zip: JSZip;
  private xmlParser: DOMParser;
  private backgroundExtractor: BackgroundExtractor;
  private themeExtractor: ThemeExtractor;
  private images: Record<string, string>;

  private textStyleParser: LayoutTextStyleParser;
  private shapeParser: LayoutShapeParser;
  private layoutCache: Map<string, LayoutData>;
  private masterCache: Map<string, MasterData>;

  constructor(
    zip: JSZip,
    xmlParser: DOMParser,
    backgroundExtractor: BackgroundExtractor,
    themeExtractor: ThemeExtractor,
    images: Record<string, string>,
  ) {
    this.zip = zip;
    this.xmlParser = xmlParser;
    this.backgroundExtractor = backgroundExtractor;
    this.themeExtractor = themeExtractor;
    this.images = images;
    this.textStyleParser = new LayoutTextStyleParser(backgroundExtractor, themeExtractor);
    this.shapeParser = new LayoutShapeParser(backgroundExtractor, themeExtractor, images);
    this.layoutCache = new Map();
    this.masterCache = new Map();
  }

  static resolveTarget(basePath: string, target: string): string | null {
    if (!basePath || !target) return null;

    if (target.startsWith('/')) {
      return target.replace(/^\/+/, '');
    }

    if (!target.startsWith('..') && !target.startsWith('/')) {
      const baseDir = basePath.substring(0, basePath.lastIndexOf('/') + 1);
      return (baseDir + target).replace(/\/+/g, '/');
    }

    const baseParts = basePath.split('/');
    baseParts.pop();
    const targetParts = target.split('/');

    for (const part of targetParts) {
      if (part === '..') baseParts.pop();
      else if (part !== '.' && part !== '') baseParts.push(part);
    }

    return baseParts.join('/');
  }

  async parseLayout(layoutPath: string): Promise<LayoutData> {
    if (this.layoutCache.has(layoutPath)) {
      return this.layoutCache.get(layoutPath)!;
    }

    const layoutData: LayoutData = {
      shapes: [],
      placeholders: new Map(),
      textStyles: new Map(),
      masterPath: null,
      _placeholderMaxOrder: -1,
    };

    try {
      const layoutFileEntry = this.zip.file(layoutPath);
      if (!layoutFileEntry) return layoutData;

      const layoutFile = await layoutFileEntry.async('string');
      const doc = this.xmlParser.parseFromString(layoutFile, 'text/xml');
      const clrMap = this.themeExtractor.parseClrMap(doc);

      const layoutRelsPath = layoutPath
        .replace('ppt/slideLayouts/', 'ppt/slideLayouts/_rels/')
        .replace('.xml', '.xml.rels');
      let layoutRels: Element[] = [];

      try {
        const relsFileEntry = this.zip.file(layoutRelsPath);
        if (relsFileEntry) {
          const relsFile = await relsFileEntry.async('string');
          const relsDoc = this.xmlParser.parseFromString(relsFile, 'text/xml');
          layoutRels = Array.from(relsDoc.getElementsByTagName('Relationship'));

          const masterRel = layoutRels.find(r =>
            (r.getAttribute('Type') ?? '').includes('slideMaster'),
          );
          if (masterRel) {
            layoutData.masterPath = LayoutParser.resolveTarget(layoutPath, masterRel.getAttribute('Target')!);
          }
        }
      } catch { /* empty */ }

      this.themeExtractor.pushClrMap(clrMap);
      try {
        const spTree = doc.getElementsByTagName('p:cSld')[0]
          ?.getElementsByTagName('p:spTree')[0];
        if (spTree) this.parseShapeTree(spTree, layoutRels, layoutData);

        const layoutTextStyles = this.textStyleParser.parseLayoutPlaceholderStyles(doc);
        if (layoutTextStyles) layoutData.textStyles = layoutTextStyles;
      } finally {
        this.themeExtractor.popClrMap();
      }

      this.layoutCache.set(layoutPath, layoutData);
      return layoutData;
    } catch (error) {
      console.warn('Error parsing layout:', error);
      return layoutData;
    }
  }

  async parseMaster(masterPath: string): Promise<MasterData> {
    if (this.masterCache.has(masterPath)) {
      return this.masterCache.get(masterPath)!;
    }

    const masterData: MasterData = {
      shapes: [],
      placeholders: new Map(),
      textStyles: null,
      _placeholderMaxOrder: -1,
    };

    try {
      const masterFileEntry = this.zip.file(masterPath);
      if (!masterFileEntry) return masterData;

      const masterFile = await masterFileEntry.async('string');
      const doc = this.xmlParser.parseFromString(masterFile, 'text/xml');
      const clrMap = this.themeExtractor.parseClrMap(doc);

      const masterRelsPath = masterPath
        .replace('ppt/slideMasters/', 'ppt/slideMasters/_rels/')
        .replace('.xml', '.xml.rels');
      let masterRels: Element[] = [];

      try {
        const relsFileEntry = this.zip.file(masterRelsPath);
        if (relsFileEntry) {
          const relsFile = await relsFileEntry.async('string');
          const relsDoc = this.xmlParser.parseFromString(relsFile, 'text/xml');
          masterRels = Array.from(relsDoc.getElementsByTagName('Relationship'));
        }
      } catch { /* empty */ }

      this.themeExtractor.pushClrMap(clrMap);
      try {
        const spTree = doc.getElementsByTagName('p:cSld')[0]
          ?.getElementsByTagName('p:spTree')[0];
        if (spTree) this.parseShapeTree(spTree, masterRels, masterData);

        const textStyles = this.textStyleParser.parseTextStyles(doc);
        if (textStyles) {
          masterData.textStyles = textStyles;
          this.textStyleParser.cacheTextStyles(masterPath, textStyles);
        }
      } finally {
        this.themeExtractor.popClrMap();
      }

      this.masterCache.set(masterPath, masterData);
      return masterData;
    } catch (error) {
      console.warn('Error parsing master:', error);
      return masterData;
    }
  }

  parseShapeTree(
    spTree: Element,
    rels: Element[],
    data: LayoutData | MasterData,
  ): void {
    const children = Array.from(spTree.children);

    const addPlaceholder = (shapeData: LayoutShape) => {
      const key = shapeData.placeholderType ?? 'body';
      const existing = data.placeholders.get(key);
      if (Array.isArray(existing)) {
        existing.push(shapeData);
      } else if (existing) {
        data.placeholders.set(key, [existing, shapeData]);
      } else {
        data.placeholders.set(key, [shapeData]);
      }
    };

    const isFullSlideGroup = (grpSp: Element): boolean => {
      const grpSpPr = grpSp.getElementsByTagName('p:grpSpPr')[0];
      const xfrm = grpSpPr?.getElementsByTagName('a:xfrm')[0];
      if (!xfrm) return false;

      const off = xfrm.getElementsByTagName('a:off')[0];
      const ext = xfrm.getElementsByTagName('a:ext')[0];
      if (!off || !ext) return false;

      const x = (parseInt(off.getAttribute('x') ?? '0', 10) / LayoutParser.SLIDE_WIDTH_EMU) * 100;
      const y = (parseInt(off.getAttribute('y') ?? '0', 10) / LayoutParser.SLIDE_HEIGHT_EMU) * 100;
      const width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / LayoutParser.SLIDE_WIDTH_EMU) * 100;
      const height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / LayoutParser.SLIDE_HEIGHT_EMU) * 100;

      const tolPos = 1;
      const tolSize = 98;
      return Math.abs(x) <= tolPos && Math.abs(y) <= tolPos && width >= tolSize && height >= tolSize;
    };

    for (let childIndex = 0; childIndex < children.length; childIndex++) {
      const child = children[childIndex];
      const tagName = child.tagName;

      if (tagName === 'p:sp') {
        const shapeData = this.shapeParser.parseLayoutShape(child, rels, this.textStyleParser);
        if (shapeData) {
          if (shapeData.isPlaceholder) {
            addPlaceholder(shapeData);
            data._placeholderMaxOrder = Math.max(data._placeholderMaxOrder ?? -1, childIndex);
          } else {
            shapeData._treeOrder = childIndex;
            data.shapes.push(shapeData);
          }
        }
      } else if (tagName === 'p:pic') {
        const picData = this.shapeParser.parseLayoutPicture(child, rels);
        if (picData) {
          picData._treeOrder = childIndex;
          data.shapes.push(picData);
        }
      } else if (tagName === 'p:grpSp') {
        const groupIsBackground = isFullSlideGroup(child);
        const groupShapes = this.shapeParser.parseGroupShape(child, rels, this.textStyleParser);
        for (let i = 0; i < groupShapes.length; i++) {
          groupShapes[i]._treeOrder = childIndex + (i / 1000);
          if (groupIsBackground) groupShapes[i]._groupIsBackground = true;
        }
        data.shapes.push(...groupShapes);
      } else if (tagName === 'p:cxnSp') {
        const cxnData = this.shapeParser.parseConnectionShape(child);
        if (cxnData) {
          cxnData._treeOrder = childIndex;
          data.shapes.push(cxnData);
        }
      }
    }
  }

  async getMergedShapes(layoutPath: string, slideShapes: LayoutShape[] = []): Promise<MergedResult> {
    const mergedShapes: LayoutShape[] = [];
    let zIndex = 0;
    let textStyles: TextStyles | null = null;
    let masterPath: string | null = null;

    let layoutData: LayoutData | null = null;
    let masterData: MasterData | null = null;

    const isFullSlideBackgroundShape = (shape: LayoutShape): boolean => {
      if (!shape || shape.isPlaceholder) return false;
      return shape._groupIsBackground === true || shape.type === 'background';
    };

    const sortByTreeOrder = (arr: LayoutShape[] = []): LayoutShape[] =>
      arr.slice().sort((a, b) => {
        const aOrder = typeof a._treeOrder === 'number' ? a._treeOrder : Number.POSITIVE_INFINITY;
        const bOrder = typeof b._treeOrder === 'number' ? b._treeOrder : Number.POSITIVE_INFINITY;
        return aOrder !== bOrder ? aOrder - bOrder : 0;
      });

    const splitSlideBackgrounds = (shapes: LayoutShape[]) => {
      const bg: LayoutShape[] = [];
      const fg: LayoutShape[] = [];
      for (const shape of shapes ?? []) {
        if (isFullSlideBackgroundShape(shape)) bg.push(shape);
        else fg.push(shape);
      }
      return { bg: sortByTreeOrder(bg), fg: sortByTreeOrder(fg) };
    };

    const splitByPlaceholderOrder = (data: LayoutData | MasterData) => {
      const shapes = data?.shapes ?? [];
      const maxPh = typeof data?._placeholderMaxOrder === 'number' ? data._placeholderMaxOrder : -1;
      if (maxPh < 0) return { bg: shapes.slice(), fg: [] as LayoutShape[] };

      const bg: LayoutShape[] = [];
      const fg: LayoutShape[] = [];
      for (const shape of shapes) {
        if (isFullSlideBackgroundShape(shape)) { bg.push(shape); continue; }
        const order = typeof shape._treeOrder === 'number' ? shape._treeOrder : -1;
        if (order > maxPh) fg.push(shape);
        else bg.push(shape);
      }
      return { bg: sortByTreeOrder(bg), fg: sortByTreeOrder(fg) };
    };

    let masterBg: LayoutShape[] = [];
    let masterFg: LayoutShape[] = [];
    let layoutBg: LayoutShape[] = [];
    let layoutFg: LayoutShape[] = [];

    if (layoutPath) {
      layoutData = await this.parseLayout(layoutPath);

      if (layoutData.masterPath) {
        masterPath = layoutData.masterPath;
        masterData = await this.parseMaster(layoutData.masterPath);
        textStyles = masterData.textStyles ?? null;

        const split = splitByPlaceholderOrder(masterData);
        masterBg = split.bg;
        masterFg = split.fg;
      }

      const split = splitByPlaceholderOrder(layoutData);
      layoutBg = split.bg;
      layoutFg = split.fg;
    }

    for (const shape of sortByTreeOrder(masterBg)) {
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'master-bg';
      mergedShapes.push(shape);
    }
    for (const shape of sortByTreeOrder(layoutBg)) {
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'layout-bg';
      mergedShapes.push(shape);
    }

    const slideSplit = splitSlideBackgrounds(slideShapes);

    for (const shape of slideSplit.bg) {
      this.applyPlaceholderDefaults(shape, layoutData, masterData);
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'slide-bg';
      mergedShapes.push(shape);
    }

    for (const shape of slideSplit.fg) {
      this.applyPlaceholderDefaults(shape, layoutData, masterData);
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'slide';
      mergedShapes.push(shape);
    }

    for (const shape of sortByTreeOrder(layoutFg)) {
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'layout-fg';
      mergedShapes.push(shape);
    }
    for (const shape of sortByTreeOrder(masterFg)) {
      shape.zIndex = zIndex++;
      (shape as LayoutShape & { layer: string }).layer = 'master-fg';
      mergedShapes.push(shape);
    }

    return { shapes: mergedShapes, textStyles, masterPath };
  }

  getTextStyleForPlaceholder(
    masterPath: string,
    placeholderType: string,
    level = 1,
  ): LevelFormatting | null {
    return this.textStyleParser.getTextStyleForPlaceholder(masterPath, placeholderType, level);
  }

  getTextDefaults(
    masterPath: string,
    placeholderType: string,
    level = 1,
    layoutPath: string | null = null,
    placeholderIdx: string | null = null,
  ): LevelFormatting {
    const defaults = this.textStyleParser.getTextDefaults(masterPath, placeholderType, level) ?? {};

    if (layoutPath) {
      const layoutInfo = this.layoutCache.get(layoutPath);
      const layoutStyles = layoutInfo?.textStyles as Map<string, Record<number | 'default', LevelFormatting>> | null;
      const placeholderKey = placeholderIdx != null
        ? `${placeholderType}:${placeholderIdx}`
        : placeholderType;
      const placeholderStyles = layoutStyles?.get(placeholderKey)
        ?? layoutStyles?.get(placeholderType)
        ?? null;
      const levelStyle = placeholderStyles
        ? (placeholderStyles[level] ?? placeholderStyles[1] ?? placeholderStyles['default'] ?? null)
        : null;

      if (levelStyle) {
        if (levelStyle.fontSize) defaults.fontSize = levelStyle.fontSize;
        if (levelStyle.fontFamily) defaults.fontFamily = levelStyle.fontFamily;
        if (levelStyle.color) defaults.color = levelStyle.color;
        if (levelStyle.bold != null) defaults.bold = levelStyle.bold;
        if (levelStyle.italic != null) defaults.italic = levelStyle.italic;
        if (levelStyle.align) defaults.align = levelStyle.align;
        if (levelStyle.marLEm != null) defaults.marLEm = levelStyle.marLEm;
        if (levelStyle.indentEm != null) defaults.indentEm = levelStyle.indentEm;
        if (levelStyle.spaceBeforeEm != null) defaults.spaceBeforeEm = levelStyle.spaceBeforeEm;
        if (levelStyle.spaceAfterEm != null) defaults.spaceAfterEm = levelStyle.spaceAfterEm;
        if (levelStyle.lineHeight != null) defaults.lineHeight = levelStyle.lineHeight;
        if (levelStyle.bullet) defaults.bullet = levelStyle.bullet;
      }
    }

    return defaults;
  }

  clearCache(): void {
    this.layoutCache.clear();
    this.masterCache.clear();
    this.textStyleParser.clearCache();
  }

  applyPlaceholderDefaults(
    shape: LayoutShape,
    layoutData: LayoutData | null,
    masterData: MasterData | null,
  ): void {
    if (!shape?.isPlaceholder) return;

    const placeholder = this.findPlaceholderDefinition(shape, layoutData, masterData);
    if (!placeholder) return;

    const hasW = (typeof (shape as unknown as Record<string, unknown>)['cxEMU'] === 'number' && (shape as unknown as Record<string, unknown>)['cxEMU'] as number > 0) || (typeof shape.width === 'number' && shape.width > 0);
    const hasH = (typeof (shape as unknown as Record<string, unknown>)['cyEMU'] === 'number' && (shape as unknown as Record<string, unknown>)['cyEMU'] as number > 0) || (typeof shape.height === 'number' && shape.height > 0);
    const hasX = Number.isFinite((shape as unknown as Record<string, unknown>)['xEMU'] as number) || Number.isFinite(shape.x);
    const hasY = Number.isFinite((shape as unknown as Record<string, unknown>)['yEMU'] as number) || Number.isFinite(shape.y);

    if (!hasX || !hasY || !hasW || !hasH) {
      let positionSource: LayoutShape = placeholder;
      if (!placeholder._hasExplicitTransform) {
        const masterPh = this._findPlaceholderInSource(shape, masterData);
        if (masterPh?._hasExplicitTransform) positionSource = masterPh;
      }

      const s = shape as unknown as Record<string, unknown>;
      if (typeof s['xEMU'] !== 'number' && typeof positionSource.x === 'number') {
        shape.x = positionSource.x;
        s['xEMU'] = Math.round((positionSource.x / 100) * ShapeParser.SLIDE_WIDTH_EMU);
      }
      if (typeof s['yEMU'] !== 'number' && typeof positionSource.y === 'number') {
        shape.y = positionSource.y;
        s['yEMU'] = Math.round((positionSource.y / 100) * ShapeParser.SLIDE_HEIGHT_EMU);
      }
      if (typeof s['cxEMU'] !== 'number' && typeof positionSource.width === 'number') {
        shape.width = positionSource.width;
        s['cxEMU'] = Math.round((positionSource.width / 100) * ShapeParser.SLIDE_WIDTH_EMU);
      }
      if (typeof s['cyEMU'] !== 'number' && typeof positionSource.height === 'number') {
        shape.height = positionSource.height;
        s['cyEMU'] = Math.round((positionSource.height / 100) * ShapeParser.SLIDE_HEIGHT_EMU);
      }
    }

    if (!shape.fill && placeholder.fill) shape.fill = placeholder.fill;
    if ((shape.stroke === null || shape.stroke === undefined) && placeholder.stroke) shape.stroke = placeholder.stroke;
    if ((!shape.strokeWidth || shape.strokeWidth === 1) && placeholder.strokeWidth) shape.strokeWidth = placeholder.strokeWidth;

    const textSource = (
      placeholder.textVAlign
      ?? placeholder.textInsetsEMU
      ?? placeholder.textVertical
      ?? placeholder.textColumns
      ?? placeholder.textColumnSpacingEMU
      ?? placeholder.textBodyRotation
      ?? placeholder.textAutoFit
    )
      ? placeholder
      : (this._findPlaceholderInSource(shape, masterData) ?? placeholder);

    if (!shape.textVAlign && textSource.textVAlign) shape.textVAlign = textSource.textVAlign;
    if (shape.textWrap === undefined) {
      const wrapSource = placeholder.textWrap !== undefined ? placeholder : textSource;
      if (wrapSource.textWrap !== undefined) shape.textWrap = wrapSource.textWrap;
    }
    if (!shape.textAutoFit && textSource.textAutoFit) shape.textAutoFit = textSource.textAutoFit;
    if (!shape.textInsetsEMU && textSource.textInsetsEMU) {
      shape.textInsetsEMU = { ...textSource.textInsetsEMU };
    }
    if (!shape.textVertical && textSource.textVertical) shape.textVertical = textSource.textVertical;
    if (shape.textColumns === undefined && textSource.textColumns !== undefined) shape.textColumns = textSource.textColumns;
    if (shape.textColumnSpacingEMU === undefined && textSource.textColumnSpacingEMU !== undefined) {
      shape.textColumnSpacingEMU = textSource.textColumnSpacingEMU;
    }
    if (shape.textBodyRotation === undefined && textSource.textBodyRotation !== undefined) {
      shape.textBodyRotation = textSource.textBodyRotation;
    }
  }

  findPlaceholderDefinition(
    shape: LayoutShape,
    layoutData: LayoutData | null,
    masterData: MasterData | null,
  ): LayoutShape | null {
    const normalize = (value: LayoutShape | LayoutShape[] | undefined): LayoutShape[] => {
      if (!value) return [];
      return Array.isArray(value) ? value : [value];
    };

    const matchFromMap = (map: Map<string, LayoutShape | LayoutShape[]> | undefined): LayoutShape | null => {
      if (!map) return null;
      const candidates = normalize(map.get(shape.placeholderType ?? ''));
      if (shape.placeholderIdx) {
        const byIdx = candidates.find(p => p?.placeholderIdx === shape.placeholderIdx);
        if (byIdx) return byIdx;
      }
      if (candidates.length > 0) return candidates[0];
      if (shape.placeholderIdx) {
        for (const value of map.values()) {
          const arr = normalize(value);
          const hit = arr.find(p => p?.placeholderIdx === shape.placeholderIdx);
          if (hit) return hit;
        }
      }
      return null;
    };

    return matchFromMap(layoutData?.placeholders) ?? matchFromMap(masterData?.placeholders) ?? null;
  }

  private _findPlaceholderInSource(
    shape: LayoutShape,
    sourceData: MasterData | null,
  ): LayoutShape | null {
    if (!sourceData?.placeholders) return null;

    const normalize = (value: LayoutShape | LayoutShape[] | undefined): LayoutShape[] => {
      if (!value) return [];
      return Array.isArray(value) ? value : [value];
    };

    const candidates = normalize(sourceData.placeholders.get(shape.placeholderType ?? ''));
    if (shape.placeholderIdx) {
      const byIdx = candidates.find(p => p?.placeholderIdx === shape.placeholderIdx);
      if (byIdx) return byIdx;
    }
    if (candidates.length > 0) return candidates[0];

    if (shape.placeholderIdx) {
      for (const value of sourceData.placeholders.values()) {
        const arr = normalize(value);
        const hit = arr.find(p => p?.placeholderIdx === shape.placeholderIdx);
        if (hit) return hit;
      }
    }
    return null;
  }
}
