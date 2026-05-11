import {
  IDocumentParser,
  IZipExtractor,
  IXmlParser,
  IDocumentModel,
  IDocumentLayout,
  IElementParser,
  IParseContext,
  IDocumentElement,
  INumberingLevel,
  IHeaderFooterSet,
  IDocumentSection,
  IStyleResolver,
  IThemeFormatScheme,
  IThemeFillStyle,
  IThemeLineStyle,
  IThemeEffectStyle,
} from '../interfaces';
import { DocumentModel } from '../models';
import { NAMESPACES } from './namespaces';
import { ParagraphParser } from './ParagraphParser';
import { RunParser } from './RunParser';
import { TableParser } from './TableParser';
import { ImageParser } from './ImageParser';
import { HyperlinkParser } from './HyperlinkParser';
import { ShapeParser } from './ShapeParser';
import { WordprocessingGroupParser } from './WordprocessingGroupParser';
import { DiagramParser } from './DiagramParser';
import { WordChartParser } from './WordChartParser';
import { FieldParser } from './FieldParser';
import { ChartParser } from '../../spreadsheet/workbook/ChartParser';
import type { ChartData } from '../../spreadsheet/types';
import { StyleResolver } from './StyleResolver';
import { TrackedChangeParser } from './TrackedChangeParser';
import { CommentRefParser } from './CommentRefParser';
import { FootnoteRefParser } from './FootnoteRefParser';
import { TextBoxParser } from './TextBoxParser';
import { MathParser } from './MathParser';
import { VmlPictParser } from './VmlPictParser';

/**
 * Single Responsibility: orchestrates the end-to-end parsing of a .docx file.
 * Dependency Inversion: depends on IZipExtractor and IXmlParser abstractions.
 * Open/Closed: element parsers are injected and can be extended.
 */
export class DocumentParser implements IDocumentParser {
  private static readonly ATTACHED_TEMPLATE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate';
  private static readonly DEFAULT_PAGE_WIDTH_TWIPS = 12240;
  private static readonly DEFAULT_PAGE_HEIGHT_TWIPS = 15840;
  private static readonly DEFAULT_MARGIN_TOP_TWIPS = 1440;
  private static readonly DEFAULT_MARGIN_RIGHT_TWIPS = 1440;
  private static readonly DEFAULT_MARGIN_BOTTOM_TWIPS = 1440;
  private static readonly DEFAULT_MARGIN_LEFT_TWIPS = 1440;
  private static readonly DEFAULT_HEADER_DISTANCE_TWIPS = 720;
  private static readonly DEFAULT_FOOTER_DISTANCE_TWIPS = 720;

  constructor(
    private readonly zipExtractor: IZipExtractor,
    private readonly xmlParser: IXmlParser,
  ) {}

  async parse(file: File): Promise<IDocumentModel> {
    // 1. Extract relationships to resolve images, hyperlinks and charts
    const relMap = await this.parseRelationships(file);
    const imageMap = await this.extractImages(file, relMap);
    const chartMap = await this.extractCharts(file, relMap);

    // 2. Parse document theme and styles.xml with theme-aware style resolution
    const themeColorMap = await this.parseThemeColors(file);
    const themeFontMap = await this.parseThemeFonts(file);
    const themeFormatScheme = await this.parseThemeFormatScheme(file, themeColorMap);
    const [attachedTemplate, isProtected] = await Promise.all([
      this.parseAttachedTemplateMetadata(file),
      this.parseDocumentProtection(file),
    ]);
    const styleResolver = await this.buildStyleResolver(file, themeColorMap, themeFontMap);
    const styleMap = await this.parseStyles(file);

    // 3. Parse numbering.xml
    const numberingMap = await this.parseNumbering(file);

    // 4. Parse comments, footnotes, endnotes XML parts (shared counters)
    const footnoteCounter = { value: 0 };
    const endnoteCounter = { value: 0 };
    const commentCounter = { value: 0 };

    // 5. Build element parsers (TextBoxParser before ShapeParser so txbx takes priority)
    const elementParsers: IElementParser[] = [
      new FieldParser(),
      new MathParser(),
      new TrackedChangeParser(),
      new CommentRefParser(),
      new FootnoteRefParser(),
      new TextBoxParser(),
      new VmlPictParser(),
      new ParagraphParser(),
      new RunParser(),
      new TableParser(),
      new ImageParser(relMap),
      new WordprocessingGroupParser(),
      new ShapeParser(),
      new DiagramParser(),
      new WordChartParser(),
      new HyperlinkParser(relMap),
    ];

    // 6. Parse footnotes/endnotes/comments XML so note content is available
    //    when footnote/comment references are encountered during body parsing.
    const footnoteMap = await this.parseNotesPart(file, 'word/footnotes.xml', elementParsers, styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, footnoteCounter, endnoteCounter, commentCounter);
    const endnoteMap = await this.parseNotesPart(file, 'word/endnotes.xml', elementParsers, styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, footnoteCounter, endnoteCounter, commentCounter);
    const commentMap = await this.parseCommentsPart(file, elementParsers, styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, footnoteCounter, endnoteCounter, commentCounter, footnoteMap, endnoteMap);

    // Reset counters so they increment correctly during body parse
    footnoteCounter.value = 0;
    endnoteCounter.value = 0;
    commentCounter.value = 0;

    // 7. Parse document.xml
    const docXml = await this.zipExtractor.extractText(file, 'word/document.xml');
    const doc = this.xmlParser.parse(docXml);

    const bodyEl = doc.getElementsByTagNameNS(NAMESPACES.w, 'body').item(0);
    if (!bodyEl) {
      return new DocumentModel(
        [],
        undefined,
        undefined,
        false,
        false,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        themeColorMap,
        themeFontMap,
        undefined,
        attachedTemplate,
        themeFormatScheme,
        this.buildNamedStylesMap(styleResolver),
        isProtected,
      );
    }

    const context = this.createContext(styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, commentMap, footnoteMap, endnoteMap, footnoteCounter, endnoteCounter, commentCounter, undefined, chartMap);
    const { elements: bodyChildren, coverPageRanges } = this.parseBodyChildren(bodyEl, context, elementParsers);

    const hasEvenOddHeaderFooter = await this.parseEvenOddSetting(file);
    const parsedSections = await this.extractSections(
      file,
      bodyEl,
      relMap,
      styleMap,
      styleResolver,
      themeColorMap,
      themeFontMap,
      themeFormatScheme,
      numberingMap,
      elementParsers,
    );

    let headers: IHeaderFooterSet;
    let footers: IHeaderFooterSet;
    let hasFirstPageHeaderFooter: boolean;
    let layout: IDocumentModel['layout'];

    if (parsedSections.length > 0) {
      const lastSection = parsedSections[parsedSections.length - 1];
      headers = lastSection.headers;
      footers = lastSection.footers;
      hasFirstPageHeaderFooter = lastSection.hasFirstPageHeaderFooter;
      layout = lastSection.layout;
    } else {
      const sectionInfo = this.extractSectionInfo(doc);
      headers = await this.buildHeaderFooterSet(
        file, sectionInfo.headerRelIds, relMap, styleMap, styleResolver, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, 'Header',
      );
      footers = await this.buildHeaderFooterSet(
        file, sectionInfo.footerRelIds, relMap, styleMap, styleResolver, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, 'Footer',
      );
      hasFirstPageHeaderFooter = sectionInfo.hasFirstPage;
      layout = sectionInfo.layout;
    }

    return new DocumentModel(
      bodyChildren,
      headers,
      footers,
      hasFirstPageHeaderFooter,
      hasEvenOddHeaderFooter,
      layout,
      parsedSections,
      commentMap,
      footnoteMap,
      endnoteMap,
      themeColorMap,
      themeFontMap,
      coverPageRanges,
      attachedTemplate,
      themeFormatScheme,
      this.buildNamedStylesMap(styleResolver),
      isProtected,
    );
  }

  private buildNamedStylesMap(styleResolver: IStyleResolver): ReadonlyMap<string, import('../interfaces/INamedStyle').INamedStyle> {
    const styles = styleResolver.getNamedStyles();
    const map = new Map<string, import('../interfaces/INamedStyle').INamedStyle>();
    for (const style of styles) {
      map.set(style.id, style);
    }
    return map;
  }

  private async parseAttachedTemplateMetadata(file: File): Promise<IDocumentModel['attachedTemplate']> {
    try {
      const settingsXml = await this.zipExtractor.extractText(file, 'word/settings.xml');
      const settingsDoc = this.xmlParser.parse(settingsXml);
      const attachedTemplate = settingsDoc.getElementsByTagNameNS(NAMESPACES.w, 'attachedTemplate').item(0);
      if (!attachedTemplate) {
        return undefined;
      }

      const relId = attachedTemplate.getAttributeNS(NAMESPACES.r, 'id') ?? attachedTemplate.getAttribute('r:id');
      if (!relId) {
        return undefined;
      }

      const relsXml = await this.zipExtractor.extractText(file, 'word/_rels/settings.xml.rels');
      const relsDoc = this.xmlParser.parse(relsXml);
      const relationships = relsDoc.getElementsByTagNameNS(NAMESPACES.rels, 'Relationship');
      for (let i = 0; i < relationships.length; i++) {
        const rel = relationships[i];
        const id = rel.getAttribute('Id');
        if (id !== relId) {
          continue;
        }

        const target = rel.getAttribute('Target') ?? '';
        if (!target) {
          return undefined;
        }

        const targetMode = rel.getAttribute('TargetMode') === 'External' ? 'External' : 'Internal';
        const relationshipType = rel.getAttribute('Type') ?? undefined;
        return {
          relationshipId: relId,
          target,
          targetMode,
          relationshipType,
        };
      }
    } catch {
      // settings.xml or settings.xml.rels may be absent.
    }

    return undefined;
  }

  private async extractSections(
    file: File,
    bodyEl: Element,
    relMap: Map<string, string>,
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    elementParsers: IElementParser[],
  ): Promise<IDocumentSection[]> {
    const breakpoints = this.collectSectionBreakpoints(bodyEl, elementParsers);
    if (breakpoints.length === 0) {
      return [];
    }

    const sections: IDocumentSection[] = [];
    let startBodyIndex = 0;

    for (const breakpoint of breakpoints) {
      if (breakpoint.endBodyIndex < startBodyIndex) {
        continue;
      }

      const headerRelIds = this.extractTypedRelIds(breakpoint.sectionProps, 'headerReference');
      const footerRelIds = this.extractTypedRelIds(breakpoint.sectionProps, 'footerReference');
      const hasTitlePg = breakpoint.sectionProps.getElementsByTagNameNS(NAMESPACES.w, 'titlePg').length > 0;

      const prevSection = sections.length > 0 ? sections[sections.length - 1] : undefined;

      // When a section defines no footer/header references it inherits from the
      // previous section ("Link to Previous" behaviour in Word).
      const hasFooterRefs = Object.keys(footerRelIds).length > 0;
      const hasHeaderRefs = Object.keys(headerRelIds).length > 0;

      const footers = hasFooterRefs
        ? await this.buildHeaderFooterSet(
            file, footerRelIds, relMap, styleMap, styleResolver, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, 'Footer',
          )
        : (prevSection?.footers ?? { default: [] });

      const headers = hasHeaderRefs
        ? await this.buildHeaderFooterSet(
            file, headerRelIds, relMap, styleMap, styleResolver, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, 'Header',
          )
        : (prevSection?.headers ?? { default: [] });

      // Inherit hasFirstPageHeaderFooter from previous section when not explicitly set
      const hasFirstPageHeaderFooter = hasTitlePg || (!hasFooterRefs && !hasHeaderRefs ? (prevSection?.hasFirstPageHeaderFooter ?? false) : false);

      sections.push({
        startBodyIndex,
        endBodyIndex: breakpoint.endBodyIndex,
        headers,
        footers,
        hasFirstPageHeaderFooter,
        layout: this.parseLayout(breakpoint.sectionProps),
      });

      startBodyIndex = breakpoint.endBodyIndex + 1;
    }

    return sections;
  }

  private collectSectionBreakpoints(
    bodyEl: Element,
    elementParsers: IElementParser[],
  ): Array<{ sectionProps: Element; endBodyIndex: number }> {
    const breakpoints: Array<{ sectionProps: Element; endBodyIndex: number }> = [];
    let parseableBodyIndex = -1;

    for (let i = 0; i < bodyEl.childNodes.length; i++) {
      const child = bodyEl.childNodes[i];
      if (!(child instanceof Element)) {
        continue;
      }

      if (this.shouldIncludeInBodyIndex(child, elementParsers)) {
        parseableBodyIndex++;
      }

      const sectionProps = this.extractSectionPropertiesFromBodyChild(child);
      if (!sectionProps) {
        continue;
      }

      if (parseableBodyIndex >= 0) {
        breakpoints.push({ sectionProps, endBodyIndex: parseableBodyIndex });
      }
    }

    return breakpoints;
  }

  private parseBodyChildren(
    bodyEl: Element,
    context: IParseContext,
    elementParsers: IElementParser[],
  ): { elements: IDocumentElement[]; coverPageRanges: Array<{ startBodyIndex: number; endBodyIndex: number }> } {
    const elements: IDocumentElement[] = [];
    const coverPageRanges: Array<{ startBodyIndex: number; endBodyIndex: number }> = [];

    for (let i = 0; i < bodyEl.childNodes.length; i++) {
      const child = bodyEl.childNodes[i];
      if (!(child instanceof Element)) {
        continue;
      }

      if (this.isStructuredDocumentTag(child)) {
        const sdtContent = this.findDirectChild(child, 'sdtContent');
        if (!sdtContent) {
          continue;
        }

        const startIndex = elements.length;
        for (const contentChild of Array.from(sdtContent.childNodes)) {
          if (!(contentChild instanceof Element)) {
            continue;
          }

          if (!this.shouldIncludeInBodyIndex(contentChild, elementParsers)) {
            continue;
          }

          for (const parser of elementParsers) {
            if (parser.canParse(contentChild)) {
              const parsed = parser.parse(contentChild, context);
              if (parsed) {
                elements.push(parsed);
              }
              break;
            }
          }
        }

        if (this.isCoverPageStructuredDocumentTag(child) && elements.length > startIndex) {
          coverPageRanges.push({
            startBodyIndex: startIndex,
            endBodyIndex: elements.length - 1,
          });
        }

        continue;
      }

      if (!this.shouldIncludeInBodyIndex(child, elementParsers)) {
        continue;
      }

      for (const parser of elementParsers) {
        if (parser.canParse(child)) {
          const parsed = parser.parse(child, context);
          if (parsed) {
            elements.push(parsed);
          }
          break;
        }
      }
    }

    return { elements, coverPageRanges };
  }

  private isStructuredDocumentTag(node: Element): boolean {
    return node.localName === 'sdt' && node.namespaceURI === NAMESPACES.w;
  }

  private isCoverPageStructuredDocumentTag(node: Element): boolean {
    const sdtPr = this.findDirectChild(node, 'sdtPr');
    if (!sdtPr) {
      return false;
    }

    const docPartObj = this.findDirectChild(sdtPr, 'docPartObj');
    const gallery = docPartObj ? this.findDirectChild(docPartObj, 'docPartGallery') : null;
    const galleryValue = gallery ? (gallery.getAttributeNS(NAMESPACES.w, 'val') ?? gallery.getAttribute('w:val') ?? '') : '';
    if (galleryValue.toLowerCase() === 'cover pages') {
      return true;
    }

    const alias = this.findDirectChild(sdtPr, 'alias');
    const aliasValue = alias ? (alias.getAttributeNS(NAMESPACES.w, 'val') ?? alias.getAttribute('w:val') ?? '') : '';
    return aliasValue.toLowerCase().includes('cover');
  }

  private shouldIncludeInBodyIndex(node: Element, elementParsers: IElementParser[]): boolean {
    if (!elementParsers.some((parser) => parser.canParse(node))) {
      return false;
    }

    return !this.isSectionBreakOnlyParagraph(node);
  }

  private isSectionBreakOnlyParagraph(node: Element): boolean {
    if (node.localName !== 'p' || node.namespaceURI !== NAMESPACES.w) {
      return false;
    }

    const pPr = this.findDirectChild(node, 'pPr');
    if (!pPr) {
      return false;
    }

    const sectionProps = this.findDirectChild(pPr, 'sectPr');
    if (!sectionProps) {
      return false;
    }

    for (const child of Array.from(node.childNodes)) {
      if (
        child instanceof Element &&
        child.namespaceURI === NAMESPACES.w &&
        child.localName !== 'pPr'
      ) {
        return false;
      }
    }

    return true;
  }

  private findDirectChild(parent: Element, localName: string, namespace: string = NAMESPACES.w): Element | null {
    for (const child of Array.from(parent.childNodes)) {
      if (child instanceof Element && child.namespaceURI === namespace && child.localName === localName) {
        return child;
      }
    }

    return null;
  }

  private extractSectionPropertiesFromBodyChild(child: Element): Element | null {
    if (child.localName === 'sectPr' && child.namespaceURI === NAMESPACES.w) {
      return child;
    }

    if (child.localName !== 'p' || child.namespaceURI !== NAMESPACES.w) {
      return null;
    }

    const pPr = child.getElementsByTagNameNS(NAMESPACES.w, 'pPr').item(0);
    if (!pPr) {
      return null;
    }

    return pPr.getElementsByTagNameNS(NAMESPACES.w, 'sectPr').item(0);
  }

  private createContext(
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    imageMap: Map<string, string>,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    elementParsers: IElementParser[],
    commentMap?: ReadonlyMap<string, IDocumentElement[]>,
    footnoteMap?: ReadonlyMap<string, IDocumentElement[]>,
    endnoteMap?: ReadonlyMap<string, IDocumentElement[]>,
    footnoteCounter?: { value: number },
    endnoteCounter?: { value: number },
    commentCounter?: { value: number },
    defaultParagraphStyleId?: string,
    chartMap?: ReadonlyMap<string, ChartData>,
  ): IParseContext {
    const context: IParseContext = {
      styleMap,
      styleResolver,
      imageMap,
      chartMap,
      themeColorMap,
      themeFontMap,
      themeFormatScheme,
      numberingMap,
      elementParsers,
      commentMap,
      footnoteMap,
      endnoteMap,
      footnoteCounter,
      endnoteCounter,
      commentCounter,
      defaultParagraphStyleId,
      parseChildren(parent: Element): IDocumentElement[] {
        const results: IDocumentElement[] = [];
        for (let i = 0; i < parent.childNodes.length; i++) {
          const child = parent.childNodes[i];
          if (!(child instanceof Element)) continue;

          // Unwrap mc:AlternateContent by selecting a single branch.
          // Prefer mc:Choice when present; otherwise use mc:Fallback.
          if (child.localName === 'AlternateContent' && child.namespaceURI === NAMESPACES.mc) {
            const choice = Array.from(child.childNodes).find(
              (n): n is Element =>
                n instanceof Element && n.localName === 'Choice' && n.namespaceURI === NAMESPACES.mc,
            );
            const fallback = Array.from(child.childNodes).find(
              (n): n is Element =>
                n instanceof Element && n.localName === 'Fallback' && n.namespaceURI === NAMESPACES.mc,
            );
            const selectedBranch = choice ?? fallback;
            if (selectedBranch) {
              results.push(...context.parseChildren(selectedBranch));
            }
            continue;
          }

          // Unwrap <w:sdt> (Structured Document Tags) to access their content.
          // SDTs are containers for content controls (e.g. page-numbers, cover pages,
          // footers). Parsers for the inner content (paragraphs, tables, …) can then
          // process the real elements inside <w:sdtContent>.
          if (child.localName === 'sdt' && child.namespaceURI === NAMESPACES.w) {
            const sdtContent = Array.from(child.childNodes).find(
              (n): n is Element =>
                n instanceof Element && n.localName === 'sdtContent' && n.namespaceURI === NAMESPACES.w,
            );
            if (sdtContent) {
              results.push(...context.parseChildren(sdtContent));
            }
            continue;
          }

          for (const parser of elementParsers) {
            if (parser.canParse(child)) {
              const element = parser.parse(child, context);
              if (element) results.push(element);
              break;
            }
          }
        }
        return results;
      },
    };
    return context;
  }

  /**
   * Parses word/footnotes.xml or word/endnotes.xml and returns a map from note ID → body elements.
   * Separator/continuation notes (id <= 0) are skipped.
   */
  private async parseNotesPart(
    file: File,
    partPath: string,
    elementParsers: IElementParser[],
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    imageMap: Map<string, string>,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    footnoteCounter: { value: number },
    endnoteCounter: { value: number },
    commentCounter: { value: number },
  ): Promise<ReadonlyMap<string, IDocumentElement[]>> {
    const result = new Map<string, IDocumentElement[]>();
    try {
      const xml = await this.zipExtractor.extractText(file, partPath);
      const doc = this.xmlParser.parse(xml);
      const isFootnotes = partPath.includes('footnote');
      const noteTag = isFootnotes ? 'footnote' : 'endnote';
      const notes = doc.getElementsByTagNameNS(NAMESPACES.w, noteTag);

      const context = this.createContext(
        styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers,
        undefined, undefined, undefined, footnoteCounter, endnoteCounter, commentCounter,
      );

      for (let i = 0; i < notes.length; i++) {
        const note = notes.item(i)!;
        const id = note.getAttributeNS(NAMESPACES.w, 'id') ?? note.getAttribute('w:id') ?? '';
        if (!id || parseInt(id, 10) <= 0) continue;
        result.set(id, context.parseChildren(note));
      }
    } catch {
      // Part absent — okay
    }
    return result;
  }

  /**
   * Parses word/comments.xml and returns a map from comment ID → body elements.
   */
  private async parseCommentsPart(
    file: File,
    elementParsers: IElementParser[],
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    imageMap: Map<string, string>,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    footnoteCounter: { value: number },
    endnoteCounter: { value: number },
    commentCounter: { value: number },
    footnoteMap: ReadonlyMap<string, IDocumentElement[]>,
    endnoteMap: ReadonlyMap<string, IDocumentElement[]>,
  ): Promise<ReadonlyMap<string, IDocumentElement[]>> {
    const result = new Map<string, IDocumentElement[]>();
    try {
      const xml = await this.zipExtractor.extractText(file, 'word/comments.xml');
      const doc = this.xmlParser.parse(xml);
      const comments = doc.getElementsByTagNameNS(NAMESPACES.w, 'comment');

      const context = this.createContext(
        styleMap, styleResolver, imageMap, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers,
        undefined, footnoteMap, endnoteMap, footnoteCounter, endnoteCounter, commentCounter,
      );

      for (let i = 0; i < comments.length; i++) {
        const comment = comments.item(i)!;
        const id = comment.getAttributeNS(NAMESPACES.w, 'id') ?? comment.getAttribute('w:id') ?? '';
        if (!id) continue;
        result.set(id, context.parseChildren(comment));
      }
    } catch {
      // Part absent — okay
    }
    return result;
  }

  private async parseRelationships(file: File): Promise<Map<string, string>> {
    const relMap = new Map<string, string>();
    try {
      const relsXml = await this.zipExtractor.extractText(file, 'word/_rels/document.xml.rels');
      const doc = this.xmlParser.parse(relsXml);
      const relationships = doc.getElementsByTagNameNS(NAMESPACES.rels, 'Relationship');

      for (let i = 0; i < relationships.length; i++) {
        const rel = relationships[i];
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        const type = rel.getAttribute('Type');
        if (id && target) {
          relMap.set(id, target);
        }
      }
    } catch {
      // No relationships file — okay
    }
    return relMap;
  }

  private extractSectionInfo(doc: XMLDocument): {
    headerRelIds: Record<string, string>;
    footerRelIds: Record<string, string>;
    hasFirstPage: boolean;
    layout?: {
      pageWidthPx: number;
      pageHeightPx: number;
      marginTopPx: number;
      marginRightPx: number;
      marginBottomPx: number;
      marginLeftPx: number;
      paddingTopPx?: number;
      paddingRightPx?: number;
      paddingBottomPx?: number;
      paddingLeftPx?: number;
      columnCount?: number;
      columnGapPx?: number;
      columnSeparator?: boolean;
      headerDistancePx: number;
      footerDistancePx: number;
    };
  } {
    const sectionProps = doc.getElementsByTagNameNS(NAMESPACES.w, 'sectPr');
    const lastSectionProps = sectionProps.item(sectionProps.length - 1);
    if (!lastSectionProps) {
      return { headerRelIds: {}, footerRelIds: {}, hasFirstPage: false };
    }

    const headerRelIds = this.extractTypedRelIds(lastSectionProps, 'headerReference');
    const footerRelIds = this.extractTypedRelIds(lastSectionProps, 'footerReference');

    const titlePg = lastSectionProps.getElementsByTagNameNS(NAMESPACES.w, 'titlePg');
    const hasFirstPage = titlePg.length > 0;

    return {
      headerRelIds,
      footerRelIds,
      hasFirstPage,
      layout: this.parseLayout(lastSectionProps),
    };
  }

  private extractTypedRelIds(sectionProps: Element, refElementName: string): Record<string, string> {
    const relIds: Record<string, string> = {};
    const refs = sectionProps.getElementsByTagNameNS(NAMESPACES.w, refElementName);
    for (let i = 0; i < refs.length; i++) {
      const ref = refs[i];
      const relId = ref.getAttributeNS(NAMESPACES.r, 'id') ?? ref.getAttribute('r:id');
      const type = ref.getAttributeNS(NAMESPACES.w, 'type') ?? ref.getAttribute('w:type') ?? 'default';
      if (relId) {
        relIds[type] = relId;
      }
    }
    return relIds;
  }

  private async parseEvenOddSetting(file: File): Promise<boolean> {
    try {
      const settingsXml = await this.zipExtractor.extractText(file, 'word/settings.xml');
      const doc = this.xmlParser.parse(settingsXml);
      const evenAndOdd = doc.getElementsByTagNameNS(NAMESPACES.w, 'evenAndOddHeaders');
      return evenAndOdd.length > 0;
    } catch {
      return false;
    }
  }

  /**
   * Returns true when `word/settings.xml` contains
   * `<w:documentProtection w:enforcement="1"/>`.
   */
  private async parseDocumentProtection(file: File): Promise<boolean> {
    try {
      const settingsXml = await this.zipExtractor.extractText(file, 'word/settings.xml');
      const doc = this.xmlParser.parse(settingsXml);
      const prot = doc.getElementsByTagNameNS(NAMESPACES.w, 'documentProtection').item(0);
      if (!prot) return false;
      const enforcement =
        prot.getAttributeNS(NAMESPACES.w, 'enforcement') ??
        prot.getAttribute('w:enforcement');
      return enforcement === '1' || enforcement === 'true';
    } catch {
      return false;
    }
  }

  private async buildStyleResolver(
    file: File,
    themeColorMap: ReadonlyMap<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
  ): Promise<IStyleResolver> {
    const resolver = new StyleResolver();
    try {
      const stylesXml = await this.zipExtractor.extractText(file, 'word/styles.xml');
      const doc = this.xmlParser.parse(stylesXml);
      resolver.load(doc, themeColorMap, themeFontMap);
    } catch {
      // No styles.xml — okay, resolver returns empty defaults
    }
    return resolver;
  }

  private async parseThemeFonts(file: File): Promise<Map<string, string>> {
    const result = new Map<string, string>();
    try {
      const themeXml = await this.zipExtractor.extractText(file, 'word/theme/theme1.xml');
      const doc = this.xmlParser.parse(themeXml);
      const fontScheme = doc.getElementsByTagNameNS(NAMESPACES.a, 'fontScheme').item(0);
      if (!fontScheme) {
        return result;
      }

      this.collectThemeFontSet(result, fontScheme, 'majorFont', 'major');
      this.collectThemeFontSet(result, fontScheme, 'minorFont', 'minor');
    } catch {
      // Theme part is optional.
    }

    return result;
  }

  private collectThemeFontSet(
    result: Map<string, string>,
    fontScheme: Element,
    tagName: 'majorFont' | 'minorFont',
    keyPrefix: 'major' | 'minor',
  ): void {
    const fontSet = fontScheme.getElementsByTagNameNS(NAMESPACES.a, tagName).item(0);
    if (!fontSet) {
      return;
    }

    const latin = fontSet.getElementsByTagNameNS(NAMESPACES.a, 'latin').item(0)?.getAttribute('typeface') ?? '';
    const eastAsia = fontSet.getElementsByTagNameNS(NAMESPACES.a, 'ea').item(0)?.getAttribute('typeface') ?? '';
    const complexScript = fontSet.getElementsByTagNameNS(NAMESPACES.a, 'cs').item(0)?.getAttribute('typeface') ?? '';

    if (latin) {
      result.set(`${keyPrefix}Ascii`, latin);
      result.set(`${keyPrefix}HAnsi`, latin);
    }
    if (eastAsia) {
      result.set(`${keyPrefix}EastAsia`, eastAsia);
    }
    if (complexScript) {
      result.set(`${keyPrefix}Cs`, complexScript);
      result.set(`${keyPrefix}Bidi`, complexScript);
    }

    // Theme token aliases often used as explicit values in styles (e.g. +mj-lt, +mn-lt).
    if (latin) {
      result.set(keyPrefix === 'major' ? '+mj-lt' : '+mn-lt', latin);
    }
    if (eastAsia) {
      result.set(keyPrefix === 'major' ? '+mj-ea' : '+mn-ea', eastAsia);
    }
    if (complexScript) {
      result.set(keyPrefix === 'major' ? '+mj-cs' : '+mn-cs', complexScript);
      result.set(keyPrefix === 'major' ? '+mj-bi' : '+mn-bi', complexScript);
    }
  }

  private async buildHeaderFooterSet(
    file: File,
    relIds: Record<string, string>,
    relMap: Map<string, string>,
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    elementParsers: IElementParser[],
    defaultParagraphStyleId?: string,
  ): Promise<IHeaderFooterSet> {
    const result: { default: IDocumentElement[]; first?: IDocumentElement[]; even?: IDocumentElement[] } = {
      default: [],
    };

    for (const [type, relId] of Object.entries(relIds)) {
      const elements = await this.parsePartWithImages(file, relId, relMap, styleMap, styleResolver, themeColorMap, themeFontMap, themeFormatScheme, numberingMap, elementParsers, defaultParagraphStyleId);
      if (type === 'first') {
        result.first = elements;
      } else if (type === 'even') {
        result.even = elements;
      } else {
        result.default = elements;
      }
    }

    return result;
  }

  private async parsePartWithImages(
    file: File,
    relationshipId: string,
    relMap: Map<string, string>,
    styleMap: Map<string, Record<string, string>>,
    styleResolver: IStyleResolver,
    themeColorMap: Map<string, string>,
    themeFontMap: ReadonlyMap<string, string>,
    themeFormatScheme: IThemeFormatScheme,
    numberingMap: Map<string, INumberingLevel[]>,
    elementParsers: IElementParser[],
    defaultParagraphStyleId?: string,
  ): Promise<IDocumentElement[]> {
    const target = relMap.get(relationshipId);
    if (!target) {
      return [];
    }

    const fullPath = this.resolvePartPath(target);

    // Parse part-specific relationships for images in headers/footers
    const partImageMap = await this.extractPartImages(file, fullPath);
    // Merge document images with part-specific images
    const mergedImageMap = new Map(partImageMap);

    const context = this.createContext(
      styleMap,
      styleResolver,
      mergedImageMap,
      themeColorMap,
      themeFontMap,
      themeFormatScheme,
      numberingMap,
      elementParsers,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      defaultParagraphStyleId,
    );

    try {
      const xml = await this.zipExtractor.extractText(file, fullPath);
      const doc = this.xmlParser.parse(xml);
      const bodyElement = doc.documentElement;
      if (!bodyElement) {
        return [];
      }
      return context.parseChildren(bodyElement);
    } catch {
      return [];
    }
  }

  private async extractPartImages(file: File, partPath: string): Promise<Map<string, string>> {
    const imageMap = new Map<string, string>();
    const dir = partPath.substring(0, partPath.lastIndexOf('/'));
    const fileName = partPath.substring(partPath.lastIndexOf('/') + 1);
    const relsPath = `${dir}/_rels/${fileName}.rels`;

    try {
      const relsXml = await this.zipExtractor.extractText(file, relsPath);
      const doc = this.xmlParser.parse(relsXml);
      const relationships = doc.getElementsByTagNameNS(NAMESPACES.rels, 'Relationship');
      const entries = await this.zipExtractor.listEntries(file);

      for (let i = 0; i < relationships.length; i++) {
        const rel = relationships[i];
        const id = rel.getAttribute('Id');
        const relTarget = rel.getAttribute('Target');
        if (!id || !relTarget) continue;

        const resolvedPath = this.resolvePartPathRelativeTo(relTarget, dir);
        if (this.isImagePath(resolvedPath) && entries.includes(resolvedPath)) {
          try {
            const binary = await this.zipExtractor.extractBinary(file, resolvedPath);
            const mimeType = this.getMimeType(resolvedPath);
            const blob = new Blob([binary], { type: mimeType });
            const url = URL.createObjectURL(blob);
            imageMap.set(id, url);
          } catch {
            // Skip unreadable images
          }
        }
      }
    } catch {
      // No part-specific relationships file — okay
    }

    return imageMap;
  }

  private resolvePartPathRelativeTo(target: string, baseDir: string): string {
    if (target.startsWith('/')) {
      return target.slice(1);
    }
    const normalized = target.replace(/^\.\//,  '');
    return `${baseDir}/${normalized}`;
  }

  private parseLayout(sectionProps: Element): {
    pageWidthPx: number;
    pageHeightPx: number;
    marginTopPx: number;
    marginRightPx: number;
    marginBottomPx: number;
    marginLeftPx: number;
    paddingTopPx?: number;
    paddingRightPx?: number;
    paddingBottomPx?: number;
    paddingLeftPx?: number;
    columnCount?: number;
    columnGapPx?: number;
    columnSeparator?: boolean;
    headerDistancePx: number;
    footerDistancePx: number;
    sectionType?: 'continuous' | 'nextPage' | 'oddPage' | 'evenPage' | 'nextColumn';
  } {
    const pageSize = sectionProps.getElementsByTagNameNS(NAMESPACES.w, 'pgSz').item(0);
    const margins = sectionProps.getElementsByTagNameNS(NAMESPACES.w, 'pgMar').item(0);
    const columns = sectionProps.getElementsByTagNameNS(NAMESPACES.w, 'cols').item(0);

    const pageWidthTwips = this.readTwipsAttribute(pageSize, 'w', DocumentParser.DEFAULT_PAGE_WIDTH_TWIPS);
    const pageHeightTwips = this.readTwipsAttribute(pageSize, 'h', DocumentParser.DEFAULT_PAGE_HEIGHT_TWIPS);
    const marginTopTwips = this.readTwipsAttribute(margins, 'top', DocumentParser.DEFAULT_MARGIN_TOP_TWIPS);
    const marginRightTwips = this.readTwipsAttribute(margins, 'right', DocumentParser.DEFAULT_MARGIN_RIGHT_TWIPS);
    const marginBottomTwips = this.readTwipsAttribute(margins, 'bottom', DocumentParser.DEFAULT_MARGIN_BOTTOM_TWIPS);
    const marginLeftTwips = this.readTwipsAttribute(margins, 'left', DocumentParser.DEFAULT_MARGIN_LEFT_TWIPS);
    const headerDistanceTwips = this.readTwipsAttribute(
      margins,
      'header',
      DocumentParser.DEFAULT_HEADER_DISTANCE_TWIPS,
    );
    const footerDistanceTwips = this.readTwipsAttribute(
      margins,
      'footer',
      DocumentParser.DEFAULT_FOOTER_DISTANCE_TWIPS,
    );
    let columnCount = this.readTwipsAttribute(columns, 'num', 0);
    if (columnCount <= 0 && columns) {
      const colChildren = columns.getElementsByTagNameNS(NAMESPACES.w, 'col');
      if (colChildren.length > 0) columnCount = colChildren.length;
    }
    if (columnCount <= 0) columnCount = 1;
    const columnGapTwips = this.readTwipsAttribute(columns, 'space', 720);
    const columnSeparator = this.readOnOffAttribute(columns, 'sep', false);

    const typeEl = sectionProps.getElementsByTagNameNS(NAMESPACES.w, 'type').item(0);
    const sectionTypeRaw = typeEl
      ? (typeEl.getAttributeNS(NAMESPACES.w, 'val') ?? typeEl.getAttribute('w:val') ?? undefined)
      : undefined;
    const sectionType = (sectionTypeRaw as IDocumentLayout['sectionType']) ?? undefined;

    return {
      pageWidthPx: this.twipsToPx(pageWidthTwips),
      pageHeightPx: this.twipsToPx(pageHeightTwips),
      marginTopPx: 0,
      marginRightPx: 0,
      marginBottomPx: 0,
      marginLeftPx: 0,
      paddingTopPx: this.twipsToPx(marginTopTwips),
      paddingRightPx: this.twipsToPx(marginRightTwips),
      paddingBottomPx: this.twipsToPx(marginBottomTwips),
      paddingLeftPx: this.twipsToPx(marginLeftTwips),
      columnCount: Math.max(1, columnCount),
      columnGapPx: this.twipsToPx(Math.max(0, columnGapTwips)),
      columnSeparator,
      headerDistancePx: this.twipsToPx(headerDistanceTwips),
      footerDistancePx: this.twipsToPx(footerDistanceTwips),
      sectionType,
    };
  }

  private readOnOffAttribute(element: Element | null, name: string, fallback: boolean): boolean {
    if (!element) {
      return fallback;
    }

    const value = element.getAttributeNS(NAMESPACES.w, name) ?? element.getAttribute(`w:${name}`) ?? element.getAttribute(name);
    if (value === null) {
      return fallback;
    }

    const normalized = value.toLowerCase();
    if (normalized === '0' || normalized === 'false' || normalized === 'off') {
      return false;
    }

    return true;
  }

  private readTwipsAttribute(element: Element | null, name: string, fallback: number): number {
    if (!element) {
      return fallback;
    }

    const value = element.getAttributeNS(NAMESPACES.w, name) ?? element.getAttribute(`w:${name}`) ?? element.getAttribute(name);
    if (!value) {
      return fallback;
    }

    const parsed = Number.parseInt(value, 10);
    return Number.isNaN(parsed) ? fallback : parsed;
  }

  private twipsToPx(twips: number): number {
    return twips / 15;
  }

  private resolvePartPath(target: string): string {
    if (target.startsWith('/')) {
      return target.slice(1);
    }

    if (target.startsWith('word/')) {
      return target;
    }

    const normalized = target.replace(/^\.\//, '').replace(/^(\.\.\/)+/, '');
    return `word/${normalized}`;
  }

  private async extractImages(file: File, relMap: Map<string, string>): Promise<Map<string, string>> {
    const imageMap = new Map<string, string>();
    const entries = await this.zipExtractor.listEntries(file);

    for (const [id, target] of relMap) {
      // Check if this relationship points to an image
      const fullPath = this.resolvePartPath(target);
      if (this.isImagePath(fullPath) && entries.includes(fullPath)) {
        try {
          const binary = await this.zipExtractor.extractBinary(file, fullPath);
          const mimeType = this.getMimeType(fullPath);
          const blob = new Blob([binary], { type: mimeType });
          const url = URL.createObjectURL(blob);
          imageMap.set(id, url);
        } catch {
          // Skip unreadable images
        }
      }
    }

    return imageMap;
  }

  private async extractCharts(file: File, relMap: Map<string, string>): Promise<ReadonlyMap<string, ChartData>> {
    const chartMap = new Map<string, ChartData>();
    const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
    // Build a secondary relType map from document.xml.rels to detect chart relationships
    try {
      const relsXml = await this.zipExtractor.extractText(file, 'word/_rels/document.xml.rels');
      const relsDoc = this.xmlParser.parse(relsXml);
      const relationships = relsDoc.getElementsByTagNameNS(NAMESPACES.rels, 'Relationship');
      for (let i = 0; i < relationships.length; i++) {
        const rel = relationships[i];
        const id = rel.getAttribute('Id');
        const target = rel.getAttribute('Target');
        const type = rel.getAttribute('Type');
        if (!id || !target || type !== CHART_REL_TYPE) continue;
        const fullPath = this.resolvePartPath(target);
        try {
          const chartXml = await this.zipExtractor.extractText(file, fullPath);
          const chartDoc = this.xmlParser.parse(chartXml);
          const chartData = ChartParser.parseChartDocument(chartDoc);
          chartMap.set(id, chartData);
        } catch {
          // Skip unreadable chart parts
        }
      }
    } catch {
      // No relationships file — okay
    }
    return chartMap;
  }

  private isImagePath(path: string): boolean {
    const imageExtensions = ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tiff', '.svg', '.emf', '.wmf'];
    return imageExtensions.some((ext) => path.toLowerCase().endsWith(ext));
  }

  private getMimeType(path: string): string {
    const ext = path.split('.').pop()?.toLowerCase() ?? '';
    const mimeMap: Record<string, string> = {
      png: 'image/png',
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      gif: 'image/gif',
      bmp: 'image/bmp',
      tiff: 'image/tiff',
      svg: 'image/svg+xml',
      emf: 'image/emf',
      wmf: 'image/wmf',
    };
    return mimeMap[ext] ?? 'application/octet-stream';
  }

  private async parseStyles(file: File): Promise<Map<string, Record<string, string>>> {
    const styleMap = new Map<string, Record<string, string>>();
    try {
      const stylesXml = await this.zipExtractor.extractText(file, 'word/styles.xml');
      const doc = this.xmlParser.parse(stylesXml);
      const styles = doc.getElementsByTagNameNS(NAMESPACES.w, 'style');

      for (let i = 0; i < styles.length; i++) {
        const styleEl = styles[i];
        const styleId = styleEl.getAttributeNS(NAMESPACES.w, 'styleId');
        if (!styleId) continue;

        const props: Record<string, string> = {};

        // Extract paragraph properties
        const pPr = styleEl.getElementsByTagNameNS(NAMESPACES.w, 'pPr').item(0);
        if (pPr) {
          this.extractParagraphStyleProps(pPr, props);
        }

        // Extract run properties
        const rPr = styleEl.getElementsByTagNameNS(NAMESPACES.w, 'rPr').item(0);
        if (rPr) {
          this.extractRunStyleProps(rPr, props);
        }

        styleMap.set(styleId, props);
      }
    } catch {
      // No styles.xml — okay
    }
    return styleMap;
  }

  private async parseThemeColors(file: File): Promise<Map<string, string>> {
    const result = new Map<string, string>();
    try {
      const themeXml = await this.zipExtractor.extractText(file, 'word/theme/theme1.xml');
      const doc = this.xmlParser.parse(themeXml);
      const colorScheme = doc.getElementsByTagNameNS(NAMESPACES.a, 'clrScheme').item(0);
      if (!colorScheme) {
        return result;
      }

      const aliases: Record<string, string[]> = {
        dk1: ['tx1'],
        lt1: ['bg1'],
        dk2: ['tx2'],
        lt2: ['bg2'],
      };

      for (let i = 0; i < colorScheme.children.length; i++) {
        const entry = colorScheme.children.item(i);
        if (!(entry instanceof Element)) {
          continue;
        }

        const key = entry.localName;
        const srgb = entry.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)?.getAttribute('val');
        const sys = entry.getElementsByTagNameNS(NAMESPACES.a, 'sysClr').item(0)?.getAttribute('lastClr');
        const raw = srgb ?? sys;
        if (!raw) {
          continue;
        }

        const value = `#${raw}`;
        result.set(key, value);
        const keyAliases = aliases[key] ?? [];
        keyAliases.forEach((alias) => result.set(alias, value));
      }
    } catch {
      // Theme part is optional.
    }

    return result;
  }

  private async parseThemeFormatScheme(
    file: File,
    themeColorMap: ReadonlyMap<string, string>,
  ): Promise<IThemeFormatScheme> {
    const fillStyles: IThemeFillStyle[] = [];
    const lineStyles: IThemeLineStyle[] = [];
    const effectStyles: IThemeEffectStyle[] = [];

    try {
      const themeXml = await this.zipExtractor.extractText(file, 'word/theme/theme1.xml');
      const doc = this.xmlParser.parse(themeXml);
      const formatScheme = doc.getElementsByTagNameNS(NAMESPACES.a, 'fmtScheme').item(0);
      if (!formatScheme) {
        return { fillStyles, lineStyles, effectStyles };
      }

      const fillStyleList = formatScheme.getElementsByTagNameNS(NAMESPACES.a, 'fillStyleLst').item(0);
      if (fillStyleList) {
        for (const child of Array.from(fillStyleList.childNodes)) {
          if (!(child instanceof Element) || child.namespaceURI !== NAMESPACES.a) {
            continue;
          }

          if (child.localName === 'noFill') {
            fillStyles.push({ type: 'none' });
            continue;
          }

          if (child.localName === 'solidFill') {
            fillStyles.push({
              type: 'solid',
              color: this.extractDrawingColor(child, themeColorMap) ?? undefined,
            });
            continue;
          }

          if (child.localName === 'gradFill') {
            const gradient = this.extractDrawingGradient(child, themeColorMap);
            if (gradient) {
              fillStyles.push({
                type: 'gradient',
                gradientStartColor: gradient.startColor,
                gradientEndColor: gradient.endColor,
                gradientAngle: gradient.angle,
              });
            }
          }
        }
      }

      const lineStyleList = formatScheme.getElementsByTagNameNS(NAMESPACES.a, 'lnStyleLst').item(0);
      if (lineStyleList) {
        const lineElements = lineStyleList.getElementsByTagNameNS(NAMESPACES.a, 'ln');
        for (let i = 0; i < lineElements.length; i++) {
          const line = lineElements[i];
          const widthEmu = Number.parseInt(line.getAttribute('w') ?? '', 10);
          const color = this.extractDrawingColor(line, themeColorMap) ?? undefined;
          const dash = line.getElementsByTagNameNS(NAMESPACES.a, 'prstDash').item(0)?.getAttribute('val') ?? 'solid';
          const cmpd = line.getAttribute('cmpd');
          const borderStyle: 'solid' | 'dashed' | 'dotted' | 'double' =
            cmpd === 'dbl' ? 'double' : dash.includes('dot') ? 'dotted' : dash.includes('dash') ? 'dashed' : 'solid';

          lineStyles.push({
            widthPx: Number.isFinite(widthEmu) ? Math.max(1, Math.round(widthEmu / 9525)) : undefined,
            color,
            borderStyle,
            dashPreset: dash,
          });
        }
      }

      const effectStyleList = formatScheme.getElementsByTagNameNS(NAMESPACES.a, 'effectStyleLst').item(0);
      if (effectStyleList) {
        const effectStyleElements = effectStyleList.getElementsByTagNameNS(NAMESPACES.a, 'effectStyle');
        for (let i = 0; i < effectStyleElements.length; i++) {
          const effectProps = effectStyleElements[i].getElementsByTagNameNS(NAMESPACES.a, 'effectLst').item(0)
            ?? effectStyleElements[i].getElementsByTagNameNS(NAMESPACES.a, 'effectDag').item(0);
          const shadow = effectProps?.getElementsByTagNameNS(NAMESPACES.a, 'outerShdw').item(0)
            ?? effectProps?.getElementsByTagNameNS(NAMESPACES.a, 'innerShdw').item(0);
          const shadowEffect = shadow ? this.extractDrawingShadowEffect(shadow, themeColorMap) : null;
          effectStyles.push({
            shadowColor: shadowEffect?.shadowColor,
            shadowOpacity: shadowEffect?.shadowOpacity,
            shadowOffsetX: shadowEffect?.shadowOffsetX,
            shadowOffsetY: shadowEffect?.shadowOffsetY,
            shadowBlurPx: shadowEffect?.shadowBlurPx,
          });
        }
      }
    } catch {
      // Theme part is optional.
    }

    return {
      fillStyles,
      lineStyles,
      effectStyles,
    };
  }

  private extractDrawingGradient(
    gradFill: Element,
    themeColorMap: ReadonlyMap<string, string>,
  ): { startColor: string; endColor: string; angle: number } | null {
    const gradientStops = Array.from(gradFill.getElementsByTagNameNS(NAMESPACES.a, 'gs'));
    if (gradientStops.length < 2) {
      return null;
    }

    const sortedStops = gradientStops
      .map((stop) => ({ stop, position: Number.parseInt(stop.getAttribute('pos') ?? '0', 10) }))
      .sort((a, b) => a.position - b.position);

    const startColor = this.extractDrawingColor(sortedStops[0].stop, themeColorMap);
    const endColor = this.extractDrawingColor(sortedStops[sortedStops.length - 1].stop, themeColorMap);
    if (!startColor || !endColor) {
      return null;
    }

    const linear = gradFill.getElementsByTagNameNS(NAMESPACES.a, 'lin').item(0);
    const angleUnits = Number.parseInt(linear?.getAttribute('ang') ?? '0', 10);
    const angle = Number.isFinite(angleUnits) ? Math.round(angleUnits / 60000) : 0;

    return {
      startColor,
      endColor,
      angle,
    };
  }

  private extractDrawingShadowEffect(
    shadow: Element,
    themeColorMap: ReadonlyMap<string, string>,
  ): { shadowColor?: string; shadowOpacity?: number; shadowOffsetX?: number; shadowOffsetY?: number; shadowBlurPx?: number } | null {
    const shadowColor = this.extractDrawingColor(shadow, themeColorMap) ?? undefined;
    const distanceEmu = Number.parseInt(shadow.getAttribute('dist') ?? '0', 10);
    const directionUnits = Number.parseInt(shadow.getAttribute('dir') ?? '0', 10);
    const blurEmu = Number.parseInt(shadow.getAttribute('blurRad') ?? '0', 10);
    const distancePx = Number.isFinite(distanceEmu) ? Math.round(distanceEmu / 9525) : 0;
    const direction = Number.isFinite(directionUnits) ? (directionUnits / 60000) * (Math.PI / 180) : 0;
    const shadowOffsetX = Math.round(distancePx * Math.cos(direction));
    const shadowOffsetY = Math.round(distancePx * Math.sin(direction));
    const shadowBlurPx = Number.isFinite(blurEmu) ? Math.round(blurEmu / 9525) : 0;
    const alphaValue = shadow.getElementsByTagNameNS(NAMESPACES.a, 'alpha').item(0)?.getAttribute('val');
    const parsedAlpha = alphaValue ? Number.parseInt(alphaValue, 10) : NaN;
    const shadowOpacity = Number.isFinite(parsedAlpha) ? Math.max(0, Math.min(1, parsedAlpha / 100000)) : undefined;

    return {
      shadowColor,
      shadowOpacity,
      shadowOffsetX,
      shadowOffsetY,
      shadowBlurPx,
    };
  }

  private extractDrawingColor(node: Element, themeColorMap: ReadonlyMap<string, string>): string | null {
    const colorNode = node.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0)
      ?? node.getElementsByTagNameNS(NAMESPACES.a, 'schemeClr').item(0)
      ?? node.getElementsByTagNameNS(NAMESPACES.a, 'prstClr').item(0)
      ?? node.getElementsByTagNameNS(NAMESPACES.a, 'sysClr').item(0);
    if (!colorNode) {
      return null;
    }

    let baseHex: string | null = null;
    if (colorNode.localName === 'srgbClr') {
      const srgb = colorNode.getAttribute('val');
      baseHex = srgb ? `#${srgb}` : null;
    } else if (colorNode.localName === 'schemeClr') {
      const scheme = colorNode.getAttribute('val');
      baseHex = scheme ? themeColorMap.get(scheme) ?? null : null;
    } else if (colorNode.localName === 'prstClr') {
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
      };
      baseHex = preset ? presetMap[preset] ?? null : null;
    } else if (colorNode.localName === 'sysClr') {
      const sys = colorNode.getAttribute('lastClr');
      baseHex = sys ? `#${sys}` : null;
    }

    return this.applyDrawingColorTransforms(baseHex, colorNode);
  }

  private applyDrawingColorTransforms(baseHex: string | null, colorNode: Element): string | null {
    if (!baseHex) {
      return null;
    }

    const normalized = baseHex.replace('#', '').trim();
    if (!/^[0-9a-fA-F]{6}$/.test(normalized)) {
      return baseHex;
    }

    const rgb = {
      r: Number.parseInt(normalized.slice(0, 2), 16),
      g: Number.parseInt(normalized.slice(2, 4), 16),
      b: Number.parseInt(normalized.slice(4, 6), 16),
    };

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
      } else if (child.localName === 'shade' || child.localName === 'lumMod') {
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

      rgb.r = Math.min(255, Math.max(0, Math.round(rgb.r)));
      rgb.g = Math.min(255, Math.max(0, Math.round(rgb.g)));
      rgb.b = Math.min(255, Math.max(0, Math.round(rgb.b)));
    }

    const toHex = (value: number): string => value.toString(16).padStart(2, '0').toUpperCase();
    return `#${toHex(rgb.r)}${toHex(rgb.g)}${toHex(rgb.b)}`;
  }

  private extractParagraphStyleProps(pPr: Element, props: Record<string, string>): void {
    const jc = pPr.getElementsByTagNameNS(NAMESPACES.w, 'jc').item(0);
    if (jc) {
      const val = jc.getAttributeNS(NAMESPACES.w, 'val');
      if (val) {
        const alignMap: Record<string, string> = {
          left: 'left', center: 'center', right: 'right', both: 'justify',
        };
        props.textAlign = alignMap[val] ?? 'left';
      }
    }

    this.applyParagraphSpacingProps(pPr, props);
    this.applyParagraphIndentProps(pPr, props);
    this.applyParagraphBorderProps(pPr, props);
  }

  private applyParagraphSpacingProps(pPr: Element, props: Record<string, string>): void {
    const spacing = pPr.getElementsByTagNameNS(NAMESPACES.w, 'spacing').item(0);
    if (!spacing) {
      return;
    }

    const before = spacing.getAttributeNS(NAMESPACES.w, 'before');
    const after = spacing.getAttributeNS(NAMESPACES.w, 'after');
    if (before) props.marginTop = `${parseInt(before, 10) / 20}pt`;
    if (after) props.marginBottom = `${parseInt(after, 10) / 20}pt`;
  }

  private applyParagraphIndentProps(pPr: Element, props: Record<string, string>): void {
    const ind = pPr.getElementsByTagNameNS(NAMESPACES.w, 'ind').item(0);
    if (!ind) {
      return;
    }

    const left = ind.getAttributeNS(NAMESPACES.w, 'left') ?? ind.getAttributeNS(NAMESPACES.w, 'start');
    const right = ind.getAttributeNS(NAMESPACES.w, 'right') ?? ind.getAttributeNS(NAMESPACES.w, 'end');
    if (left) props.marginLeft = `${parseInt(left, 10) / 20}pt`;
    if (right) props.marginRight = `${parseInt(right, 10) / 20}pt`;
  }

  private applyParagraphBorderProps(pPr: Element, props: Record<string, string>): void {
    const pBdr = pPr.getElementsByTagNameNS(NAMESPACES.w, 'pBdr').item(0);
    if (!pBdr) {
      return;
    }

    this.applyParagraphBorderSideProps(pBdr, 'top', 'borderTop', 'paddingTop', props);
    this.applyParagraphBorderSideProps(pBdr, 'right', 'borderRight', 'paddingRight', props);
    this.applyParagraphBorderSideProps(pBdr, 'bottom', 'borderBottom', 'paddingBottom', props);
    this.applyParagraphBorderSideProps(pBdr, 'left', 'borderLeft', 'paddingLeft', props);
  }

  private applyParagraphBorderSideProps(
    pBdr: Element,
    side: 'top' | 'right' | 'bottom' | 'left',
    borderKey: 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft',
    paddingKey: 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft',
    props: Record<string, string>,
  ): void {
    const borderEl = pBdr.getElementsByTagNameNS(NAMESPACES.w, side).item(0);
    if (!borderEl) {
      return;
    }

    const padding = borderEl.getAttributeNS(NAMESPACES.w, 'space');
    if (padding) {
      props[paddingKey] = `${parseInt(padding, 10)}pt`;
    }

    const val = borderEl.getAttributeNS(NAMESPACES.w, 'val');
    if (!val || val === 'none' || val === 'nil') {
      return;
    }

    const size = parseInt(borderEl.getAttributeNS(NAMESPACES.w, 'sz') ?? '0', 10);
    const color = borderEl.getAttributeNS(NAMESPACES.w, 'color');
    const borderColor = color && color !== 'auto' ? `#${color}` : '#000000';
    const borderStyle = this.mapWordBorderStyle(val);
    const borderWidth = size > 0 ? `${size / 8}pt` : '1pt';
    props[borderKey] = `${borderWidth} ${borderStyle} ${borderColor}`;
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

  private extractRunStyleProps(rPr: Element, props: Record<string, string>): void {
    const bold = rPr.getElementsByTagNameNS(NAMESPACES.w, 'b').item(0);
    if (bold) props.fontWeight = 'bold';

    const italic = rPr.getElementsByTagNameNS(NAMESPACES.w, 'i').item(0);
    if (italic) props.fontStyle = 'italic';

    const sz = rPr.getElementsByTagNameNS(NAMESPACES.w, 'sz').item(0);
    if (sz) {
      const val = sz.getAttributeNS(NAMESPACES.w, 'val');
      if (val) props.fontSize = `${parseInt(val) / 2}pt`;
    }

    const color = rPr.getElementsByTagNameNS(NAMESPACES.w, 'color').item(0);
    if (color) {
      const val = color.getAttributeNS(NAMESPACES.w, 'val');
      if (val && val !== 'auto') props.color = `#${val}`;
    }

    const rFonts = rPr.getElementsByTagNameNS(NAMESPACES.w, 'rFonts').item(0);
    if (rFonts) {
      const ascii = rFonts.getAttributeNS(NAMESPACES.w, 'ascii');
      if (ascii) props.fontFamily = ascii;
    }
  }

  private async parseNumbering(file: File): Promise<Map<string, INumberingLevel[]>> {
    const numberingMap = new Map<string, INumberingLevel[]>();
    try {
      const numXml = await this.zipExtractor.extractText(file, 'word/numbering.xml');
      const doc = this.xmlParser.parse(numXml);
      const abstractNums = doc.getElementsByTagNameNS(NAMESPACES.w, 'abstractNum');

      // Use a separate map for abstract definitions so concrete numId keys
      // cannot collide with abstractNumId keys.
      const abstractMap = new Map<string, INumberingLevel[]>();

      for (let i = 0; i < abstractNums.length; i++) {
        const abstractNum = abstractNums[i];
        const abstractNumId = abstractNum.getAttributeNS(NAMESPACES.w, 'abstractNumId');
        if (!abstractNumId) continue;

        const levels: INumberingLevel[] = [];
        const lvls = abstractNum.getElementsByTagNameNS(NAMESPACES.w, 'lvl');

        for (let j = 0; j < lvls.length; j++) {
          const lvl = lvls[j];
          const ilvl = lvl.getAttributeNS(NAMESPACES.w, 'ilvl');
          const numFmt = lvl.getElementsByTagNameNS(NAMESPACES.w, 'numFmt').item(0);
          const lvlText = lvl.getElementsByTagNameNS(NAMESPACES.w, 'lvlText').item(0);
          const start = lvl.getElementsByTagNameNS(NAMESPACES.w, 'start').item(0);

          const rPr = lvl.getElementsByTagNameNS(NAMESPACES.w, 'rPr').item(0);
          const rFonts = rPr?.getElementsByTagNameNS(NAMESPACES.w, 'rFonts').item(0);
          const bulletFont =
            rFonts?.getAttributeNS(NAMESPACES.w, 'ascii') ??
            rFonts?.getAttribute('w:ascii') ??
            undefined;

          levels.push({
            level: ilvl ? parseInt(ilvl) : 0,
            format: numFmt?.getAttributeNS(NAMESPACES.w, 'val') ?? 'decimal',
            text: lvlText?.getAttributeNS(NAMESPACES.w, 'val') ?? '%1.',
            start: start ? parseInt(start.getAttributeNS(NAMESPACES.w, 'val') ?? '1') : 1,
            bulletFont: bulletFont || undefined,
          });
        }

        abstractMap.set(abstractNumId, levels);
      }

      // Map concrete nums to abstract nums
      const nums = doc.getElementsByTagNameNS(NAMESPACES.w, 'num');
      for (let i = 0; i < nums.length; i++) {
        const num = nums[i];
        const numId = num.getAttributeNS(NAMESPACES.w, 'numId');
        const abstractNumIdRef = num.getElementsByTagNameNS(NAMESPACES.w, 'abstractNumId').item(0);
        if (numId && abstractNumIdRef) {
          const abstractId = abstractNumIdRef.getAttributeNS(NAMESPACES.w, 'val');
          if (abstractId && abstractMap.has(abstractId)) {
            numberingMap.set(numId, abstractMap.get(abstractId)!);
          }
        }
      }
    } catch {
      // No numbering.xml — okay
    }
    return numberingMap;
  }
}
