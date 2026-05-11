import JSZip from 'jszip';
import { XMLUtils } from './xml-utils';
import { ThemeExtractor } from './theme-extractor';
import { BackgroundExtractor } from './background-extractor';
import { TextExtractor } from './text-extractor';
import { ShapeParser } from './shape-parser';
import { TableParser } from './table-parser';
import { ChartParser } from './pptx/chart-parser';
import { EMFConverter } from './pptx/emf-converter';
import { LayoutParser } from './layout/layout-parser';
import { LayoutShapeParser } from './layout/layout-shape-parser';
import { TransitionParser } from './pptx/transition-parser';
import { AnimationParser } from './pptx/animation-parser';
import { NotesParser } from './pptx/notes-parser';
import { SmartArtParser } from './pptx/smartart-parser';
import type { DiagramShape } from '../types';
import type {
    AnyShape,
    ParsedSlide,
    ParsedPresentation,
    SlideSize,
    SlideIdEntry,
    TextDefaultsProvider,
    LineShape,
    ShapeBase,
    HeaderFooterSettings,
    TextContent,
} from '../types';

/** Connector connection endpoint descriptor */
interface ConnectorCxn {
    shapeId: number;
    idx: number;
}

/** Raw shape type for lines with optional connection endpoints */
type AnyShapeWithCxn = AnyShape & {
    startCxn?: ConnectorCxn | null;
    endCxn?: ConnectorCxn | null;
};

/**
 * PPTXParser
 * Main orchestrator for parsing PowerPoint (.pptx) files.
 * Merges presentation, theme, slide, and shape parsing into one class.
 */
export class PPTXParser {
    static SLIDE_WIDTH_EMU = 9144000;
    static SLIDE_HEIGHT_EMU = 5143500;

    private zip: JSZip | null = null;
    private readonly xmlParser = new DOMParser();
    private themeExtractor: ThemeExtractor | null = null;
    private backgroundExtractor: BackgroundExtractor | null = null;
    private shapeParser: ShapeParser | null = null;
    private textExtractor: TextExtractor | null = null;
    private layoutParser: LayoutParser | null = null;
    private tableParser: TableParser | null = null;
    private chartParser: ChartParser | null = null;
    private _chartDataCache = new Map<string, Promise<import('../types').ChartData | null>>();
    private slides: ParsedSlide[] = [];
    private theme: unknown = null;
    private images: Record<string, string> = {};
    private mediaMimeTypes: Record<string, string> = {};
    private presentation: ParsedPresentation | null = null;
    private slideRelationships = new Map<string, string>();

    private async getClrMapForPart(partPath: string | null): Promise<Record<string, string>> {
        if (!partPath || !this.zip) return {};
        try {
            const xml = await this.zip.file(partPath)?.async('string');
            if (!xml) return {};
            const doc = this.xmlParser.parseFromString(xml, 'text/xml');
            return this.themeExtractor?.parseClrMap(doc) ?? {};
        } catch {
            return {};
        }
    }

    // ──────────────────────────── Public API ─────────────────────────────────

    async parse(file: File | Blob | ArrayBuffer): Promise<{ slides: ParsedSlide[]; theme: unknown; images: Record<string, string>; presentation: ParsedPresentation | null }> {
        try {
            this.reset();
            this.zip = await JSZip.loadAsync(file as Blob);
            await this.loadImages();
            await this.parsePresentation();
            await this.parseTheme();
            await this.parseSlides();
            return { slides: this.slides, theme: this.theme, images: this.images, presentation: this.presentation };
        } catch (error) {
            console.error('Error parsing PPTX:', error);
            throw error;
        }
    }

    getSlides(): ParsedSlide[] { return this.slides; }
    getTheme(): unknown { return this.theme; }

    getThemeColors(): import('../types').ThemeColors {
        return this.themeExtractor?.themeColors ?? {};
    }

    getThemeFonts(): import('../types').ThemeFonts {
        return this.themeExtractor?.themeFonts ?? { majorFont: 'Calibri Light', minorFont: 'Calibri' };
    }

    setThemeColors(colors: import('../types').ThemeColors): void {
        if (this.themeExtractor) {
            this.themeExtractor.themeColors = colors;
        }
    }

    setThemeFonts(fonts: import('../types').ThemeFonts): void {
        if (this.themeExtractor) {
            this.themeExtractor.themeFonts = fonts;
        }
    }
    getImages(): Record<string, string> { return this.images; }

    /**
     * Returns all slide layout templates from the loaded PPTX as ParsedSlide objects.
     * Each entry represents a master layout (e.g. "Title Slide", "Blank") with its
     * background and merged master+layout shapes — but no slide content.
     * Must be called after parse() has completed.
     */
    async getLayoutTemplates(): Promise<ParsedSlide[]> {
        if (!this.zip || !this.layoutParser) return [];

        const layoutPaths = Object.keys(this.zip.files)
            .filter(p => p.startsWith('ppt/slideLayouts/') && p.endsWith('.xml') && !p.includes('_rels'))
            .sort();

        const templates: ParsedSlide[] = [];
        for (const layoutPath of layoutPaths) {
            try {
                const [merged, background, layoutName] = await Promise.all([
                    this.layoutParser.getMergedShapes(layoutPath, []),
                    this.parseLayoutBackground(layoutPath),
                    this.readLayoutName(layoutPath),
                ]);
                templates.push({
                    background: background ?? { type: 'solid', color: '#ffffff', gradient: null, image: null },
                    shapes: merged.shapes as unknown as AnyShape[],
                    layoutPath,
                    textStyles: merged.textStyles,
                    masterPath: merged.masterPath,
                    slideSize: this.presentation?.slideSize ?? null,
                    sourceSlidePath: null,
                    sourceSlideRelsPath: null,
                    layoutName,
                });
            } catch (_) { /* skip layouts that fail to parse */ }
        }
        return templates;
    }

    private async readLayoutName(layoutPath: string): Promise<string | null> {
        try {
            const file = this.zip!.file(layoutPath);
            if (!file) return null;
            const xml = await file.async('string');
            const doc = this.xmlParser.parseFromString(xml, 'text/xml');
            return doc.getElementsByTagName('p:cSld')[0]?.getAttribute('name') ?? null;
        } catch (_) {
            return null;
        }
    }

    /** Resolve a relationship target against a referencing file path. */
    static resolveTarget(basePath: string, target: string): string | null {
        if (!basePath || !target) return null;
        if (target.startsWith('/')) return target.replace(/^\/+/, '');
        const baseParts = basePath.split('/');
        baseParts.pop();
        const targetParts = target.split('/');
        for (const part of targetParts) {
            if (part === '..') baseParts.pop();
            else if (part !== '.' && part !== '') baseParts.push(part);
        }
        return baseParts.join('/');
    }

    // ──────────────────────────── Reset ──────────────────────────────────────

    private reset(): void {
        Object.values(this.images).forEach(url => { try { URL.revokeObjectURL(url); } catch (_) {} });
        if (this.layoutParser) this.layoutParser.clearCache();
        this.zip = null;
        this.themeExtractor = null;
        this.backgroundExtractor = null;
        this.shapeParser = null;
        this.textExtractor = null;
        this.layoutParser = null;
        this.tableParser = null;
        this.chartParser = null;
        this._chartDataCache = new Map();
        this.slides = [];
        this.theme = null;
        this.images = {};
        this.mediaMimeTypes = {};
        this.presentation = null;
        this.slideRelationships = new Map();
    }

    // ──────────────────────────── Image Loading ───────────────────────────────

    private async loadImages(): Promise<void> {
        const mediaFolder = this.zip!.folder('ppt/media');
        if (!mediaFolder) return;

        const VIDEO_EXTENSIONS: Record<string, string> = {
            mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm',
            ogg: 'video/ogg', ogv: 'video/ogg', mov: 'video/quicktime', avi: 'video/x-msvideo'
        };
        const AUDIO_EXTENSIONS: Record<string, string> = {
            mp3: 'audio/mpeg', wav: 'audio/wav', ogg: 'audio/ogg', m4a: 'audio/mp4', wma: 'audio/x-ms-wma'
        };

        const createEmfPlaceholder = (label: string): string => {
            const safeLabel = (label || 'EMF image').replace(/</g, '&lt;').replace(/>/g, '&gt;');
            const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200" viewBox="0 0 400 200" role="img" aria-label="${safeLabel} unsupported"><rect width="400" height="200" fill="#f3f4f6" stroke="#d1d5db"/><text x="200" y="80" text-anchor="middle" font-family="Arial, sans-serif" font-size="18" fill="#4b5563">EMF not rendered</text><text x="200" y="120" text-anchor="middle" font-family="Arial, sans-serif" font-size="14" fill="#6b7280">Converter unavailable</text></svg>`;
            const blob = new Blob([svg], { type: 'image/svg+xml' });
            return URL.createObjectURL(blob);
        };

        const emfConverter = new EMFConverter();

        const convertEmfBlobToSvgUrl = async (blob: Blob, label: string | null = null): Promise<string> => {
            try {
                const url = await emfConverter.convertToObjectUrl(blob, label);
                return url ?? createEmfPlaceholder(label ?? 'EMF image');
            } catch (e) {
                console.warn('EMF to SVG conversion failed, using placeholder', e);
                return createEmfPlaceholder(label ?? 'EMF image');
            }
        };

        const files = Object.keys((mediaFolder as unknown as { files: Record<string, { dir: boolean; name: string; async(type: string): Promise<unknown> }> }).files);
        for (const filePath of files) {
            const fileEntry = (mediaFolder as unknown as { files: Record<string, { dir: boolean; name: string; async(type: 'blob'): Promise<Blob>; async(type: 'arraybuffer'): Promise<ArrayBuffer> }> }).files[filePath];
            if (!fileEntry || fileEntry.dir) continue;
            try {
                const blob = await fileEntry.async('blob');
                const fileName = fileEntry.name.split('/').pop() ?? '';
                const ext = (fileName.split('.').pop() ?? '').toLowerCase();

                if (ext === 'emf' || ext === 'wmf') {
                    this.images[fileName] = await convertEmfBlobToSvgUrl(blob, fileName);
                } else if (VIDEO_EXTENSIONS[ext]) {
                    const ab = await fileEntry.async('arraybuffer');
                    const typedBlob = new Blob([ab], { type: VIDEO_EXTENSIONS[ext] });
                    this.images[fileName] = URL.createObjectURL(typedBlob);
                    this.mediaMimeTypes[fileName] = VIDEO_EXTENSIONS[ext];
                } else if (AUDIO_EXTENSIONS[ext]) {
                    const ab = await fileEntry.async('arraybuffer');
                    const typedBlob = new Blob([ab], { type: AUDIO_EXTENSIONS[ext] });
                    this.images[fileName] = URL.createObjectURL(typedBlob);
                    this.mediaMimeTypes[fileName] = AUDIO_EXTENSIONS[ext];
                } else {
                    this.images[fileName] = URL.createObjectURL(blob);
                    if (ext === 'gif') this.mediaMimeTypes[fileName] = 'image/gif';
                }
            } catch (error) {
                console.warn(`Failed to load image: ${filePath}`, error);
            }
        }
    }

    // ──────────────────────────── Table Styles ────────────────────────────────

    private async loadTableStyles(): Promise<void> {
        if (!this.zip || !this.tableParser) return;
        try {
            const entry = this.zip.file('ppt/tableStyles.xml');
            if (!entry) return;
            const xml = await entry.async('string');
            this.tableParser.setTableStyles(xml, this.xmlParser);
        } catch (e) {
            console.warn('Unable to load tableStyles.xml', e);
        }
    }

    // ──────────────────────────── Presentation ────────────────────────────────

    private async parsePresentation(): Promise<void> {
        try {
            const presFile = await this.zip!.file('ppt/presentation.xml')!.async('string');
            const doc = this.xmlParser.parseFromString(presFile, 'text/xml');

            const sldSz = doc.getElementsByTagName('p:sldSz')[0];
            let slideSize: SlideSize | null = null;
            if (sldSz) {
                const cx = parseInt(sldSz.getAttribute('cx') ?? '0', 10);
                const cy = parseInt(sldSz.getAttribute('cy') ?? '0', 10);
                if (cx > 0 && cy > 0) {
                    slideSize = { cx, cy, ratio: cx / cy, invRatio: cy / cx };
                    PPTXParser.SLIDE_WIDTH_EMU = cx;
                    PPTXParser.SLIDE_HEIGHT_EMU = cy;
                    ShapeParser.SLIDE_WIDTH_EMU = cx;
                    ShapeParser.SLIDE_HEIGHT_EMU = cy;
                    LayoutParser.SLIDE_WIDTH_EMU = cx;
                    LayoutParser.SLIDE_HEIGHT_EMU = cy;
                    LayoutShapeParser.SLIDE_WIDTH_EMU = cx;
                    LayoutShapeParser.SLIDE_HEIGHT_EMU = cy;
                }
            }

            const sldIdLst = doc.getElementsByTagName('p:sldIdLst')[0];
            const slideIds: SlideIdEntry[] = sldIdLst
                ? Array.from(sldIdLst.getElementsByTagName('p:sldId')).map(el => ({
                id: el.getAttribute('id'),
                rId: el.getAttribute('r:id')
                }))
                : [];

            const headerFooter = this.parseHeaderFooterSettings(doc, this.getTodayText());

            const presRels = await this.zip!.file('ppt/_rels/presentation.xml.rels')!.async('string');
            const relsDoc = this.xmlParser.parseFromString(presRels, 'text/xml');
            this.slideRelationships = new Map();
            Array.from(relsDoc.getElementsByTagName('Relationship')).forEach(rel => {
                this.slideRelationships.set(rel.getAttribute('Id') ?? '', rel.getAttribute('Target') ?? '');
            });

            this.presentation = { slideCount: slideIds.length, slideIds, slideSize, headerFooter };
        } catch (error) {
            console.error('Error parsing presentation structure:', error);
            throw error;
        }
    }

    private getTodayText(): string {
        try {
            const now = new Date();
            return new Intl.DateTimeFormat(undefined, {
                year: 'numeric', month: 'short', day: 'numeric',
            }).format(now);
        } catch {
            return new Date().toLocaleDateString();
        }
    }

    private parseBoolAttr(hf: Element | undefined, names: string[], fallback: boolean): boolean {
        if (!hf) return fallback;
        for (const name of names) {
            const raw = hf.getAttribute(name);
            if (raw == null) continue;
            const v = raw.toLowerCase();
            if (v === '1' || v === 'true' || v === 'on') return true;
            if (v === '0' || v === 'false' || v === 'off') return false;
        }
        return fallback;
    }

    private parseHeaderFooterSettings(
        doc: Document,
        defaultDateText: string,
        base?: HeaderFooterSettings | null,
    ): HeaderFooterSettings {
        const hf = doc.getElementsByTagName('p:hf')[0] ?? undefined;
        const fallback: HeaderFooterSettings = base
            ? { ...base }
            : {
                showSlideNumber: true,
                showFooter: true,
                showDate: true,
                footerText: '',
                dateText: defaultDateText,
            };

        return {
            showSlideNumber: this.parseBoolAttr(hf, ['sldNum', 'showSlideNumber', 'showSldNum'], fallback.showSlideNumber),
            showFooter: this.parseBoolAttr(hf, ['ftr', 'showFooter'], fallback.showFooter),
            showDate: this.parseBoolAttr(hf, ['dt', 'showDate'], fallback.showDate),
            footerText: fallback.footerText,
            dateText: fallback.dateText || defaultDateText,
        };
    }

    private async parseHeaderFooterFromPart(
        partPath: string | null,
        base: HeaderFooterSettings,
        defaultDateText: string,
    ): Promise<HeaderFooterSettings> {
        if (!partPath) return { ...base };
        try {
            const xml = await this.zip?.file(partPath)?.async('string');
            if (!xml) return { ...base };
            const doc = this.xmlParser.parseFromString(xml, 'text/xml');
            return this.parseHeaderFooterSettings(doc, defaultDateText, base);
        } catch {
            return { ...base };
        }
    }

    private textFromRuns(paragraphs: TextContent['paragraphs'] | null | undefined): string {
        if (!paragraphs || paragraphs.length === 0) return '';
        const first = paragraphs[0] ?? [];
        return first.map(r => r.text ?? '').join('').trim();
    }

    private makeTextContent(text: string): TextContent {
        return {
            paragraphs: [[{
                text,
                fontSize: 12,
                color: '#111827',
            }]],
        };
    }

    private applyHeaderFooterToShapes(
        shapes: AnyShape[],
        headerFooter: HeaderFooterSettings,
        slideNumber: number | null,
    ): void {
        if (!Array.isArray(shapes) || shapes.length === 0) return;

        for (const shape of shapes) {
            const s = shape as ShapeBase;
            if (!s?.isPlaceholder) continue;
            const pType = (s.placeholderType ?? '').toLowerCase();

            if (pType === 'sldnum') {
                if (headerFooter.showSlideNumber) {
                    s.text = this.makeTextContent(String(slideNumber ?? ''));
                } else {
                    s.text = null;
                }
                continue;
            }

            if (pType === 'ftr' || pType === 'footer') {
                if (!headerFooter.showFooter) {
                    s.text = null;
                } else if (!s.text && headerFooter.footerText.trim()) {
                    // Keep authored placeholder styling when text already exists.
                    s.text = this.makeTextContent(headerFooter.footerText);
                }
                continue;
            }

            if (pType === 'dt') {
                if (!headerFooter.showDate) {
                    s.text = null;
                } else if (!s.text) {
                    const dateText = (headerFooter.dateText || this.getTodayText()).trim();
                    s.text = this.makeTextContent(dateText);
                }
            }
        }
    }

    // ──────────────────────────── Theme ──────────────────────────────────────

    private async parseTheme(): Promise<void> {
        const initExtractors = (themeExtractor: ThemeExtractor) => {
            this.backgroundExtractor = new BackgroundExtractor(themeExtractor, this.images);
            this.shapeParser = new ShapeParser(this.backgroundExtractor, this.images, themeExtractor);
            this.textExtractor = new TextExtractor(themeExtractor, this.backgroundExtractor);
            this.tableParser = new TableParser(this.backgroundExtractor, themeExtractor, this.shapeParser);
            this.chartParser = new ChartParser(this.backgroundExtractor, themeExtractor);
            this.layoutParser = new LayoutParser(this.zip!, this.xmlParser, this.backgroundExtractor, themeExtractor, this.images);
        };

        try {
            const themeFileEntry = this.zip!.file('ppt/theme/theme1.xml');
            if (!themeFileEntry) throw new Error('Theme file not found');

            const themeFile = await themeFileEntry.async('string');
            const doc = this.xmlParser.parseFromString(themeFile, 'text/xml');

            this.themeExtractor = new ThemeExtractor();

            try {
                const themeRelsXml = await this.zip!.file('ppt/theme/_rels/theme1.xml.rels')?.async('string');
                const themeRels = XMLUtils.parseRelationships(themeRelsXml ?? '');
                this.themeExtractor.setThemeRelationships(themeRels);
            } catch (_) {
                this.themeExtractor.setThemeRelationships([]);
            }

            this.theme = await this.themeExtractor.extract(doc);
            initExtractors(this.themeExtractor);
            await this.loadTableStyles();
        } catch (error) {
            console.error('Error parsing theme:', error);
            this.themeExtractor = new ThemeExtractor();
            this.themeExtractor.setThemeRelationships([]);
            this.theme = await this.themeExtractor.extract(null);
            initExtractors(this.themeExtractor);
            await this.loadTableStyles();
        }
    }

    // ──────────────────────────── Slides ─────────────────────────────────────

    private async parseSlides(): Promise<void> {
        if (!this.presentation?.slideIds) throw new Error('Presentation not initialized');

        for (let index = 0; index < this.presentation.slideIds.length; index++) {
            const slideInfo = this.presentation.slideIds[index];
            const slidePath = this.slideRelationships.get(slideInfo.rId ?? '');
            if (!slidePath) continue;
            const slide = await this.parseSlide(`ppt/${slidePath}`, index + 1);
            if (slide) this.slides.push(slide);
        }
    }

    private async parseSlide(slidePath: string, slideNumber: number | null = null): Promise<ParsedSlide | null> {
        try {
            const slideFile = await this.zip!.file(slidePath)!.async('string');
            const doc = this.xmlParser.parseFromString(slideFile, 'text/xml');
            const todayText = this.getTodayText();
            const defaultHf = this.presentation?.headerFooter ?? null;
            let headerFooter = this.parseHeaderFooterSettings(doc, todayText, defaultHf);

            const slideRelsPath = slidePath
                .replace('ppt/slides/', 'ppt/slides/_rels/')
                .replace('.xml', '.xml.rels');

            let slideRels: Element[] = [];
            let layoutPath: string | null = null;

            try {
                const slideRelsFile = await this.zip!.file(slideRelsPath)!.async('string');
                const relsDoc = this.xmlParser.parseFromString(slideRelsFile, 'text/xml');
                slideRels = Array.from(relsDoc.getElementsByTagName('Relationship'));
                const layoutRel = slideRels.find(r => (r.getAttribute('Type') ?? '').includes('slideLayout'));
                if (layoutRel) {
                    layoutPath = PPTXParser.resolveTarget(slidePath, layoutRel.getAttribute('Target') ?? '');
                }
            } catch (_) {}

            // Parse speaker notes from the linked notesSlide (if any)
            let speakerNotes: string | null = null;
            try {
                const notesRel = slideRels.find(r => (r.getAttribute('Type') ?? '').includes('notesSlide'));
                if (notesRel) {
                    const notesTarget = notesRel.getAttribute('Target') ?? '';
                    const notesPath = PPTXParser.resolveTarget(slidePath, notesTarget);
                    if (notesPath) {
                        const notesFile = await this.zip!.file(notesPath)?.async('string');
                        if (notesFile) {
                            const notesDoc = this.xmlParser.parseFromString(notesFile, 'text/xml');
                            speakerNotes = new NotesParser().parse(notesDoc);
                        }
                    }
                }
            } catch (_) {}

            let masterPath: string | null = null;
            if (this.layoutParser && layoutPath) {
                const layoutInfo = await this.layoutParser.parseLayout(layoutPath);
                masterPath = (layoutInfo as { masterPath?: string | null }).masterPath ?? null;
                if (masterPath) await this.layoutParser.parseMaster(masterPath);
            }

            // Apply p:hf overrides in the normal inheritance order:
            // presentation -> master -> layout -> slide
            headerFooter = await this.parseHeaderFooterFromPart(masterPath, headerFooter, todayText);
            headerFooter = await this.parseHeaderFooterFromPart(layoutPath, headerFooter, todayText);
            headerFooter = this.parseHeaderFooterSettings(doc, todayText, headerFooter);

            const slideShapes: AnyShape[] = [];
            const textDefaultsProvider: TextDefaultsProvider = (placeholderType, level, placeholderIdx = null) => {
                if (!this.layoutParser) return null;
                return this.layoutParser.getTextDefaults(masterPath ?? '', placeholderType, level, layoutPath, placeholderIdx);
            };

            const masterClrMap = await this.getClrMapForPart(masterPath);
            const layoutClrMap = await this.getClrMapForPart(layoutPath);
            const slideClrMap = this.themeExtractor?.parseClrMap(doc) ?? {};

            this.themeExtractor?.pushClrMap(masterClrMap);
            this.themeExtractor?.pushClrMap(layoutClrMap);
            this.themeExtractor?.pushClrMap(slideClrMap);

            let background: import('../types').Background | null = null;
            try {
                background = this.backgroundExtractor!.extract(doc, slideRels);
                if (!background && layoutPath) background = await this.parseLayoutBackground(layoutPath);
                if (!background) background = await this.parseMasterBackground(layoutPath);

                const spTree = doc.getElementsByTagName('p:cSld')[0]?.getElementsByTagName('p:spTree')[0];
                if (spTree) {
                    const shapeElements = Array.from(spTree.children).filter(el =>
                        el.tagName === 'p:sp' || el.tagName === 'p:pic' || el.tagName === 'p:grpSp' ||
                        el.tagName === 'p:cxnSp' || el.tagName === 'p:graphicFrame' || el.tagName === 'mc:AlternateContent'
                    );

                    for (let i = 0; i < shapeElements.length; i++) {
                        const shapeEl = shapeElements[i];
                        const result = this.parseShape(shapeEl, slideRels, textDefaultsProvider, slideNumber, slidePath, background);
                        if (result) {
                            if (Array.isArray(result)) {
                                for (let k = 0; k < result.length; k++) {
                                    const s = result[k] as AnyShape & { _treeOrder?: number };
                                    if (typeof s._treeOrder !== 'number') s._treeOrder = i + k / 1000;
                                    slideShapes.push(s);
                                }
                            } else {
                                const s = result as AnyShape & { _treeOrder?: number };
                                if (typeof s._treeOrder !== 'number') s._treeOrder = i;
                                slideShapes.push(s);
                            }
                        }
                    }
                }
            } finally {
                this.themeExtractor?.popClrMap();
                this.themeExtractor?.popClrMap();
                this.themeExtractor?.popClrMap();
            }

            if (slideShapes.length > 0) {
                await this.attachChartData(slideShapes);
                await this.attachDiagramData(slideShapes, slideRels, slidePath);
            }

            let mergedShapes = slideShapes;
            let textStyles: unknown = null;

            if (this.layoutParser && layoutPath) {
                const mergeResult = await this.layoutParser.getMergedShapes(layoutPath, slideShapes as unknown as import('./layout/layout-shape-parser').LayoutShape[]);
                mergedShapes = (mergeResult as { shapes: AnyShape[] }).shapes;
                textStyles = (mergeResult as { textStyles?: unknown }).textStyles ?? null;
                masterPath = masterPath ?? (mergeResult as { masterPath?: string | null }).masterPath ?? null;
            }

            // Pull default footer/date text from existing placeholders when available.
            for (const shape of mergedShapes) {
                const s = shape as ShapeBase;
                if (!s?.isPlaceholder || !s.text) continue;
                const pType = (s.placeholderType ?? '').toLowerCase();
                if ((pType === 'ftr' || pType === 'footer') && !headerFooter.footerText) {
                    const t = this.textFromRuns((s.text as TextContent).paragraphs);
                    if (t) headerFooter.footerText = t;
                }
                if (pType === 'dt' && !headerFooter.dateText) {
                    const t = this.textFromRuns((s.text as TextContent).paragraphs);
                    if (t) headerFooter.dateText = t;
                }
            }

            if (!headerFooter.showFooter && headerFooter.footerText.trim()) {
                headerFooter.showFooter = true;
            }

            this.applyHeaderFooterToShapes(mergedShapes, headerFooter, slideNumber);

            if (mergedShapes && mergedShapes.length > 0) {
                await this.attachChartData(mergedShapes);
                this.resolveConnectorEndpoints(mergedShapes);
            }

            const transitionParser = new TransitionParser();
            const animationParser = new AnimationParser();

            return {
                background,
                shapes: mergedShapes,
                layoutPath,
                textStyles,
                masterPath,
                slideSize: this.presentation?.slideSize ?? null,
                sourceSlidePath: slidePath,
                sourceSlideRelsPath: slideRelsPath,
                transition: transitionParser.parse(doc),
                animations: animationParser.parse(doc),
                speakerNotes,
                headerFooter,
            };
        } catch (error) {
            console.error(`Error parsing slide ${slidePath}:`, error);
            return null;
        }
    }

    // ──────────────────────────── Diagram / SmartArt ─────────────────────────

    private async attachDiagramData(shapes: AnyShape[], slideRels: Element[], basePath: string): Promise<void> {
        const tasks: Promise<void>[] = [];

        for (const shape of shapes) {
            if (shape.type !== 'diagram') continue;
            const ds = shape as DiagramShape & { _diagramRelIds?: { dm: string; lo: string } };
            if (!ds._diagramRelIds) continue;

            tasks.push((async () => {
                try {
                    const { dm, lo } = ds._diagramRelIds!;
                    const parser = new SmartArtParser();

                    // Resolve & parse the data model (node text + connections)
                    const dmRel = slideRels.find(r => r.getAttribute('Id') === dm);
                    if (!dmRel) return;
                    const dmPath = PPTXParser.resolveTarget(basePath, dmRel.getAttribute('Target') ?? '');
                    if (!dmPath) return;
                    const dmFile = await this.zip!.file(dmPath)?.async('string');
                    if (!dmFile) return;
                    const dmDoc = this.xmlParser.parseFromString(dmFile, 'text/xml');
                    ds.nodes = parser.parseDataModel(dmDoc);

                    // Resolve & parse the layout (to determine diagram type)
                    if (lo) {
                        const loRel = slideRels.find(r => r.getAttribute('Id') === lo);
                        if (loRel) {
                            const loPath = PPTXParser.resolveTarget(basePath, loRel.getAttribute('Target') ?? '');
                            if (loPath) {
                                const loFile = await this.zip!.file(loPath)?.async('string');
                                if (loFile) {
                                    const loDoc = this.xmlParser.parseFromString(loFile, 'text/xml');
                                    ds.diagramType = parser.detectLayoutType(loDoc);
                                }
                            }
                        }
                    }

                    delete ds._diagramRelIds;
                } catch (err) {
                    console.warn('Failed to parse SmartArt diagram:', err);
                }
            })());
        }

        await Promise.all(tasks);
    }

    // ──────────────────────────── Chart Data ─────────────────────────────────

    private async attachChartData(shapes: AnyShape[]): Promise<void> {
        if (!this.chartParser || !shapes.length) return;
        const tasks: Promise<void>[] = [];
        for (const shape of shapes) {
            const chart = shape as { type: string; chartTarget?: string | null; chartData?: unknown };
            if (!shape || chart.type !== 'chart' || !chart.chartTarget || chart.chartData) continue;

            const cacheKey = chart.chartTarget;
            if (!this._chartDataCache.has(cacheKey)) {
                const loader = this.chartParser.parseChart(this.zip!, cacheKey).catch(err => {
                    console.warn(`Failed to parse chart ${cacheKey}:`, err);
                    return null;
                });
                this._chartDataCache.set(cacheKey, loader);
            }
            const promise = this._chartDataCache.get(cacheKey)!.then(data => {
                if (data) chart.chartData = data;
            });
            tasks.push(promise);
        }
        if (tasks.length > 0) await Promise.all(tasks);
    }

    // ──────────────────────────── Connector Resolution ───────────────────────

    private resolveConnectorEndpoints(shapes: AnyShape[]): void {
        if (!shapes.length) return;
        const byId = new Map<number, AnyShape>();
        for (const s of shapes) {
            if (s && typeof s.shapeId === 'number' && s.type !== 'line') byId.set(s.shapeId, s);
        }

        const anchorFor = (shape: AnyShape, idx: number): { x: number; y: number } | null => {
            const x = shape.x ?? 0;
            const y = shape.y ?? 0;
            const w = shape.width ?? 0;
            const h = shape.height ?? 0;
            switch (idx) {
                case 0: return { x: x + w * 0.5, y };
                case 1: return { x: x + w, y: y + h * 0.5 };
                case 2: return { x: x + w * 0.5, y: y + h };
                case 3: return { x, y: y + h * 0.5 };
                default: return { x: x + w * 0.5, y: y + h * 0.5 };
            }
        };

        for (const shape of shapes) {
            if (!shape || shape.type !== 'line') continue;
            const line = shape as AnyShapeWithCxn;
            const startShape = line.startCxn ? byId.get(line.startCxn.shapeId) : null;
            const endShape = line.endCxn ? byId.get(line.endCxn.shapeId) : null;
            const start = startShape ? anchorFor(startShape, line.startCxn!.idx) : null;
            const end = endShape ? anchorFor(endShape, line.endCxn!.idx) : null;
            if (!start && !end) continue;

            const startPt = start ?? { x: line.x ?? 0, y: line.y ?? 0 };
            const endPt = end ?? { x: (line.x ?? 0) + (line.width ?? 0), y: (line.y ?? 0) + (line.height ?? 0) };

            const minX = Math.min(startPt.x, endPt.x);
            const minY = Math.min(startPt.y, endPt.y);
            const maxX = Math.max(startPt.x, endPt.x);
            const maxY = Math.max(startPt.y, endPt.y);
            const w = Math.max(0.1, maxX - minX);
            const h = Math.max(0.1, maxY - minY);

            line.x = minX;
            line.y = minY;
            line.width = w;
            line.height = h;
            (line as LineShape).linePoints = {
                x1: ((startPt.x - minX) / w) * 100,
                y1: ((startPt.y - minY) / h) * 100,
                x2: ((endPt.x - minX) / w) * 100,
                y2: ((endPt.y - minY) / h) * 100
            };
            delete line.flipH;
            delete line.flipV;
        }
    }

    // ──────────────────────────── Background Helpers ─────────────────────────

    private async parseLayoutBackground(layoutPath: string): Promise<import('../types').Background | null> {
        try {
            const layoutFileEntry = this.zip!.file(layoutPath);
            if (!layoutFileEntry) return null;
            const layoutFile = await layoutFileEntry.async('string');
            const doc = this.xmlParser.parseFromString(layoutFile, 'text/xml');
            const clrMap = this.themeExtractor?.parseClrMap(doc) ?? {};

            const layoutRelsPath = layoutPath
                .replace('ppt/slideLayouts/', 'ppt/slideLayouts/_rels/')
                .replace('.xml', '.xml.rels');
            let layoutRels: Element[] = [];
            try {
                const relsFileEntry = this.zip!.file(layoutRelsPath);
                if (relsFileEntry) {
                    const relsFile = await relsFileEntry.async('string');
                    const relsDoc = this.xmlParser.parseFromString(relsFile, 'text/xml');
                    layoutRels = Array.from(relsDoc.getElementsByTagName('Relationship'));
                }
            } catch (_) {}

            this.themeExtractor?.pushClrMap(clrMap);
            try {
                return this.backgroundExtractor!.extract(doc, layoutRels);
            } finally {
                this.themeExtractor?.popClrMap();
            }
        } catch (_) {
            return null;
        }
    }

    private async parseMasterBackground(layoutPath: string | null): Promise<import('../types').Background | null> {
        try {
            let masterPath = 'ppt/slideMasters/slideMaster1.xml';
            if (layoutPath) {
                const layoutRelsPath = layoutPath
                    .replace('ppt/slideLayouts/', 'ppt/slideLayouts/_rels/')
                    .replace('.xml', '.xml.rels');
                try {
                    const relsFileEntry = this.zip!.file(layoutRelsPath);
                    if (relsFileEntry) {
                        const relsFile = await relsFileEntry.async('string');
                        const relsDoc = this.xmlParser.parseFromString(relsFile, 'text/xml');
                        const masterRel = Array.from(relsDoc.getElementsByTagName('Relationship')).find(r =>
                            (r.getAttribute('Type') ?? '').includes('slideMaster')
                        );
                        if (masterRel) {
                            masterPath = ('ppt/slideLayouts/' + (masterRel.getAttribute('Target') ?? '')).replace(/[^/]+\/\.\.\//g, '');
                        }
                    }
                } catch (_) {}
            }

            const masterFileEntry = this.zip!.file(masterPath);
            if (!masterFileEntry) return null;
            const masterFile = await masterFileEntry.async('string');
            const doc = this.xmlParser.parseFromString(masterFile, 'text/xml');
            const clrMap = this.themeExtractor?.parseClrMap(doc) ?? {};

            const masterRelsPath = masterPath
                .replace('ppt/slideMasters/', 'ppt/slideMasters/_rels/')
                .replace('.xml', '.xml.rels');
            let masterRels: Element[] = [];
            try {
                const relsFileEntry = this.zip!.file(masterRelsPath);
                if (relsFileEntry) {
                    const relsFile = await relsFileEntry.async('string');
                    const relsDoc = this.xmlParser.parseFromString(relsFile, 'text/xml');
                    masterRels = Array.from(relsDoc.getElementsByTagName('Relationship'));
                }
            } catch (_) {}

            this.themeExtractor?.pushClrMap(clrMap);
            try {
                return this.backgroundExtractor!.extract(doc, masterRels);
            } finally {
                this.themeExtractor?.popClrMap();
            }
        } catch (_) {
            return null;
        }
    }

    // ──────────────────────────── Shape Dispatch ─────────────────────────────

    private parseShape(
        shapeEl: Element,
        slideRels: Element[],
        textDefaultsProvider: TextDefaultsProvider | null = null,
        slideNumber: number | null = null,
        basePath: string | null = null,
        slideBackground: import('../types').Background | null = null,
    ): AnyShape | AnyShape[] | null {
        const tagName = shapeEl.tagName;

        if (tagName === 'p:sp') {
            return this.shapeParser!.parseShape(shapeEl, slideRels, textDefaultsProvider, slideNumber, slideBackground);
        } else if (tagName === 'p:pic') {
            return this.parsePicture(shapeEl, slideRels);
        } else if (tagName === 'p:cxnSp') {
            return this.parseConnectionShape(shapeEl, slideRels);
        } else if (tagName === 'p:grpSp') {
            return this.parseGroupShape(shapeEl, slideRels, textDefaultsProvider, slideNumber, basePath, slideBackground);
        } else if (tagName === 'p:graphicFrame') {
            return this.parseGraphicFrame(shapeEl, slideRels, textDefaultsProvider, basePath);
        } else if (tagName === 'mc:AlternateContent') {
            return this.parseAlternateContent(shapeEl, slideRels, textDefaultsProvider, slideNumber, basePath, slideBackground);
        }
        return null;
    }

    // ──────────────────────────── Graphic Frame ──────────────────────────────

    private parseGraphicFrame(
        graphicFrame: Element,
        slideRels: Element[],
        textDefaultsProvider: TextDefaultsProvider | null = null,
        basePath: string | null = null
    ): AnyShape | null {
        const hasTable = graphicFrame.getElementsByTagName('a:tbl')[0];
        if (hasTable && this.tableParser) {
            return this.tableParser.parseTable(graphicFrame, slideRels, textDefaultsProvider);
        }

        const graphicData = graphicFrame.getElementsByTagName('a:graphicData')[0];
        // ── SmartArt diagram ──────────────────────────────────────────────
        const dgmRelIds = graphicData?.getElementsByTagName('dgm:relIds')[0];
        if (dgmRelIds) {
            const dmRelId = dgmRelIds.getAttribute('r:dm') ?? dgmRelIds.getAttribute('dm') ?? '';
            const loRelId = dgmRelIds.getAttribute('r:lo') ?? dgmRelIds.getAttribute('lo') ?? '';

            let x = 0, y = 0, width = 60, height = 40;
            const xfrm = graphicFrame.getElementsByTagName('p:xfrm')[0] ?? graphicFrame.getElementsByTagName('a:xfrm')[0];
            if (xfrm) {
                const off = xfrm.getElementsByTagName('a:off')[0];
                const ext = xfrm.getElementsByTagName('a:ext')[0];
                if (off) {
                    x = (parseInt(off.getAttribute('x') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    y = (parseInt(off.getAttribute('y') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                }
                if (ext) {
                    width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                }
            }

            const stub: DiagramShape = {
                type: 'diagram',
                x, y, width, height,
                xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
                diagramType: 'list',
                nodes: [],
                layer: 'slide',
                _diagramRelIds: { dm: dmRelId, lo: loRelId },
            };
            return stub as unknown as AnyShape;
        }

        const chartEl = graphicData?.getElementsByTagName('c:chart')[0];
        if (chartEl) {
            const relId = chartEl.getAttribute('r:id');
            let chartTarget: string | null = null;
            if (relId && Array.isArray(slideRels)) {
                const rel = slideRels.find(r => r.getAttribute('Id') === relId);
                if (rel) {
                    const base = basePath ?? 'ppt/slides/slide1.xml';
                    chartTarget = PPTXParser.resolveTarget(base, rel.getAttribute('Target') ?? '') ?? rel.getAttribute('Target');
                }
            }

            let x = 0, y = 0, width = 50, height = 30;
            const xfrm = graphicFrame.getElementsByTagName('p:xfrm')[0] ?? graphicFrame.getElementsByTagName('a:xfrm')[0];
            if (xfrm) {
                const off = xfrm.getElementsByTagName('a:off')[0];
                const ext = xfrm.getElementsByTagName('a:ext')[0];
                if (off) {
                    x = (parseInt(off.getAttribute('x') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    y = (parseInt(off.getAttribute('y') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                }
                if (ext) {
                    width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                }
            }

            const name = graphicFrame.getElementsByTagName('p:cNvPr')[0]?.getAttribute('name') ?? 'Chart';
            return { type: 'chart', x, y, width, height, chartRelId: relId ?? null, chartTarget, name, layer: 'slide' } as AnyShape;
        }

        return null;
    }

    // ──────────────────────────── Connection Shape ────────────────────────────

    private parseConnectionShape(cxnSp: Element, slideRels: Element[]): AnyShape | null {
        const cNvPr = cxnSp.getElementsByTagName('p:cNvPr')[0];
        if (cNvPr?.getAttribute('hidden') === '1') return null;
        const shapeIdAttr = cNvPr?.getAttribute('id');
        const cNvCxnSpPr = cxnSp.getElementsByTagName('p:cNvCxnSpPr')[0];
        const stCxn = cNvCxnSpPr?.getElementsByTagName('a:stCxn')[0];
        const endCxn = cNvCxnSpPr?.getElementsByTagName('a:endCxn')[0];

        const shape: AnyShapeWithCxn = {
            type: 'line', x: 0, y: 0, width: 0, height: 0,
            fill: 'none' as unknown as import('../types').ShapeFill,
            stroke: null, strokeWidth: 1, rotation: 0,
            shapeId: shapeIdAttr ? parseInt(shapeIdAttr, 10) : undefined,
            startCxn: stCxn ? {
                shapeId: parseInt(stCxn.getAttribute('id') ?? '-1', 10),
                idx: parseInt(stCxn.getAttribute('idx') ?? '-1', 10)
            } : null,
            endCxn: endCxn ? {
                shapeId: parseInt(endCxn.getAttribute('id') ?? '-1', 10),
                idx: parseInt(endCxn.getAttribute('idx') ?? '-1', 10)
            } : null
        };

        const spPr = cxnSp.getElementsByTagName('p:spPr')[0];
        if (!spPr) return null;

        const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
        if (xfrm) {
            const off = xfrm.getElementsByTagName('a:off')[0];
            const ext = xfrm.getElementsByTagName('a:ext')[0];
            if (off) {
                shape.x = (parseInt(off.getAttribute('x') ?? '0') / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                shape.y = (parseInt(off.getAttribute('y') ?? '0') / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
            }
            if (ext) {
                shape.width = (parseInt(ext.getAttribute('cx') ?? '0') / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                shape.height = (parseInt(ext.getAttribute('cy') ?? '0') / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
            }
            const rot = xfrm.getAttribute('rot');
            if (rot) shape.rotation = parseInt(rot) / 60000;
            if (xfrm.getAttribute('flipH') === '1') shape.flipH = true;
            if (xfrm.getAttribute('flipV') === '1') shape.flipV = true;
        }

        const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
        if (prstGeom) shape.type = prstGeom.getAttribute('prst') ?? 'line';

        const ln = spPr.getElementsByTagName('a:ln')[0];
        if (ln) {
            const w = ln.getAttribute('w');
            if (w) shape.strokeWidth = parseInt(w) / 914400 * 96;

            const lnSolidFill = ln.getElementsByTagName('a:solidFill')[0];
            if (lnSolidFill) shape.stroke = this.backgroundExtractor!.extractColor(lnSolidFill);
            const prstDash = ln.getElementsByTagName('a:prstDash')[0];
            if (prstDash) shape.strokeDash = (prstDash.getAttribute('val') ?? 'solid') as ShapeBase['strokeDash'];

            const headEnd = ln.getElementsByTagName('a:headEnd')[0];
            if (headEnd && headEnd.getAttribute('type') && headEnd.getAttribute('type') !== 'none') {
                (shape as unknown as Record<string, unknown>)['arrowHead'] = headEnd.getAttribute('type');
            }
            const tailEnd = ln.getElementsByTagName('a:tailEnd')[0];
            if (tailEnd && tailEnd.getAttribute('type') && tailEnd.getAttribute('type') !== 'none') {
                (shape as unknown as Record<string, unknown>)['arrowTail'] = tailEnd.getAttribute('type');
            }
        }

        if (!shape.stroke) {
            const pStyle = cxnSp.getElementsByTagName('p:style')[0];
            if (pStyle) {
                const lnRef = pStyle.getElementsByTagName('a:lnRef')[0];
                if (lnRef) {
                    const refColor = this.backgroundExtractor!.extractColor(lnRef);
                    if (refColor) {
                        shape.stroke = refColor;
                    } else {
                        const lnIdx = parseInt(lnRef.getAttribute('idx') ?? '0', 10);
                        if (lnIdx > 0 && lnIdx <= 6 && this.themeExtractor) {
                            const accentColor = this.themeExtractor.getAccentColor(lnIdx);
                            if (accentColor) shape.stroke = accentColor;
                        }
                    }
                }
            }
        }
        if (!shape.stroke) {
            shape.stroke = this.themeExtractor ? this.themeExtractor.getDefaultTextColor() : '#000000';
        }

        return shape as unknown as AnyShape;
    }

    // ──────────────────────────── Group Shape ────────────────────────────────

    private parseGroupShape(
        grpSp: Element,
        slideRels: Element[],
        textDefaultsProvider: TextDefaultsProvider | null = null,
        slideNumber: number | null = null,
        basePath: string | null = null,
        slideBackground: import('../types').Background | null = null,
    ): AnyShape[] {
        const shapes: AnyShape[] = [];
        const grpSpPr = grpSp.getElementsByTagName('p:grpSpPr')[0];
        let groupOffsetX = 0, groupOffsetY = 0;
        let groupOffsetXEMU = 0, groupOffsetYEMU = 0;
        let groupScaleX = 1, groupScaleY = 1;
        let groupIsBackground = false;

        if (grpSpPr) {
            const xfrm = grpSpPr.getElementsByTagName('a:xfrm')[0];
            if (xfrm) {
                const off = xfrm.getElementsByTagName('a:off')[0];
                const chOff = xfrm.getElementsByTagName('a:chOff')[0];
                const ext = xfrm.getElementsByTagName('a:ext')[0];
                const chExt = xfrm.getElementsByTagName('a:chExt')[0];

                if (off && chOff) {
                    groupOffsetXEMU = parseInt(off.getAttribute('x') ?? '0') - parseInt(chOff.getAttribute('x') ?? '0');
                    groupOffsetYEMU = parseInt(off.getAttribute('y') ?? '0') - parseInt(chOff.getAttribute('y') ?? '0');
                    groupOffsetX = (groupOffsetXEMU / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    groupOffsetY = (groupOffsetYEMU / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                }

                if (off && ext) {
                    const x = (parseInt(off.getAttribute('x') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    const y = (parseInt(off.getAttribute('y') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    const width = (parseInt(ext.getAttribute('cx') ?? '0', 10) / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                    const height = (parseInt(ext.getAttribute('cy') ?? '0', 10) / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    const tolPos = 1, tolSize = 98;
                    const nearZero = (v: number) => Math.abs(v) <= tolPos;
                    groupIsBackground = nearZero(x) && nearZero(y) && width >= tolSize && height >= tolSize;
                }

                if (ext && chExt) {
                    const extCx = parseInt(ext.getAttribute('cx') ?? '1');
                    const chExtCx = parseInt(chExt.getAttribute('cx') ?? '1');
                    const extCy = parseInt(ext.getAttribute('cy') ?? '1');
                    const chExtCy = parseInt(chExt.getAttribute('cy') ?? '1');
                    if (chExtCx > 0) groupScaleX = extCx / chExtCx;
                    if (chExtCy > 0) groupScaleY = extCy / chExtCy;
                }
            }
        }

        const applyGroupTransform = (shapeData: AnyShape) => {
            shapeData.x = shapeData.x * groupScaleX + groupOffsetX;
            shapeData.y = shapeData.y * groupScaleY + groupOffsetY;
            shapeData.width = shapeData.width * groupScaleX;
            shapeData.height = shapeData.height * groupScaleY;
            if (typeof shapeData.xEMU === 'number') shapeData.xEMU = shapeData.xEMU * groupScaleX + groupOffsetXEMU;
            if (typeof shapeData.yEMU === 'number') shapeData.yEMU = shapeData.yEMU * groupScaleY + groupOffsetYEMU;
            if (typeof shapeData.cxEMU === 'number') shapeData.cxEMU = shapeData.cxEMU * groupScaleX;
            if (typeof shapeData.cyEMU === 'number') shapeData.cyEMU = shapeData.cyEMU * groupScaleY;
        };

        for (const child of grpSp.children) {
            const tagName = child.tagName;
            let shapeData: AnyShape | AnyShape[] | null = null;

            if (tagName === 'p:sp') {
                shapeData = this.shapeParser!.parseShape(child, slideRels, textDefaultsProvider, slideNumber, slideBackground);
            } else if (tagName === 'p:pic') {
                shapeData = this.parsePicture(child, slideRels);
            } else if (tagName === 'p:cxnSp') {
                shapeData = this.parseConnectionShape(child, slideRels);
            } else if (tagName === 'p:grpSp') {
                const nestedShapes = this.parseGroupShape(child, slideRels, textDefaultsProvider, slideNumber, basePath, slideBackground);
                for (const nested of nestedShapes) {
                    applyGroupTransform(nested);
                    if (groupIsBackground) (nested as AnyShape & { _groupIsBackground?: boolean })._groupIsBackground = true;
                    shapes.push(nested);
                }
                continue;
            }

            if (shapeData && !Array.isArray(shapeData)) {
                applyGroupTransform(shapeData);
                if (groupIsBackground) (shapeData as AnyShape & { _groupIsBackground?: boolean })._groupIsBackground = true;
                shapes.push(shapeData);
            }
        }

        return shapes;
    }

    // ──────────────────────────── Alternate Content ──────────────────────────

    private parseAlternateContent(
        altEl: Element,
        slideRels: Element[],
        textDefaultsProvider: TextDefaultsProvider | null,
        slideNumber: number | null,
        basePath: string | null,
        slideBackground: import('../types').Background | null = null,
    ): AnyShape | AnyShape[] | null {
        const choice = altEl.getElementsByTagName('mc:Choice')[0];
        if (choice) {
            const videoResult = this.parseVideoFromChoice(choice, slideRels);
            if (videoResult) return videoResult;
            for (const child of choice.children) {
                const result = this.parseShape(child, slideRels, textDefaultsProvider, slideNumber, basePath, slideBackground);
                if (result) return result;
            }
        }

        const fallback = altEl.getElementsByTagName('mc:Fallback')[0];
        if (fallback) {
            for (const child of fallback.children) {
                const result = this.parseShape(child, slideRels, textDefaultsProvider, slideNumber, basePath, slideBackground);
                if (result) return result;
            }
        }

        return null;
    }

    // ──────────────────────────── Video ──────────────────────────────────────

    private parseVideoFromChoice(choiceEl: Element, slideRels: Element[]): AnyShape | null {
        const videoFile = choiceEl.getElementsByTagName('a:videoFile')[0];
        const audioFile = !videoFile ? choiceEl.getElementsByTagName('a:audioFile')[0] : null;
        const mediaFile = videoFile ?? audioFile;
        if (!mediaFile) return null;

        const linkId = mediaFile.getAttribute('r:link') ?? mediaFile.getAttribute('r:embed');
        const shapeEl = choiceEl.getElementsByTagName('p:sp')[0] ?? choiceEl.getElementsByTagName('p:pic')[0];

        const video: AnyShape & { src: string | null; mimeType: string | null; poster: string | null; isAudio: boolean } = {
            type: 'video', x: 0, y: 0, width: 100, height: 100,
            src: null, mimeType: null, poster: null, isAudio: !!audioFile
        };

        if (linkId && slideRels) {
            const rel = slideRels.find(r => r.getAttribute('Id') === linkId);
            if (rel) {
                const target = rel.getAttribute('Target') ?? '';
                const targetMode = rel.getAttribute('TargetMode') ?? '';
                if (targetMode === 'External') {
                    video.src = target;
                } else {
                    const mediaName = target.split('/').pop() ?? '';
                    video.src = this.images[mediaName] ?? null;
                    video.mimeType = this.mediaMimeTypes[mediaName] ?? null;
                }
            }
        }

        const blip = choiceEl.getElementsByTagName('a:blip')[0];
        if (blip) {
            const embedId = blip.getAttribute('r:embed');
            if (embedId && slideRels) {
                const rel = slideRels.find(r => r.getAttribute('Id') === embedId);
                if (rel) {
                    const posterName = (rel.getAttribute('Target') ?? '').split('/').pop() ?? '';
                    video.poster = this.images[posterName] ?? null;
                }
            }
        }

        if (shapeEl) {
            const spPr = shapeEl.getElementsByTagName('p:spPr')[0] ?? shapeEl.getElementsByTagName('a:spPr')[0];
            if (spPr) {
                const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
                if (xfrm) {
                    const off = xfrm.getElementsByTagName('a:off')[0];
                    const ext = xfrm.getElementsByTagName('a:ext')[0];
                    if (off) {
                        const xEMU = parseInt(off.getAttribute('x') ?? '0');
                        const yEMU = parseInt(off.getAttribute('y') ?? '0');
                        video.xEMU = xEMU;
                        video.yEMU = yEMU;
                        video.x = (xEMU / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                        video.y = (yEMU / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    }
                    if (ext) {
                        const cxEMU = parseInt(ext.getAttribute('cx') ?? '0');
                        const cyEMU = parseInt(ext.getAttribute('cy') ?? '0');
                        video.cxEMU = cxEMU;
                        video.cyEMU = cyEMU;
                        video.width = (cxEMU / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                        video.height = (cyEMU / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    }
                }
            }
        }

        return video.src ? video : null;
    }

    // ──────────────────────────── Picture ────────────────────────────────────

    private parsePicture(picEl: Element, slideRels: Element[]): AnyShape | null {
        const cNvPr = picEl.getElementsByTagName('p:cNvPr')[0];
        if (cNvPr?.getAttribute('hidden') === '1') return null;
        const picture: AnyShape & { src: string | null } = {
            type: 'picture', x: 0, y: 0, width: 100, height: 100, src: null
        };

        try {
            const blipFill = picEl.getElementsByTagName('p:blipFill')[0];
            if (blipFill) {
                const blip = blipFill.getElementsByTagName('a:blip')[0];
                if (blip) {
                    const svgBlip = blip.getElementsByTagName('asvg:svgBlip')[0];
                    const svgId = svgBlip ? svgBlip.getAttribute('r:embed') : null;
                    const pngId = blip.getAttribute('r:embed');
                    const linkedId = blip.getAttribute('r:link');

                    const resolveRel = (embedId: string | null): string | null => {
                        if (!embedId) return null;
                        const rel = slideRels.find(r => r.getAttribute('Id') === embedId);
                        if (!rel) return null;

                        const rawTarget = rel.getAttribute('Target') ?? '';
                        const normalized = rawTarget
                            .replace(/\\/g, '/')
                            .split('?')[0]
                            .split('#')[0]
                            .trim();

                        const decoded = (() => {
                            try {
                                return decodeURIComponent(normalized);
                            } catch {
                                return normalized;
                            }
                        })();

                        const imageName = decoded.split('/').pop() ?? '';
                        return this.images[imageName] ?? null;
                    };

                    const svgUrl = resolveRel(svgId);
                    const pngUrl = resolveRel(pngId);
                    const linkedUrl = resolveRel(linkedId);
                    picture.src = svgUrl ?? pngUrl ?? linkedUrl ?? null;
                }
            }

            const spPr = picEl.getElementsByTagName('p:spPr')[0];
            if (spPr) {
                const xfrm = spPr.getElementsByTagName('a:xfrm')[0];
                if (xfrm) {
                    const off = xfrm.getElementsByTagName('a:off')[0];
                    const ext = xfrm.getElementsByTagName('a:ext')[0];
                    if (off) {
                        const xEMU = parseInt(off.getAttribute('x') ?? '0');
                        const yEMU = parseInt(off.getAttribute('y') ?? '0');
                        picture.xEMU = xEMU;
                        picture.yEMU = yEMU;
                        picture.x = (xEMU / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                        picture.y = (yEMU / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    }
                    if (ext) {
                        const cxEMU = parseInt(ext.getAttribute('cx') ?? '0');
                        const cyEMU = parseInt(ext.getAttribute('cy') ?? '0');
                        picture.cxEMU = cxEMU;
                        picture.cyEMU = cyEMU;
                        picture.width = (cxEMU / PPTXParser.SLIDE_WIDTH_EMU) * 100;
                        picture.height = (cyEMU / PPTXParser.SLIDE_HEIGHT_EMU) * 100;
                    }
                }
            }

            return picture;
        } catch (error) {
            console.warn('Error parsing picture:', error);
            return null;
        }
    }
}
