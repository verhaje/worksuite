import {
  ElementType,
  IDocumentElement,
  IDocumentEditSession,
  IDocumentLayout,
  IDocumentModel,
  IDocumentSection,
  IDocumentSaveOptions,
  IDocumentSaver,
  IEditCommand,
  IXmlParser,
  IZipExtractor,
} from '../interfaces';
import { NAMESPACES } from '../parsers/namespaces';
import type { ChartData } from '../../spreadsheet/types';
import type { StaticUserChart } from '@/shared/chart/types';

const DOCX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const CONTENT_TYPES_XML_PATH = '[Content_Types].xml';
const ROOT_RELS_XML_PATH = '_rels/.rels';
const CORE_PROPERTIES_XML_PATH = 'docProps/core.xml';
const APP_PROPERTIES_XML_PATH = 'docProps/app.xml';
const DOCUMENT_XML_PATH = 'word/document.xml';
const DOCUMENT_RELS_XML_PATH = 'word/_rels/document.xml.rels';
const STYLES_XML_PATH = 'word/styles.xml';
const NUMBERING_XML_PATH = 'word/numbering.xml';
const SETTINGS_XML_PATH = 'word/settings.xml';
const SETTINGS_RELS_XML_PATH = 'word/_rels/settings.xml.rels';
const HYPERLINK_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const HEADER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const FOOTER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';
const SETTINGS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings';
const ATTACHED_TEMPLATE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate';
const CORE_PROPERTIES_REL_TYPE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
const APP_PROPERTIES_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
const CHART_PART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

interface ISerializationContext {
  readonly hyperlinkIdsByHref: Map<string, string>;
  readonly imagePartBySource: Map<string, { relId: string; target: string }>;
  readonly imageContentTypes: Set<string>;
  readonly mediaEntries: Map<string, ArrayBuffer>;
  readonly chartEntries: Map<string, string>;
  readonly relationships: Array<{
    id: string;
    target: string;
    type: string;
    targetMode?: 'External';
  }>;
  nextRelationshipId: number;
}

interface IImageUpdateContext {
  readonly mediaUpdates: Map<string, ArrayBuffer>;
  readonly mediaTargets: Set<string>;
  readonly chartUpdates: Map<string, string>;
  readonly chartTargets: Set<string>;
  readonly contentTypesDoc: Document;
  contentTypesChanged: boolean;
}

interface ISerializedSection {
  endBodyIndex: number;
  layout?: IDocumentLayout;
  hasFirstPageHeaderFooter: boolean;
  headerRelIds: Record<'default' | 'first' | 'even', string | undefined>;
  footerRelIds: Record<'default' | 'first' | 'even', string | undefined>;
}

/**
 * Applies supported edit commands to the original XML parts and writes back only changed entries.
 */
export class WordDocumentSaver implements IDocumentSaver {
  constructor(
    private readonly zipExtractor: IZipExtractor,
    private readonly xmlParser: IXmlParser,
  ) {}

  async save(session: IDocumentEditSession, fileName?: string, options?: IDocumentSaveOptions): Promise<File> {
    const defaultName = fileName ?? session.getSourceFile()?.name ?? 'Untitled.docx';
    const resolvedName = this.resolveFileName(defaultName);

    const sourceFile = session.getSourceFile();
    const isTemplateSource = sourceFile?.name.toLowerCase().endsWith('.dotx') === true;
    if (!sourceFile) {
      return this.createNewDocumentFile(session.getModel(), resolvedName, options);
    }

    const appliedEntries = session.getAppliedHistory();

    if (appliedEntries.length === 0) {
      if (resolvedName === sourceFile.name) {
        return sourceFile;
      }

      if (isTemplateSource) {
        const updates = new Map<string, string | ArrayBuffer>();
        await this.ensureDocumentMainContentType(sourceFile, updates);
        const normalizedArchive = updates.size > 0
          ? await this.zipExtractor.updateEntries(sourceFile, updates)
          : await this.readBlobBytes(sourceFile);

        return new File([normalizedArchive], resolvedName, {
          type: DOCX_MIME_TYPE,
          lastModified: Date.now(),
        });
      }

      const sourceBytes = await this.readBlobBytes(sourceFile);
      return new File([sourceBytes], resolvedName, {
        type: DOCX_MIME_TYPE,
        lastModified: Date.now(),
      });
    }

    const originalDocumentXml = await this.zipExtractor.extractText(sourceFile, DOCUMENT_XML_PATH);
    const documentDoc = this.xmlParser.parse(originalDocumentXml);

    let relsDoc = await this.tryLoadRels(sourceFile);

    let documentChanged = false;
    let relsChanged = false;
    const hasMediaInsertCommand = appliedEntries.some((entry) => (
      entry.command.type === 'insertImage'
      || entry.command.type === 'insertChart'
      || entry.command.type === 'updateChart'
    ));
    const imageUpdateContext = hasMediaInsertCommand
      ? await this.createImageUpdateContext(sourceFile)
      : null;
    if (imageUpdateContext) {
      this.collectExistingImageTargets(relsDoc).forEach((target) => imageUpdateContext.mediaTargets.add(target));
      this.collectExistingChartTargets(relsDoc).forEach((target) => imageUpdateContext.chartTargets.add(target));
    }

    for (const entry of appliedEntries) {
      const result = this.applyCommand(documentDoc, relsDoc, entry.command, imageUpdateContext);
      documentChanged = documentChanged || result.documentChanged;
      relsChanged = relsChanged || result.relsChanged;
      relsDoc = result.relsDoc;
    }

    if (!documentChanged && !relsChanged) {
      if (resolvedName === sourceFile.name) {
        return sourceFile;
      }

      const sourceBytes = await this.readBlobBytes(sourceFile);
      return new File([sourceBytes], resolvedName, {
        type: DOCX_MIME_TYPE,
        lastModified: Date.now(),
      });
    }

    const serializer = new XMLSerializer();
    const updates = new Map<string, string | ArrayBuffer>();

    if (documentChanged) {
      updates.set(DOCUMENT_XML_PATH, serializer.serializeToString(documentDoc));
    }

    if (relsChanged) {
      updates.set(DOCUMENT_RELS_XML_PATH, serializer.serializeToString(relsDoc));
    }

    if (imageUpdateContext) {
      if (imageUpdateContext.contentTypesChanged) {
        updates.set(CONTENT_TYPES_XML_PATH, serializer.serializeToString(imageUpdateContext.contentTypesDoc));
      }

      imageUpdateContext.mediaUpdates.forEach((bytes, path) => updates.set(path, bytes));
      imageUpdateContext.chartUpdates.forEach((xml, path) => updates.set(path, xml));
    }

    if (isTemplateSource) {
      await this.ensureDocumentMainContentType(sourceFile, updates);
    }

    const updatedArchive = await this.zipExtractor.updateEntries(sourceFile, updates);
    return new File([updatedArchive], resolvedName, {
      type: DOCX_MIME_TYPE,
      lastModified: Date.now(),
    });
  }

  private async readBlobBytes(blob: Blob): Promise<ArrayBuffer> {
    const asBlob = blob as Blob & { arrayBuffer?: () => Promise<ArrayBuffer> };
    if (typeof asBlob.arrayBuffer === 'function') {
      return asBlob.arrayBuffer();
    }

    return new Response(blob).arrayBuffer();
  }

  private resolveFileName(fileName: string): string {
    if (fileName.toLowerCase().endsWith('.dotx')) {
      return fileName.replace(/\.dotx$/i, '.docx');
    }

    return fileName.toLowerCase().endsWith('.docx') ? fileName : `${fileName}.docx`;
  }

  private async createNewDocumentFile(
    model: IDocumentModel,
    fileName: string,
    options?: IDocumentSaveOptions,
  ): Promise<File> {
    const entries = this.createNewDocumentEntries(model, fileName, options);
    const archive = await this.zipExtractor.createArchive(entries);

    return new File([archive], fileName, {
      type: DOCX_MIME_TYPE,
      lastModified: Date.now(),
    });
  }

  private createNewDocumentEntries(
    model: IDocumentModel,
    fileName: string,
    options?: IDocumentSaveOptions,
  ): Map<string, string | ArrayBuffer> {
    const serializationContext: ISerializationContext = {
      hyperlinkIdsByHref: new Map<string, string>(),
      imagePartBySource: new Map<string, { relId: string; target: string }>(),
      imageContentTypes: new Set<string>(),
      mediaEntries: new Map<string, ArrayBuffer>(),
      chartEntries: new Map<string, string>(),
      relationships: [],
      nextRelationshipId: 1,
    };

    const sectionPartEntries = new Map<string, string | ArrayBuffer>();
    const sections = this.prepareSectionsForSerialization(model, serializationContext, sectionPartEntries);
    const bodyXml = this.serializeBodyWithSections(model, serializationContext, sections);
    const hasNumbering = this.modelHasNumbering(model);
    const includeAttachedTemplate = Boolean(model.attachedTemplate?.target);
    const includeSettings = model.hasEvenOddHeaderFooter || includeAttachedTemplate;
    const attachedTemplateRelId = model.attachedTemplate?.relationshipId || 'rId1';
    const includeBasicProperties = options?.includeBasicDocumentProperties ?? false;

    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
      'xmlns:o="urn:schemas-microsoft-com:office:office" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
      'xmlns:v="urn:schemas-microsoft-com:vml" ' +
      'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:w10="urn:schemas-microsoft-com:office:word" ' +
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ' +
      'xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" ' +
      'xmlns:wpi="http://schemas.microsoft.com/office/word/2010/wordprocessingInk" ' +
      'xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" ' +
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
      'mc:Ignorable="w14 wp14">' +
      `<w:body>${bodyXml}</w:body>` +
      '</w:document>';

    if (includeSettings) {
      const settingsRelId = `rId${serializationContext.nextRelationshipId++}`;
      serializationContext.relationships.push({
        id: settingsRelId,
        target: 'settings.xml',
        type: SETTINGS_REL_TYPE,
      });
    }

    const documentRelsXml = this.buildDocumentRelationshipsXml(serializationContext.relationships);
    const contentTypesXml = this.buildContentTypesXml(
      hasNumbering,
      includeSettings,
      includeBasicProperties,
      Array.from(sectionPartEntries.keys()),
      Array.from(serializationContext.imageContentTypes),
      Array.from(serializationContext.chartEntries.keys()),
    );
    const rootRelsXml = this.buildRootRelationshipsXml(includeBasicProperties);
    const stylesXml = this.buildStylesXml();

    const entries = new Map<string, string | ArrayBuffer>();
    entries.set(CONTENT_TYPES_XML_PATH, contentTypesXml);
    entries.set(ROOT_RELS_XML_PATH, rootRelsXml);
    entries.set(DOCUMENT_XML_PATH, documentXml);
    entries.set(DOCUMENT_RELS_XML_PATH, documentRelsXml);
    entries.set(STYLES_XML_PATH, stylesXml);
    if (includeSettings) {
      if (includeAttachedTemplate) {
        entries.set(SETTINGS_XML_PATH, this.buildSettingsXml(model.hasEvenOddHeaderFooter, attachedTemplateRelId));
        entries.set(SETTINGS_RELS_XML_PATH, this.buildSettingsRelationshipsXml(attachedTemplateRelId, model.attachedTemplate!));
      } else {
        entries.set(SETTINGS_XML_PATH, this.buildSettingsXml(model.hasEvenOddHeaderFooter));
      }
    }
    sectionPartEntries.forEach((content, path) => entries.set(path, content));
    serializationContext.mediaEntries.forEach((content, path) => entries.set(path, content));
    serializationContext.chartEntries.forEach((content, path) => entries.set(path, content));

    if (includeBasicProperties) {
      entries.set(CORE_PROPERTIES_XML_PATH, this.buildCorePropertiesXml(fileName, options));
      entries.set(APP_PROPERTIES_XML_PATH, this.buildAppPropertiesXml(options));
    }

    if (hasNumbering) {
      entries.set(NUMBERING_XML_PATH, this.buildNumberingXml());
    }

    return entries;
  }

  private serializeBodyElement(element: IDocumentElement, context: ISerializationContext): string {
    if (element.type === ElementType.Paragraph) {
      return this.serializeParagraph(element, context);
    }

    if (element.type === ElementType.Table) {
      return this.serializeTable(element, context);
    }

    return '';
  }

  private serializeParagraph(paragraph: IDocumentElement, context: ISerializationContext): string {
    const typedParagraph = paragraph as IDocumentElement & {
      numberingId?: string;
      numberingLevel?: number;
      numberingFormat?: string;
    };

    const paragraphProperties: string[] = [];
    const alignment = this.mapAlignmentValue(paragraph.style.textAlign);
    if (alignment) {
      paragraphProperties.push(`<w:jc w:val="${alignment}"/>`);
    }

    const spacing = this.serializeParagraphSpacing(paragraph.style.marginTop, paragraph.style.marginBottom);
    if (spacing) {
      paragraphProperties.push(spacing);
    }

    const indentation = this.serializeParagraphIndentation(
      paragraph.style.marginLeft,
      paragraph.style.marginRight,
      paragraph.style.textIndent,
    );
    if (indentation) {
      paragraphProperties.push(indentation);
    }

    const borders = this.serializeParagraphBorders(paragraph.style);
    if (borders) {
      paragraphProperties.push(borders);
    }

    if (typedParagraph.numberingFormat && typedParagraph.numberingFormat !== 'none') {
      const level = Math.max(0, typedParagraph.numberingLevel ?? 0);
      const numId = typedParagraph.numberingFormat === 'decimal' ? '2' : '1';
      paragraphProperties.push(`<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${numId}"/></w:numPr>`);
    }

    const pPrXml = paragraphProperties.length > 0 ? `<w:pPr>${paragraphProperties.join('')}</w:pPr>` : '';

    const childrenXml = paragraph.children
      .map((child) => this.serializeInlineElement(child, context))
      .join('');

    return `<w:p>${pPrXml}${childrenXml}</w:p>`;
  }

  private serializeTable(table: IDocumentElement, context: ISerializationContext): string {
    const typedTable = table as IDocumentElement & {
      columnWidths?: readonly string[];
      tableStyleId?: string;
    };
    const rows = table.children.filter((child) => child.type === ElementType.TableRow);
    const hasRows = rows.length > 0;
    const tableRowsXml = (hasRows ? rows : [{ children: [] as IDocumentElement[] } as IDocumentElement]).map((row) =>
      this.serializeTableRow(row, context),
    ).join('');
    const tableWidthXml = this.serializeTableWidth(table.style.width);
    const tableGridXml = this.serializeTableGrid(typedTable.columnWidths);
    const tableStyleXml = typedTable.tableStyleId
      ? `<w:tblStyle w:val="${this.escapeAttribute(typedTable.tableStyleId)}"/>`
      : '';
    const tableAlignmentXml = this.serializeTableAlignment(table.style);
    const tableIndentXml = this.serializeTableIndent(table.style);
    const tableShadingXml = this.serializeTableShading(table.style.backgroundColor);
    const tableBordersXml = this.serializeTableBorders(table.style);

    return (
      '<w:tbl>' +
      '<w:tblPr>' +
      tableStyleXml +
      tableWidthXml +
      tableAlignmentXml +
      tableIndentXml +
      tableShadingXml +
      tableBordersXml +
      '</w:tblPr>' +
      tableGridXml +
      tableRowsXml +
      '</w:tbl>'
    );
  }

  private serializeTableRow(row: IDocumentElement, context: ISerializationContext): string {
    const typedRow = row as IDocumentElement & {
      heightRule?: 'auto' | 'atLeast' | 'exact';
      isHeader?: boolean;
      isFooter?: boolean;
    };
    const cells = row.children.filter((child) => child.type === ElementType.TableCell);
    const normalizedCells = cells.length > 0 ? cells : [this.createEmptyCell()];
    const cellsXml = normalizedCells.map((cell) => this.serializeTableCell(cell, context)).join('');

    const rowHeightTwips = this.parseTwipsFromStyleValue(row.style.height);
    const hasRowHeight = rowHeightTwips !== null;
    const hasHeightRule = typedRow.heightRule !== undefined;
    const trPrParts: string[] = [];
    if (typedRow.isHeader) {
      trPrParts.push('<w:tblHeader/>');
    }
    const rowConditionalStyleXml = this.serializeRowConditionalStyle(typedRow.isHeader === true, typedRow.isFooter === true);
    if (rowConditionalStyleXml) {
      trPrParts.push(rowConditionalStyleXml);
    }
    if (hasRowHeight || hasHeightRule) {
      trPrParts.push(`<w:trHeight${hasRowHeight ? ` w:val="${rowHeightTwips}"` : ''}${hasHeightRule ? ` w:hRule="${typedRow.heightRule}"` : ''}/>`);
    }
    const trPrXml = trPrParts.length > 0 ? `<w:trPr>${trPrParts.join('')}</w:trPr>` : '';

    return `<w:tr>${trPrXml}${cellsXml}</w:tr>`;
  }

  private serializeTableBorders(style: IDocumentElement['style']): string {
    const hasExplicitOuterBorders = Boolean(style.borderTop || style.borderRight || style.borderBottom || style.borderLeft);
    if (!hasExplicitOuterBorders) {
      return (
        '<w:tblBorders>' +
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '<w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '<w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '<w:insideH w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '<w:insideV w:val="single" w:sz="8" w:space="0" w:color="000000"/>' +
        '</w:tblBorders>'
      );
    }

    const top = this.serializeTableBorderSide('top', style.borderTop);
    const left = this.serializeTableBorderSide('left', style.borderLeft);
    const bottom = this.serializeTableBorderSide('bottom', style.borderBottom);
    const right = this.serializeTableBorderSide('right', style.borderRight);
    const content = [top, left, bottom, right].join('');
    return content ? `<w:tblBorders>${content}</w:tblBorders>` : '';
  }

  private serializeTableBorderSide(
    side: 'top' | 'right' | 'bottom' | 'left',
    border?: string,
  ): string {
    const parsedBorder = this.parseBorderStyle(border);
    if (!parsedBorder) {
      return '';
    }

    return `<w:${side} w:val="${parsedBorder.val}" w:sz="${parsedBorder.sz}" w:space="0" w:color="${parsedBorder.color}"/>`;
  }

  private serializeTableAlignment(style: IDocumentElement['style']): string {
    const alignment = this.getTableAlignment(style);
    return alignment ? `<w:jc w:val="${alignment}"/>` : '';
  }

  private serializeTableIndent(style: IDocumentElement['style']): string {
    const alignment = this.getTableAlignment(style);
    if (alignment !== 'left') {
      return '';
    }

    const indent = this.parseTwipsFromStyleValue(style.marginLeft);
    if (indent === null || indent <= 0) {
      return '';
    }

    return `<w:tblInd w:w="${indent}" w:type="dxa"/>`;
  }

  private getTableAlignment(style: IDocumentElement['style']): 'left' | 'center' | 'right' | null {
    const left = style.marginLeft?.trim().toLowerCase();
    const right = style.marginRight?.trim().toLowerCase();

    if (left === 'auto' && right === 'auto') {
      return 'center';
    }

    if (left === 'auto') {
      return 'right';
    }

    if (right === 'auto' || (left !== undefined && this.parseTwipsFromStyleValue(style.marginLeft) !== null)) {
      return 'left';
    }

    return null;
  }

  private serializeTableShading(color?: string): string {
    const normalized = this.normalizeHexColor(color);
    if (!normalized) {
      return '';
    }

    return `<w:shd w:val="clear" w:color="auto" w:fill="${normalized}"/>`;
  }

  private serializeTableCellMargins(style: IDocumentElement['style']): string {
    const top = this.serializeTableCellMarginSide('top', style.paddingTop);
    const right = this.serializeTableCellMarginSide('right', style.paddingRight);
    const bottom = this.serializeTableCellMarginSide('bottom', style.paddingBottom);
    const left = this.serializeTableCellMarginSide('left', style.paddingLeft);
    const content = [top, right, bottom, left].join('');
    return content ? `<w:tcMar>${content}</w:tcMar>` : '';
  }

  private serializeTableCellMarginSide(
    side: 'top' | 'right' | 'bottom' | 'left',
    value?: string,
  ): string {
    const twips = this.parseTwipsFromStyleValue(value);
    if (twips === null || twips < 0) {
      return '';
    }

    return `<w:${side} w:w="${twips}" w:type="dxa"/>`;
  }

  private serializeTableCellVerticalAlign(verticalAlign?: string): string {
    if (!verticalAlign) {
      return '';
    }

    const normalized = verticalAlign.trim().toLowerCase();
    if (normalized === 'center' || normalized === 'middle') {
      return '<w:vAlign w:val="center"/>';
    }
    if (normalized === 'bottom') {
      return '<w:vAlign w:val="bottom"/>';
    }
    if (normalized === 'top') {
      return '<w:vAlign w:val="top"/>';
    }

    return '';
  }

  private serializeRowConditionalStyle(isHeader: boolean, isFooter: boolean): string {
    if (!isHeader && !isFooter) {
      return '';
    }

    const firstRow = isHeader ? '1' : '0';
    const lastRow = isFooter ? '1' : '0';
    return `<w:cnfStyle w:firstRow="${firstRow}" w:lastRow="${lastRow}"/>`;
  }

  private createEmptyCell(): IDocumentElement {
    return {
      type: ElementType.TableCell,
      children: [],
      style: {},
    };
  }

  private serializeTableCell(cell: IDocumentElement, context: ISerializationContext): string {
    const typedCell = cell as IDocumentElement & {
      colSpan?: number;
      verticalMerge?: 'restart' | 'continue';
    };
    const tcPrParts: string[] = [];
    if ((typedCell.colSpan ?? 1) > 1) {
      tcPrParts.push(`<w:gridSpan w:val="${typedCell.colSpan}"/>`);
    }
    const widthXml = this.serializeCellWidth(cell.style.width);
    if (widthXml) {
      tcPrParts.push(widthXml);
    }
    const cellShadingXml = this.serializeTableShading(cell.style.backgroundColor);
    if (cellShadingXml) {
      tcPrParts.push(cellShadingXml);
    }
    const cellVerticalAlignXml = this.serializeTableCellVerticalAlign(cell.style.verticalAlign);
    if (cellVerticalAlignXml) {
      tcPrParts.push(cellVerticalAlignXml);
    }
    const cellMarginsXml = this.serializeTableCellMargins(cell.style);
    if (cellMarginsXml) {
      tcPrParts.push(cellMarginsXml);
    }
    if (typedCell.verticalMerge === 'restart') {
      tcPrParts.push('<w:vMerge w:val="restart"/>');
    }
    if (typedCell.verticalMerge === 'continue') {
      tcPrParts.push('<w:vMerge/>');
    }

    const tcPrXml = tcPrParts.length > 0 ? `<w:tcPr>${tcPrParts.join('')}</w:tcPr>` : '';
    const bodyChildren = cell.children
      .filter((child) => child.type === ElementType.Paragraph)
      .map((child) => this.serializeParagraph(child, context));
    if (bodyChildren.length === 0) {
      bodyChildren.push('<w:p/>');
    }

    return `<w:tc>${tcPrXml}${bodyChildren.join('')}</w:tc>`;
  }

  private serializeTableWidth(width: string | undefined): string {
    if (!width) {
      return '<w:tblW w:w="0" w:type="auto"/>';
    }

    const normalized = width.trim().toLowerCase();
    if (normalized.endsWith('%')) {
      const pct = Number.parseFloat(normalized.slice(0, -1));
      if (Number.isFinite(pct) && pct > 0) {
        return `<w:tblW w:w="${Math.round(pct * 50)}" w:type="pct"/>`;
      }
    }

    if (normalized.endsWith('pt')) {
      const pt = Number.parseFloat(normalized.slice(0, -2));
      if (Number.isFinite(pt) && pt > 0) {
        return `<w:tblW w:w="${Math.round(pt * 20)}" w:type="dxa"/>`;
      }
    }

    if (normalized.endsWith('px')) {
      const px = Number.parseFloat(normalized.slice(0, -2));
      if (Number.isFinite(px) && px > 0) {
        return `<w:tblW w:w="${Math.round(px * 15)}" w:type="dxa"/>`;
      }
    }

    return '<w:tblW w:w="0" w:type="auto"/>';
  }

  private serializeTableGrid(columnWidths: readonly string[] | undefined): string {
    if (!columnWidths || columnWidths.length === 0) {
      return '';
    }

    const gridCols = columnWidths
      .map((width) => this.cssWidthToTwips(width))
      .filter((value): value is number => value !== null)
      .map((value) => `<w:gridCol w:w="${value}"/>`)
      .join('');

    return gridCols.length > 0 ? `<w:tblGrid>${gridCols}</w:tblGrid>` : '';
  }

  private serializeCellWidth(width: string | undefined): string {
    if (!width) {
      return '';
    }

    const normalized = width.trim().toLowerCase();
    if (normalized.endsWith('%')) {
      const pct = Number.parseFloat(normalized.slice(0, -1));
      if (Number.isFinite(pct) && pct > 0) {
        return `<w:tcW w:w="${Math.round(pct * 50)}" w:type="pct"/>`;
      }
      return '';
    }

    const twips = this.cssWidthToTwips(normalized);
    if (twips === null) {
      return '';
    }

    return `<w:tcW w:w="${twips}" w:type="dxa"/>`;
  }

  private cssWidthToTwips(width: string): number | null {
    if (width.endsWith('pt')) {
      const pt = Number.parseFloat(width.slice(0, -2));
      return Number.isFinite(pt) && pt > 0 ? Math.round(pt * 20) : null;
    }

    if (width.endsWith('px')) {
      const px = Number.parseFloat(width.slice(0, -2));
      return Number.isFinite(px) && px > 0 ? Math.round(px * 15) : null;
    }

    return null;
  }

  private serializeInlineElement(element: IDocumentElement, context: ISerializationContext): string {
    if (element.type === ElementType.Run) {
      return this.serializeRun(element);
    }

    if (element.type === ElementType.Hyperlink) {
      return this.serializeHyperlink(element, context);
    }

    if (element.type === ElementType.LineBreak) {
      return '<w:r><w:br/></w:r>';
    }

    if (element.type === ElementType.PageBreak) {
      return '<w:r><w:br w:type="page"/></w:r>';
    }

    if (element.type === ElementType.ColumnBreak) {
      return '<w:r><w:br w:type="column"/></w:r>';
    }

    if (element.type === ElementType.Tab) {
      return '<w:r><w:tab/></w:r>';
    }

    if (element.type === ElementType.Image) {
      const imageInfo = this.getOrCreateImagePart(element, context);
      if (!imageInfo) {
        return '';
      }

      const widthEmu = this.toImageDimensionEmu(this.parsePxValue(element.style.width), 320);
      const heightEmu = this.toImageDimensionEmu(this.parsePxValue(element.style.height), 240);
      const altText = this.getImageAltText(element);
      return this.buildImageDrawingRunXml(imageInfo.relId, widthEmu, heightEmu, altText);
    }

    if (element.type === ElementType.Chart) {
      const chartDrawing = this.serializeChartDrawing(element, context);
      return chartDrawing ?? '';
    }

    if (element.type === ElementType.PageNumber) {
      const typedPageNumber = element as IDocumentElement & { numberType?: 'current' | 'total' };
      const instruction = typedPageNumber.numberType === 'total' ? ' NUMPAGES ' : ' PAGE ';
      return `<w:fldSimple w:instr="${instruction}"><w:r><w:t>1</w:t></w:r></w:fldSimple>`;
    }

    return '';
  }

  private serializeChartDrawing(element: IDocumentElement, context: ISerializationContext): string | null {
    const widthPx = this.parsePxValue(element.style.width) ?? 500;
    const heightPx = this.parsePxValue(element.style.height) ?? 300;
    const chartInfo = this.createChartPartForSerialization(element, context);
    if (!chartInfo) {
      return null;
    }

    const widthEmu = this.toImageDimensionEmu(widthPx, 500);
    const heightEmu = this.toImageDimensionEmu(heightPx, 300);
    return this.buildChartDrawingRunXml(chartInfo.relId, widthEmu, heightEmu, 'Chart');
  }

  private serializeRun(run: IDocumentElement): string {
    const typedRun = run as IDocumentElement & { text?: string };
    const runProperties: string[] = [];

    const fontWeight = (run.style.fontWeight ?? '').toLowerCase();
    if (fontWeight === '700' || fontWeight === 'bold') {
      runProperties.push('<w:b/>');
    }

    const fontStyle = (run.style.fontStyle ?? '').toLowerCase();
    if (fontStyle === 'italic') {
      runProperties.push('<w:i/>');
    }

    const textDecoration = (run.style.textDecoration ?? '').toLowerCase();
    if (textDecoration.includes('underline')) {
      runProperties.push('<w:u w:val="single"/>');
    }
    if (textDecoration.includes('line-through')) {
      runProperties.push('<w:strike/>');
    }

    const verticalAlign = (run.style.verticalAlign ?? '').toLowerCase();
    if (verticalAlign === 'super' || verticalAlign === 'superscript') {
      runProperties.push('<w:vertAlign w:val="superscript"/>');
    } else if (verticalAlign === 'sub' || verticalAlign === 'subscript') {
      runProperties.push('<w:vertAlign w:val="subscript"/>');
    }

    if (run.style.fontFamily) {
      const escapedFont = this.escapeAttribute(run.style.fontFamily);
      runProperties.push(`<w:rFonts w:ascii="${escapedFont}" w:hAnsi="${escapedFont}"/>`);
    }

    if (run.style.fontSize) {
      const halfPoints = this.parseHalfPoints(run.style.fontSize);
      if (halfPoints) {
        runProperties.push(`<w:sz w:val="${halfPoints}"/>`);
      }
    }

    if (run.style.color) {
      const color = run.style.color.replace('#', '').toUpperCase();
      runProperties.push(`<w:color w:val="${this.escapeAttribute(color)}"/>`);
    }

    const rPrXml = runProperties.length > 0 ? `<w:rPr>${runProperties.join('')}</w:rPr>` : '';
    const text = typedRun.text ?? '';
    const escapedText = this.escapeXml(text);
    const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';

    return `<w:r>${rPrXml}<w:t${preserve}>${escapedText}</w:t></w:r>`;
  }

  private serializeHyperlink(hyperlink: IDocumentElement, context: ISerializationContext): string {
    const typedHyperlink = hyperlink as IDocumentElement & { href?: string };
    const href = typedHyperlink.href ?? '#';
    const relId = this.getOrCreateHyperlinkId(href, context);

    const inlineXml = hyperlink.children
      .map((child) => this.serializeInlineElement(child, context))
      .join('');

    const contentXml = inlineXml.length > 0 ? inlineXml : '<w:r><w:t/></w:r>';
    return `<w:hyperlink r:id="${this.escapeAttribute(relId)}">${contentXml}</w:hyperlink>`;
  }

  private getOrCreateHyperlinkId(href: string, context: ISerializationContext): string {
    const existing = context.hyperlinkIdsByHref.get(href);
    if (existing) {
      return existing;
    }

    const id = `rId${context.nextRelationshipId++}`;
    context.hyperlinkIdsByHref.set(href, id);
    context.relationships.push({
      id,
      target: href,
      type: HYPERLINK_REL_TYPE,
      targetMode: 'External',
    });
    return id;
  }

  private getOrCreateImagePart(
    image: IDocumentElement,
    context: ISerializationContext,
  ): { relId: string; target: string } | null {
    const source = (image as IDocumentElement & { src?: string }).src;
    if (!source) {
      return null;
    }

    const existing = context.imagePartBySource.get(source);
    if (existing) {
      return existing;
    }

    const decoded = this.decodeImageSourceForSerialization(source);
    if (!decoded) {
      return null;
    }

    const target = this.nextMediaTarget(context.relationships, decoded.extension);
    const relId = `rId${context.nextRelationshipId++}`;

    context.relationships.push({
      id: relId,
      target,
      type: IMAGE_REL_TYPE,
    });
    context.mediaEntries.set(`word/${target}`, decoded.bytes);
    context.imageContentTypes.add(decoded.contentType);

    const imagePart = { relId, target };
    context.imagePartBySource.set(source, imagePart);
    return imagePart;
  }

  private createChartPartForSerialization(
    chartElement: IDocumentElement,
    context: ISerializationContext,
  ): { relId: string; target: string } | null {
    const chartXml = this.buildChartPartXmlForElement(chartElement);
    if (!chartXml) {
      return null;
    }

    const target = this.nextChartTarget(
      context.relationships.map((relationship) => ({ target: relationship.target })),
      new Set<string>(Array.from(context.chartEntries.keys()).map((path) => path.replace(/^word\//, ''))),
    );
    const relId = `rId${context.nextRelationshipId++}`;

    context.relationships.push({
      id: relId,
      target,
      type: CHART_REL_TYPE,
    });
    context.chartEntries.set(`word/${target}`, chartXml);

    return { relId, target };
  }

  private buildChartPartXmlForElement(element: IDocumentElement): string | null {
    const typedElement = element as IDocumentElement & {
      userChart?: StaticUserChart | null;
      chartData?: ChartData | null;
    };

    if (typedElement.userChart) {
      return this.buildChartPartXmlFromUserChart(typedElement.userChart);
    }

    if (typedElement.chartData) {
      return this.buildChartPartXmlFromChartData(typedElement.chartData);
    }

    return null;
  }

  private buildChartPartXmlFromUserChart(chart: StaticUserChart): string {
    const categories = Array.isArray(chart.categories) ? chart.categories : [];
    const palette = Array.isArray(chart.colors) && chart.colors.length > 0
      ? chart.colors
      : ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000'];

    const series = (chart.series ?? []).map((item, index) => ({
      name: item?.name || `Series ${index + 1}`,
      points: (item?.data ?? []).map((value, pointIndex) => ({
        category: categories[pointIndex] ?? String(pointIndex + 1),
        value: Number.isFinite(value) ? value : 0,
      })),
      color: item?.color ?? palette[index % palette.length],
    }));

    const chartData: ChartData = {
      type: chart.type,
      title: chart.title ?? '',
      series,
      categoryAxis: {
        id: '148921728',
        title: chart.axes?.xTitle ?? '',
      },
      valueAxis: {
        id: '154227840',
        title: chart.axes?.yTitle ?? '',
      },
      usesCache: true,
    };

    return this.buildChartPartXmlFromChartData(chartData, {
      showLegend: chart.showLegend,
      legendPosition: chart.legendPosition,
      showDataLabels: chart.showDataLabels,
      smoothLines: chart.smoothLines,
      stacked: chart.stacked,
      stacked100: chart.stacked100,
      yMin: chart.axes?.yMin,
      yMax: chart.axes?.yMax,
      showGridLines: chart.axes?.showGridLines,
    });
  }

  private buildChartPartXmlFromChartData(
    chartData: ChartData,
    options?: {
      showLegend?: boolean;
      legendPosition?: 'top' | 'bottom' | 'left' | 'right' | 'none';
      showDataLabels?: boolean;
      smoothLines?: boolean;
      stacked?: boolean;
      stacked100?: boolean;
      yMin?: number | null;
      yMax?: number | null;
      showGridLines?: boolean;
    },
  ): string {
    const normalized = this.normalizeChartData(chartData);
    const chartType = normalized.type;
    const axisBased = chartType !== 'pie' && chartType !== 'doughnut';
    const catAxisId = normalized.categoryAxis?.id || '148921728';
    const valAxisId = normalized.valueAxis?.id || '154227840';

    const seriesXml = normalized.series
      .map((series, index) => this.buildChartSeriesXml(chartType, series, index))
      .join('');
    const groupingXml = this.buildChartGroupingXml(chartType, options?.stacked, options?.stacked100);
    const smoothXml = chartType === 'line' && options?.smoothLines ? '<c:smooth val="1"/>' : '';
    const dLblsXml = options?.showDataLabels ? '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>' : '';

    const chartBodyXml = this.buildChartBodyXml(chartType, groupingXml, seriesXml, dLblsXml, smoothXml, axisBased, catAxisId, valAxisId);
    const axisXml = axisBased
      ? this.buildAxisXml(catAxisId, valAxisId, normalized.categoryAxis?.title ?? '', normalized.valueAxis?.title ?? '', options)
      : '';
    const titleXml = normalized.title.trim().length > 0
      ? `<c:title><c:tx><c:rich>${this.buildSimpleRichTextXml(normalized.title)}</c:rich></c:tx><c:layout/></c:title><c:autoTitleDeleted val="0"/>`
      : '<c:autoTitleDeleted val="1"/>';
    const showLegend = options?.showLegend !== false;
    const legendXml = showLegend ? `<c:legend><c:legendPos val="${this.mapLegendPosition(options?.legendPosition)}"/><c:layout/></c:legend>` : '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<c:lang val="en-US"/>' +
      '<c:roundedCorners val="0"/>' +
      '<c:chart>' +
      titleXml +
      '<c:plotArea><c:layout/>' +
      chartBodyXml +
      axisXml +
      '</c:plotArea>' +
      legendXml +
      '<c:plotVisOnly val="1"/>' +
      '</c:chart>' +
      '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings>' +
      '</c:chartSpace>'
    );
  }

  private normalizeChartData(chartData: ChartData): ChartData {
    const normalizedSeries = (chartData.series ?? []).map((series, seriesIndex) => ({
      name: series?.name || `Series ${seriesIndex + 1}`,
      points: (series?.points ?? []).map((point, pointIndex) => ({
        category: point?.category ?? String(pointIndex + 1),
        value: Number.isFinite(point?.value) ? point.value : 0,
      })),
      color: series?.color,
    }));

    const safeType = chartData.type === 'unknown' ? 'col' : chartData.type;
    return {
      ...chartData,
      type: safeType,
      title: chartData.title ?? '',
      series: normalizedSeries,
      usesCache: true,
    };
  }

  private buildChartBodyXml(
    chartType: ChartData['type'],
    groupingXml: string,
    seriesXml: string,
    dLblsXml: string,
    smoothXml: string,
    axisBased: boolean,
    catAxisId: string,
    valAxisId: string,
  ): string {
    if (chartType === 'line') {
      return `<c:lineChart>${groupingXml}${seriesXml}${dLblsXml}${smoothXml}${axisBased ? `<c:axId val="${this.escapeAttribute(catAxisId)}"/><c:axId val="${this.escapeAttribute(valAxisId)}"/>` : ''}</c:lineChart>`;
    }

    if (chartType === 'area') {
      return `<c:areaChart>${groupingXml}${seriesXml}${dLblsXml}${axisBased ? `<c:axId val="${this.escapeAttribute(catAxisId)}"/><c:axId val="${this.escapeAttribute(valAxisId)}"/>` : ''}</c:areaChart>`;
    }

    if (chartType === 'pie') {
      return `<c:pieChart>${seriesXml}${dLblsXml}<c:firstSliceAng val="0"/></c:pieChart>`;
    }

    if (chartType === 'doughnut') {
      return `<c:doughnutChart>${seriesXml}${dLblsXml}<c:holeSize val="50"/></c:doughnutChart>`;
    }

    if (chartType === 'scatter') {
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/>${seriesXml}${dLblsXml}<c:axId val="${this.escapeAttribute(catAxisId)}"/><c:axId val="${this.escapeAttribute(valAxisId)}"/></c:scatterChart>`;
    }

    if (chartType === 'radar') {
      return `<c:radarChart><c:radarStyle val="standard"/>${seriesXml}${dLblsXml}<c:axId val="${this.escapeAttribute(catAxisId)}"/><c:axId val="${this.escapeAttribute(valAxisId)}"/></c:radarChart>`;
    }

    const barDirection = chartType === 'bar' ? 'bar' : 'col';
    return `<c:barChart><c:barDir val="${barDirection}"/>${groupingXml}${seriesXml}${dLblsXml}<c:axId val="${this.escapeAttribute(catAxisId)}"/><c:axId val="${this.escapeAttribute(valAxisId)}"/></c:barChart>`;
  }

  private buildChartGroupingXml(chartType: ChartData['type'], stacked?: boolean, stacked100?: boolean): string {
    if (chartType === 'pie' || chartType === 'doughnut' || chartType === 'scatter' || chartType === 'radar') {
      return '';
    }

    if (stacked100) {
      return '<c:grouping val="percentStacked"/>';
    }

    if (stacked) {
      return '<c:grouping val="stacked"/>';
    }

    return '<c:grouping val="clustered"/>';
  }

  private buildChartSeriesXml(chartType: ChartData['type'], series: ChartData['series'][number], index: number): string {
    const nameXml = `<c:tx><c:v>${this.escapeXml(series.name)}</c:v></c:tx>`;
    const colorXml = this.buildSeriesColorXml(series.color);
    const categories = series.points.map((point) => point.category);
    const values = series.points.map((point) => Number.isFinite(point.value) ? point.value : 0);

    if (chartType === 'scatter') {
      return (
        `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>` +
        nameXml +
        colorXml +
        `<c:xVal>${this.buildNumLitXml(categories.map((category, categoryIndex) => this.tryParseNumeric(category, categoryIndex + 1)))}</c:xVal>` +
        `<c:yVal>${this.buildNumLitXml(values)}</c:yVal>` +
        '</c:ser>'
      );
    }

    return (
      `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>` +
      nameXml +
      colorXml +
      `<c:cat>${this.buildStrLitXml(categories)}</c:cat>` +
      `<c:val>${this.buildNumLitXml(values)}</c:val>` +
      '</c:ser>'
    );
  }

  private buildSeriesColorXml(color?: string): string {
    const normalized = this.normalizeHexColor(color);
    if (!normalized) {
      return '';
    }

    return `<c:spPr><a:solidFill><a:srgbClr val="${normalized}"/></a:solidFill></c:spPr>`;
  }

  private buildStrLitXml(values: string[]): string {
    const pointsXml = values
      .map((value, index) => `<c:pt idx="${index}"><c:v>${this.escapeXml(value)}</c:v></c:pt>`)
      .join('');
    return `<c:strLit><c:ptCount val="${values.length}"/>${pointsXml}</c:strLit>`;
  }

  private buildNumLitXml(values: number[]): string {
    const pointsXml = values
      .map((value, index) => `<c:pt idx="${index}"><c:v>${this.escapeXml(String(value))}</c:v></c:pt>`)
      .join('');
    return `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pointsXml}</c:numLit>`;
  }

  private tryParseNumeric(value: string, fallback: number): number {
    const parsed = Number.parseFloat(value);
    return Number.isFinite(parsed) ? parsed : fallback;
  }

  private buildAxisXml(
    categoryAxisId: string,
    valueAxisId: string,
    categoryTitle: string,
    valueTitle: string,
    options?: {
      yMin?: number | null;
      yMax?: number | null;
      showGridLines?: boolean;
    },
  ): string {
    const categoryTitleXml = categoryTitle.trim().length > 0
      ? `<c:title><c:tx><c:rich>${this.buildSimpleRichTextXml(categoryTitle)}</c:rich></c:tx><c:layout/></c:title>`
      : '';
    const valueTitleXml = valueTitle.trim().length > 0
      ? `<c:title><c:tx><c:rich>${this.buildSimpleRichTextXml(valueTitle)}</c:rich></c:tx><c:layout/></c:title>`
      : '';
    const majorGridLinesXml = options?.showGridLines === false ? '' : '<c:majorGridlines/>';
    const scalingMin = typeof options?.yMin === 'number' ? `<c:min val="${this.escapeAttribute(String(options.yMin))}"/>` : '';
    const scalingMax = typeof options?.yMax === 'number' ? `<c:max val="${this.escapeAttribute(String(options.yMax))}"/>` : '';

    const catAxXml =
      `<c:catAx><c:axId val="${this.escapeAttribute(categoryAxisId)}"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
      '<c:delete val="0"/><c:axPos val="b"/>' +
      categoryTitleXml +
      '<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>' +
      `<c:crossAx val="${this.escapeAttribute(valueAxisId)}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/></c:catAx>`;

    const valAxXml =
      `<c:valAx><c:axId val="${this.escapeAttribute(valueAxisId)}"/><c:scaling><c:orientation val="minMax"/>${scalingMin}${scalingMax}</c:scaling>` +
      '<c:delete val="0"/><c:axPos val="l"/>' +
      majorGridLinesXml +
      valueTitleXml +
      '<c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/>' +
      `<c:crossAx val="${this.escapeAttribute(categoryAxisId)}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;

    return catAxXml + valAxXml;
  }

  private buildSimpleRichTextXml(text: string): string {
    return (
      '<a:bodyPr/><a:lstStyle/>' +
      `<a:p><a:r><a:rPr lang="en-US"/><a:t>${this.escapeXml(text)}</a:t></a:r></a:p>`
    );
  }

  private mapLegendPosition(position: 'top' | 'bottom' | 'left' | 'right' | 'none' | undefined): 't' | 'b' | 'l' | 'r' {
    if (position === 'top') {
      return 't';
    }

    if (position === 'left') {
      return 'l';
    }

    if (position === 'right') {
      return 'r';
    }

    return 'b';
  }

  private buildDocumentRelationshipsXml(
    relationships: Array<{
      id: string;
      target: string;
      type: string;
      targetMode?: 'External';
    }>,
  ): string {
    const relationshipXml = relationships
      .map((rel) => {
        return (
          `<Relationship Id="${this.escapeAttribute(rel.id)}" ` +
          `Type="${this.escapeAttribute(rel.type)}" ` +
          `Target="${this.escapeAttribute(rel.target)}" ` +
          (rel.targetMode ? `TargetMode="${rel.targetMode}"/>` : '/>')
        );
      })
      .join('');

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      relationshipXml +
      '</Relationships>'
    );
  }

  private buildStylesXml(): string {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults>' +
      '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr/></w:pPrDefault>' +
      '</w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '</w:styles>'
    );
  }

  private buildNumberingXml(): string {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:lvlJc w:val="left"/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1">' +
      '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>' +
      '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/><w:lvlJc w:val="left"/></w:lvl>' +
      '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
      '</w:numbering>'
    );
  }

  private buildSettingsXml(hasEvenOddHeaderFooter: boolean, attachedTemplateRelId?: string): string {
    const evenOddXml = hasEvenOddHeaderFooter ? '<w:evenAndOddHeaders/>' : '';
    const attachedTemplateXml = attachedTemplateRelId
      ? `<w:attachedTemplate r:id="${this.escapeAttribute(attachedTemplateRelId)}"/>`
      : '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:settings xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
      'xmlns:oid="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ' +
      'mc:Ignorable="w14">' +
      attachedTemplateXml +
      evenOddXml +
      '</w:settings>'
    );
  }

  private buildSettingsRelationshipsXml(
    relationshipId: string,
    attachedTemplate: NonNullable<IDocumentModel['attachedTemplate']>,
  ): string {
    const relationshipType = attachedTemplate.relationshipType ?? ATTACHED_TEMPLATE_REL_TYPE;
    const targetMode = attachedTemplate.targetMode === 'External' ? ' TargetMode="External"' : '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="${this.escapeAttribute(relationshipId)}" Type="${this.escapeAttribute(relationshipType)}" Target="${this.escapeAttribute(attachedTemplate.target)}"${targetMode}/>` +
      '</Relationships>'
    );
  }

  private async ensureDocumentMainContentType(sourceFile: File, updates: Map<string, string | ArrayBuffer>): Promise<void> {
    const contentTypesXml = updates.get(CONTENT_TYPES_XML_PATH);
    const rawXml = typeof contentTypesXml === 'string'
      ? contentTypesXml
      : await this.zipExtractor.extractText(sourceFile, CONTENT_TYPES_XML_PATH);
    const doc = this.xmlParser.parse(rawXml);
    const overrideNodes = doc.getElementsByTagNameNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');

    let found = false;
    for (let i = 0; i < overrideNodes.length; i++) {
      const node = overrideNodes[i];
      if (node.getAttribute('PartName') === '/word/document.xml') {
        node.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml');
        found = true;
        break;
      }
    }

    if (!found) {
      const root = doc.documentElement;
      const override = doc.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
      override.setAttribute('PartName', '/word/document.xml');
      override.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml');
      root.appendChild(override);
    }

    updates.set(CONTENT_TYPES_XML_PATH, new XMLSerializer().serializeToString(doc));
  }

  private buildContentTypesXml(
    hasNumbering: boolean,
    includeSettings: boolean,
    includeBasicProperties: boolean,
    sectionPartPaths: string[],
    imageContentTypes: string[],
    chartPartPaths: string[],
  ): string {
    const numberingOverride = hasNumbering
      ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
      : '';
    const corePropsOverride = includeBasicProperties
      ? '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
      : '';
    const appPropsOverride = includeBasicProperties
      ? '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
      : '';
    const settingsOverride = includeSettings
      ? '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
      : '';
    const sectionOverrides = sectionPartPaths
      .map((path) => {
        const normalizedPath = `/${path}`;
        if (path.includes('/header')) {
          return `<Override PartName="${normalizedPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
        }

        if (path.includes('/footer')) {
          return `<Override PartName="${normalizedPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
        }

        return '';
      })
      .join('');
    const imageDefaults = imageContentTypes
      .map((contentType) => {
        const extension = this.imageExtensionFromContentType(contentType);
        return extension ? `<Default Extension="${extension}" ContentType="${contentType}"/>` : '';
      })
      .join('');
    const chartOverrides = chartPartPaths
      .map((path) => `<Override PartName="/${this.escapeAttribute(path)}" ContentType="${CHART_PART_CONTENT_TYPE}"/>`)
      .join('');

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      imageDefaults +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      settingsOverride +
      corePropsOverride +
      appPropsOverride +
      sectionOverrides +
      chartOverrides +
      numberingOverride +
      '</Types>'
    );
  }

  private buildRootRelationshipsXml(includeBasicProperties: boolean): string {
    const propertiesRelationships = includeBasicProperties
      ? `<Relationship Id="rId2" Type="${CORE_PROPERTIES_REL_TYPE}" Target="docProps/core.xml"/>` +
        `<Relationship Id="rId3" Type="${APP_PROPERTIES_REL_TYPE}" Target="docProps/app.xml"/>`
      : '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      propertiesRelationships +
      '</Relationships>'
    );
  }

  private buildCorePropertiesXml(fileName: string, options?: IDocumentSaveOptions): string {
    const created = new Date().toISOString();
    const title = options?.title ?? this.getDefaultTitle(fileName);
    const subject = options?.subject ?? '';
    const description = options?.description ?? '';
    const keywords = options?.keywords ?? '';
    const creator = options?.creator ?? 'WordDoc';
    const category = options?.category ?? '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
      'xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" ' +
      'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dc:title>${this.escapeXml(title)}</dc:title>` +
      `<dc:subject>${this.escapeXml(subject)}</dc:subject>` +
      `<dc:creator>${this.escapeXml(creator)}</dc:creator>` +
      '<cp:lastModifiedBy>WordDoc</cp:lastModifiedBy>' +
      `<cp:keywords>${this.escapeXml(keywords)}</cp:keywords>` +
      `<dc:description>${this.escapeXml(description)}</dc:description>` +
      `<cp:category>${this.escapeXml(category)}</cp:category>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${created}</dcterms:created>` +
      `<dcterms:modified xsi:type="dcterms:W3CDTF">${created}</dcterms:modified>` +
      '</cp:coreProperties>'
    );
  }

  private buildAppPropertiesXml(options?: IDocumentSaveOptions): string {
    const company = options?.company ?? '';
    const manager = options?.manager ?? '';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>WordDoc</Application>' +
      '<DocSecurity>0</DocSecurity>' +
      '<ScaleCrop>false</ScaleCrop>' +
      `<Manager>${this.escapeXml(manager)}</Manager>` +
      `<Company>${this.escapeXml(company)}</Company>` +
      '<LinksUpToDate>false</LinksUpToDate>' +
      '<SharedDoc>false</SharedDoc>' +
      '<HyperlinksChanged>false</HyperlinksChanged>' +
      '<AppVersion>1.0</AppVersion>' +
      '</Properties>'
    );
  }

  private getDefaultTitle(fileName: string): string {
    return fileName.replace(/\.docx$/i, '') || 'Document';
  }

  private modelHasNumbering(model: IDocumentModel): boolean {
    const stack = [...model.body];

    while (stack.length > 0) {
      const element = stack.pop();
      if (!element) {
        continue;
      }

      if (element.type === ElementType.Paragraph) {
        const paragraph = element as IDocumentElement & { numberingFormat?: string };
        if (paragraph.numberingFormat && paragraph.numberingFormat !== 'none') {
          return true;
        }
      }

      stack.push(...element.children);
    }

    return false;
  }

  private serializeBodyWithSections(
    model: IDocumentModel,
    context: ISerializationContext,
    sections: ISerializedSection[],
  ): string {
    const bodyParts: string[] = [];
    const sectionByEndIndex = new Map<number, ISerializedSection>();
    const coverPageByStartIndex = new Map<number, { startBodyIndex: number; endBodyIndex: number }>();
    const coverPageByEndIndex = new Map<number, { startBodyIndex: number; endBodyIndex: number }>();

    sections.forEach((section) => {
      sectionByEndIndex.set(section.endBodyIndex, section);
    });

    (model.coverPageRanges ?? []).forEach((range) => {
      coverPageByStartIndex.set(range.startBodyIndex, range);
      coverPageByEndIndex.set(range.endBodyIndex, range);
    });

    for (let i = 0; i < model.body.length; i++) {
      if (coverPageByStartIndex.has(i)) {
        bodyParts.push(this.serializeCoverPageStart());
      }

      bodyParts.push(this.serializeBodyElement(model.body[i], context));

      if (coverPageByEndIndex.has(i)) {
        bodyParts.push(this.serializeCoverPageEnd());
      }

      const section = sectionByEndIndex.get(i);
      if (section && i < model.body.length - 1) {
        bodyParts.push(this.serializeSectionBreakParagraph(section));
      }
    }

    const finalSection = sections.length > 0 ? sections[sections.length - 1] : this.createFallbackSection(model.layout);
    bodyParts.push(this.serializeSectionProperties(finalSection));

    return bodyParts.join('');
  }

  private serializeCoverPageStart(): string {
    return (
      '<w:sdt>' +
      '<w:sdtPr>' +
      '<w:alias w:val="Cover Page"/>' +
      '<w:docPartObj><w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj>' +
      '</w:sdtPr>' +
      '<w:sdtContent>'
    );
  }

  private serializeCoverPageEnd(): string {
    return '</w:sdtContent></w:sdt>';
  }

  private prepareSectionsForSerialization(
    model: IDocumentModel,
    context: ISerializationContext,
    sectionPartEntries: Map<string, string | ArrayBuffer>,
  ): ISerializedSection[] {
    const sections = this.normalizeSections(model);
    if (sections.length === 0) {
      return [this.createFallbackSection(model.layout)];
    }

    let headerPartIndex = 1;
    let footerPartIndex = 1;

    return sections.map((section) => {
      const headerRelIds = this.serializeHeaderFooterReferences(
        section.headers,
        true,
        context,
        sectionPartEntries,
        () => headerPartIndex++,
      );
      const footerRelIds = this.serializeHeaderFooterReferences(
        section.footers,
        false,
        context,
        sectionPartEntries,
        () => footerPartIndex++,
      );

      return {
        endBodyIndex: section.endBodyIndex,
        layout: section.layout,
        hasFirstPageHeaderFooter: section.hasFirstPageHeaderFooter,
        headerRelIds,
        footerRelIds,
      };
    });
  }

  private normalizeSections(model: IDocumentModel): Array<{
    endBodyIndex: number;
    layout?: IDocumentLayout;
    headers: IDocumentSection['headers'];
    footers: IDocumentSection['footers'];
    hasFirstPageHeaderFooter: boolean;
  }> {
    const bodyEnd = Math.max(0, model.body.length - 1);

    if (!model.sections || model.sections.length === 0) {
      return [
        {
          endBodyIndex: bodyEnd,
          layout: model.layout,
          headers: model.headers,
          footers: model.footers,
          hasFirstPageHeaderFooter: model.hasFirstPageHeaderFooter,
        },
      ];
    }

    const normalized = model.sections
      .map((section) => ({
        endBodyIndex: Math.min(bodyEnd, Math.max(section.startBodyIndex, section.endBodyIndex)),
        layout: section.layout,
        headers: section.headers,
        footers: section.footers,
        hasFirstPageHeaderFooter: section.hasFirstPageHeaderFooter,
      }))
      .filter((section) => section.endBodyIndex >= 0)
      .sort((a, b) => a.endBodyIndex - b.endBodyIndex);

    if (normalized.length === 0) {
      return [
        {
          endBodyIndex: bodyEnd,
          layout: model.layout,
          headers: model.headers,
          footers: model.footers,
          hasFirstPageHeaderFooter: model.hasFirstPageHeaderFooter,
        },
      ];
    }

    if (normalized[normalized.length - 1].endBodyIndex < bodyEnd) {
      normalized.push({
        endBodyIndex: bodyEnd,
        layout: normalized[normalized.length - 1].layout,
        headers: normalized[normalized.length - 1].headers,
        footers: normalized[normalized.length - 1].footers,
        hasFirstPageHeaderFooter: normalized[normalized.length - 1].hasFirstPageHeaderFooter,
      });
    }

    return normalized;
  }

  private createFallbackSection(layout?: IDocumentLayout): ISerializedSection {
    return {
      endBodyIndex: Number.MAX_SAFE_INTEGER,
      layout,
      hasFirstPageHeaderFooter: false,
      headerRelIds: { default: undefined, first: undefined, even: undefined },
      footerRelIds: { default: undefined, first: undefined, even: undefined },
    };
  }

  private serializeSectionBreakParagraph(section: ISerializedSection): string {
    return `<w:p><w:pPr>${this.serializeSectionProperties(section)}</w:pPr></w:p>`;
  }

  private serializeHeaderFooterReferences(
    set: { default: IDocumentElement[]; first?: IDocumentElement[]; even?: IDocumentElement[] },
    isHeader: boolean,
    context: ISerializationContext,
    entries: Map<string, string | ArrayBuffer>,
    getNextIndex: () => number,
  ): Record<'default' | 'first' | 'even', string | undefined> {
    const relIds: Record<'default' | 'first' | 'even', string | undefined> = {
      default: undefined,
      first: undefined,
      even: undefined,
    };

    const variants: Array<'default' | 'first' | 'even'> = ['default', 'first', 'even'];
    for (const variant of variants) {
      const elements = variant === 'default' ? set.default : set[variant];
      if (!elements || elements.length === 0) {
        continue;
      }

      const partIndex = getNextIndex();
      const fileName = `${isHeader ? 'header' : 'footer'}${partIndex}.xml`;
      const partPath = `word/${fileName}`;
      const relId = `rId${context.nextRelationshipId++}`;

      entries.set(partPath, this.serializeHeaderFooterPart(elements, isHeader));
      context.relationships.push({
        id: relId,
        target: fileName,
        type: isHeader ? HEADER_REL_TYPE : FOOTER_REL_TYPE,
      });

      relIds[variant] = relId;
    }

    return relIds;
  }

  private serializeHeaderFooterPart(elements: IDocumentElement[], isHeader: boolean): string {
    const rootTag = isHeader ? 'w:hdr' : 'w:ftr';
    const content = elements.length > 0
      ? elements
        .map((element) => this.serializeBodyElement(element, {
        hyperlinkIdsByHref: new Map<string, string>(),
        imagePartBySource: new Map<string, { relId: string; target: string }>(),
        imageContentTypes: new Set<string>(),
        mediaEntries: new Map<string, ArrayBuffer>(),
          chartEntries: new Map<string, string>(),
        relationships: [],
        nextRelationshipId: 1,
      }))
        .join('')
      : '<w:p/>';

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<${rootTag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      content +
      `</${rootTag}>`
    );
  }

  private serializeSectionProperties(section: ISerializedSection): string {
    const layout = section.layout;
    const pageWidthTwips = this.pxToTwips(layout?.pageWidthPx, 12240);
    const pageHeightTwips = this.pxToTwips(layout?.pageHeightPx, 15840);
    const marginTopTwips = this.pxToTwips(this.resolvePagePaddingPx(layout, 'paddingTopPx', 'marginTopPx'), 1440);
    const marginRightTwips = this.pxToTwips(this.resolvePagePaddingPx(layout, 'paddingRightPx', 'marginRightPx'), 1440);
    const marginBottomTwips = this.pxToTwips(this.resolvePagePaddingPx(layout, 'paddingBottomPx', 'marginBottomPx'), 1440);
    const marginLeftTwips = this.pxToTwips(this.resolvePagePaddingPx(layout, 'paddingLeftPx', 'marginLeftPx'), 1440);
    const headerDistanceTwips = this.pxToTwips(layout?.headerDistancePx, 720);
    const footerDistanceTwips = this.pxToTwips(layout?.footerDistancePx, 720);
    const columnCount = this.resolveColumnCount(layout?.columnCount);
    const columnGapTwips = this.pxToTwips(layout?.columnGapPx, 720);
    const columnSeparator = layout?.columnSeparator === true;
    const hasExplicitColumns = columnCount > 1 || columnSeparator || layout?.columnGapPx !== undefined;
    const colsXml = hasExplicitColumns
      ? `<w:cols w:num="${columnCount}" w:space="${columnGapTwips}"${columnSeparator ? ' w:sep="1"' : ''}/>`
      : '';
    const headerReferences = this.serializeSectionReferenceXml(section.headerRelIds, 'headerReference');
    const footerReferences = this.serializeSectionReferenceXml(section.footerRelIds, 'footerReference');
    const firstPageXml = section.hasFirstPageHeaderFooter ? '<w:titlePg/>' : '';

    return (
      '<w:sectPr>' +
      headerReferences +
      footerReferences +
      firstPageXml +
      `<w:pgSz w:w="${pageWidthTwips}" w:h="${pageHeightTwips}"/>` +
      `<w:pgMar w:top="${marginTopTwips}" w:right="${marginRightTwips}" w:bottom="${marginBottomTwips}" w:left="${marginLeftTwips}" w:header="${headerDistanceTwips}" w:footer="${footerDistanceTwips}" w:gutter="0"/>` +
      colsXml +
      '</w:sectPr>'
    );
  }

  private serializeSectionReferenceXml(
    refs: Record<'default' | 'first' | 'even', string | undefined>,
    tagName: 'headerReference' | 'footerReference',
  ): string {
    const variants: Array<'default' | 'first' | 'even'> = ['default', 'first', 'even'];
    return variants
      .filter((variant) => refs[variant])
      .map((variant) => `<w:${tagName} w:type="${variant}" r:id="${refs[variant]}"/>`)
      .join('');
  }

  private resolveColumnCount(value: number | undefined): number {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 1) {
      return 1;
    }

    return Math.floor(value);
  }

  private pxToTwips(value: number | undefined, fallback: number): number {
    if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0) {
      return fallback;
    }

    return Math.round(value * 15);
  }

  private serializeParagraphSpacing(marginTop?: string, marginBottom?: string): string {
    const before = this.parseTwipsFromStyleValue(marginTop);
    const after = this.parseTwipsFromStyleValue(marginBottom);
    if (before === null && after === null) {
      return '';
    }

    const beforePart = before !== null ? ` w:before="${before}"` : '';
    const afterPart = after !== null ? ` w:after="${after}"` : '';
    return `<w:spacing${beforePart}${afterPart}/>`;
  }

  private serializeParagraphIndentation(marginLeft?: string, marginRight?: string, textIndent?: string): string {
    const left = this.parseTwipsFromStyleValue(marginLeft);
    const right = this.parseTwipsFromStyleValue(marginRight);
    const indent = this.parseTwipsFromStyleValue(textIndent);
    if (left === null && right === null && indent === null) {
      return '';
    }

    const leftPart = left !== null ? ` w:left="${left}"` : '';
    const rightPart = right !== null ? ` w:right="${right}"` : '';
    const indentPart = indent === null
      ? ''
      : indent >= 0
        ? ` w:firstLine="${indent}"`
        : ` w:hanging="${Math.abs(indent)}"`;
    return `<w:ind${leftPart}${rightPart}${indentPart}/>`;
  }

  private serializeParagraphBorders(style: IDocumentElement['style']): string {
    const top = this.serializeParagraphBorderSide('top', style.borderTop, style.paddingTop);
    const right = this.serializeParagraphBorderSide('right', style.borderRight, style.paddingRight);
    const bottom = this.serializeParagraphBorderSide('bottom', style.borderBottom, style.paddingBottom);
    const left = this.serializeParagraphBorderSide('left', style.borderLeft, style.paddingLeft);
    const content = [top, right, bottom, left].join('');
    return content ? `<w:pBdr>${content}</w:pBdr>` : '';
  }

  private serializeParagraphBorderSide(
    side: 'top' | 'right' | 'bottom' | 'left',
    border?: string,
    padding?: string,
  ): string {
    if (!border && !padding) {
      return '';
    }

    const parsedBorder = this.parseBorderStyle(border);
    if (!parsedBorder) {
      return '';
    }

    const space = this.parseBorderSpace(padding);
    const spacePart = space > 0 ? ` w:space="${space}"` : '';
    return `<w:${side} w:val="${parsedBorder.val}" w:sz="${parsedBorder.sz}"${spacePart} w:color="${parsedBorder.color}"/>`;
  }

  private parseBorderStyle(border?: string): { val: string; sz: number; color: string } | null {
    if (!border) {
      return null;
    }

    const parts = border.trim().split(/\s+/);
    if (parts.length < 3) {
      return null;
    }

    const [widthPart, stylePart, colorPart] = parts;
    const widthMatch = /^([0-9]+(?:\.[0-9]+)?)(px|pt)$/i.exec(widthPart);
    if (!widthMatch) {
      return null;
    }

    const widthValue = Number.parseFloat(widthMatch[1]);
    if (!Number.isFinite(widthValue) || widthValue <= 0) {
      return null;
    }

    const widthInPoints = widthMatch[2].toLowerCase() === 'px' ? widthValue * 0.75 : widthValue;
    const sz = Math.max(2, Math.round(widthInPoints * 8));

    const borderStyleMap: Record<string, string> = {
      dashed: 'dashed',
      dotted: 'dotted',
      double: 'double',
      solid: 'single',
    };

    const color = colorPart.replace('#', '').toUpperCase();
    return {
      val: borderStyleMap[stylePart.toLowerCase()] ?? 'single',
      sz,
      color: /^[0-9A-F]{6}$/i.test(color) ? color : '000000',
    };
  }

  private parseBorderSpace(value?: string): number {
    const twips = this.parseTwipsFromStyleValue(value);
    if (twips === null) {
      return 0;
    }

    return Math.max(0, Math.round(twips / 20));
  }

  private normalizeHexColor(color?: string): string | null {
    if (!color) {
      return null;
    }

    const normalized = color.replace('#', '').toUpperCase();
    return /^[0-9A-F]{6}$/i.test(normalized) ? normalized : null;
  }

  private resolvePagePaddingPx(
    layout: IDocumentLayout | undefined,
    paddingKey: 'paddingTopPx' | 'paddingRightPx' | 'paddingBottomPx' | 'paddingLeftPx',
    legacyMarginKey: 'marginTopPx' | 'marginRightPx' | 'marginBottomPx' | 'marginLeftPx',
  ): number | undefined {
    if (!layout) {
      return undefined;
    }

    return typeof layout[paddingKey] === 'number' ? layout[paddingKey] : layout[legacyMarginKey];
  }

  private parseTwipsFromStyleValue(value?: string): number | null {
    if (!value) {
      return null;
    }

    const match = /^\s*([0-9]+(?:\.[0-9]+)?)\s*(pt|px)?\s*$/i.exec(value);
    if (!match) {
      return null;
    }

    const numeric = Number.parseFloat(match[1]);
    if (!Number.isFinite(numeric)) {
      return null;
    }

    const unit = (match[2] ?? 'pt').toLowerCase();
    if (unit === 'px') {
      return this.pxToTwips(numeric, 0);
    }

    return Math.round(numeric * 20);
  }

  private mapAlignmentValue(alignment?: string): 'left' | 'center' | 'right' | 'both' | null {
    if (!alignment) {
      return null;
    }

    const normalized = alignment.toLowerCase();
    if (normalized === 'justify') {
      return 'both';
    }

    if (normalized === 'left' || normalized === 'center' || normalized === 'right') {
      return normalized;
    }

    return null;
  }

  private escapeXml(value: string): string {
    return value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  private escapeAttribute(value: string): string {
    return this.escapeXml(value);
  }

  private async tryLoadRels(sourceFile: File): Promise<Document> {
    try {
      const relsXml = await this.zipExtractor.extractText(sourceFile, DOCUMENT_RELS_XML_PATH);
      return this.xmlParser.parse(relsXml);
    } catch {
      return this.xmlParser.parse(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
      );
    }
  }

  private async createImageUpdateContext(sourceFile: File): Promise<IImageUpdateContext> {
    let contentTypesDoc: Document;
    try {
      const contentTypesXml = await this.zipExtractor.extractText(sourceFile, CONTENT_TYPES_XML_PATH);
      contentTypesDoc = this.xmlParser.parse(contentTypesXml);
    } catch {
      contentTypesDoc = this.xmlParser.parse(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '</Types>',
      );
    }

    return {
      mediaUpdates: new Map<string, ArrayBuffer>(),
      mediaTargets: new Set<string>(),
      chartUpdates: new Map<string, string>(),
      chartTargets: new Set<string>(),
      contentTypesDoc,
      contentTypesChanged: false,
    };
  }

  private collectExistingImageTargets(relsDoc: Document): string[] {
    const root = this.getRelationshipsRoot(relsDoc);
    const relationships = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.rels && node.localName === 'Relationship';
    });

    return relationships
      .filter((relationship) => relationship.getAttribute('Type') === IMAGE_REL_TYPE)
      .map((relationship) => relationship.getAttribute('Target') ?? '')
      .filter((target) => target.length > 0);
  }

  private collectExistingChartTargets(relsDoc: Document): string[] {
    const root = this.getRelationshipsRoot(relsDoc);
    const relationships = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.rels && node.localName === 'Relationship';
    });

    return relationships
      .filter((relationship) => relationship.getAttribute('Type') === CHART_REL_TYPE)
      .map((relationship) => relationship.getAttribute('Target') ?? '')
      .filter((target) => target.length > 0);
  }

  private applyCommand(
    documentDoc: Document,
    relsDoc: Document,
    command: IEditCommand,
    imageUpdateContext: IImageUpdateContext | null,
  ): {
    documentChanged: boolean;
    relsChanged: boolean;
    relsDoc: Document;
  } {
    switch (command.type) {
      case 'updateRunText':
        return {
          documentChanged: this.updateRunText(documentDoc, command.path[0], command.path[1], command.text),
          relsChanged: false,
          relsDoc,
        };
      case 'toggleInlineStyle':
        return {
          documentChanged: this.toggleInlineStyle(documentDoc, command.path[0], command.path[1], command.style, command.enabled),
          relsChanged: false,
          relsDoc,
        };
      case 'insertParagraph':
        return {
          documentChanged: this.insertParagraph(documentDoc, command.index, command.text ?? ''),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteParagraph':
        return {
          documentChanged: this.deleteParagraph(documentDoc, command.index),
          relsChanged: false,
          relsDoc,
        };
      case 'updateTableCellText':
        return {
          documentChanged: this.updateTableCellText(documentDoc, command.path[0], command.path[1], command.path[2], command.text),
          relsChanged: false,
          relsDoc,
        };
      case 'setRunFontFamily':
        return {
          documentChanged: this.setRunFontFamily(documentDoc, command.path[0], command.path[1], command.fontFamily),
          relsChanged: false,
          relsDoc,
        };
      case 'setRunFontSize':
        return {
          documentChanged: this.setRunFontSize(documentDoc, command.path[0], command.path[1], command.fontSize),
          relsChanged: false,
          relsDoc,
        };
      case 'setRunColor':
        return {
          documentChanged: this.setRunColor(documentDoc, command.path[0], command.path[1], command.color),
          relsChanged: false,
          relsDoc,
        };
      case 'setRunHighlightColor':
        return {
          documentChanged: this.setRunHighlightColor(documentDoc, command.path[0], command.path[1], command.color),
          relsChanged: false,
          relsDoc,
        };
      case 'setParagraphHeaderStyle':
        return {
          documentChanged: this.setParagraphHeaderStyle(documentDoc, command.index, command.level),
          relsChanged: false,
          relsDoc,
        };
      case 'setParagraphAlignment':
        return {
          documentChanged: this.setParagraphAlignment(documentDoc, command.index, command.alignment),
          relsChanged: false,
          relsDoc,
        };
      case 'insertLineBreak':
        return {
          documentChanged: this.insertInlineRunAfter(documentDoc, command.path[0], command.path[1], 'br'),
          relsChanged: false,
          relsDoc,
        };
      case 'insertPageBreak':
        return {
          documentChanged: this.insertInlineRunAfter(documentDoc, command.path[0], command.path[1], 'br', 'page'),
          relsChanged: false,
          relsDoc,
        };
      case 'insertColumnBreak':
        return {
          documentChanged: this.insertInlineRunAfter(documentDoc, command.path[0], command.path[1], 'br', 'column'),
          relsChanged: false,
          relsDoc,
        };
      case 'insertTab':
        return {
          documentChanged: this.insertInlineRunAfter(documentDoc, command.path[0], command.path[1], 'tab'),
          relsChanged: false,
          relsDoc,
        };
      case 'insertImage': {
        const update = this.insertImage(
          documentDoc,
          relsDoc,
          command.path[0],
          command.path[1],
          command.dataUrl,
          command.alt,
          command.widthPx,
          command.heightPx,
          imageUpdateContext,
        );
        return {
          documentChanged: update.documentChanged,
          relsChanged: update.relsChanged,
          relsDoc: update.relsDoc,
        };
      }
      case 'moveImage':
        return {
          documentChanged: this.moveImage(documentDoc, command.fromPath[0], command.fromPath[1], command.toPath[0], command.toPath[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'moveChart':
        return {
          documentChanged: this.moveImage(documentDoc, command.fromPath[0], command.fromPath[1], command.toPath[0], command.toPath[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'resizeImage':
        return {
          documentChanged: this.resizeImage(documentDoc, command.path[0], command.path[1], command.widthPx, command.heightPx),
          relsChanged: false,
          relsDoc,
        };
      case 'updateImageSettings': {
        const imgUpdate = this.updateImageSettings(
          documentDoc,
          relsDoc,
          command.path[0],
          command.path[1],
          command.widthPx,
          command.heightPx,
          command.cropLeft,
          command.cropTop,
          command.cropRight,
          command.cropBottom,
          command.shadow,
          command.transparency,
          command.hyperlink,
        );
        return imgUpdate;
      }
      case 'resizeChart':
        return {
          documentChanged: this.resizeImage(documentDoc, command.path[0], command.path[1], command.widthPx, command.heightPx),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteImage':
        return {
          documentChanged: this.deleteImage(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteShape':
        return {
          documentChanged: this.deleteImage(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteChart':
        return {
          documentChanged: this.deleteImage(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'insertChart': {
        const update = this.insertChart(
          documentDoc,
          relsDoc,
          command.path[0],
          command.path[1],
          command.userChart,
          command.widthPx,
          command.heightPx,
          imageUpdateContext,
        );
        return {
          documentChanged: update.documentChanged,
          relsChanged: update.relsChanged,
          relsDoc: update.relsDoc,
        };
      }
      case 'updateChart': {
        const update = this.updateChart(
          documentDoc,
          relsDoc,
          command.path[0],
          command.path[1],
          command.userChart,
          imageUpdateContext,
        );
        return {
          documentChanged: update.documentChanged,
          relsChanged: update.relsChanged,
          relsDoc: update.relsDoc,
        };
      }
      case 'insertTableRow':
        return {
          documentChanged: this.insertTableRow(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteTableRow':
        return {
          documentChanged: this.deleteTableRow(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'addHyperlink': {
        const update = this.addHyperlink(documentDoc, relsDoc, command.path[0], command.path[1], command.href, command.text);
        return {
          documentChanged: update.documentChanged,
          relsChanged: update.relsChanged,
          relsDoc: update.relsDoc,
        };
      }
      case 'updateHyperlink': {
        const update = this.updateHyperlink(documentDoc, relsDoc, command.path[0], command.path[1], command.href, command.text);
        return {
          documentChanged: update.documentChanged,
          relsChanged: update.relsChanged,
          relsDoc: update.relsDoc,
        };
      }
      case 'removeHyperlink':
        return {
          documentChanged: this.removeHyperlink(documentDoc, command.path[0], command.path[1]),
          relsChanged: false,
          relsDoc,
        };
      case 'setParagraphList':
        return {
          documentChanged: this.setParagraphList(documentDoc, command.index, command.listType, command.level ?? 0),
          relsChanged: false,
          relsDoc,
        };
      case 'insertTableCell':
        return {
          documentChanged: this.insertTableCell(documentDoc, command.path[0], command.path[1], command.path[2]),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteTableCell':
        return {
          documentChanged: this.deleteTableCell(documentDoc, command.path[0], command.path[1], command.path[2]),
          relsChanged: false,
          relsDoc,
        };
      case 'insertTable':
        return {
          documentChanged: this.insertTable(documentDoc, command.index, command.rows ?? 3, command.columns ?? 3),
          relsChanged: false,
          relsDoc,
        };
      case 'mergeTableCells':
        return {
          documentChanged: this.mergeTableCells(documentDoc, command.tableIndex, command.cellPaths),
          relsChanged: false,
          relsDoc,
        };
      case 'unmergeTableCell':
        return {
          documentChanged: this.unmergeTableCell(documentDoc, command.tableIndex, command.rowIndex, command.cellIndex),
          relsChanged: false,
          relsDoc,
        };
      case 'mergeTableRows':
        return {
          documentChanged: this.mergeTableRows(documentDoc, command.tableIndex, command.rowIndexes),
          relsChanged: false,
          relsDoc,
        };
      case 'mergeTableColumns':
        return {
          documentChanged: this.mergeTableColumns(documentDoc, command.tableIndex, command.columnIndexes),
          relsChanged: false,
          relsDoc,
        };
      case 'insertTableColumn':
        return {
          documentChanged: this.insertTableColumn(documentDoc, command.tableIndex, command.columnIndex),
          relsChanged: false,
          relsDoc,
        };
      case 'deleteTableColumn':
        return {
          documentChanged: this.deleteTableColumn(documentDoc, command.tableIndex, command.columnIndex),
          relsChanged: false,
          relsDoc,
        };
      case 'setTableColumnWidth':
        return {
          documentChanged: this.setTableColumnWidth(documentDoc, command.tableIndex, command.columnIndex, command.width),
          relsChanged: false,
          relsDoc,
        };
      case 'setTableRowHeight':
        return {
          documentChanged: this.setTableRowHeight(documentDoc, command.tableIndex, command.rowIndex, command.height, command.heightRule),
          relsChanged: false,
          relsDoc,
        };
      case 'setTableTheme':
        return {
          documentChanged: false, // no OOXML theme needed
          relsChanged: false,
          relsDoc,
        };
      case 'splitParagraph':
        return {
          documentChanged: this.splitParagraph(documentDoc, command.paragraphIndex, command.runIndex, command.charOffset),
          relsChanged: false,
          relsDoc,
        };
      default:
        return {
          documentChanged: false,
          relsChanged: false,
          relsDoc,
        };
    }
  }

  private getDocumentBody(doc: Document): Element | null {
    return doc.getElementsByTagNameNS(NAMESPACES.w, 'body').item(0);
  }

  private getSupportedBodyChildren(body: Element): Element[] {
    return Array.from(body.childNodes).filter((node): node is Element => {
      return (
        node instanceof Element &&
        node.namespaceURI === NAMESPACES.w &&
        (node.localName === 'p' || node.localName === 'tbl') &&
        !this.isSectionBreakOnlyParagraph(node)
      );
    });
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

  private getBodyChild(doc: Document, bodyIndex: number): Element | null {
    const body = this.getDocumentBody(doc);
    if (!body || bodyIndex < 0) {
      return null;
    }

    const supported = this.getSupportedBodyChildren(body);
    return supported[bodyIndex] ?? null;
  }

  private getParagraph(doc: Document, bodyIndex: number): Element | null {
    const element = this.getBodyChild(doc, bodyIndex);
    return element && element.localName === 'p' ? element : null;
  }

  private getTable(doc: Document, bodyIndex: number): Element | null {
    const element = this.getBodyChild(doc, bodyIndex);
    return element && element.localName === 'tbl' ? element : null;
  }

  private getParagraphChildren(paragraph: Element): Element[] {
    return Array.from(paragraph.childNodes).filter((node): node is Element => {
      return (
        node instanceof Element &&
        node.namespaceURI === NAMESPACES.w &&
        (node.localName === 'r' || node.localName === 'hyperlink' || node.localName === 'fldSimple')
      );
    });
  }

  private getTableRows(table: Element): Element[] {
    return Array.from(table.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.w && node.localName === 'tr';
    });
  }

  private getRowCells(row: Element): Element[] {
    return Array.from(row.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.w && node.localName === 'tc';
    });
  }

  private findDirectChild(parent: Element, localName: string, namespace: string = NAMESPACES.w): Element | null {
    for (const child of Array.from(parent.childNodes)) {
      if (child instanceof Element && child.namespaceURI === namespace && child.localName === localName) {
        return child;
      }
    }

    return null;
  }

  private getOrCreateDirectChild(parent: Element, localName: string): Element {
    const existing = this.findDirectChild(parent, localName);
    if (existing) {
      return existing;
    }

    const child = parent.ownerDocument.createElementNS(NAMESPACES.w, `w:${localName}`);
    parent.insertBefore(child, parent.firstChild);
    return child;
  }

  private getOrCreateRunProperty(run: Element, localName: string): Element {
    const rPr = this.getOrCreateDirectChild(run, 'rPr');
    const existing = this.findDirectChild(rPr, localName);
    if (existing) {
      return existing;
    }

    const property = run.ownerDocument.createElementNS(NAMESPACES.w, `w:${localName}`);
    rPr.appendChild(property);
    return property;
  }

  private removeRunProperty(run: Element, localName: string): boolean {
    const rPr = this.findDirectChild(run, 'rPr');
    if (!rPr) {
      return false;
    }

    const target = this.findDirectChild(rPr, localName);
    if (!target) {
      return false;
    }

    rPr.removeChild(target);
    return true;
  }

  private getInlineRun(paragraph: Element, childIndex: number): Element | null {
    if (childIndex < 0) {
      return null;
    }

    const child = this.getParagraphChildren(paragraph)[childIndex];
    if (!child || child.localName !== 'r') {
      return null;
    }

    return child;
  }

  private getInlineHyperlink(paragraph: Element, childIndex: number): Element | null {
    if (childIndex < 0) {
      return null;
    }

    const child = this.getParagraphChildren(paragraph)[childIndex];
    if (!child || child.localName !== 'hyperlink') {
      return null;
    }

    return child;
  }

  private setRunText(run: Element, text: string): boolean {
    const doc = run.ownerDocument;
    const textNodes = Array.from(run.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.w && node.localName === 't';
    });

    let textElement = textNodes[0] ?? null;
    if (!textElement) {
      textElement = doc.createElementNS(NAMESPACES.w, 'w:t');
      const rPr = this.findDirectChild(run, 'rPr');
      if (rPr && rPr.nextSibling) {
        run.insertBefore(textElement, rPr.nextSibling);
      } else {
        run.appendChild(textElement);
      }
    }

    for (let i = 1; i < textNodes.length; i++) {
      run.removeChild(textNodes[i]);
    }

    const previous = textElement.textContent ?? '';
    if (previous === text) {
      return false;
    }

    textElement.textContent = text;
    if (/^\s|\s$/.test(text)) {
      textElement.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    } else {
      textElement.removeAttributeNS('http://www.w3.org/XML/1998/namespace', 'space');
      textElement.removeAttribute('xml:space');
    }

    return true;
  }

  private updateRunText(doc: Document, bodyIndex: number, childIndex: number, text: string): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    return this.setRunText(run, text);
  }

  private toggleInlineStyle(
    doc: Document,
    bodyIndex: number,
    childIndex: number,
    style: 'bold' | 'italic' | 'underline',
    enabled?: boolean,
  ): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    const map: Record<'bold' | 'italic' | 'underline', 'b' | 'i' | 'u'> = {
      bold: 'b',
      italic: 'i',
      underline: 'u',
    };

    const localName = map[style];
    const rPr = this.getOrCreateDirectChild(run, 'rPr');
    const prop = this.findDirectChild(rPr, localName);

    const currentlyEnabled =
      localName === 'u'
        ? !!prop && (prop.getAttributeNS(NAMESPACES.w, 'val') ?? prop.getAttribute('w:val') ?? 'single') !== 'none'
        : !!prop && (prop.getAttributeNS(NAMESPACES.w, 'val') ?? prop.getAttribute('w:val') ?? 'true') !== 'false';

    const shouldEnable = enabled ?? !currentlyEnabled;
    if (shouldEnable === currentlyEnabled) {
      return false;
    }

    if (shouldEnable) {
      const target = prop ?? run.ownerDocument.createElementNS(NAMESPACES.w, `w:${localName}`);
      if (!prop) {
        rPr.appendChild(target);
      }

      if (localName === 'u') {
        target.setAttributeNS(NAMESPACES.w, 'w:val', 'single');
      } else {
        target.removeAttributeNS(NAMESPACES.w, 'val');
        target.removeAttribute('w:val');
      }

      return true;
    }

    if (prop) {
      rPr.removeChild(prop);
      return true;
    }

    return false;
  }

  private setRunFontFamily(doc: Document, bodyIndex: number, childIndex: number, fontFamily: string): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    const rFonts = this.getOrCreateRunProperty(run, 'rFonts');
    const previous = rFonts.getAttributeNS(NAMESPACES.w, 'ascii') ?? rFonts.getAttribute('w:ascii');
    if (previous === fontFamily) {
      return false;
    }

    rFonts.setAttributeNS(NAMESPACES.w, 'w:ascii', fontFamily);
    rFonts.setAttributeNS(NAMESPACES.w, 'w:hAnsi', fontFamily);
    return true;
  }

  private setRunFontSize(doc: Document, bodyIndex: number, childIndex: number, fontSize: string): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    const halfPoints = this.parseHalfPoints(fontSize);
    if (!halfPoints) {
      return false;
    }

    const sz = this.getOrCreateRunProperty(run, 'sz');
    const previous = sz.getAttributeNS(NAMESPACES.w, 'val') ?? sz.getAttribute('w:val');
    if (previous === String(halfPoints)) {
      return false;
    }

    sz.setAttributeNS(NAMESPACES.w, 'w:val', String(halfPoints));
    return true;
  }

  private setRunColor(doc: Document, bodyIndex: number, childIndex: number, color: string): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    const normalized = color.replace('#', '').toUpperCase();
    const colorElement = this.getOrCreateRunProperty(run, 'color');
    const previous = colorElement.getAttributeNS(NAMESPACES.w, 'val') ?? colorElement.getAttribute('w:val');
    if (previous === normalized) {
      return false;
    }

    colorElement.setAttributeNS(NAMESPACES.w, 'w:val', normalized);
    return true;
  }

  private setRunHighlightColor(doc: Document, bodyIndex: number, childIndex: number, color: string): boolean {
    const paragraph = this.getParagraph(doc, bodyIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run) {
      return false;
    }

    const normalized = color.replace('#', '').toUpperCase();
    const shdElement = this.getOrCreateRunProperty(run, 'shd');
    const previous = shdElement.getAttributeNS(NAMESPACES.w, 'fill') ?? shdElement.getAttribute('w:fill');
    if (previous === normalized) {
      return false;
    }

    shdElement.setAttributeNS(NAMESPACES.w, 'w:val', 'clear');
    shdElement.setAttributeNS(NAMESPACES.w, 'w:color', 'auto');
    shdElement.setAttributeNS(NAMESPACES.w, 'w:fill', normalized);
    return true;
  }

  private insertParagraph(doc: Document, index: number, text: string): boolean {
    const body = this.getDocumentBody(doc);
    if (!body || index < 0) {
      return false;
    }

    const supported = this.getSupportedBodyChildren(body);
    if (index > supported.length) {
      return false;
    }

    const paragraph = this.createParagraph(doc, text);
    const reference = supported[index] ?? null;
    if (reference) {
      body.insertBefore(paragraph, reference);
    } else {
      body.appendChild(paragraph);
    }

    return true;
  }

  private splitParagraph(doc: Document, paragraphIndex: number, runIndex: number, charOffset: number): boolean {
    const body = this.getDocumentBody(doc);
    if (!body) return false;

    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph || !paragraph.parentNode) return false;

    const runs = this.getParagraphChildren(paragraph);
    const clampedRunIndex = Math.max(0, Math.min(runIndex, runs.length - 1));
    const splitRun = runs[clampedRunIndex];

    // Clone the entire paragraph to become the "after" paragraph
    const afterParagraph = paragraph.cloneNode(true) as Element;
    const afterParagraphRuns = this.getParagraphChildren(afterParagraph);

    // Truncate the split run in the original paragraph to text before the caret
    if (splitRun) {
      const textEl = this.findRunTextNode(splitRun);
      if (textEl) {
        const beforeText = (textEl.textContent ?? '').slice(0, charOffset);
        textEl.textContent = beforeText;
        if (/^\s|\s$/.test(beforeText)) {
          textEl.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        } else {
          textEl.removeAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space');
        }
      }
      // Remove all runs after the split run from the original paragraph
      for (let i = runs.length - 1; i > clampedRunIndex; i--) {
        const r = runs[i];
        if (r.parentNode) r.parentNode.removeChild(r);
      }
    }

    // In the "after" paragraph: set the split run text to the portion after the caret,
    // and remove all runs before the split run
    const splitRunAfter = afterParagraphRuns[clampedRunIndex];
    if (splitRunAfter) {
      const textEl = this.findRunTextNode(splitRunAfter);
      if (textEl) {
        const afterText = (textEl.textContent ?? '').slice(charOffset);
        textEl.textContent = afterText;
        if (/^\s|\s$/.test(afterText)) {
          textEl.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        } else {
          textEl.removeAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space');
        }
        // Remove split run from after paragraph if it has no text and there are other after-runs
        if (afterText.length === 0 && afterParagraphRuns.length > clampedRunIndex + 1) {
          if (splitRunAfter.parentNode) splitRunAfter.parentNode.removeChild(splitRunAfter);
        }
      }
      // Remove all runs before the split run from the after paragraph
      for (let i = clampedRunIndex - 1; i >= 0; i--) {
        const r = afterParagraphRuns[i];
        if (r.parentNode) r.parentNode.removeChild(r);
      }
    }

    // Insert the "after" paragraph right after the original
    paragraph.parentNode.insertBefore(afterParagraph, paragraph.nextSibling);
    return true;
  }

  private findRunTextNode(run: Element): Element | null {
    return this.findDirectChild(run, 't') ?? null;
  }

  private deleteParagraph(doc: Document, index: number): boolean {
    const paragraph = this.getParagraph(doc, index);
    if (!paragraph || !paragraph.parentNode) {
      return false;
    }

    paragraph.parentNode.removeChild(paragraph);
    return true;
  }

  private createParagraph(doc: Document, text: string): Element {
    const paragraph = doc.createElementNS(NAMESPACES.w, 'w:p');
    if (text.length === 0) {
      return paragraph;
    }

    const run = doc.createElementNS(NAMESPACES.w, 'w:r');
    const textNode = doc.createElementNS(NAMESPACES.w, 'w:t');
    textNode.textContent = text;
    if (/^\s|\s$/.test(text)) {
      textNode.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    }
    run.appendChild(textNode);
    paragraph.appendChild(run);
    return paragraph;
  }

  private updateTableCellText(doc: Document, tableIndex: number, rowIndex: number, cellIndex: number, text: string): boolean {
    const cell = this.getTableCell(doc, tableIndex, rowIndex, cellIndex);
    if (!cell) {
      return false;
    }

    const tcPrClone = this.findDirectChild(cell, 'tcPr')?.cloneNode(true) ?? null;
    while (cell.firstChild) {
      cell.removeChild(cell.firstChild);
    }

    if (tcPrClone) {
      cell.appendChild(tcPrClone);
    }

    cell.appendChild(this.createParagraph(doc, text));
    return true;
  }

  private getTableCell(doc: Document, tableIndex: number, rowIndex: number, cellIndex: number): Element | null {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0 || cellIndex < 0) {
      return null;
    }

    const rows = this.getTableRows(table);
    const row = rows[rowIndex];
    if (!row) {
      return null;
    }

    const cells = this.getRowCells(row);
    return cells[cellIndex] ?? null;
  }

  private setParagraphHeaderStyle(
    doc: Document,
    index: number,
    level: 'normal' | 'heading1' | 'heading2' | 'heading3',
  ): boolean {
    const paragraph = this.getParagraph(doc, index);
    if (!paragraph) {
      return false;
    }

    const pPr = this.getOrCreateDirectChild(paragraph, 'pPr');
    const spacing = this.getOrCreateDirectChild(pPr, 'spacing');

    let changed = false;
    if (level === 'heading1') {
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:before', '240') || changed;
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:after', '160') || changed;
      changed = this.applyHeaderRunStyle(paragraph, '48', true) || changed;
      return changed;
    }

    if (level === 'heading2') {
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:before', '200') || changed;
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:after', '140') || changed;
      changed = this.applyHeaderRunStyle(paragraph, '36', true) || changed;
      return changed;
    }

    if (level === 'heading3') {
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:before', '160') || changed;
      changed = this.setAttribute(spacing, NAMESPACES.w, 'w:after', '120') || changed;
      changed = this.applyHeaderRunStyle(paragraph, '28', true) || changed;
      return changed;
    }

    changed = this.removeAttribute(spacing, NAMESPACES.w, 'before') || changed;
    changed = this.removeAttribute(spacing, NAMESPACES.w, 'after') || changed;
    changed = this.applyHeaderRunStyle(paragraph, null, false) || changed;
    return changed;
  }

  private applyHeaderRunStyle(paragraph: Element, fontSizeHalfPoints: string | null, bold: boolean): boolean {
    let changed = false;

    const runs: Element[] = [];
    for (const child of this.getParagraphChildren(paragraph)) {
      if (child.localName === 'r') {
        runs.push(child);
      }

      if (child.localName === 'hyperlink') {
        for (const linkChild of Array.from(child.childNodes)) {
          if (linkChild instanceof Element && linkChild.namespaceURI === NAMESPACES.w && linkChild.localName === 'r') {
            runs.push(linkChild);
          }
        }
      }
    }

    for (const run of runs) {
      if (bold) {
        this.getOrCreateRunProperty(run, 'b');
      } else {
        changed = this.removeRunProperty(run, 'b') || changed;
      }

      if (fontSizeHalfPoints) {
        const sz = this.getOrCreateRunProperty(run, 'sz');
        changed = this.setAttribute(sz, NAMESPACES.w, 'w:val', fontSizeHalfPoints) || changed;
      } else {
        changed = this.removeRunProperty(run, 'sz') || changed;
      }
    }

    return changed;
  }

  private setParagraphAlignment(doc: Document, index: number, alignment: 'left' | 'center' | 'right' | 'justify'): boolean {
    const paragraph = this.getParagraph(doc, index);
    if (!paragraph) {
      return false;
    }

    const pPr = this.getOrCreateDirectChild(paragraph, 'pPr');
    const jc = this.getOrCreateDirectChild(pPr, 'jc');
    const value = alignment === 'justify' ? 'both' : alignment;
    return this.setAttribute(jc, NAMESPACES.w, 'w:val', value);
  }

  private insertInlineRunAfter(
    doc: Document,
    paragraphIndex: number,
    childIndex: number,
    inlineType: 'br' | 'tab',
    breakType?: 'page' | 'column',
  ): boolean {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run || !run.parentNode) {
      return false;
    }

    const newRun = doc.createElementNS(NAMESPACES.w, 'w:r');
    const inline = doc.createElementNS(NAMESPACES.w, `w:${inlineType}`);
    if (inlineType === 'br' && breakType) {
      inline.setAttributeNS(NAMESPACES.w, 'w:type', breakType);
    }
    newRun.appendChild(inline);

    run.parentNode.insertBefore(newRun, run.nextSibling);
    return true;
  }

  private insertImage(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    dataUrl: string,
    alt: string | undefined,
    widthPx: number | undefined,
    heightPx: number | undefined,
    imageUpdateContext: IImageUpdateContext | null,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    if (!imageUpdateContext) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run || !run.parentNode) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const media = this.decodeImageDataUrl(dataUrl);
    if (!media) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const rel = this.ensureImageRelationship(relsDoc, media.extension, imageUpdateContext.mediaTargets);
    imageUpdateContext.mediaUpdates.set(`word/${rel.target}`, media.bytes);
    imageUpdateContext.mediaTargets.add(rel.target);

    imageUpdateContext.contentTypesChanged =
      this.ensureImageContentTypeDefault(imageUpdateContext.contentTypesDoc, media.extension, media.contentType)
      || imageUpdateContext.contentTypesChanged;

    const drawingRun = this.createImageDrawingRun(
      doc,
      rel.id,
      this.toImageDimensionEmu(widthPx, 320),
      this.toImageDimensionEmu(heightPx, 240),
      alt ?? 'Inserted image',
    );

    run.parentNode.insertBefore(drawingRun, run.nextSibling);
    return { documentChanged: true, relsChanged: rel.created, relsDoc };
  }

  private insertChart(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    userChart: StaticUserChart,
    widthPx: number | undefined,
    heightPx: number | undefined,
    imageUpdateContext: IImageUpdateContext | null,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    if (!imageUpdateContext) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run || !run.parentNode) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const chartData = this.staticUserChartToChartData(userChart);
    const chartXml = this.buildChartPartXmlFromChartData(chartData, {
      showLegend: userChart.showLegend,
      legendPosition: userChart.legendPosition,
      showDataLabels: userChart.showDataLabels,
      smoothLines: userChart.smoothLines,
      stacked: userChart.stacked,
      stacked100: userChart.stacked100,
      yMin: userChart.axes?.yMin,
      yMax: userChart.axes?.yMax,
      showGridLines: userChart.axes?.showGridLines,
    });

    const rel = this.ensureChartRelationship(relsDoc, imageUpdateContext.chartTargets);
    const chartPartPath = this.resolveRelationshipTargetPath(rel.target);
    imageUpdateContext.chartUpdates.set(chartPartPath, chartXml);
    imageUpdateContext.chartTargets.add(rel.target);
    imageUpdateContext.contentTypesChanged =
      this.ensureChartContentTypeOverride(imageUpdateContext.contentTypesDoc, chartPartPath)
      || imageUpdateContext.contentTypesChanged;

    const normalizedWidth = typeof widthPx === 'number' && Number.isFinite(widthPx) && widthPx > 0 ? widthPx : 500;
    const normalizedHeight = typeof heightPx === 'number' && Number.isFinite(heightPx) && heightPx > 0 ? heightPx : 300;
    const drawingRun = this.createChartDrawingRun(
      doc,
      rel.id,
      this.toImageDimensionEmu(normalizedWidth, 500),
      this.toImageDimensionEmu(normalizedHeight, 300),
      'Chart',
    );

    run.parentNode.insertBefore(drawingRun, run.nextSibling);
    return { documentChanged: true, relsChanged: rel.created, relsDoc };
  }

  private updateChart(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    userChart: StaticUserChart,
    imageUpdateContext: IImageUpdateContext | null,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    if (!imageUpdateContext) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const run = this.getParagraphChildren(paragraph)[childIndex];
    if (!run || run.localName !== 'r' || !this.runContainsDrawing(run) || !run.parentNode) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const drawingSize = this.getDrawingDimensionsPx(run);
    const widthPx = drawingSize?.widthPx ?? 500;
    const heightPx = drawingSize?.heightPx ?? 300;
    const chartData = this.staticUserChartToChartData(userChart);
    const chartXml = this.buildChartPartXmlFromChartData(chartData, {
      showLegend: userChart.showLegend,
      legendPosition: userChart.legendPosition,
      showDataLabels: userChart.showDataLabels,
      smoothLines: userChart.smoothLines,
      stacked: userChart.stacked,
      stacked100: userChart.stacked100,
      yMin: userChart.axes?.yMin,
      yMax: userChart.axes?.yMax,
      showGridLines: userChart.axes?.showGridLines,
    });

    let relId = this.getChartRelationshipIdFromRun(run);
    let targetPath: string | null = null;
    let relsChanged = false;

    if (relId) {
      const existingRelationship = this.findRelationshipById(relsDoc, relId);
      if (existingRelationship?.getAttribute('Type') === CHART_REL_TYPE) {
        targetPath = this.resolveRelationshipTargetPath(existingRelationship.getAttribute('Target') ?? '');
      } else {
        relId = null;
      }
    }

    if (!relId || !targetPath) {
      const rel = this.ensureChartRelationship(relsDoc, imageUpdateContext.chartTargets);
      relId = rel.id;
      targetPath = this.resolveRelationshipTargetPath(rel.target);
      relsChanged = rel.created;
      imageUpdateContext.chartTargets.add(rel.target);
    }

    imageUpdateContext.chartUpdates.set(targetPath, chartXml);
    imageUpdateContext.contentTypesChanged =
      this.ensureChartContentTypeOverride(imageUpdateContext.contentTypesDoc, targetPath)
      || imageUpdateContext.contentTypesChanged;

    const replacementRun = this.createChartDrawingRun(
      doc,
      relId,
      this.toImageDimensionEmu(widthPx, 500),
      this.toImageDimensionEmu(heightPx, 300),
      'Chart',
    );

    run.parentNode.replaceChild(replacementRun, run);
    return { documentChanged: true, relsChanged, relsDoc };
  }

  private staticUserChartToChartData(chart: StaticUserChart): ChartData {
    const categories = Array.isArray(chart.categories) ? chart.categories : [];
    const palette = Array.isArray(chart.colors) && chart.colors.length > 0
      ? chart.colors
      : ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000'];

    return {
      type: chart.type,
      title: chart.title ?? '',
      series: (chart.series ?? []).map((series, seriesIndex) => ({
        name: series?.name || `Series ${seriesIndex + 1}`,
        points: (series?.data ?? []).map((value, pointIndex) => ({
          category: categories[pointIndex] ?? String(pointIndex + 1),
          value: Number.isFinite(value) ? value : 0,
        })),
        color: series?.color ?? palette[seriesIndex % palette.length],
      })),
      categoryAxis: {
        id: '148921728',
        title: chart.axes?.xTitle ?? '',
      },
      valueAxis: {
        id: '154227840',
        title: chart.axes?.yTitle ?? '',
      },
      usesCache: true,
    };
  }

  private getDrawingDimensionsPx(run: Element): { widthPx: number; heightPx: number } | null {
    const extent = run.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (!extent) {
      return null;
    }

    const cx = Number.parseInt(extent.getAttribute('cx') ?? '', 10);
    const cy = Number.parseInt(extent.getAttribute('cy') ?? '', 10);
    if (!Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0) {
      return null;
    }

    return {
      widthPx: Math.max(1, Math.round(cx / 9525)),
      heightPx: Math.max(1, Math.round(cy / 9525)),
    };
  }

  private moveImage(
    doc: Document,
    fromParagraphIndex: number,
    fromChildIndex: number,
    toParagraphIndex: number,
    toChildIndex: number,
  ): boolean {
    const fromParagraph = this.getParagraph(doc, fromParagraphIndex);
    const toParagraph = this.getParagraph(doc, toParagraphIndex);
    if (!fromParagraph || !toParagraph) {
      return false;
    }

    const fromChildren = this.getParagraphChildren(fromParagraph);
    const source = fromChildren[fromChildIndex];
    if (!source || source.localName !== 'r' || !this.runContainsDrawing(source) || !source.parentNode) {
      return false;
    }

    const destinationChildren = this.getParagraphChildren(toParagraph);
    const clampedTarget = Math.max(0, Math.min(destinationChildren.length, toChildIndex));
    const insertionIndex = fromParagraphIndex === toParagraphIndex && clampedTarget > fromChildIndex
      ? clampedTarget - 1
      : clampedTarget;

    const sourceParent = source.parentNode;
    sourceParent.removeChild(source);

    const targetChildrenAfterRemoval = this.getParagraphChildren(toParagraph);
    const reference = targetChildrenAfterRemoval[Math.max(0, Math.min(targetChildrenAfterRemoval.length, insertionIndex))] ?? null;
    if (reference) {
      toParagraph.insertBefore(source, reference);
    } else {
      toParagraph.appendChild(source);
    }

    return true;
  }

  private resizeImage(
    doc: Document,
    paragraphIndex: number,
    childIndex: number,
    widthPx: number,
    heightPx: number,
  ): boolean {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return false;
    }

    const run = this.getParagraphChildren(paragraph)[childIndex];
    if (!run || run.localName !== 'r' || !this.runContainsDrawing(run)) {
      return false;
    }

    const widthEmu = this.toImageDimensionEmu(widthPx, 320);
    const heightEmu = this.toImageDimensionEmu(heightPx, 240);
    let changed = false;

    const extent = run.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (extent) {
      const prevCx = extent.getAttribute('cx');
      const prevCy = extent.getAttribute('cy');
      const nextCx = String(widthEmu);
      const nextCy = String(heightEmu);
      if (prevCx !== nextCx) {
        extent.setAttribute('cx', nextCx);
        changed = true;
      }

      if (prevCy !== nextCy) {
        extent.setAttribute('cy', nextCy);
        changed = true;
      }
    }

    const ext = run.getElementsByTagNameNS(NAMESPACES.a, 'ext').item(0);
    if (ext) {
      const prevCx = ext.getAttribute('cx');
      const prevCy = ext.getAttribute('cy');
      const nextCx = String(widthEmu);
      const nextCy = String(heightEmu);
      if (prevCx !== nextCx) {
        ext.setAttribute('cx', nextCx);
        changed = true;
      }

      if (prevCy !== nextCy) {
        ext.setAttribute('cy', nextCy);
        changed = true;
      }
    }

    return changed;
  }

  private updateImageSettings(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    widthPx: number,
    heightPx: number,
    cropLeft: number,
    cropTop: number,
    cropRight: number,
    cropBottom: number,
    shadow: boolean,
    transparency: number,
    hyperlink: string,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const run = this.getParagraphChildren(paragraph)[childIndex];
    if (!run || run.localName !== 'r' || !this.runContainsDrawing(run)) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    let changed = false;
    let relsChanged = false;

    // 1. Resize
    changed = this.resizeImage(doc, paragraphIndex, childIndex, widthPx, heightPx) || changed;

    // 2. Crop — update/create <a:srcRect> inside <pic:blipFill>
    const blipFill = run.getElementsByTagNameNS(NAMESPACES.pic, 'blipFill').item(0);
    if (blipFill) {
      let srcRect = blipFill.getElementsByTagNameNS(NAMESPACES.a, 'srcRect').item(0);
      const hasCrop = cropLeft > 0 || cropTop > 0 || cropRight > 0 || cropBottom > 0;
      if (hasCrop) {
        if (!srcRect) {
          srcRect = doc.createElementNS(NAMESPACES.a, 'a:srcRect');
          const blip = blipFill.getElementsByTagNameNS(NAMESPACES.a, 'blip').item(0);
          if (blip?.nextSibling) {
            blipFill.insertBefore(srcRect, blip.nextSibling);
          } else {
            blipFill.appendChild(srcRect);
          }
        }
        srcRect.setAttribute('l', String(Math.round(cropLeft * 1000)));
        srcRect.setAttribute('t', String(Math.round(cropTop * 1000)));
        srcRect.setAttribute('r', String(Math.round(cropRight * 1000)));
        srcRect.setAttribute('b', String(Math.round(cropBottom * 1000)));
        changed = true;
      } else if (srcRect) {
        blipFill.removeChild(srcRect);
        changed = true;
      }
    }

    // 3. Transparency — update/create <a:alphaModFix> inside <a:blip>
    const blip = run.getElementsByTagNameNS(NAMESPACES.a, 'blip').item(0);
    if (blip) {
      let alphaModFix = blip.getElementsByTagNameNS(NAMESPACES.a, 'alphaModFix').item(0);
      if (transparency > 0) {
        const amt = String(Math.round((1 - transparency / 100) * 100000));
        if (!alphaModFix) {
          alphaModFix = doc.createElementNS(NAMESPACES.a, 'a:alphaModFix');
          blip.appendChild(alphaModFix);
        }
        alphaModFix.setAttribute('amt', amt);
        changed = true;
      } else if (alphaModFix) {
        blip.removeChild(alphaModFix);
        changed = true;
      }
    }

    // 4. Shadow — update/create <a:effectLst><a:outerShdw> inside <pic:spPr>
    const spPr = run.getElementsByTagNameNS(NAMESPACES.pic, 'spPr').item(0);
    if (spPr) {
      let effectLst = spPr.getElementsByTagNameNS(NAMESPACES.a, 'effectLst').item(0);
      if (shadow) {
        if (!effectLst) {
          effectLst = doc.createElementNS(NAMESPACES.a, 'a:effectLst');
          spPr.appendChild(effectLst);
        }
        let outerShdw = effectLst.getElementsByTagNameNS(NAMESPACES.a, 'outerShdw').item(0);
        if (!outerShdw) {
          outerShdw = doc.createElementNS(NAMESPACES.a, 'a:outerShdw');
          effectLst.appendChild(outerShdw);
        }
        // Default shadow: 4px blur, 3px distance, 45° angle, 40% opacity black
        outerShdw.setAttribute('blurRad', '38100');   // ~4px
        outerShdw.setAttribute('dist', '28575');       // ~3px
        outerShdw.setAttribute('dir', '2700000');      // 45°
        outerShdw.setAttribute('rotWithShape', '0');
        // Ensure shadow color node
        let srgbClr = outerShdw.getElementsByTagNameNS(NAMESPACES.a, 'srgbClr').item(0);
        if (!srgbClr) {
          srgbClr = doc.createElementNS(NAMESPACES.a, 'a:srgbClr');
          srgbClr.setAttribute('val', '000000');
          outerShdw.appendChild(srgbClr);
        }
        let alphaEl = srgbClr.getElementsByTagNameNS(NAMESPACES.a, 'alpha').item(0);
        if (!alphaEl) {
          alphaEl = doc.createElementNS(NAMESPACES.a, 'a:alpha');
          srgbClr.appendChild(alphaEl);
        }
        alphaEl.setAttribute('val', '40000');
        changed = true;
      } else if (effectLst) {
        spPr.removeChild(effectLst);
        changed = true;
      }
    }

    // 5. Hyperlink — update/create <a:hlinkClick> in <pic:cNvPr>
    const cNvPr = run.getElementsByTagNameNS(NAMESPACES.pic, 'cNvPr').item(0);
    if (cNvPr) {
      const existingHlinkClick = cNvPr.getElementsByTagNameNS(NAMESPACES.a, 'hlinkClick').item(0);
      if (hyperlink) {
        // Find or create a relationship for this hyperlink URL
        const relId = this.ensureHyperlinkRelationship(relsDoc, hyperlink).id;
        if (!existingHlinkClick) {
          const hlinkClick = doc.createElementNS(NAMESPACES.a, 'a:hlinkClick');
          hlinkClick.setAttributeNS(NAMESPACES.r, 'r:id', relId);
          cNvPr.appendChild(hlinkClick);
        } else {
          existingHlinkClick.setAttributeNS(NAMESPACES.r, 'r:id', relId);
        }
        relsChanged = true;
        changed = true;
      } else if (existingHlinkClick) {
        cNvPr.removeChild(existingHlinkClick);
        changed = true;
      }
    }

    return { documentChanged: changed, relsChanged, relsDoc };
  }

  private deleteImage(doc: Document, paragraphIndex: number, childIndex: number): boolean {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return false;
    }

    const child = this.getParagraphChildren(paragraph)[childIndex];
    if (!child || child.localName !== 'r' || !this.runContainsDrawing(child) || !child.parentNode) {
      return false;
    }

    child.parentNode.removeChild(child);
    return true;
  }

  private runContainsDrawing(run: Element): boolean {
    return run.getElementsByTagNameNS(NAMESPACES.w, 'drawing').length > 0;
  }

  private insertTableRow(doc: Document, tableIndex: number, rowIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0) {
      return false;
    }

    const rows = this.getTableRows(table);
    const referenceRow = rows[rowIndex];
    if (!referenceRow || !referenceRow.parentNode) {
      return false;
    }

    const insertedRow = referenceRow.cloneNode(true) as Element;
    for (const cell of this.getRowCells(insertedRow)) {
      const tcPrClone = this.findDirectChild(cell, 'tcPr')?.cloneNode(true) ?? null;
      while (cell.firstChild) {
        cell.removeChild(cell.firstChild);
      }

      if (tcPrClone) {
        cell.appendChild(tcPrClone);
      }

      cell.appendChild(this.createParagraph(doc, ''));
    }

    referenceRow.parentNode.insertBefore(insertedRow, referenceRow.nextSibling);
    return true;
  }

  private deleteTableRow(doc: Document, tableIndex: number, rowIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0) {
      return false;
    }

    const rows = this.getTableRows(table);
    if (rows.length <= 1) {
      return false;
    }

    const row = rows[rowIndex];
    if (!row || !row.parentNode) {
      return false;
    }

    row.parentNode.removeChild(row);
    return true;
  }

  private setTableColumnWidth(doc: Document, tableIndex: number, columnIndex: number, width: string): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || columnIndex < 0) {
      return false;
    }

    const widthTwips = this.cssWidthToTwips(width.trim().toLowerCase());
    if (widthTwips === null) {
      return false;
    }

    let changed = false;
    const tableGrid = this.getOrCreateDirectChild(table, 'tblGrid');
    const gridCols = Array.from(tableGrid.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.w && node.localName === 'gridCol';
    });

    while (gridCols.length <= columnIndex) {
      const col = doc.createElementNS(NAMESPACES.w, 'w:gridCol');
      col.setAttributeNS(NAMESPACES.w, 'w:w', String(widthTwips));
      tableGrid.appendChild(col);
      gridCols.push(col);
      changed = true;
    }

    const targetGridCol = gridCols[columnIndex];
    changed = this.setAttribute(targetGridCol, NAMESPACES.w, 'w:w', String(widthTwips)) || changed;
    return changed;
  }

  private setTableRowHeight(
    doc: Document,
    tableIndex: number,
    rowIndex: number,
    height: string | null,
    heightRule?: 'auto' | 'atLeast' | 'exact',
  ): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0) {
      return false;
    }

    const rows = this.getTableRows(table);
    const row = rows[rowIndex];
    if (!row) {
      return false;
    }

    const trPr = this.getOrCreateDirectChild(row, 'trPr');
    const trHeight = this.getOrCreateDirectChild(trPr, 'trHeight');

    let changed = false;
    if (height === null) {
      if (trHeight.hasAttributeNS(NAMESPACES.w, 'val')) {
        trHeight.removeAttributeNS(NAMESPACES.w, 'val');
        changed = true;
      }

      if (trHeight.hasAttribute('w:val')) {
        trHeight.removeAttribute('w:val');
        changed = true;
      }
    } else {
      const twips = this.cssWidthToTwips(height.trim().toLowerCase());
      if (twips === null) {
        return changed;
      }
      changed = this.setAttribute(trHeight, NAMESPACES.w, 'w:val', String(twips)) || changed;
    }

    if (heightRule) {
      changed = this.setAttribute(trHeight, NAMESPACES.w, 'w:hRule', heightRule) || changed;
    }

    return changed;
  }

  private addHyperlink(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    href: string,
    text?: string,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const run = this.getInlineRun(paragraph, childIndex);
    if (!run || !run.parentNode) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const rel = this.ensureHyperlinkRelationship(relsDoc, href);

    const hyperlink = doc.createElementNS(NAMESPACES.w, 'w:hyperlink');
    hyperlink.setAttributeNS(NAMESPACES.r, 'r:id', rel.id);

    const hyperlinkRun = run.cloneNode(true) as Element;
    if (text !== undefined) {
      this.setRunText(hyperlinkRun, text);
    }

    hyperlink.appendChild(hyperlinkRun);
    run.parentNode.replaceChild(hyperlink, run);

    return {
      documentChanged: true,
      relsChanged: rel.created || rel.updated,
      relsDoc,
    };
  }

  private updateHyperlink(
    doc: Document,
    relsDoc: Document,
    paragraphIndex: number,
    childIndex: number,
    href: string,
    text?: string,
  ): { documentChanged: boolean; relsChanged: boolean; relsDoc: Document } {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const hyperlink = this.getInlineHyperlink(paragraph, childIndex);
    if (!hyperlink) {
      return { documentChanged: false, relsChanged: false, relsDoc };
    }

    const rel = this.ensureHyperlinkRelationship(relsDoc, href);
    const previousRelId = hyperlink.getAttributeNS(NAMESPACES.r, 'id') ?? hyperlink.getAttribute('r:id');

    let documentChanged = false;
    if (previousRelId !== rel.id) {
      hyperlink.setAttributeNS(NAMESPACES.r, 'r:id', rel.id);
      documentChanged = true;
    }

    if (text !== undefined) {
      const firstRun = Array.from(hyperlink.childNodes).find((node): node is Element => {
        return node instanceof Element && node.namespaceURI === NAMESPACES.w && node.localName === 'r';
      });

      if (firstRun) {
        documentChanged = this.setRunText(firstRun, text) || documentChanged;
      }
    }

    return {
      documentChanged,
      relsChanged: rel.created || rel.updated,
      relsDoc,
    };
  }

  private removeHyperlink(doc: Document, paragraphIndex: number, childIndex: number): boolean {
    const paragraph = this.getParagraph(doc, paragraphIndex);
    if (!paragraph) {
      return false;
    }

    const hyperlink = this.getInlineHyperlink(paragraph, childIndex);
    if (!hyperlink || !hyperlink.parentNode) {
      return false;
    }

    const parent = hyperlink.parentNode;
    const children = Array.from(hyperlink.childNodes);
    for (const child of children) {
      parent.insertBefore(child, hyperlink);
    }

    parent.removeChild(hyperlink);
    return true;
  }

  private ensureHyperlinkRelationship(relsDoc: Document, href: string): { id: string; created: boolean; updated: boolean } {
    const root = this.getRelationshipsRoot(relsDoc);

    const relationships = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.rels && node.localName === 'Relationship';
    });

    for (const relationship of relationships) {
      const type = relationship.getAttribute('Type');
      const target = relationship.getAttribute('Target');
      if (type === HYPERLINK_REL_TYPE && target === href) {
        const id = relationship.getAttribute('Id');
        if (id) {
          return { id, created: false, updated: false };
        }
      }
    }

    const nextId = this.nextRelationshipId(relationships);
    const relationship = relsDoc.createElementNS(NAMESPACES.rels, 'Relationship');
    relationship.setAttribute('Id', nextId);
    relationship.setAttribute('Type', HYPERLINK_REL_TYPE);
    relationship.setAttribute('Target', href);
    relationship.setAttribute('TargetMode', 'External');
    root.appendChild(relationship);

    return { id: nextId, created: true, updated: false };
  }

  private getRelationshipsRoot(relsDoc: Document): Element {
    const root = relsDoc.getElementsByTagNameNS(NAMESPACES.rels, 'Relationships').item(0);
    if (root) {
      return root;
    }

    const created = relsDoc.createElementNS(NAMESPACES.rels, 'Relationships');
    relsDoc.appendChild(created);
    return created;
  }

  private nextRelationshipId(relationships: Element[]): string {
    let maxId = 0;

    for (const relationship of relationships) {
      const id = relationship.getAttribute('Id') ?? '';
      const match = /^rId(\d+)$/i.exec(id);
      if (!match) {
        continue;
      }

      const value = Number.parseInt(match[1], 10);
      if (!Number.isNaN(value)) {
        maxId = Math.max(maxId, value);
      }
    }

    return `rId${maxId + 1}`;
  }

  private ensureImageRelationship(
    relsDoc: Document,
    extension: string,
    mediaTargets: Set<string>,
  ): { id: string; target: string; created: boolean } {
    const root = this.getRelationshipsRoot(relsDoc);
    const relationships = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.rels && node.localName === 'Relationship';
    });

    const target = this.nextMediaTarget(
      relationships.map((relationship) => ({ target: relationship.getAttribute('Target') ?? '' })),
      extension,
      mediaTargets,
    );
    const id = this.nextRelationshipId(relationships);

    const relationship = relsDoc.createElementNS(NAMESPACES.rels, 'Relationship');
    relationship.setAttribute('Id', id);
    relationship.setAttribute('Type', IMAGE_REL_TYPE);
    relationship.setAttribute('Target', target);
    root.appendChild(relationship);

    return { id, target, created: true };
  }

  private ensureChartRelationship(
    relsDoc: Document,
    chartTargets: Set<string>,
  ): { id: string; target: string; created: boolean } {
    const root = this.getRelationshipsRoot(relsDoc);
    const relationships = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.namespaceURI === NAMESPACES.rels && node.localName === 'Relationship';
    });

    const target = this.nextChartTarget(
      relationships.map((relationship) => ({ target: relationship.getAttribute('Target') ?? '' })),
      chartTargets,
    );
    const id = this.nextRelationshipId(relationships);

    const relationship = relsDoc.createElementNS(NAMESPACES.rels, 'Relationship');
    relationship.setAttribute('Id', id);
    relationship.setAttribute('Type', CHART_REL_TYPE);
    relationship.setAttribute('Target', target);
    root.appendChild(relationship);

    return { id, target, created: true };
  }

  private findRelationshipById(relsDoc: Document, relationshipId: string): Element | null {
    const root = this.getRelationshipsRoot(relsDoc);
    for (const child of Array.from(root.childNodes)) {
      if (!(child instanceof Element) || child.namespaceURI !== NAMESPACES.rels || child.localName !== 'Relationship') {
        continue;
      }

      if (child.getAttribute('Id') === relationshipId) {
        return child;
      }
    }

    return null;
  }

  private ensureImageContentTypeDefault(contentTypesDoc: Document, extension: string, contentType: string): boolean {
    const root = contentTypesDoc.documentElement;
    if (!root) {
      return false;
    }

    const defaults = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.localName === 'Default';
    });

    const hasDefault = defaults.some((entry) => {
      const existingExtension = (entry.getAttribute('Extension') ?? '').toLowerCase();
      return existingExtension === extension.toLowerCase();
    });

    if (hasDefault) {
      return false;
    }

    const defaultEntry = contentTypesDoc.createElementNS(root.namespaceURI, 'Default');
    defaultEntry.setAttribute('Extension', extension);
    defaultEntry.setAttribute('ContentType', contentType);
    root.appendChild(defaultEntry);
    return true;
  }

  private ensureChartContentTypeOverride(contentTypesDoc: Document, partPath: string): boolean {
    const root = contentTypesDoc.documentElement;
    if (!root) {
      return false;
    }

    const normalizedPartName = `/${partPath.replace(/^\/+/, '')}`;
    const overrides = Array.from(root.childNodes).filter((node): node is Element => {
      return node instanceof Element && node.localName === 'Override';
    });

    for (const override of overrides) {
      if (override.getAttribute('PartName') !== normalizedPartName) {
        continue;
      }

      if (override.getAttribute('ContentType') === CHART_PART_CONTENT_TYPE) {
        return false;
      }

      override.setAttribute('ContentType', CHART_PART_CONTENT_TYPE);
      return true;
    }

    const overrideEntry = contentTypesDoc.createElementNS(root.namespaceURI, 'Override');
    overrideEntry.setAttribute('PartName', normalizedPartName);
    overrideEntry.setAttribute('ContentType', CHART_PART_CONTENT_TYPE);
    root.appendChild(overrideEntry);
    return true;
  }

  private decodeImageDataUrl(dataUrl: string): { bytes: ArrayBuffer; contentType: string; extension: string } | null {
    const match = /^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/s.exec(dataUrl);
    if (!match) {
      return null;
    }

    const contentType = match[1].toLowerCase();
    const extension = this.imageExtensionFromContentType(contentType);
    if (!extension) {
      return null;
    }

    try {
      const binary = atob(match[2]);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) {
        bytes[i] = binary.charCodeAt(i);
      }

      return { bytes: bytes.buffer, contentType, extension };
    } catch {
      return null;
    }
  }

  private decodeImageSourceForSerialization(source: string): { bytes: ArrayBuffer; contentType: string; extension: string } | null {
    return this.decodeImageDataUrl(source);
  }

  private imageExtensionFromContentType(contentType: string): string | null {
    const map: Record<string, string> = {
      'image/png': 'png',
      'image/jpeg': 'jpeg',
      'image/jpg': 'jpg',
      'image/gif': 'gif',
      'image/webp': 'webp',
      'image/bmp': 'bmp',
      'image/svg+xml': 'svg',
      'image/tiff': 'tiff',
    };

    return map[contentType.toLowerCase()] ?? null;
  }

  private nextMediaTarget(
    relationships: Array<{ target: string }>,
    extension: string,
    takenTargets: Set<string> = new Set<string>(),
  ): string {
    const normalizedExtension = extension.toLowerCase();
    const used = new Set<string>(takenTargets);
    relationships.forEach((relationship) => {
      if (relationship.target.length > 0) {
        used.add(relationship.target);
      }
    });

    let index = 1;
    while (used.has(`media/image${index}.${normalizedExtension}`)) {
      index += 1;
    }

    return `media/image${index}.${normalizedExtension}`;
  }

  private nextChartTarget(
    relationships: Array<{ target: string }>,
    takenTargets: Set<string> = new Set<string>(),
  ): string {
    const used = new Set<string>(takenTargets);
    relationships.forEach((relationship) => {
      if (relationship.target.length > 0) {
        used.add(relationship.target);
      }
    });

    let index = 1;
    while (used.has(`charts/chart${index}.xml`)) {
      index += 1;
    }

    return `charts/chart${index}.xml`;
  }

  private resolveRelationshipTargetPath(target: string): string {
    const normalized = target
      .replace(/\\/g, '/')
      .replace(/^\/+/, '')
      .replace(/^\.\//, '')
      .replace(/^(\.\.\/)+/, '');

    return normalized.startsWith('word/') ? normalized : `word/${normalized}`;
  }

  private getChartRelationshipIdFromRun(run: Element): string | null {
    const drawing = run.getElementsByTagNameNS(NAMESPACES.w, 'drawing').item(0);
    if (!drawing) {
      return null;
    }

    const graphicData = drawing.getElementsByTagNameNS(NAMESPACES.a, 'graphicData').item(0);
    if (!graphicData || graphicData.getAttribute('uri') !== 'http://schemas.openxmlformats.org/drawingml/2006/chart') {
      return null;
    }

    const chartRef = graphicData.getElementsByTagNameNS(NAMESPACES.c, 'chart').item(0);
    if (!chartRef) {
      return null;
    }

    return chartRef.getAttributeNS(NAMESPACES.r, 'id') ?? chartRef.getAttribute('r:id');
  }

  private toImageDimensionEmu(value: number | undefined, fallbackPx: number): number {
    const px = typeof value === 'number' && Number.isFinite(value) && value > 0
      ? value
      : fallbackPx;
    return Math.round(px * 9525);
  }

  private parsePxValue(value?: string): number | undefined {
    if (!value) {
      return undefined;
    }

    const match = /^\s*([0-9]+(?:\.[0-9]+)?)\s*px\s*$/i.exec(value);
    if (!match) {
      return undefined;
    }

    const parsed = Number.parseFloat(match[1]);
    return Number.isFinite(parsed) && parsed > 0 ? parsed : undefined;
  }

  private getImageAltText(image: IDocumentElement): string {
    const alt = (image as IDocumentElement & { alt?: string }).alt;
    return alt && alt.trim().length > 0 ? alt.trim() : 'Inserted image';
  }

  private buildImageDrawingRunXml(relId: string, widthEmu: number, heightEmu: number, altText: string): string {
    const escapedAlt = this.escapeAttribute(altText);
    const drawingId = Math.max(1, widthEmu + heightEmu);
    return (
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      `<wp:docPr id="${drawingId}" name="Picture" descr="${escapedAlt}"/>` +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="0" name="Inserted image"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill>' +
      `<a:blip r:embed="${this.escapeAttribute(relId)}"/>` +
      '<a:stretch><a:fillRect/></a:stretch>' +
      '</pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + widthEmu + '" cy="' + heightEmu + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic>' +
      '</wp:inline></w:drawing></w:r>'
    );
  }

  private buildChartDrawingRunXml(relId: string, widthEmu: number, heightEmu: number, altText: string): string {
    const escapedAlt = this.escapeAttribute(altText);
    const drawingId = Math.max(1, widthEmu + heightEmu);
    return (
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${widthEmu}" cy="${heightEmu}"/>` +
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      `<wp:docPr id="${drawingId}" name="Chart" descr="${escapedAlt}"/>` +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${this.escapeAttribute(relId)}"/>` +
      '</a:graphicData>' +
      '</a:graphic>' +
      '</wp:inline></w:drawing></w:r>'
    );
  }

  private createImageDrawingRun(doc: Document, relId: string, widthEmu: number, heightEmu: number, altText: string): Element {
    const drawingXml = this.buildImageDrawingRunXml(relId, widthEmu, heightEmu, altText);
    const drawingDoc = this.xmlParser.parse(`<root xmlns:w="${NAMESPACES.w}" xmlns:r="${NAMESPACES.r}" xmlns:wp="${NAMESPACES.wp}" xmlns:a="${NAMESPACES.a}" xmlns:pic="${NAMESPACES.pic}">${drawingXml}</root>`);
    const run = drawingDoc.documentElement.firstElementChild;
    if (!run) {
      return doc.createElementNS(NAMESPACES.w, 'w:r');
    }

    return doc.importNode(run, true);
  }

  private createChartDrawingRun(doc: Document, relId: string, widthEmu: number, heightEmu: number, altText: string): Element {
    const drawingXml = this.buildChartDrawingRunXml(relId, widthEmu, heightEmu, altText);
    const drawingDoc = this.xmlParser.parse(
      `<root xmlns:w="${NAMESPACES.w}" xmlns:r="${NAMESPACES.r}" xmlns:wp="${NAMESPACES.wp}" xmlns:a="${NAMESPACES.a}" xmlns:c="${NAMESPACES.c}">${drawingXml}</root>`,
    );
    const run = drawingDoc.documentElement.firstElementChild;
    if (!run) {
      return doc.createElementNS(NAMESPACES.w, 'w:r');
    }

    return doc.importNode(run, true);
  }

  private setParagraphList(
    doc: Document,
    index: number,
    listType: 'none' | 'bullet' | 'decimal',
    level: number,
  ): boolean {
    const paragraph = this.getParagraph(doc, index);
    if (!paragraph) {
      return false;
    }

    const pPr = this.getOrCreateDirectChild(paragraph, 'pPr');
    const currentNumPr = this.findDirectChild(pPr, 'numPr');

    if (listType === 'none') {
      if (!currentNumPr) {
        return false;
      }
      pPr.removeChild(currentNumPr);
      return true;
    }

    const numPr = currentNumPr ?? paragraph.ownerDocument.createElementNS(NAMESPACES.w, 'w:numPr');
    if (!currentNumPr) {
      pPr.appendChild(numPr);
    }

    const ilvl = this.findDirectChild(numPr, 'ilvl') ?? paragraph.ownerDocument.createElementNS(NAMESPACES.w, 'w:ilvl');
    const numId = this.findDirectChild(numPr, 'numId') ?? paragraph.ownerDocument.createElementNS(NAMESPACES.w, 'w:numId');

    if (!ilvl.parentNode) {
      numPr.appendChild(ilvl);
    }

    if (!numId.parentNode) {
      numPr.appendChild(numId);
    }

    const normalizedLevel = Math.max(0, Math.floor(level));
    const targetNumId = listType === 'decimal' ? '2' : '1';

    let changed = false;
    changed = this.setAttribute(ilvl, NAMESPACES.w, 'w:val', String(normalizedLevel)) || changed;
    changed = this.setAttribute(numId, NAMESPACES.w, 'w:val', targetNumId) || changed;
    return changed;
  }

  private insertTableCell(doc: Document, tableIndex: number, rowIndex: number, cellIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0 || cellIndex < 0) {
      return false;
    }

    const row = this.getTableRows(table)[rowIndex];
    if (!row) {
      return false;
    }

    const cells = this.getRowCells(row);
    const referenceCell = cells[cellIndex];
    if (!referenceCell || !referenceCell.parentNode) {
      return false;
    }

    const insertedCell = referenceCell.cloneNode(true) as Element;
    const tcPrClone = this.findDirectChild(insertedCell, 'tcPr')?.cloneNode(true) ?? null;
    while (insertedCell.firstChild) {
      insertedCell.removeChild(insertedCell.firstChild);
    }

    if (tcPrClone) {
      insertedCell.appendChild(tcPrClone);
    }

    insertedCell.appendChild(this.createParagraph(doc, ''));
    referenceCell.parentNode.insertBefore(insertedCell, referenceCell.nextSibling);
    return true;
  }

  private insertTable(doc: Document, index: number, rows: number, columns: number): boolean {
    const body = this.getDocumentBody(doc);
    if (!body || index < 0) {
      return false;
    }

    const supported = this.getSupportedBodyChildren(body);
    if (index > supported.length) {
      return false;
    }

    const table = this.createTableElement(doc, rows, columns);
    const reference = supported[index] ?? null;
    if (reference) {
      body.insertBefore(table, reference);
    } else {
      body.appendChild(table);
    }

    return true;
  }

  private mergeTableCells(
    doc: Document,
    tableIndex: number,
    cellPaths: ReadonlyArray<readonly [number, number]>,
  ): boolean {
    if (cellPaths.length < 2) {
      return false;
    }

    const table = this.getTable(doc, tableIndex);
    if (!table) {
      return false;
    }

    const uniquePaths = Array.from(new Set(cellPaths.map(([rowIndex, columnIndex]) => `${rowIndex}.${columnIndex}`)))
      .map((path) => path.split('.').map((value) => Number.parseInt(value, 10)) as [number, number]);
    const rowIndexes = Array.from(new Set(uniquePaths.map(([rowIndex]) => rowIndex))).sort((a, b) => a - b);
    const columnIndexes = Array.from(new Set(uniquePaths.map(([, columnIndex]) => columnIndex))).sort((a, b) => a - b);
    const rowStart = rowIndexes[0];
    const rowEnd = rowIndexes[rowIndexes.length - 1];
    const columnStart = columnIndexes[0];
    const columnEnd = columnIndexes[columnIndexes.length - 1];

    for (let rowIndex = rowStart; rowIndex <= rowEnd; rowIndex++) {
      for (let columnIndex = columnStart; columnIndex <= columnEnd; columnIndex++) {
        if (!uniquePaths.some(([selectedRow, selectedCol]) => selectedRow === rowIndex && selectedCol === columnIndex)) {
          return false;
        }
      }
    }

    const rows = this.getTableRows(table);
    const anchorRow = rows[rowStart];
    if (!anchorRow) {
      return false;
    }

    const anchorCell = this.getRowCells(anchorRow)[columnStart];
    if (!anchorCell) {
      return false;
    }

    const mergedWidth = columnEnd - columnStart + 1;
    const mergedHeight = rowEnd - rowStart + 1;
    let changed = false;

    const anchorTcPr = this.getOrCreateTableCellProperties(anchorCell);
    changed = this.setTableCellGridSpan(anchorTcPr, mergedWidth) || changed;
    changed = this.setTableCellVerticalMerge(anchorTcPr, mergedHeight > 1 ? 'restart' : null) || changed;

    for (let rowIndex = rowStart; rowIndex <= rowEnd; rowIndex++) {
      const row = rows[rowIndex];
      if (!row) {
        return false;
      }

      const rowCells = this.getRowCells(row);
      for (let columnIndex = columnEnd; columnIndex >= columnStart; columnIndex--) {
        const cell = rowCells[columnIndex];
        if (!cell) {
          return false;
        }

        if (rowIndex === rowStart && columnIndex === columnStart) {
          continue;
        }

        if (rowIndex > rowStart && columnIndex === columnStart) {
          const tcPr = this.getOrCreateTableCellProperties(cell);
          changed = this.setTableCellGridSpan(tcPr, mergedWidth) || changed;
          changed = this.setTableCellVerticalMerge(tcPr, 'continue') || changed;
          this.resetTableCellBody(doc, cell);
          changed = true;
          continue;
        }

        if (cell.parentNode) {
          cell.parentNode.removeChild(cell);
          changed = true;
        }
      }
    }

    return changed;
  }

  private unmergeTableCell(doc: Document, tableIndex: number, rowIndex: number, cellIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table) return false;

    const rows = this.getTableRows(table);
    const anchorRow = rows[rowIndex];
    if (!anchorRow) return false;

    const anchorCells = this.getRowCells(anchorRow);
    const anchorCell = anchorCells[cellIndex];
    if (!anchorCell) return false;

    const anchorTcPr = this.findDirectChild(anchorCell, 'tcPr');
    const gridSpanEl = anchorTcPr ? this.findDirectChild(anchorTcPr, 'gridSpan') : null;
    const vMergeEl = anchorTcPr ? this.findDirectChild(anchorTcPr, 'vMerge') : null;

    const colSpan = gridSpanEl
      ? Math.max(1, Number.parseInt(gridSpanEl.getAttributeNS(NAMESPACES.w, 'val') ?? gridSpanEl.getAttribute('w:val') ?? '1', 10))
      : 1;
    const hasRowMerge = vMergeEl !== null;

    if (colSpan <= 1 && !hasRowMerge) return false; // Nothing to unmerge.

    let changed = false;

    // Reset anchor cell properties.
    if (anchorTcPr) {
      if (gridSpanEl) { anchorTcPr.removeChild(gridSpanEl); changed = true; }
      if (vMergeEl) { anchorTcPr.removeChild(vMergeEl); changed = true; }
    }

    // Re-insert cells for the extra columns in the anchor row.
    const refCell = anchorCell;
    for (let c = 1; c < colSpan; c++) {
      const newCell = doc.createElementNS(NAMESPACES.w, 'w:tc');
      newCell.appendChild(this.createParagraph(doc, ''));
      // Preserve style from anchor.
      const tcPrClone = this.findDirectChild(refCell, 'tcPr')?.cloneNode(true) as Element | null;
      if (tcPrClone) {
        this.findDirectChild(tcPrClone, 'gridSpan')?.parentNode?.removeChild(this.findDirectChild(tcPrClone, 'gridSpan')!);
        this.findDirectChild(tcPrClone, 'vMerge')?.parentNode?.removeChild(this.findDirectChild(tcPrClone, 'vMerge')!);
        newCell.insertBefore(tcPrClone, newCell.firstChild);
      }
      anchorRow.insertBefore(newCell, anchorCells[cellIndex + 1] ?? null);
      changed = true;
    }

    // Fix continuation rows created by vertical merge.
    if (hasRowMerge) {
      for (let r = rowIndex + 1; r < rows.length; r++) {
        const contRow = rows[r];
        if (!contRow) break;
        const contCells = this.getRowCells(contRow);
        const contCell = contCells[cellIndex];
        if (!contCell) break;
        const contTcPr = this.findDirectChild(contCell, 'tcPr');
        const contVMerge = contTcPr ? this.findDirectChild(contTcPr, 'vMerge') : null;
        const isContinue = contVMerge !== null &&
          (contVMerge.getAttributeNS(NAMESPACES.w, 'val') ?? contVMerge.getAttribute('w:val')) == null;
        if (!isContinue) break; // End of vertical merge span.

        // Reset the continue cell and add back extra columns.
        if (contTcPr && contVMerge) { contTcPr.removeChild(contVMerge); changed = true; }
        const contGridSpan = contTcPr ? this.findDirectChild(contTcPr, 'gridSpan') : null;
        if (contTcPr && contGridSpan) { contTcPr.removeChild(contGridSpan); changed = true; }
        this.resetTableCellBody(doc, contCell);

        for (let c = 1; c < colSpan; c++) {
          const newCell = doc.createElementNS(NAMESPACES.w, 'w:tc');
          newCell.appendChild(this.createParagraph(doc, ''));
          contRow.insertBefore(newCell, contCells[cellIndex + 1] ?? null);
          changed = true;
        }
      }
    }

    return changed;
  }

  private mergeTableRows(doc: Document, tableIndex: number, rowIndexes: readonly number[]): boolean {
    if (rowIndexes.length < 2) {
      return false;
    }
    const table = this.getTable(doc, tableIndex);
    if (!table) {
      return false;
    }

    const normalizedRows = Array.from(new Set(rowIndexes)).sort((a, b) => a - b);
    for (let index = normalizedRows[0]; index <= normalizedRows[normalizedRows.length - 1]; index++) {
      if (!normalizedRows.includes(index)) {
        return false;
      }
    }

    const rows = this.getTableRows(table);
    const topRow = rows[normalizedRows[0]];
    if (!topRow) {
      return false;
    }

    const topCells = this.getRowCells(topRow);
    let changed = false;
    for (let colIndex = 0; colIndex < topCells.length; colIndex++) {
      const topCell = topCells[colIndex];
      const topTcPr = this.getOrCreateTableCellProperties(topCell);
      changed = this.setTableCellVerticalMerge(topTcPr, 'restart') || changed;

      for (let rowPointer = 1; rowPointer < normalizedRows.length; rowPointer++) {
        const row = rows[normalizedRows[rowPointer]];
        if (!row) {
          return false;
        }

        const rowCells = this.getRowCells(row);
        const cell = rowCells[colIndex];
        if (!cell) {
          return false;
        }

        const tcPr = this.getOrCreateTableCellProperties(cell);
        changed = this.setTableCellVerticalMerge(tcPr, 'continue') || changed;
        this.resetTableCellBody(doc, cell);
        changed = true;
      }
    }

    return changed;
  }

  private mergeTableColumns(doc: Document, tableIndex: number, columnIndexes: readonly number[]): boolean {
    if (columnIndexes.length < 2) {
      return false;
    }

    const table = this.getTable(doc, tableIndex);
    if (!table) {
      return false;
    }

    const normalizedColumns = Array.from(new Set(columnIndexes)).sort((a, b) => a - b);
    for (let index = normalizedColumns[0]; index <= normalizedColumns[normalizedColumns.length - 1]; index++) {
      if (!normalizedColumns.includes(index)) {
        return false;
      }
    }

    const startColumn = normalizedColumns[0];
    const width = normalizedColumns.length;
    const rows = this.getTableRows(table);
    let changed = false;

    rows.forEach((row) => {
      const cells = this.getRowCells(row);
      const anchor = cells[startColumn];
      if (!anchor) {
        return;
      }

      const tcPr = this.getOrCreateTableCellProperties(anchor);
      changed = this.setTableCellGridSpan(tcPr, width) || changed;

      for (let colIndex = normalizedColumns[normalizedColumns.length - 1]; colIndex > startColumn; colIndex--) {
        const cell = cells[colIndex];
        if (!cell || !cell.parentNode) {
          continue;
        }

        cell.parentNode.removeChild(cell);
        changed = true;
      }
    });

    return changed;
  }

  private insertTableColumn(doc: Document, tableIndex: number, columnIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || columnIndex < 0) {
      return false;
    }

    const rows = this.getTableRows(table);
    let changed = false;
    for (const row of rows) {
      const cells = this.getRowCells(row);
      const reference = cells[columnIndex];
      if (!reference || !reference.parentNode) {
        return false;
      }

      const insertedCell = reference.cloneNode(true) as Element;
      const tcPrClone = this.findDirectChild(insertedCell, 'tcPr')?.cloneNode(true) ?? null;
      while (insertedCell.firstChild) {
        insertedCell.removeChild(insertedCell.firstChild);
      }

      if (tcPrClone) {
        insertedCell.appendChild(tcPrClone);
      }

      insertedCell.appendChild(this.createParagraph(doc, ''));
      reference.parentNode.insertBefore(insertedCell, reference.nextSibling);
      changed = true;
    }

    return changed;
  }

  private deleteTableColumn(doc: Document, tableIndex: number, columnIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || columnIndex < 0) {
      return false;
    }

    const rows = this.getTableRows(table);
    let changed = false;
    for (const row of rows) {
      const cells = this.getRowCells(row);
      if (cells.length <= 1) {
        return false;
      }

      const cell = cells[columnIndex];
      if (!cell || !cell.parentNode) {
        return false;
      }

      cell.parentNode.removeChild(cell);
      changed = true;
    }

    return changed;
  }

  private deleteTableCell(doc: Document, tableIndex: number, rowIndex: number, cellIndex: number): boolean {
    const table = this.getTable(doc, tableIndex);
    if (!table || rowIndex < 0 || cellIndex < 0) {
      return false;
    }

    const row = this.getTableRows(table)[rowIndex];
    if (!row) {
      return false;
    }

    const cells = this.getRowCells(row);
    if (cells.length <= 1) {
      return false;
    }

    const cell = cells[cellIndex];
    if (!cell || !cell.parentNode) {
      return false;
    }

    cell.parentNode.removeChild(cell);
    return true;
  }

  private createTableElement(doc: Document, rows: number, columns: number): Element {
    const normalizedRows = Math.max(1, Math.floor(rows));
    const normalizedColumns = Math.max(1, Math.floor(columns));

    const table = doc.createElementNS(NAMESPACES.w, 'w:tbl');
    const tblPr = doc.createElementNS(NAMESPACES.w, 'w:tblPr');
    const tblW = doc.createElementNS(NAMESPACES.w, 'w:tblW');
    tblW.setAttributeNS(NAMESPACES.w, 'w:w', '0');
    tblW.setAttributeNS(NAMESPACES.w, 'w:type', 'auto');
    tblPr.appendChild(tblW);
    table.appendChild(tblPr);

    for (let rowIndex = 0; rowIndex < normalizedRows; rowIndex++) {
      const row = doc.createElementNS(NAMESPACES.w, 'w:tr');
      for (let colIndex = 0; colIndex < normalizedColumns; colIndex++) {
        const cell = doc.createElementNS(NAMESPACES.w, 'w:tc');
        cell.appendChild(this.createParagraph(doc, ''));
        row.appendChild(cell);
      }

      table.appendChild(row);
    }

    return table;
  }

  private getOrCreateTableCellProperties(cell: Element): Element {
    const existing = this.findDirectChild(cell, 'tcPr');
    if (existing) {
      return existing;
    }

    const tcPr = cell.ownerDocument.createElementNS(NAMESPACES.w, 'w:tcPr');
    cell.insertBefore(tcPr, cell.firstChild);
    return tcPr;
  }

  private setTableCellVerticalMerge(tcPr: Element, mode: 'restart' | 'continue' | null): boolean {
    const existing = this.findDirectChild(tcPr, 'vMerge');
    if (!mode) {
      if (!existing) {
        return false;
      }

      tcPr.removeChild(existing);
      return true;
    }

    const vMerge = existing ?? tcPr.ownerDocument.createElementNS(NAMESPACES.w, 'w:vMerge');
    if (!existing) {
      tcPr.appendChild(vMerge);
    }

    if (mode === 'restart') {
      return this.setAttribute(vMerge, NAMESPACES.w, 'w:val', 'restart');
    }

    const current = vMerge.getAttributeNS(NAMESPACES.w, 'val') ?? vMerge.getAttribute('w:val');
    if (current === null) {
      return false;
    }

    vMerge.removeAttributeNS(NAMESPACES.w, 'val');
    vMerge.removeAttribute('w:val');
    return true;
  }

  private setTableCellGridSpan(tcPr: Element, span: number): boolean {
    const normalizedSpan = Math.max(1, Math.floor(span));
    const existing = this.findDirectChild(tcPr, 'gridSpan');
    if (normalizedSpan <= 1) {
      if (!existing) {
        return false;
      }

      tcPr.removeChild(existing);
      return true;
    }

    const gridSpan = existing ?? tcPr.ownerDocument.createElementNS(NAMESPACES.w, 'w:gridSpan');
    if (!existing) {
      tcPr.appendChild(gridSpan);
    }

    return this.setAttribute(gridSpan, NAMESPACES.w, 'w:val', String(normalizedSpan));
  }

  private resetTableCellBody(doc: Document, cell: Element): void {
    const tcPr = this.findDirectChild(cell, 'tcPr')?.cloneNode(true) ?? null;
    while (cell.firstChild) {
      cell.removeChild(cell.firstChild);
    }

    if (tcPr) {
      cell.appendChild(tcPr);
    }

    cell.appendChild(this.createParagraph(doc, ''));
  }

  private parseHalfPoints(fontSize: string): number | null {
    const match = /([0-9]+(?:\.[0-9]+)?)/.exec(fontSize);
    if (!match) {
      return null;
    }

    const points = Number.parseFloat(match[1]);
    if (!Number.isFinite(points) || points <= 0) {
      return null;
    }

    return Math.round(points * 2);
  }

  private setAttribute(element: Element, namespace: string, qualifiedName: string, value: string): boolean {
    const localName = qualifiedName.includes(':') ? qualifiedName.split(':')[1] : qualifiedName;
    const previous = element.getAttributeNS(namespace, localName) ?? element.getAttribute(qualifiedName);
    if (previous === value) {
      return false;
    }

    element.setAttributeNS(namespace, qualifiedName, value);
    return true;
  }

  private removeAttribute(element: Element, namespace: string, localName: string): boolean {
    const current = element.getAttributeNS(namespace, localName);
    if (current === null) {
      return false;
    }

    element.removeAttributeNS(namespace, localName);
    element.removeAttribute(`w:${localName}`);
    return true;
  }
}
