import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { WordDocumentSaver, DocumentEditSession } from '../../../src/word/services';
import { DocumentParser, ZipExtractor, XmlParser } from '../../../src/word/parsers';
import { HtmlDocumentRenderer } from '../../../src/word/renderers/HtmlDocumentRenderer';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
  ChartElement,
  PageBreakElement,
  ColumnBreakElement,
  TableElement,
  TableRowElement,
  TableCellElement,
} from '../../../src/word/models';
import { IDocumentSection } from '../../../src/word/interfaces';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

async function createSourceFile(documentXml: string, relsXml: string, stylesXml: string): Promise<File> {
  const zip = new JSZip();
  zip.file('word/document.xml', documentXml);
  zip.file('word/_rels/document.xml.rels', relsXml);
  zip.file('word/styles.xml', stylesXml);

  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  return new File([buffer], 'sample.docx', { type: DOCX_MIME });
}

async function createTemplateSourceFile(): Promise<File> {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '</Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  );
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Template</w:t></w:r></w:p></w:body></w:document>',
  );
  zip.file(
    'word/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>',
  );
  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  return new File([buffer], 'template.dotx', { type: DOCX_MIME });
}

function createStaticChart(overrides: Partial<Parameters<typeof ChartElement>[2]> = {}) {
  return {
    id: 'chart-1',
    type: 'col',
    title: 'Quarterly Sales',
    categories: ['Q1', 'Q2'],
    series: [{ name: 'Sales', data: [10, 20], color: '#4472C4' }],
    colors: ['#4472C4'],
    backgroundColor: '#ffffff',
    borderColor: '#d1d5db',
    showLegend: true,
    legendPosition: 'bottom',
    stacked: false,
    stacked100: false,
    showDataLabels: false,
    smoothLines: false,
    axes: { xTitle: 'Quarter', yTitle: 'Value', yMin: null, yMax: null, showGridLines: true },
    ...overrides,
  } as NonNullable<Parameters<typeof ChartElement>[2]>;
}

describe('WordDocumentSaver', () => {
  it('serializes chart elements as native OOXML chart parts', async () => {
    const chart = new ChartElement(
      null,
      { width: '500px', height: '300px' },
      createStaticChart(),
      0,
    );
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Chart:'), chart]),
    ]);

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'ChartSerialized.docx');

    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const relsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const contentTypesXml = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const chartXml = await zipExtractor.extractText(savedFile, 'word/charts/chart1.xml');

    expect(documentXml).toContain('<w:drawing>');
    expect(documentXml).toContain('drawingml/2006/chart');
    expect(relsXml).toContain('relationships/chart');
    expect(relsXml).toContain('Target="charts/chart1.xml"');
    expect(contentTypesXml).toContain('/word/charts/chart1.xml');
    expect(chartXml).toContain('<c:chartSpace');
    expect(chartXml).toContain('<c:barChart>');
  });

  it('insertChart command writes native chart part and relationship', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' +
      '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);
    const model = new DocumentModel([new ParagraphElement([new RunElement('Before')])]);
    const session = new DocumentEditSession(model, sourceFile);
    session.execute({
      type: 'insertChart',
      path: [0, 0],
      userChart: createStaticChart(),
      widthPx: 480,
      heightPx: 320,
    });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');

    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const contentTypesXml = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const chartXml = await zipExtractor.extractText(savedFile, 'word/charts/chart1.xml');

    expect(savedDocumentXml).toContain('r:id="rId1"');
    expect(savedDocumentXml).toContain('drawingml/2006/chart');
    expect(savedRelsXml).toContain('relationships/chart');
    expect(savedRelsXml).toContain('Target="charts/chart1.xml"');
    expect(contentTypesXml).toContain('/word/charts/chart1.xml');
    expect(chartXml).toContain('Quarterly Sales');
  });

  it('updateChart command updates existing native chart part', async () => {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
        '<w:body><w:p><w:r><w:t>Before</w:t></w:r><w:r><w:drawing><wp:inline><wp:extent cx="4572000" cy="3048000"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>' +
        '</w:document>',
    );
    zip.file(
      'word/_rels/document.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>' +
        '</Relationships>',
    );
    zip.file(
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
        '</Types>',
    );
    zip.file('word/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>');
    zip.file('word/charts/chart1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>');
    const sourceFile = new File([await zip.generateAsync({ type: 'arraybuffer' })], 'sample.docx', { type: DOCX_MIME });

    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Before'),
        new ChartElement(null, { width: '480px', height: '320px' }, createStaticChart(), 0),
      ]),
    ]);
    const session = new DocumentEditSession(model, sourceFile);
    session.execute({
      type: 'updateChart',
      path: [0, 1],
      userChart: createStaticChart({ title: 'Updated Chart Title' }),
    });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');

    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const contentTypesXml = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const updatedChartXml = await zipExtractor.extractText(savedFile, 'word/charts/chart1.xml');

    expect(savedDocumentXml).toContain('<c:chart r:id="rId5"');
    expect(savedRelsXml).toContain('Id="rId5"');
    expect(savedRelsXml).toContain('Target="charts/chart1.xml"');
    expect(contentTypesXml).toContain('/word/charts/chart1.xml');
    expect(updatedChartXml).toContain('Updated Chart Title');
  });

  it('serializes page and column breaks in paragraph runs', async () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Before'),
        new PageBreakElement(),
        new RunElement('Middle'),
        new ColumnBreakElement(),
        new RunElement('After'),
      ]),
    ]);

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Breaks.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:br w:type="page"/>');
    expect(documentXml).toContain('<w:br w:type="column"/>');
  });

  it('exports a new document session without a source file', async () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Brand new document')]),
    ]);

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Untitled.docx');

    const contentTypes = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const rootRels = await zipExtractor.extractText(savedFile, '_rels/.rels');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const stylesXml = await zipExtractor.extractText(savedFile, 'word/styles.xml');

    expect(savedFile.name).toBe('Untitled.docx');
    expect(contentTypes).toContain('/word/document.xml');
    expect(rootRels).toContain('officeDocument');
    expect(documentXml).toContain('Brand new document');
    expect(stylesXml).toContain('<w:styles');
  });

  it('normalizes template output names to .docx', async () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Template-derived document')]),
    ]);

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Template.dotx');

    expect(savedFile.name).toBe('Template.docx');
  });

  it('normalizes .dotx package semantics to document main content type on rename save', async () => {
    const templateFile = await createTemplateSourceFile();
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const parsedModel = await parser.parse(templateFile);
    const session = new DocumentEditSession(parsedModel, templateFile);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Converted.docx');
    const contentTypes = await zipExtractor.extractText(savedFile, '[Content_Types].xml');

    expect(savedFile.name).toBe('Converted.docx');
    expect(contentTypes).toContain('wordprocessingml.document.main+xml');
    expect(contentTypes).not.toContain('wordprocessingml.template.main+xml');
  });

  it('serializes attached template settings metadata for new documents', async () => {
    const model = new DocumentModel(
      [new ParagraphElement([new RunElement('Body')])],
      { default: [] },
      { default: [] },
      false,
      false,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      {
        relationshipId: 'rIdTpl',
        target: '../templates/Corp.dotx',
        targetMode: 'External',
      },
    );

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'AttachedTemplate.docx');

    const settingsXml = await zipExtractor.extractText(savedFile, 'word/settings.xml');
    const settingsRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/settings.xml.rels');

    expect(settingsXml).toContain('<w:attachedTemplate r:id="rIdTpl"/>');
    expect(settingsRelsXml).toContain('relationships/attachedTemplate');
    expect(settingsRelsXml).toContain('Target="../templates/Corp.dotx"');
    expect(settingsRelsXml).toContain('TargetMode="External"');
  });

  it('serializes cover page body ranges as structured document tags', async () => {
    const model = new DocumentModel(
      [
        new ParagraphElement([new RunElement('Cover Title')]),
        new ParagraphElement([new RunElement('Cover Subtitle')]),
        new ParagraphElement([new RunElement('Body paragraph')]),
      ],
      { default: [] },
      { default: [] },
      false,
      false,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      [{ startBodyIndex: 0, endBodyIndex: 1 }],
    );

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'CoverPage.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:sdt>');
    expect(documentXml).toContain('<w:docPartGallery w:val="Cover Pages"/>');
    expect(documentXml).toContain('Cover Title');
    expect(documentXml).toContain('Cover Subtitle');
  });

  it('optionally exports basic document properties for new documents', async () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Metadata test')]),
    ]);

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Metadata.docx', {
      includeBasicDocumentProperties: true,
      title: 'My Metadata Doc',
      creator: 'Test Author',
      company: 'Contoso',
    });

    const contentTypes = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const rootRels = await zipExtractor.extractText(savedFile, '_rels/.rels');
    const coreProps = await zipExtractor.extractText(savedFile, 'docProps/core.xml');
    const appProps = await zipExtractor.extractText(savedFile, 'docProps/app.xml');

    expect(contentTypes).toContain('/docProps/core.xml');
    expect(contentTypes).toContain('/docProps/app.xml');
    expect(rootRels).toContain('metadata/core-properties');
    expect(rootRels).toContain('extended-properties');
    expect(coreProps).toContain('<dc:title>My Metadata Doc</dc:title>');
    expect(coreProps).toContain('<dc:creator>Test Author</dc:creator>');
    expect(appProps).toContain('<Company>Contoso</Company>');
  });

  it('exports settings.xml when even/odd headers are enabled', async () => {
    const model = new DocumentModel(
      [new ParagraphElement([new RunElement('Even odd settings test')])],
      { default: [] },
      { default: [] },
      false,
      true,
    );

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'EvenOdd.docx');

    const contentTypes = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const relsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const settingsXml = await zipExtractor.extractText(savedFile, 'word/settings.xml');

    expect(contentTypes).toContain('/word/settings.xml');
    expect(relsXml).toContain('relationships/settings');
    expect(relsXml).toContain('Target="settings.xml"');
    expect(settingsXml).toContain('<w:evenAndOddHeaders/>');
  });

  it('serializes page padding and paragraph spacing, indents, and borders for new documents', async () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Styled export'),
      ], {
        marginTop: '12pt',
        marginBottom: '10pt',
        marginLeft: '18pt',
        marginRight: '9pt',
        textIndent: '6pt',
        paddingLeft: '4pt',
        borderLeft: '1pt solid #1F4E79',
      }),
    ], { default: [] }, { default: [] }, false, false, {
      pageWidthPx: 700,
      pageHeightPx: 1200,
      marginTopPx: 0,
      marginRightPx: 0,
      marginBottomPx: 0,
      marginLeftPx: 0,
      paddingTopPx: 120,
      paddingRightPx: 90,
      paddingBottomPx: 140,
      paddingLeftPx: 80,
      columnCount: 2,
      columnGapPx: 42,
      columnSeparator: true,
      headerDistancePx: 36,
      footerDistancePx: 40,
    });

    const session = new DocumentEditSession(model);

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Styled.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:pgMar w:top="1800" w:right="1350" w:bottom="2100" w:left="1200"');
    expect(documentXml).toContain('<w:cols w:num="2" w:space="630" w:sep="1"/>');
    expect(documentXml).toContain('<w:spacing w:before="240" w:after="200"/>');
    expect(documentXml).toContain('<w:ind w:left="360" w:right="180" w:firstLine="120"/>');
    expect(documentXml).toContain('<w:left w:val="single" w:sz="8" w:space="4" w:color="1F4E79"/>');
  });

  it('preserves unsupported xml and updates only changed supported xml', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:r><w:t>Hello</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="Normal"></w:style>' +
      '</w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);

    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);

    const session = new DocumentEditSession(model, sourceFile);
    session.execute({ type: 'updateRunText', path: [0, 0], text: 'Updated text' });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');

    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedStylesXml = await zipExtractor.extractText(savedFile, 'word/styles.xml');

    expect(savedDocumentXml).toContain('<w:bookmarkStart');
    expect(savedDocumentXml).toContain('Updated text');
    expect(savedStylesXml).toBe(stylesXml);
  });

  it('adds hyperlink relationships when hyperlink is added', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' +
      '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);

    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);

    const session = new DocumentEditSession(model, sourceFile);
    session.execute({
      type: 'addHyperlink',
      path: [0, 0],
      href: 'https://example.com',
      text: 'Example',
    });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');

    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');

    expect(savedDocumentXml).toContain('<w:hyperlink');
    expect(savedDocumentXml).toContain('r:id="rId1"');
    expect(savedRelsXml).toContain('https://example.com');
    expect(savedRelsXml).toContain('hyperlink');
  });

  it('adds image relationships and media parts when image is inserted', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' +
      '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);

    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);

    const session = new DocumentEditSession(model, sourceFile);
    session.execute({
      type: 'insertImage',
      path: [0, 0],
      dataUrl: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7+vYwAAAAASUVORK5CYII=',
      alt: 'Pixel',
      widthPx: 24,
      heightPx: 24,
    });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');

    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const contentTypesXml = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const imageBytes = await zipExtractor.extractBinary(savedFile, 'word/media/image1.png');

    expect(savedDocumentXml).toContain('<w:drawing>');
    expect(savedDocumentXml).toContain('a:blip r:embed="rId1"');
    expect(savedRelsXml).toContain('relationships/image');
    expect(savedRelsXml).toContain('Target="media/image1.png"');
    expect(contentTypesXml).toContain('<Default Extension="png" ContentType="image/png"/>');
    expect(imageBytes.byteLength).toBeGreaterThan(0);
  });

  it('updates editable body indices correctly when source contains section-break-only paragraphs', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:p><w:r><w:t>First</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>' +
      '<w:p><w:r><w:t>Second</w:t></w:r></w:p>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('First')]),
      new ParagraphElement([new RunElement('Second')]),
    ]);

    const session = new DocumentEditSession(model, sourceFile);
    session.execute({ type: 'updateRunText', path: [1, 0], text: 'Second updated' });

    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'sample.docx');
    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(savedDocumentXml).toContain('<w:t>First</w:t>');
    expect(savedDocumentXml).toContain('<w:t>Second updated</w:t>');
    expect(savedDocumentXml).toContain('<w:sectPr>');
  });

  it('serializes vertical table merges using vMerge restart/continue markers', async () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Merged')])], {}, 1, 2, 'restart'),
          new TableCellElement([new ParagraphElement([new RunElement('A1')])]),
        ]),
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Ignored')])], {}, 1, 1, 'continue'),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])]),
        ]),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'TableMerge.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:vMerge w:val="restart"/>');
    expect(documentXml).toContain('<w:vMerge/>');
  });

  it('serializes section break paragraphs and final section properties for multi-section models', async () => {
    const sections: IDocumentSection[] = [
      {
        startBodyIndex: 0,
        endBodyIndex: 0,
        headers: { default: [new ParagraphElement([new RunElement('Header 1')])] },
        footers: { default: [new ParagraphElement([new RunElement('Footer 1')])] },
        hasFirstPageHeaderFooter: false,
        layout: {
          pageWidthPx: 700,
          pageHeightPx: 1200,
          marginTopPx: 0,
          marginRightPx: 0,
          marginBottomPx: 0,
          marginLeftPx: 0,
          paddingTopPx: 120,
          paddingRightPx: 90,
          paddingBottomPx: 140,
          paddingLeftPx: 80,
          headerDistancePx: 36,
          footerDistancePx: 40,
        },
      },
      {
        startBodyIndex: 1,
        endBodyIndex: 1,
        headers: { default: [new ParagraphElement([new RunElement('Header 2')])] },
        footers: { default: [new ParagraphElement([new RunElement('Footer 2')])] },
        hasFirstPageHeaderFooter: false,
        layout: {
          pageWidthPx: 780,
          pageHeightPx: 1200,
          marginTopPx: 0,
          marginRightPx: 0,
          marginBottomPx: 0,
          marginLeftPx: 0,
          paddingTopPx: 90,
          paddingRightPx: 70,
          paddingBottomPx: 120,
          paddingLeftPx: 70,
          headerDistancePx: 30,
          footerDistancePx: 30,
        },
      },
    ];

    const model = new DocumentModel(
      [
        new ParagraphElement([new RunElement('Section One')]),
        new ParagraphElement([new RunElement('Section Two')]),
      ],
      { default: [] },
      { default: [] },
      false,
      false,
      sections[1].layout,
      sections,
    );

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'Sections.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const relsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const contentTypes = await zipExtractor.extractText(savedFile, '[Content_Types].xml');
    const entries = await zipExtractor.listEntries(savedFile);

    expect(documentXml).toContain('<w:body><w:p><w:r><w:t>Section One</w:t></w:r></w:p><w:p><w:pPr><w:sectPr>');
    expect(documentXml).toContain('<w:headerReference w:type="default" r:id="rId1"/>');
    expect(documentXml).toContain('<w:footerReference w:type="default" r:id="rId2"/>');
    expect(documentXml).toContain('<w:pgSz w:w="10500" w:h="18000"/>');
    expect(documentXml).toContain('<w:pgSz w:w="11700" w:h="18000"/>');
    expect(documentXml).toContain('<w:headerReference w:type="default"');
    expect(documentXml).toContain('<w:footerReference w:type="default"');
    expect(relsXml).toContain('relationships/header');
    expect(relsXml).toContain('relationships/footer');
    expect(contentTypes).toContain('/word/header1.xml');
    expect(contentTypes).toContain('/word/footer1.xml');
    expect(entries).toContain('word/header1.xml');
    expect(entries).toContain('word/footer1.xml');
  });

  it('serializes explicit table grid widths and row heights', async () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('A1')])], { width: '120pt' }),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])], { width: '180pt' }),
        ], { height: '24pt' }, false, false, 'exact'),
      ], { width: '60%' }, ['120pt', '180pt']),
    ]);

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'TableSizing.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:tblW w:w="3000" w:type="pct"/>');
    expect(documentXml).toContain('<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="3600"/></w:tblGrid>');
    expect(documentXml).toContain('<w:trHeight w:val="480" w:hRule="exact"/>');
    expect(documentXml).toContain('<w:tcW w:w="2400" w:type="dxa"/>');
    expect(documentXml).toContain('<w:tcW w:w="3600" w:type="dxa"/>');
  });

  it('preserves table style identity, header rows, and explicit outer borders when saving tables', async () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Heading')])]),
        ], {}, true),
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Value')])]),
        ]),
      ], {
        borderTop: '2px dashed #112233',
        borderRight: '1pt double #445566',
        borderBottom: '1px dotted #778899',
        borderLeft: '3px solid #AABBCC',
      }, [], 'TableGrid'),
    ]);

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'TablePreservation.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(documentXml).toContain('<w:trPr><w:tblHeader/><w:cnfStyle w:firstRow="1" w:lastRow="0"/></w:trPr>');
    expect(documentXml).toContain('<w:top w:val="dashed" w:sz="12" w:space="0" w:color="112233"/>');
    expect(documentXml).toContain('<w:right w:val="double" w:sz="8" w:space="0" w:color="445566"/>');
    expect(documentXml).toContain('<w:bottom w:val="dotted" w:sz="6" w:space="0" w:color="778899"/>');
    expect(documentXml).toContain('<w:left w:val="single" w:sz="18" w:space="0" w:color="AABBCC"/>');
    expect(documentXml).not.toContain('<w:insideH w:val="single" w:sz="8" w:space="0" w:color="000000"/>');
    expect(documentXml).not.toContain('<w:insideV w:val="single" w:sz="8" w:space="0" w:color="000000"/>');
  });

  it('serializes table alignment, indentation, shading, and cell margins', async () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([
            new ParagraphElement([new RunElement('Heading')]),
          ], {
            backgroundColor: '#FFF2CC',
            verticalAlign: 'center',
            paddingTop: '2pt',
            paddingRight: '6pt',
            paddingBottom: '4pt',
            paddingLeft: '8pt',
          }),
        ], {}, true),
        new TableRowElement([
          new TableCellElement([
            new ParagraphElement([new RunElement('Footer')]),
          ]),
        ], {}, false, true),
      ], {
        width: '240pt',
        marginLeft: '36pt',
        marginRight: 'auto',
        backgroundColor: '#EEF2FF',
      }, [], 'TableGrid'),
    ]);

    const session = new DocumentEditSession(model);
    const zipExtractor = new ZipExtractor();
    const saver = new WordDocumentSaver(zipExtractor, new XmlParser());
    const savedFile = await saver.save(session, 'TableLayout.docx');
    const documentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');

    expect(documentXml).toContain('<w:jc w:val="left"/>');
    expect(documentXml).toContain('<w:tblInd w:w="720" w:type="dxa"/>');
    expect(documentXml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="EEF2FF"/>');
    expect(documentXml).toContain('<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>');
    expect(documentXml).toContain('<w:vAlign w:val="center"/>');
    expect(documentXml).toContain('<w:cnfStyle w:firstRow="0" w:lastRow="1"/>');
    expect(documentXml).toContain('<w:tcMar><w:top w:w="40" w:type="dxa"/><w:right w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:left w:w="160" w:type="dxa"/></w:tcMar>');
  });

  it('preserves table semantics after parse save parse round-trip', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:tbl>' +
      '<w:tblPr>' +
      '<w:tblStyle w:val="TableGrid"/>' +
      '<w:tblW w:w="4800" w:type="dxa"/>' +
      '<w:tblInd w:w="720" w:type="dxa"/>' +
      '<w:jc w:val="left"/>' +
      '<w:shd w:val="clear" w:color="auto" w:fill="EEF2FF"/>' +
      '<w:tblBorders>' +
      '<w:top w:val="dashed" w:sz="12" w:color="112233"/>' +
      '<w:left w:val="single" w:sz="18" w:color="AABBCC"/>' +
      '<w:bottom w:val="dotted" w:sz="6" w:color="778899"/>' +
      '<w:right w:val="double" w:sz="8" w:color="445566"/>' +
      '</w:tblBorders>' +
      '</w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' +
      '<w:tr>' +
      '<w:trPr><w:tblHeader/></w:trPr>' +
      '<w:tc>' +
      '<w:tcPr>' +
      '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>' +
      '<w:vAlign w:val="center"/>' +
      '<w:tcMar>' +
      '<w:top w:w="40" w:type="dxa"/>' +
      '<w:right w:w="120" w:type="dxa"/>' +
      '<w:bottom w:w="80" w:type="dxa"/>' +
      '<w:left w:w="160" w:type="dxa"/>' +
      '</w:tcMar>' +
      '</w:tcPr>' +
      '<w:p><w:r><w:t>Heading</w:t></w:r></w:p>' +
      '</w:tc>' +
      '<w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '<w:tr>' +
      '<w:trPr><w:cnfStyle w:lastRow="1"/></w:trPr>' +
      '<w:tc><w:p><w:r><w:t>Footer</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:p><w:r><w:t>Footer Value</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '</w:tbl>' +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>' +
      '</w:body>' +
      '</w:document>';

    const relsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    const stylesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>';

    const sourceFile = await createSourceFile(documentXml, relsXml, stylesXml);
    const zipExtractor = new ZipExtractor();
    const xmlParser = new XmlParser();
    const parser = new DocumentParser(zipExtractor, xmlParser);
    const parsed = await parser.parse(sourceFile);
    const session = new DocumentEditSession(parsed, sourceFile);
    session.execute({ type: 'updateTableCellText', path: [0, 0, 1], text: 'Value updated' });
    const saver = new WordDocumentSaver(zipExtractor, xmlParser);
    const savedFile = await saver.save(session, 'RoundTripTable.docx');
    const savedDocumentXml = await zipExtractor.extractText(savedFile, 'word/document.xml');
    const savedRelsXml = await zipExtractor.extractText(savedFile, 'word/_rels/document.xml.rels');
    const savedStylesXml = await zipExtractor.extractText(savedFile, 'word/styles.xml');
    const reparsedFile = await createSourceFile(savedDocumentXml, savedRelsXml, savedStylesXml);
    const reparsed = await parser.parse(reparsedFile);

    const table = reparsed.body[0] as TableElement;
    const headerRow = table.children[0] as TableRowElement;
    const firstCell = headerRow.children[0] as TableCellElement;
    const footerRow = table.children[1] as TableRowElement;

    expect(table.tableStyleId).toBe('TableGrid');
    expect(table.style.width).toBe('240pt');
    expect(table.style.marginLeft).toBe('36pt');
    expect(table.style.marginRight).toBe('auto');
    expect(table.style.backgroundColor).toBe('#EEF2FF');
    expect(table.style.borderTop).toContain('dashed');
    expect(table.style.borderTop).toContain('#112233');
    expect(table.style.borderRight).toContain('double');
    expect(table.style.borderRight).toContain('#445566');
    expect(headerRow.isHeader).toBe(true);
    expect(footerRow.isFooter).toBe(true);
    expect(firstCell.style.backgroundColor).toBe('#FFF2CC');
    expect(firstCell.style.verticalAlign).toBe('center');
    expect(firstCell.style.paddingTop).toBe('2pt');
    expect(firstCell.style.paddingRight).toBe('6pt');
    expect(firstCell.style.paddingBottom).toBe('4pt');
    expect(firstCell.style.paddingLeft).toBe('8pt');

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(reparsed as unknown as DocumentModel);
    const tableEl = root.querySelector('.docx-page-body table') as HTMLTableElement;
    const renderedRows = root.querySelectorAll('.docx-page-body table tr');
    const renderedFirstCell = renderedRows[0].querySelectorAll('td')[0] as HTMLTableCellElement;

    expect(tableEl.style.marginLeft).toBe('36pt');
    expect(tableEl.style.backgroundColor).toContain('rgb(238, 242, 255)');
    expect(renderedRows[1].classList.contains('docx-table-row--footer')).toBe(true);
    expect(renderedFirstCell.style.backgroundColor).toContain('rgb(255, 242, 204)');
    expect(renderedFirstCell.style.verticalAlign).toBe('middle');
  });
});
