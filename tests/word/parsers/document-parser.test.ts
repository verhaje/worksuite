import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { DocumentParser, XmlParser, ZipExtractor } from '../../../src/word/parsers';
import { ElementType } from '../../../src/word/interfaces';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

async function createDocx(documentXml: string): Promise<File> {
  const zip = new JSZip();
  zip.file('word/document.xml', documentXml);
  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  return new File([buffer], 'sample.docx', { type: DOCX_MIME });
}

function getFirstRunText(paragraph: unknown): string {
  const typedParagraph = paragraph as { children?: Array<{ type?: ElementType; text?: string }> };
  const run = typedParagraph.children?.find((child) => child.type === ElementType.Run);
  return run?.text ?? '';
}

describe('DocumentParser', () => {
  it('extracts attached template metadata from settings relationships', async () => {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:body>' +
      '</w:document>',
    );
    zip.file(
      'word/settings.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:attachedTemplate r:id="rIdTpl"/>' +
      '</w:settings>',
    );
    zip.file(
      'word/_rels/settings.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdTpl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="../templates/Corp.dotx" TargetMode="External"/>' +
      '</Relationships>',
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.attachedTemplate).toEqual({
      relationshipId: 'rIdTpl',
      target: '../templates/Corp.dotx',
      targetMode: 'External',
      relationshipType: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate',
    });
  });

  it('flattens structured cover pages while preserving their body range metadata', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:sdt>' +
      '<w:sdtPr><w:alias w:val="Cover Page"/><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr>' +
      '<w:sdtContent>' +
      '<w:p><w:r><w:t>Title</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Subtitle</w:t></w:r></w:p>' +
      '</w:sdtContent>' +
      '</w:sdt>' +
      '<w:p><w:r><w:t>Body</w:t></w:r></w:p>' +
      '</w:body>' +
      '</w:document>';

    const file = await createDocx(documentXml);
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.body).toHaveLength(3);
    expect(getFirstRunText(model.body[0])).toBe('Title');
    expect(getFirstRunText(model.body[1])).toBe('Subtitle');
    expect(getFirstRunText(model.body[2])).toBe('Body');
    expect(model.coverPageRanges).toEqual([{ startBodyIndex: 0, endBodyIndex: 1 }]);
  });

  it('preserves parsed theme colors on the document model', async () => {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Themed</w:t></w:r></w:p></w:body>' +
      '</w:document>',
    );
    zip.file(
      'word/theme/theme1.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:themeElements><a:clrScheme name="Office">' +
      '<a:dk1><a:srgbClr val="111111"/></a:dk1>' +
      '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
      '</a:clrScheme></a:themeElements>' +
      '</a:theme>',
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.themeColorMap?.get('accent1')).toBe('#4472C4');
    expect(model.themeColorMap?.get('tx1')).toBe('#111111');
  });

  it('parses theme font scheme major/minor families and token aliases', async () => {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Themed</w:t></w:r></w:p></w:body>' +
      '</w:document>',
    );
    zip.file(
      'word/theme/theme1.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:themeElements>' +
      '<a:fontScheme name="Office">' +
      '<a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface="MS Mincho"/><a:cs typeface="Times New Roman"/></a:majorFont>' +
      '<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:minorFont>' +
      '</a:fontScheme>' +
      '</a:themeElements>' +
      '</a:theme>',
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.themeFontMap?.get('majorAscii')).toBe('Aptos Display');
    expect(model.themeFontMap?.get('minorAscii')).toBe('Aptos');
    expect(model.themeFontMap?.get('majorBidi')).toBe('Times New Roman');
    expect(model.themeFontMap?.get('+mj-lt')).toBe('Aptos Display');
    expect(model.themeFontMap?.get('+mn-lt')).toBe('Aptos');
  });

  it('parses theme format scheme fill and line style matrices', async () => {
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body><w:p><w:r><w:t>Themed</w:t></w:r></w:p></w:body>' +
      '</w:document>',
    );
    zip.file(
      'word/theme/theme1.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:themeElements>' +
      '<a:clrScheme name="Office"><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme>' +
      '<a:fmtScheme name="Office">' +
      '<a:fillStyleLst>' +
      '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' +
      '</a:fillStyleLst>' +
      '<a:lnStyleLst>' +
      '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:prstDash val="dash"/></a:ln>' +
      '</a:lnStyleLst>' +
      '</a:fmtScheme>' +
      '</a:themeElements>' +
      '</a:theme>',
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.themeFormatScheme?.fillStyles[0]).toEqual({
      type: 'solid',
      color: '#4472C4',
    });
    expect(model.themeFormatScheme?.lineStyles[0]).toEqual({
      widthPx: 1,
      color: '#4472C4',
      borderStyle: 'dashed',
      dashPreset: 'dash',
    });
  });

  it('parses page and column breaks from run break types', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:p>' +
      '<w:r><w:t>Before</w:t></w:r>' +
      '<w:r><w:br w:type="page"/></w:r>' +
      '<w:r><w:t>Middle</w:t></w:r>' +
      '<w:r><w:br w:type="column"/></w:r>' +
      '<w:r><w:t>After</w:t></w:r>' +
      '</w:p>' +
      '</w:body>' +
      '</w:document>';

    const file = await createDocx(documentXml);
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);
    const paragraph = model.body[0] as { children: Array<{ type: ElementType }> };

    expect(paragraph.children.map((child) => child.type)).toEqual([
      ElementType.Run,
      ElementType.PageBreak,
      ElementType.Run,
      ElementType.ColumnBreak,
      ElementType.Run,
    ]);
  });

  it('ignores section-break-only paragraphs in body output while preserving section ranges', async () => {
    const documentXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:p><w:r><w:t>First</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>' +
      '<w:p><w:r><w:t>Second</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>' +
      '</w:body>' +
      '</w:document>';

    const file = await createDocx(documentXml);
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    expect(model.body).toHaveLength(2);
    expect(model.body[0].type).toBe(ElementType.Paragraph);
    expect(model.body[1].type).toBe(ElementType.Paragraph);
    expect(getFirstRunText(model.body[0])).toBe('First');
    expect(getFirstRunText(model.body[1])).toBe('Second');

    expect(model.sections).toHaveLength(2);
    expect(model.sections?.[0].startBodyIndex).toBe(0);
    expect(model.sections?.[0].endBodyIndex).toBe(0);
    expect(model.sections?.[1].startBodyIndex).toBe(1);
    expect(model.sections?.[1].endBodyIndex).toBe(1);
  });

  it('parses PAGE field code in footer as a PageNumberElement', async () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const zip = new JSZip();

    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
          <w:sectPr>
            <w:footerReference w:type="default" r:id="rId10"/>
          </w:sectPr>
        </w:body>
      </w:document>`,
    );

    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="${RELS_NS}">
        <Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
      </Relationships>`,
    );

    // Footer with a complex PAGE field
    zip.file(
      'word/footer1.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:ftr xmlns:w="${W_NS}">
        <w:p>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>1</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
      </w:ftr>`,
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    const footerParagraph = model.footers.default[0] as { children: Array<{ type: ElementType }> };
    expect(footerParagraph).toBeDefined();
    expect(footerParagraph.children).toHaveLength(1);
    expect(footerParagraph.children[0].type).toBe(ElementType.PageNumber);
  });

  it('parses NUMPAGES field code in footer as a total PageNumberElement', async () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const zip = new JSZip();

    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p><w:r><w:t>Body</w:t></w:r></w:p>
          <w:sectPr><w:footerReference w:type="default" r:id="rId11"/></w:sectPr>
        </w:body>
      </w:document>`,
    );

    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="${RELS_NS}">
        <Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>
      </Relationships>`,
    );

    zip.file(
      'word/footer2.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:ftr xmlns:w="${W_NS}">
        <w:p>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
          <w:r><w:t>5</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r>
        </w:p>
      </w:ftr>`,
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    const footerParagraph = model.footers.default[0] as { children: Array<{ type: ElementType; numberType?: string }> };
    expect(footerParagraph).toBeDefined();
    expect(footerParagraph.children[0].type).toBe(ElementType.PageNumber);
    expect(footerParagraph.children[0].numberType).toBe('total');
  });

  it('parses w:drawing containing a shape (wps:wsp) in footer as a ShapeElement', async () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const zip = new JSZip();

    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p><w:r><w:t>Body</w:t></w:r></w:p>
          <w:sectPr><w:footerReference w:type="default" r:id="rId20"/></w:sectPr>
        </w:body>
      </w:document>`,
    );

    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="${RELS_NS}">
        <Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer3.xml"/>
      </Relationships>`,
    );

    // Footer with an inline shape (rectangle) using wps:wsp — no a:blip
    zip.file(
      'word/footer3.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:ftr xmlns:w="${W_NS}" xmlns:wps="${WPS_NS}" xmlns:a="${A_NS}" xmlns:wp="${WP_NS}">
        <w:p>
          <w:r>
            <w:drawing>
              <wp:inline xmlns:wp="${WP_NS}">
                <wp:extent cx="914400" cy="457200"/>
                <a:graphic xmlns:a="${A_NS}">
                  <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    <wps:wsp xmlns:wps="${WPS_NS}">
                      <wps:spPr>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>
                      </wps:spPr>
                    </wps:wsp>
                  </a:graphicData>
                </a:graphic>
              </wp:inline>
            </w:drawing>
          </w:r>
        </w:p>
      </w:ftr>`,
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    const footerParagraph = model.footers.default[0] as { children: Array<{ type: ElementType }> };
    expect(footerParagraph).toBeDefined();
    expect(footerParagraph.children).toHaveLength(1);
    expect(footerParagraph.children[0].type).toBe(ElementType.Shape);
  });

  it('parses VML fallback w:pict content in footer as shape content', async () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const V_NS = 'urn:schemas-microsoft-com:vml';
    const zip = new JSZip();

    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p><w:r><w:t>Body</w:t></w:r></w:p>
          <w:sectPr><w:footerReference w:type="default" r:id="rId31"/></w:sectPr>
        </w:body>
      </w:document>`,
    );

    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="${RELS_NS}">
        <Relationship Id="rId31" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer-vml.xml"/>
      </Relationships>`,
    );

    zip.file(
      'word/footer-vml.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:ftr xmlns:w="${W_NS}" xmlns:v="${V_NS}">
        <w:p>
          <w:r>
            <w:pict>
              <v:shape style="position:absolute;margin-left:10pt;margin-top:4pt;width:120pt;height:30pt" fillcolor="#D2EAF1" stroked="f">
                <v:textbox>
                  <w:txbxContent>
                    <w:p><w:r><w:t>VML Footer Box</w:t></w:r></w:p>
                  </w:txbxContent>
                </v:textbox>
              </v:shape>
            </w:pict>
          </w:r>
        </w:p>
      </w:ftr>`,
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);
    const footerParagraph = model.footers.default[0] as { children: Array<{ type: ElementType; richText?: Array<{ children?: Array<{ text?: string }> }> }> };

    expect(footerParagraph).toBeDefined();
    expect(footerParagraph.children[0].type).toBe(ElementType.Shape);
    const firstText = footerParagraph.children[0].richText?.[0] as { children?: Array<{ text?: string }> };
    const runText = firstText?.children?.[0]?.text ?? '';
    expect(runText).toBe('VML Footer Box');
  });

  it('unwraps w:sdt in footer so shapes inside content controls are rendered', async () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const zip = new JSZip();

    zip.file(
      'word/document.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <w:body>
          <w:p><w:r><w:t>Body</w:t></w:r></w:p>
          <w:sectPr><w:footerReference w:type="default" r:id="rId30"/></w:sectPr>
        </w:body>
      </w:document>`,
    );

    zip.file(
      'word/_rels/document.xml.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="${RELS_NS}">
        <Relationship Id="rId30" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer4.xml"/>
      </Relationships>`,
    );

    // Footer wraps the content in a w:sdt (as real-world footers often do)
    zip.file(
      'word/footer4.xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:ftr xmlns:w="${W_NS}" xmlns:wps="${WPS_NS}" xmlns:a="${A_NS}" xmlns:wp="${WP_NS}">
        <w:sdt>
          <w:sdtPr><w:id w:val="12345"/></w:sdtPr>
          <w:sdtContent>
            <w:p>
              <w:r>
                <w:drawing>
                  <wp:inline xmlns:wp="${WP_NS}">
                    <wp:extent cx="914400" cy="457200"/>
                    <a:graphic xmlns:a="${A_NS}">
                      <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                        <wps:wsp xmlns:wps="${WPS_NS}">
                          <wps:spPr>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>
                          </wps:spPr>
                        </wps:wsp>
                      </a:graphicData>
                    </a:graphic>
                  </wp:inline>
                </w:drawing>
              </w:r>
            </w:p>
          </w:sdtContent>
        </w:sdt>
      </w:ftr>`,
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());

    const model = await parser.parse(file);

    // The footer should have content despite the w:sdt wrapper
    expect(model.footers.default).toHaveLength(1);
    const footerParagraph = model.footers.default[0] as { children: Array<{ type: ElementType }> };
    expect(footerParagraph.children).toHaveLength(1);
    expect(footerParagraph.children[0].type).toBe(ElementType.Shape);
  });

  describe('footer inheritance (link to previous)', () => {
    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

    async function createDocxWithSections(zip: JSZip): Promise<ReturnType<InstanceType<typeof DocumentParser>['parse']>> {
      const buffer = await zip.generateAsync({ type: 'arraybuffer' });
      const file = new File([buffer], 'sample.docx', { type: DOCX_MIME });
      return new DocumentParser(new ZipExtractor(), new XmlParser()).parse(file);
    }

    it('inherits footer from the previous section when no footer reference is defined', async () => {
      const zip = new JSZip();

      zip.file(
        'word/document.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:body>
            <w:p><w:r><w:t>Section A</w:t></w:r></w:p>
            <w:sectPr>
              <w:footerReference w:type="default" r:id="rId50"/>
            </w:sectPr>
            <w:p><w:r><w:t>Section B</w:t></w:r></w:p>
            <w:sectPr>
              <w:type w:val="continuous"/>
            </w:sectPr>
          </w:body>
        </w:document>`,
      );

      zip.file(
        'word/_rels/document.xml.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="${RELS_NS}">
          <Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_inh1.xml"/>
        </Relationships>`,
      );

      zip.file(
        'word/footer_inh1.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:ftr xmlns:w="${W_NS}">
          <w:p><w:r><w:t>Shared Footer</w:t></w:r></w:p>
        </w:ftr>`,
      );

      const model = await createDocxWithSections(zip);

      // Section 0 has its own footer reference
      expect(model.sections[0].footers.default).toHaveLength(1);
      const section0Footer = model.sections[0].footers.default[0] as { children: Array<{ text?: string }> };
      expect(section0Footer.children[0].text).toBe('Shared Footer');

      // Section 1 has no footer reference → should inherit from section 0
      expect(model.sections[1].footers.default).toHaveLength(1);
      const section1Footer = model.sections[1].footers.default[0] as { children: Array<{ text?: string }> };
      expect(section1Footer.children[0].text).toBe('Shared Footer');
    });

    it('does not inherit footer when the section defines its own footer reference', async () => {
      const zip = new JSZip();

      zip.file(
        'word/document.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:body>
            <w:p><w:r><w:t>Section A</w:t></w:r></w:p>
            <w:sectPr>
              <w:footerReference w:type="default" r:id="rId51"/>
            </w:sectPr>
            <w:p><w:r><w:t>Section B</w:t></w:r></w:p>
            <w:sectPr>
              <w:type w:val="continuous"/>
              <w:footerReference w:type="default" r:id="rId52"/>
            </w:sectPr>
          </w:body>
        </w:document>`,
      );

      zip.file(
        'word/_rels/document.xml.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="${RELS_NS}">
          <Relationship Id="rId51" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_inh2a.xml"/>
          <Relationship Id="rId52" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_inh2b.xml"/>
        </Relationships>`,
      );

      zip.file(
        'word/footer_inh2a.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:ftr xmlns:w="${W_NS}">
          <w:p><w:r><w:t>Footer A</w:t></w:r></w:p>
        </w:ftr>`,
      );

      zip.file(
        'word/footer_inh2b.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:ftr xmlns:w="${W_NS}">
          <w:p><w:r><w:t>Footer B</w:t></w:r></w:p>
        </w:ftr>`,
      );

      const model = await createDocxWithSections(zip);

      const section0Footer = model.sections[0].footers.default[0] as { children: Array<{ text?: string }> };
      expect(section0Footer.children[0].text).toBe('Footer A');

      const section1Footer = model.sections[1].footers.default[0] as { children: Array<{ text?: string }> };
      expect(section1Footer.children[0].text).toBe('Footer B');
    });

    it('inherits hasFirstPageHeaderFooter from previous section when neither has its own refs', async () => {
      const zip = new JSZip();

      zip.file(
        'word/document.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:body>
            <w:p><w:r><w:t>Section A</w:t></w:r></w:p>
            <w:sectPr>
              <w:footerReference w:type="default" r:id="rId53"/>
              <w:titlePg/>
            </w:sectPr>
            <w:p><w:r><w:t>Section B</w:t></w:r></w:p>
            <w:sectPr>
              <w:type w:val="continuous"/>
            </w:sectPr>
          </w:body>
        </w:document>`,
      );

      zip.file(
        'word/_rels/document.xml.rels',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="${RELS_NS}">
          <Relationship Id="rId53" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer_inh3.xml"/>
        </Relationships>`,
      );

      zip.file(
        'word/footer_inh3.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:ftr xmlns:w="${W_NS}">
          <w:p><w:r><w:t>Titled Footer</w:t></w:r></w:p>
        </w:ftr>`,
      );

      const model = await createDocxWithSections(zip);

      // Section 0 has <w:titlePg/> → hasFirstPageHeaderFooter = true
      expect(model.sections[0].hasFirstPageHeaderFooter).toBe(true);

      // Section 1 inherits hasFirstPageHeaderFooter from section 0
      expect(model.sections[1].hasFirstPageHeaderFooter).toBe(true);
    });
  });

  it('resolves numbering fonts correctly when numId and abstractNumId values collide', async () => {
    // Regression: the numbering map used the same key space for abstract and
    // concrete nums.  When numId=1 mapped to abstractNumId=2, it overwrote
    // the abstractNum 1 entry, causing numId=3 (→ abstractNumId=1) to get
    // the wrong levels.
    const zip = new JSZip();
    zip.file(
      'word/document.xml',
      '<?xml version="1.0"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:body>' +
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>' +
      '<w:r><w:t>Wingdings bullet</w:t></w:r></w:p>' +
      '</w:body></w:document>',
    );
    zip.file(
      'word/numbering.xml',
      '<?xml version="1.0"?>' +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      // abstractNum 1: Wingdings bullet at ilvl 0
      '<w:abstractNum w:abstractNumId="1">' +
      '<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="\uF0E8"/>' +
      '<w:rPr><w:rFonts w:ascii="Wingdings"/></w:rPr></w:lvl></w:abstractNum>' +
      // abstractNum 2: plain disc at ilvl 0
      '<w:abstractNum w:abstractNumId="2">' +
      '<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/></w:lvl></w:abstractNum>' +
      // numId 1 → abstractNum 2 (would overwrite key "1" in old code)
      '<w:num w:numId="1"><w:abstractNumId w:val="2"/></w:num>' +
      // numId 3 → abstractNum 1 (must get Wingdings, not the overwritten value)
      '<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>' +
      '</w:numbering>',
    );

    const buffer = await zip.generateAsync({ type: 'arraybuffer' });
    const file = new File([buffer], 'test.docx', { type: DOCX_MIME });
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);

    const para = model.body[0] as { numberingFont?: string };
    expect(para.numberingFont).toBe('Wingdings');
  });
});
