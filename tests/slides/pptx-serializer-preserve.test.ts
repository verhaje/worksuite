import JSZip from 'jszip';
import { PPTXSerializer } from '../../src/slides/export/PPTXSerializer';
import type { ParsedSlide } from '../../src/slides/types';

const BASE_SLIDE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/><a:chOff x="0" y="0"/><a:chExt cx="9144000" cy="5143500"/></a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Original Content"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`;

const BASE_SLIDE_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`;

const BASE_PRESENTATION_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
</p:presentation>`;

const BASE_PRESENTATION_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
</Relationships>`;

const BASE_CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>`;

const BASE_ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

const CUSTOM_PROPS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <property pid="2" name="MyCustomProperty" fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}">
    <vt:lpwstr>keep-me</vt:lpwstr>
  </property>
</Properties>`;

async function makeBasePptxBuffer(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', BASE_CONTENT_TYPES);
  zip.file('_rels/.rels', BASE_ROOT_RELS);
  zip.file('ppt/presentation.xml', BASE_PRESENTATION_XML);
  zip.file('ppt/_rels/presentation.xml.rels', BASE_PRESENTATION_RELS);
  zip.file('ppt/slides/slide1.xml', BASE_SLIDE_XML);
  zip.file('ppt/slides/_rels/slide1.xml.rels', BASE_SLIDE_RELS);
  zip.file('docProps/custom.xml', CUSTOM_PROPS_XML);
  return zip.generateAsync({ type: 'arraybuffer' });
}

function makeSlide(): ParsedSlide {
  return {
    background: null,
    shapes: [],
    layoutPath: null,
    textStyles: null,
    masterPath: null,
    slideSize: { cx: 9144000, cy: 5143500, ratio: 9144000 / 5143500, invRatio: 5143500 / 9144000 },
    sourceSlidePath: 'ppt/slides/slide1.xml',
    sourceSlideRelsPath: 'ppt/slides/_rels/slide1.xml.rels',
  };
}

describe('PPTXSerializer base archive save mode', () => {
  it('preserves original unchanged slide OpenXML and unrelated original properties', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide = makeSlide();

    const blob = await serializer.serialize([slide], {
      basePptx: base,
      unchangedSourceSlides: [{ index: 0, sourcePath: 'ppt/slides/slide1.xml', sourceRelsPath: 'ppt/slides/_rels/slide1.xml.rels' }],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const outSlideXml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    const outCustomProps = await outZip.file('docProps/custom.xml')?.async('string');

    expect(outSlideXml).toBe(BASE_SLIDE_XML);
    expect(outCustomProps).toBe(CUSTOM_PROPS_XML);
  });

  it('regenerates slide XML when slide content changed while keeping unrelated original properties', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide = makeSlide();

    slide.shapes.push({
      type: 'rect',
      x: 10,
      y: 10,
      width: 30,
      height: 20,
      xEMU: 0,
      yEMU: 0,
      cxEMU: 0,
      cyEMU: 0,
      fill: '#FF0000',
      stroke: '#000000',
      strokeWidth: 1,
      layer: 'slide',
      text: { paragraphs: [[{ text: 'Changed' }]] },
    } as any);

    const blob = await serializer.serialize([slide], {
      basePptx: base,
      unchangedSourceSlides: [],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const outSlideXml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    const outCustomProps = await outZip.file('docProps/custom.xml')?.async('string');

    expect(outSlideXml).not.toBe(BASE_SLIDE_XML);
    expect(outSlideXml).toContain('Changed');
    expect(outCustomProps).toBe(CUSTOM_PROPS_XML);
  });

  it('minimally patches structure files and preserves unrelated original nodes on slide-count change', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide1 = makeSlide();
    const slide2 = {
      ...makeSlide(),
      sourceSlidePath: null,
      sourceSlideRelsPath: null,
    } as ParsedSlide;

    const blob = await serializer.serialize([slide1, slide2], {
      basePptx: base,
      unchangedSourceSlides: [{ index: 0, sourcePath: 'ppt/slides/slide1.xml', sourceRelsPath: 'ppt/slides/_rels/slide1.xml.rels' }],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const outPresentationXml = await outZip.file('ppt/presentation.xml')?.async('string');
    const outPresentationRels = await outZip.file('ppt/_rels/presentation.xml.rels')?.async('string');
    const outContentTypes = await outZip.file('[Content_Types].xml')?.async('string');

    expect(outPresentationXml).toContain('<p:defaultTextStyle>');
    expect(outPresentationXml).toContain('r:id="rId2"');
    expect(outPresentationXml).toContain('r:id="rId3"');

    expect(outPresentationRels).toContain('Id="rId99"');
    expect(outPresentationRels).toContain('Target="slides/slide1.xml"');
    expect(outPresentationRels).toContain('Target="slides/slide2.xml"');

    expect(outContentTypes).toContain('PartName="/docProps/custom.xml"');
    expect(outContentTypes).toContain('PartName="/ppt/slides/slide1.xml"');
    expect(outContentTypes).toContain('PartName="/ppt/slides/slide2.xml"');
  });
});

describe('PPTXSerializer shape serialization', () => {
  it('serializes ellipse shape with correct prstGeom', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'ellipse', x: 10, y: 10, width: 30, height: 20, layer: 'slide',
      fill: '#4472C4', stroke: 'none',
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('prst="ellipse"');
  });

  it('serializes triangle shape with isoscelesTriangle preset', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'triangle', x: 5, y: 5, width: 20, height: 15, layer: 'slide',
      fill: '#FF0000', stroke: 'none',
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('prst="isoscelesTriangle"');
  });

  it('serializes roundRect shape with corner radius adjustment', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'roundRect', x: 5, y: 5, width: 25, height: 15, layer: 'slide',
      fill: '#00B0F0', stroke: 'none', cornerRadius: 0.1,
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('prst="roundRect"');
    expect(xml).toContain('<a:adj val="20000"');
  });

  it('serializes shape with flipH and flipV attributes', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'triangle', x: 5, y: 5, width: 20, height: 15, layer: 'slide',
      fill: '#FF0000', stroke: 'none', flipH: true, flipV: false,
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('flipH="1"');
  });

  it('serializes line connector as p:cxnSp', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'line', x: 0, y: 0, width: 50, height: 30, layer: 'slide',
      stroke: '#000000', strokeWidth: 1,
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('<p:cxnSp>');
    expect(xml).toContain('prst="straightConnector1"');
  });

  it('serializes table shape as p:graphicFrame', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'table', x: 5, y: 10, width: 60, height: 40, layer: 'slide',
      columnWidths: [50, 50],
      rowHeights: [50, 50],
      rows: [
        { cells: [
          { text: { paragraphs: [[{ text: 'A' }]] }, fill: null, borders: {}, colSpan: 1, rowSpan: 1, isHeader: true },
          { text: { paragraphs: [[{ text: 'B' }]] }, fill: null, borders: {}, colSpan: 1, rowSpan: 1, isHeader: true },
        ]},
        { cells: [
          { text: { paragraphs: [[{ text: 'C' }]] }, fill: null, borders: {}, colSpan: 1, rowSpan: 1, isHeader: false },
          { text: { paragraphs: [[{ text: 'D' }]] }, fill: null, borders: {}, colSpan: 1, rowSpan: 1, isHeader: false },
        ]},
      ],
    } as any);

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    expect(xml).toContain('<p:graphicFrame>');
    expect(xml).toContain('<a:tbl>');
    expect(xml).toContain('<a:tblGrid>');
    expect(xml).toContain('<a:tr ');
    expect(xml).toContain('<a:tc>');
    expect(xml).toContain('>A<');
    expect(xml).toContain('>D<');
  });

  it('omits chart and video shapes from output', async () => {
    const serializer = new PPTXSerializer();
    const slide = makeSlide();
    slide.shapes.push(
      { type: 'chart', x: 5, y: 5, width: 30, height: 20, layer: 'slide' } as any,
      { type: 'video', x: 40, y: 5, width: 30, height: 20, layer: 'slide' } as any,
    );

    const blob = await serializer.serialize([slide]);
    const zip = await JSZip.loadAsync(blob as any);
    const xml = await zip.file('ppt/slides/slide1.xml')?.async('string') ?? '';
    // Should not output broken p:sp elements for chart/video
    expect(xml).not.toContain('prst="chart"');
    expect(xml).not.toContain('prst="video"');
  });
});
