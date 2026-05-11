import { describe, it, expect } from 'vitest';
import { ShapeRenderer } from '../../src/slides/renderers/shape-renderer';
import { StyleBuilder } from '../../src/slides/renderers/style-builder';
import { TextFormatter } from '../../src/slides/renderers/text-formatter';
import type { ShapeBase, LineShape } from '../../src/slides/types';

function makeRenderer(): ShapeRenderer {
  return new ShapeRenderer(new StyleBuilder(), new TextFormatter());
}

function makeRect(strokeDash: ShapeBase['strokeDash']): ShapeBase {
  return {
    type: 'rect',
    x: 10, y: 10, width: 30, height: 20,
    fill: { type: 'solid', color: '#ffffff', opacity: 1 },
    stroke: '#ff0000',
    strokeWidth: 2,
    strokeDash,
  };
}

function makeLine(strokeDash: ShapeBase['strokeDash']): LineShape {
  return {
    type: 'line',
    x: 5, y: 5, width: 40, height: 1,
    fill: 'none' as any,
    stroke: '#0000ff',
    strokeWidth: 3,
    strokeDash,
  } as LineShape;
}

// ── buildShapeStyle — CSS border-style ────────────────────────────────────────

describe('ShapeRenderer.buildShapeStyle dash styles', () => {
  const renderer = makeRenderer();

  it('solid renders as border-style: solid', () => {
    const style = renderer.buildShapeStyle(makeRect('solid'));
    expect(style).toContain('2px solid #ff0000');
  });

  it('undefined strokeDash renders as solid border', () => {
    const style = renderer.buildShapeStyle(makeRect(undefined));
    expect(style).toContain('2px solid #ff0000');
  });

  it('dot renders as border-style: dotted', () => {
    const style = renderer.buildShapeStyle(makeRect('dot'));
    expect(style).toContain('2px dotted #ff0000');
  });

  it('sysDot renders as border-style: dotted', () => {
    const style = renderer.buildShapeStyle(makeRect('sysDot'));
    expect(style).toContain('2px dotted #ff0000');
  });

  it('dash renders as border-style: dashed', () => {
    const style = renderer.buildShapeStyle(makeRect('dash'));
    expect(style).toContain('2px dashed #ff0000');
  });

  it('sysDash renders as border-style: dashed', () => {
    const style = renderer.buildShapeStyle(makeRect('sysDash'));
    expect(style).toContain('2px dashed #ff0000');
  });

  it('lgDash renders as border-style: dashed', () => {
    const style = renderer.buildShapeStyle(makeRect('lgDash'));
    expect(style).toContain('2px dashed #ff0000');
  });

  it('dashDot renders as border-style: dashed', () => {
    const style = renderer.buildShapeStyle(makeRect('dashDot'));
    expect(style).toContain('2px dashed #ff0000');
  });

  it('lgDashDotDot renders as border-style: dashed', () => {
    const style = renderer.buildShapeStyle(makeRect('lgDashDotDot'));
    expect(style).toContain('2px dashed #ff0000');
  });
});

// ── renderLineShape — SVG stroke-dasharray ────────────────────────────────────

describe('ShapeRenderer.renderLineShape dash styles', () => {
  const renderer = makeRenderer();

  it('solid line has no stroke-dasharray', () => {
    const svg = renderer.renderLineShape(makeLine('solid'));
    expect(svg).not.toContain('stroke-dasharray');
  });

  it('undefined strokeDash produces no stroke-dasharray', () => {
    const svg = renderer.renderLineShape(makeLine(undefined));
    expect(svg).not.toContain('stroke-dasharray');
  });

  it('dot produces stroke-dasharray="1 3"', () => {
    const svg = renderer.renderLineShape(makeLine('dot'));
    expect(svg).toContain('stroke-dasharray="1 3"');
  });

  it('sysDot produces stroke-dasharray="1 3"', () => {
    const svg = renderer.renderLineShape(makeLine('sysDot'));
    expect(svg).toContain('stroke-dasharray="1 3"');
  });

  it('dash produces stroke-dasharray="5 3"', () => {
    const svg = renderer.renderLineShape(makeLine('dash'));
    expect(svg).toContain('stroke-dasharray="5 3"');
  });

  it('sysDash produces stroke-dasharray="5 3"', () => {
    const svg = renderer.renderLineShape(makeLine('sysDash'));
    expect(svg).toContain('stroke-dasharray="5 3"');
  });

  it('dashDot produces stroke-dasharray="5 3 1 3"', () => {
    const svg = renderer.renderLineShape(makeLine('dashDot'));
    expect(svg).toContain('stroke-dasharray="5 3 1 3"');
  });

  it('sysDashDot produces stroke-dasharray="5 3 1 3"', () => {
    const svg = renderer.renderLineShape(makeLine('sysDashDot'));
    expect(svg).toContain('stroke-dasharray="5 3 1 3"');
  });

  it('lgDash produces stroke-dasharray="10 4"', () => {
    const svg = renderer.renderLineShape(makeLine('lgDash'));
    expect(svg).toContain('stroke-dasharray="10 4"');
  });

  it('lgDashDot produces stroke-dasharray="10 4 1 4"', () => {
    const svg = renderer.renderLineShape(makeLine('lgDashDot'));
    expect(svg).toContain('stroke-dasharray="10 4 1 4"');
  });

  it('lgDashDotDot produces stroke-dasharray="10 4 1 4 1 4"', () => {
    const svg = renderer.renderLineShape(makeLine('lgDashDotDot'));
    expect(svg).toContain('stroke-dasharray="10 4 1 4 1 4"');
  });
});

// ── PPTXSerializer — strokeDash serialization ─────────────────────────────────

import JSZip from 'jszip';
import { PPTXSerializer } from '../../src/slides/export/PPTXSerializer';
import type { ParsedSlide } from '../../src/slides/types';

const SLIDE_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/><a:chOff x="0" y="0"/><a:chExt cx="9144000" cy="5143500"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
</p:sld>`;

const SLIDE_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`;

const PRES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>
  <p:defaultTextStyle><a:defPPr/></p:defaultTextStyle>
</p:presentation>`;

const PRES_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`;

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>`;

async function makeBasePptxBuffer(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file('ppt/slides/slide1.xml', SLIDE_XML);
  zip.file('ppt/slides/_rels/slide1.xml.rels', SLIDE_RELS);
  zip.file('ppt/presentation.xml', PRES_XML);
  zip.file('ppt/_rels/presentation.xml.rels', PRES_RELS);
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  const blob = await zip.generateAsync({ type: 'arraybuffer' });
  return blob;
}

function makeSlide(): ParsedSlide {
  return {
    shapes: [],
    background: null,
    slideNumber: 1,
    sourceSlidePath: 'ppt/slides/slide1.xml',
    sourceSlideRelsPath: 'ppt/slides/_rels/slide1.xml.rels',
    isModified: true,
  } as unknown as ParsedSlide;
}

describe('PPTXSerializer strokeDash serialization', () => {
  it('serializes strokeDash="dash" as prstDash val="dash" in PPTX', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'rect',
      x: 10, y: 10, width: 30, height: 20,
      xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
      fill: '#aabbcc',
      stroke: '#000000',
      strokeWidth: 2,
      strokeDash: 'dash',
      layer: 'slide',
    } as any);

    const blob = await serializer.serialize([slide], {
      basePptx: base,
      unchangedSourceSlides: [],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const xml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    expect(xml).toContain('prstDash val="dash"');
  });

  it('serializes strokeDash="dot" as prstDash val="dot" in PPTX', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'rect',
      x: 10, y: 10, width: 30, height: 20,
      xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
      fill: '#ffffff',
      stroke: '#ff0000',
      strokeWidth: 1,
      strokeDash: 'dot',
      layer: 'slide',
    } as any);

    const blob = await serializer.serialize([slide], {
      basePptx: base,
      unchangedSourceSlides: [],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const xml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    expect(xml).toContain('prstDash val="dot"');
  });

  it('serializes strokeDash="solid" (default) as prstDash val="solid"', async () => {
    const serializer = new PPTXSerializer();
    const base = await makeBasePptxBuffer();
    const slide = makeSlide();
    slide.shapes.push({
      type: 'rect',
      x: 10, y: 10, width: 30, height: 20,
      xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
      fill: '#ffffff',
      stroke: '#000000',
      strokeWidth: 1,
      layer: 'slide',
    } as any);

    const blob = await serializer.serialize([slide], {
      basePptx: base,
      unchangedSourceSlides: [],
    });

    const outZip = await JSZip.loadAsync(blob as any);
    const xml = await outZip.file('ppt/slides/slide1.xml')?.async('string');
    expect(xml).toContain('prstDash val="solid"');
  });
});
