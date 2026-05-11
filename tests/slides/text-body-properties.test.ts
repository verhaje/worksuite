import { describe, expect, it } from 'vitest';
import { JSDOM } from 'jsdom';

import { ShapeParser } from '../../src/slides/parsers/shape-parser';
import { LayoutParser } from '../../src/slides/parsers/layout/layout-parser';
import type { ShapeBase } from '../../src/slides/types';
import { ShapeRenderer } from '../../src/slides/renderers/shape-renderer';
import { StyleBuilder } from '../../src/slides/renderers/style-builder';
import { TextFormatter } from '../../src/slides/renderers/text-formatter';

function parseXml(xml: string): Element {
  const parser = new JSDOM('').window.DOMParser;
  const doc = new parser().parseFromString(xml, 'application/xml');
  return doc.documentElement;
}

function createBackgroundExtractorStub() {
  return {
    extractColor: () => null,
    extractColorWithOpacity: () => null,
    extractGradient: () => null,
  } as any;
}

describe('bodyPr parsing and rendering', () => {
  it('parses vert, numCol, spAutoFit, spcCol and rot from slide shapes', () => {
    const sp = parseXml(`
      <p:sp xmlns:p="urn:p" xmlns:a="urn:a">
        <p:nvSpPr>
          <p:cNvPr id="7" name="Text Box" />
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0" />
            <a:ext cx="9144000" cy="4572000" />
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst /></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr vert="vert270" numCol="2" spcCol="457200" rot="5400000">
            <a:spAutoFit />
          </a:bodyPr>
          <a:lstStyle />
          <a:p><a:r><a:t>Sample</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    `);

    const parser = new ShapeParser(createBackgroundExtractorStub(), {}, null);
    const shape = parser.parseShape(sp);

    expect(shape).toBeTruthy();
    expect(shape?.textVertical).toBe('vert270');
    expect(shape?.textColumns).toBe(2);
    expect(shape?.textColumnSpacingEMU).toBe(457200);
    expect(shape?.textBodyRotation).toBe(90);
    expect(shape?.textAutoFit).toBe('shape');
  });

  it('inherits advanced bodyPr fields from placeholder definitions', () => {
    const domParser = new JSDOM('').window.DOMParser;
    const parser = new LayoutParser(
      {} as any,
      new domParser(),
      createBackgroundExtractorStub(),
      {} as any,
      {},
    );

    const shape: any = {
      type: 'rect',
      x: 0,
      y: 0,
      width: 0,
      height: 0,
      fill: null,
      stroke: null,
      strokeWidth: 1,
      rotation: 0,
      text: null,
      isPlaceholder: true,
      placeholderType: 'body',
      placeholderIdx: '1',
      fromLayout: true,
      shadow: null,
      cornerRadius: null,
      customGeometry: null,
      shapeId: 42,
    };

    const placeholder: any = {
      ...shape,
      width: 50,
      height: 30,
      _hasExplicitTransform: true,
      textVertical: 'vert',
      textColumns: 3,
      textColumnSpacingEMU: 228600,
      textBodyRotation: 180,
      textAutoFit: 'shape',
    };

    const layoutData: any = {
      shapes: [],
      placeholders: new Map([['body', placeholder]]),
      textStyles: null,
      masterPath: null,
      _placeholderMaxOrder: 0,
    };

    parser.applyPlaceholderDefaults(shape, layoutData, null);

    expect(shape.textVertical).toBe('vert');
    expect(shape.textColumns).toBe(3);
    expect(shape.textColumnSpacingEMU).toBe(228600);
    expect(shape.textBodyRotation).toBe(180);
    expect(shape.textAutoFit).toBe('shape');
  });

  it('renders vertical text, columns, shape autofit and text-body rotation in text box CSS', () => {
    const renderer = new ShapeRenderer(new StyleBuilder(), new TextFormatter());
    const style = renderer.buildTextBoxStyle({
      type: 'rect',
      x: 0,
      y: 0,
      width: 40,
      height: 20,
      cxEMU: 9144000,
      cyEMU: 4572000,
      text: { paragraphs: [[{ text: 'Column text' }]] },
      textVertical: 'vert270',
      textColumns: 2,
      textColumnSpacingEMU: 457200,
      textBodyRotation: 90,
      textAutoFit: 'shape',
      textInsetsEMU: { left: 91440, right: 91440, top: 91440, bottom: 91440 },
    } as ShapeBase);

    expect(style).toContain('writing-mode: vertical-lr;');
    expect(style).toContain('column-count: 2;');
    expect(style).toContain('column-gap: 48px;');
    expect(style).toContain('width: auto;');
    expect(style).toContain('transform: rotate(90deg);');
  });

  it('uses txBody lstStyle defaults for paragraph color and bullets', () => {
    const extractor = {
      ...createBackgroundExtractorStub(),
      extractColor: (el: Element | null | undefined) => {
        if (!el) return null;
        const srgb = el.getElementsByTagName('a:srgbClr')[0];
        return srgb ? `#${srgb.getAttribute('val')}` : null;
      },
    } as any;

    const sp = parseXml(`
      <p:sp xmlns:p="urn:p" xmlns:a="urn:a">
        <p:nvSpPr>
          <p:cNvPr id="11" name="List Text" />
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="0" y="0" /><a:ext cx="9144000" cy="4572000" /></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst /></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr />
          <a:lstStyle>
            <a:lvl1pPr>
              <a:buChar char="•" />
              <a:defRPr>
                <a:solidFill><a:srgbClr val="FFFFFF" /></a:solidFill>
              </a:defRPr>
            </a:lvl1pPr>
          </a:lstStyle>
          <a:p>
            <a:r><a:t>Situating this module</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    `);

    const parser = new ShapeParser(extractor, {}, null);
    const shape = parser.parseShape(sp);

    const firstRun = shape?.text?.paragraphs?.[0]?.[0] as any;
    expect(firstRun?.color).toBe('#FFFFFF');
    expect(firstRun?.bullet?.type).toBe('char');
    expect(firstRun?.bullet?.char).toBe('•');
  });

  it('renders picture bullets extracted from buBlip', () => {
    const extractor = {
      ...createBackgroundExtractorStub(),
      extractColor: () => '#111111',
    } as any;

    const sp = parseXml(`
      <p:sp xmlns:p="urn:p" xmlns:a="urn:a" xmlns:r="urn:r">
        <p:nvSpPr>
          <p:cNvPr id="12" name="Image Bullet List" />
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="0" y="0" /><a:ext cx="9144000" cy="4572000" /></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst /></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr />
          <a:lstStyle>
            <a:lvl1pPr>
              <a:buBlip r:embed="rIdImg" />
            </a:lvl1pPr>
          </a:lstStyle>
          <a:p>
            <a:r><a:t>One day/week dedicated to the project.</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    `);

    const relDoc = parseXml(`
      <Relationships xmlns="urn:r">
        <Relationship Id="rIdImg" Target="../media/image1.png" />
      </Relationships>
    `);
    const rel = relDoc.getElementsByTagName('Relationship')[0];

    const parser = new ShapeParser(extractor, { 'image1.png': 'blob:image1' }, null);
    const shape = parser.parseShape(sp, [rel]);
    const renderer = new ShapeRenderer(new StyleBuilder(), new TextFormatter());
    const html = renderer.renderShape(shape as ShapeBase);

    expect(html).toContain('class="pptx-bullet-marker"');
    expect(html).toContain('<img src="blob:image1"');
  });

  it('computes paragraph line-height from lnSpc spcPts using point units and font size', () => {
    const sp = parseXml(`
      <p:sp xmlns:p="urn:p" xmlns:a="urn:a">
        <p:nvSpPr>
          <p:cNvPr id="13" name="Title" />
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0" />
            <a:ext cx="9144000" cy="4572000" />
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst /></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr />
          <a:lstStyle />
          <a:p>
            <a:pPr>
              <a:defRPr sz="3200" />
              <a:lnSpc><a:spcPts val="3840" /></a:lnSpc>
            </a:pPr>
            <a:r><a:t>Overzicht Cybercrime</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
    `);

    const parser = new ShapeParser(createBackgroundExtractorStub(), {}, null);
    const shape = parser.parseShape(sp);
    const lineHeight = shape?.text?.paragraphs?.[0]?.[0]?.lineHeight;

    expect(lineHeight).toBeDefined();
    expect(lineHeight).not.toBeNull();
    expect(lineHeight as number).toBeCloseTo(1.2, 3);
  });

  it('normalizes PPTX alignment tokens when rendering paragraph HTML', () => {
    const renderer = new ShapeRenderer(new StyleBuilder(), new TextFormatter());
    const html = renderer.renderShape({
      type: 'rect',
      x: 0,
      y: 0,
      width: 40,
      height: 20,
      text: {
        paragraphs: [[{ text: 'Centered', align: 'ctr' }]],
      },
    } as ShapeBase);

    expect(html).toContain('text-align: center;');
  });

  it('renders table shapes with visible overflow so full table content is not clipped', () => {
    const renderer = new ShapeRenderer(new StyleBuilder(), new TextFormatter());
    const html = renderer.renderShape({
      type: 'table',
      x: 0,
      y: 0,
      width: 30,
      height: 10,
      rows: [
        { cells: [{ text: { paragraphs: [[{ text: 'A' }]] }, fill: 'none', borders: {} }] },
      ],
      columnWidths: [100],
      rowHeights: [100],
    } as any);

    expect(html).toContain('overflow: visible;');
  });
});
