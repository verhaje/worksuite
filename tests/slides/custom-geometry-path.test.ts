import { describe, expect, it } from 'vitest';
import { JSDOM } from 'jsdom';

import { ShapeParser } from '../../src/slides/parsers/shape-parser';

function parseElement(xml: string): Element {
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

describe('ShapeParser custom geometry path data', () => {
  it('parses quadratic bezier commands in custom geometry paths', () => {
    const parser = new ShapeParser(createBackgroundExtractorStub(), {}, null);

    const path = parseElement(`
      <a:path xmlns:a="urn:a" w="21600" h="21600">
        <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
        <a:quadBezTo>
          <a:pt x="10800" y="0"/>
          <a:pt x="21600" y="21600"/>
        </a:quadBezTo>
        <a:close/>
      </a:path>
    `);

    const d = parser.extractPathData(path, 21600, 21600);
    expect(d).toContain('M 0 0');
    expect(d).toContain('Q 50 0 100 100');
    expect(d).toContain('Z');
  });

  it('stores slide custom geometry as renderer-ready path entries', () => {
    const parser = new ShapeParser(createBackgroundExtractorStub(), {}, null);

    const shape = parseElement(`
      <p:sp xmlns:a="urn:a" xmlns:p="urn:p">
        <p:nvSpPr>
          <p:cNvPr id="7" name="Freeform 1"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="914400" cy="914400"/>
          </a:xfrm>
          <a:custGeom>
            <a:pathLst>
              <a:path w="21600" h="21600">
                <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                <a:lnTo><a:pt x="21600" y="0"/></a:lnTo>
                <a:lnTo><a:pt x="21600" y="21600"/></a:lnTo>
                <a:close/>
              </a:path>
            </a:pathLst>
          </a:custGeom>
        </p:spPr>
      </p:sp>
    `);

    const parsed = parser.parseShape(shape, [], null, null) as { type: string; customGeometry?: Array<{ d: string }> };

    expect(parsed.type).toBe('custom');
    expect(Array.isArray(parsed.customGeometry)).toBe(true);
    expect(parsed.customGeometry).toHaveLength(1);
    expect(parsed.customGeometry?.[0]?.d).toContain('M 0 0');
  });

  it('uses the slide background fill when useBgFill is set', () => {
    const parser = new ShapeParser(createBackgroundExtractorStub(), {}, null);

    const shape = parseElement(`
      <p:sp xmlns:a="urn:a" xmlns:p="urn:p" useBgFill="1">
        <p:nvSpPr>
          <p:cNvPr id="8" name="Background bound shape"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="914400" cy="914400"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:style>
          <a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>
        </p:style>
      </p:sp>
    `);

    const parsed = parser.parseShape(
      shape,
      [],
      null,
      null,
      { type: 'solid', color: '#FFFFFF', gradient: null, image: null },
    );

    expect(parsed?.fill).toBe('#FFFFFF');
  });
});
