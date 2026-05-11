import { describe, expect, it } from 'vitest';
import { JSDOM } from 'jsdom';

import { BackgroundExtractor } from '../../src/slides/parsers/background-extractor';
import { ThemeExtractor } from '../../src/slides/parsers/theme-extractor';

function parseXml(xml: string): Document {
  const parser = new JSDOM('').window.DOMParser;
  return new parser().parseFromString(xml, 'application/xml');
}

describe('BackgroundExtractor bgRef resolution', () => {
  it('resolves p:bgRef style index from theme bgFillStyle list before scheme fallback', () => {
    const themeExtractor = new ThemeExtractor();
    const themeDoc = parseXml(`
      <a:theme xmlns:a="urn:a">
        <a:themeElements>
          <a:fmtScheme name="Office">
            <a:bgFillStyleLst>
              <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
              <a:solidFill><a:srgbClr val="000000"/></a:solidFill>
              <a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs></a:gsLst></a:gradFill>
            </a:bgFillStyleLst>
          </a:fmtScheme>
        </a:themeElements>
      </a:theme>
    `);
    themeExtractor.extractFormatScheme(themeDoc);

    const extractor = new BackgroundExtractor(themeExtractor, {});

    const slideDoc = parseXml(`
      <p:sld xmlns:p="urn:p" xmlns:a="urn:a">
        <p:cSld>
          <p:bg>
            <p:bgRef idx="1001">
              <a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr>
            </p:bgRef>
          </p:bg>
        </p:cSld>
      </p:sld>
    `);

    const background = extractor.extract(slideDoc, []);
    expect(background?.type).toBe('solid');
    expect(background?.color).toBe('#ffffff');
  });
});
