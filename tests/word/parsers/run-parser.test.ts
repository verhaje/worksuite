import { describe, expect, it } from 'vitest';
import { RunParser } from '../../../src/word/parsers/RunParser';
import type { IParseContext, IStyleResolver } from '../../../src/word/interfaces';
import { ElementType } from '../../../src/word/interfaces';

const stubStyleResolver: IStyleResolver = {
  load() {},
  resolveRunStyle() { return {}; },
  resolveParagraphStyle() { return {}; },
  getDocDefaultRunProps() { return {}; },
  getDocDefaultParagraphProps() { return {}; },
  getDefaultRunPropsForParagraphStyle() { return {}; },
  resolveTableStyle() { return null; },
};

const context: IParseContext = {
  styleMap: new Map(),
  styleResolver: stubStyleResolver,
  imageMap: new Map(),
  numberingMap: new Map(),
  elementParsers: [],
  parseChildren: () => [],
};

describe('RunParser', () => {
  it('parses w:sym glyph runs and preserves symbol font', () => {
    const xml = `
      <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:rPr>
          <w:color w:val="2E74B5"/>
        </w:rPr>
        <w:sym w:font="Wingdings" w:char="F0E0"/>
      </w:r>
    `;

    const run = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new RunParser();
    const result = parser.parse(run, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Run);
    expect(result && 'text' in result ? result.text : '').toBe('\uf0e0');
    expect(result?.style.fontFamily).toBe('Wingdings');
    expect(result?.style.color).toBe('#2E74B5');
  });
});
