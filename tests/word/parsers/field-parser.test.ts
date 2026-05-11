import { describe, it, expect } from 'vitest';
import { FieldParser } from '../../../src/word/parsers/FieldParser';
import { ParagraphParser } from '../../../src/word/parsers/ParagraphParser';
import { RunParser, FieldCharMarker, InstrTextMarker } from '../../../src/word/parsers/RunParser';
import { PageNumberElement, RunElement } from '../../../src/word/models';
import { IParseContext, IElementParser, IDocumentElement, INumberingLevel, IStyleResolver } from '../../../src/word/interfaces';

const stubStyleResolver: IStyleResolver = {
  load() {},
  resolveRunStyle() { return {}; },
  resolveParagraphStyle() { return {}; },
  getDocDefaultRunProps() { return {}; },
  getDocDefaultParagraphProps() { return {}; },
  getDefaultRunPropsForParagraphStyle() { return {}; },
};

function createContext(parsers?: IElementParser[]): IParseContext {
  const elementParsers = parsers ?? [new ParagraphParser(), new RunParser()];
  const context: IParseContext = {
    styleMap: new Map(),
    styleResolver: stubStyleResolver,
    imageMap: new Map(),
    numberingMap: new Map(),
    elementParsers,
    parseChildren(parent: Element): IDocumentElement[] {
      const results: IDocumentElement[] = [];
      for (let i = 0; i < parent.childNodes.length; i++) {
        const child = parent.childNodes[i];
        if (!(child instanceof Element)) continue;
        for (const parser of elementParsers) {
          if (parser.canParse(child)) {
            const element = parser.parse(child, context);
            if (element) results.push(element);
            break;
          }
        }
      }
      return results;
    },
  };
  return context;
}

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

describe('FieldParser', () => {
  const fieldParser = new FieldParser();

  it('canParse identifies w:fldSimple elements', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" PAGE "/>`);
    expect(fieldParser.canParse(doc.documentElement)).toBe(true);
  });

  it('does not match non-fldSimple elements', () => {
    const doc = parseXml(`<w:p xmlns:w="${W_NS}"/>`);
    expect(fieldParser.canParse(doc.documentElement)).toBe(false);
  });

  it('returns PageNumberElement for PAGE field', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>`);
    const context = createContext([fieldParser, new RunParser()]);
    const result = fieldParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(PageNumberElement);
    expect((result as PageNumberElement).numberType).toBe('current');
  });

  it('returns PageNumberElement for PAGE field case-insensitively', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" page "><w:r><w:t>2</w:t></w:r></w:fldSimple>`);
    const context = createContext([fieldParser, new RunParser()]);
    const result = fieldParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(PageNumberElement);
    expect((result as PageNumberElement).numberType).toBe('current');
  });

  it('returns PageNumberElement with total type for NUMPAGES field', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" NUMPAGES "><w:r><w:t>5</w:t></w:r></w:fldSimple>`);
    const context = createContext([fieldParser, new RunParser()]);
    const result = fieldParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(PageNumberElement);
    expect((result as PageNumberElement).numberType).toBe('total');
  });

  it('returns PageNumberElement with total type for SECTIONPAGES field', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" SECTIONPAGES "><w:r><w:t>3</w:t></w:r></w:fldSimple>`);
    const context = createContext([fieldParser, new RunParser()]);
    const result = fieldParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(PageNumberElement);
    expect((result as PageNumberElement).numberType).toBe('total');
  });

  it('returns child content for non-PAGE fields', () => {
    const doc = parseXml(`<w:fldSimple xmlns:w="${W_NS}" w:instr=" DATE "><w:r><w:t>2024-01-01</w:t></w:r></w:fldSimple>`);
    const context = createContext([fieldParser, new RunParser()]);
    const result = fieldParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(RunElement);
    expect((result as RunElement).text).toBe('2024-01-01');
  });
});

describe('RunParser - complex field codes', () => {
  const runParser = new RunParser();

  it('returns FieldCharMarker for fldChar begin', () => {
    const doc = parseXml(`<w:r xmlns:w="${W_NS}"><w:fldChar w:fldCharType="begin"/></w:r>`);
    const context = createContext();
    const result = runParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(FieldCharMarker);
    expect((result as FieldCharMarker).fieldCharType).toBe('begin');
  });

  it('returns FieldCharMarker for fldChar separate', () => {
    const doc = parseXml(`<w:r xmlns:w="${W_NS}"><w:fldChar w:fldCharType="separate"/></w:r>`);
    const context = createContext();
    const result = runParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(FieldCharMarker);
    expect((result as FieldCharMarker).fieldCharType).toBe('separate');
  });

  it('returns FieldCharMarker for fldChar end', () => {
    const doc = parseXml(`<w:r xmlns:w="${W_NS}"><w:fldChar w:fldCharType="end"/></w:r>`);
    const context = createContext();
    const result = runParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(FieldCharMarker);
    expect((result as FieldCharMarker).fieldCharType).toBe('end');
  });

  it('returns InstrTextMarker for instrText', () => {
    const doc = parseXml(`<w:r xmlns:w="${W_NS}"><w:instrText> PAGE </w:instrText></w:r>`);
    const context = createContext();
    const result = runParser.parse(doc.documentElement, context);

    expect(result).toBeInstanceOf(InstrTextMarker);
    expect((result as InstrTextMarker).instruction).toBe(' PAGE ');
  });
});

describe('ParagraphParser - complex field resolution', () => {
  const paragraphParser = new ParagraphParser();

  it('resolves complex PAGE field to PageNumberElement', () => {
    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> PAGE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>1</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);
    const context = createContext([paragraphParser, new RunParser()]);
    const result = paragraphParser.parse(doc.documentElement, context);

    const pageNumChildren = result.children.filter(c => c instanceof PageNumberElement);
    expect(pageNumChildren.length).toBe(1);
    expect((pageNumChildren[0] as PageNumberElement).numberType).toBe('current');
  });

  it('resolves complex NUMPAGES field to total PageNumberElement', () => {
    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> NUMPAGES </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>8</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);
    const context = createContext([paragraphParser, new RunParser()]);
    const result = paragraphParser.parse(doc.documentElement, context);

    const pageNumChildren = result.children.filter(c => c instanceof PageNumberElement);
    expect(pageNumChildren.length).toBe(1);
    expect((pageNumChildren[0] as PageNumberElement).numberType).toBe('total');
  });

  it('preserves non-field text alongside complex fields', () => {
    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:t>Page </w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> PAGE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>3</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:r><w:t> of 10</w:t></w:r>
      </w:p>
    `);
    const context = createContext([paragraphParser, new RunParser()]);
    const result = paragraphParser.parse(doc.documentElement, context);

    expect(result.children.length).toBe(3);
    expect((result.children[0] as RunElement).text).toBe('Page ');
    expect(result.children[1]).toBeInstanceOf(PageNumberElement);
    expect((result.children[2] as RunElement).text).toBe(' of 10');
  });

  it('preserves displayed content for non-PAGE field codes', () => {
    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> DATE </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>2024-01-01</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
      </w:p>
    `);
    const context = createContext([paragraphParser, new RunParser()]);
    const result = paragraphParser.parse(doc.documentElement, context);

    expect(result.children.length).toBe(1);
    expect((result.children[0] as RunElement).text).toBe('2024-01-01');
  });
});
