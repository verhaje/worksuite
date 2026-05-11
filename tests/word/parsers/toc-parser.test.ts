import { describe, it, expect } from 'vitest';
import { ParagraphParser } from '../../../src/word/parsers/ParagraphParser';
import { RunParser } from '../../../src/word/parsers/RunParser';
import { HyperlinkParser } from '../../../src/word/parsers/HyperlinkParser';
import { FieldParser } from '../../../src/word/parsers/FieldParser';
import { FieldCodeResolver } from '../../../src/word/parsers/FieldCodeResolver';
import { ParagraphElement, RunElement, PageNumberElement, HyperlinkElement } from '../../../src/word/models';
import type { IParseContext, IElementParser, IDocumentElement, IStyleResolver } from '../../../src/word/interfaces';
import { ElementType } from '../../../src/word/interfaces';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const stubStyleResolver: IStyleResolver = {
  load() {},
  resolveRunStyle() { return {}; },
  resolveParagraphStyle() { return {}; },
  getDocDefaultRunProps() { return {}; },
  getDocDefaultParagraphProps() { return {}; },
  getDefaultRunPropsForParagraphStyle() { return {}; },
  resolveTableStyle() { return null; },
};

function buildContext(parsers: IElementParser[]): IParseContext {
  const context: IParseContext = {
    styleMap: new Map(),
    styleResolver: stubStyleResolver,
    imageMap: new Map(),
    numberingMap: new Map(),
    elementParsers: parsers,
    parseChildren(parent: Element): IDocumentElement[] {
      const results: IDocumentElement[] = [];
      for (let i = 0; i < parent.childNodes.length; i++) {
        const child = parent.childNodes[i];
        if (!(child instanceof Element)) continue;
        for (const parser of parsers) {
          if (parser.canParse(child)) {
            const el = parser.parse(child, context);
            if (el) results.push(el);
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

// ---------------------------------------------------------------------------
// FieldCodeResolver unit tests
// ---------------------------------------------------------------------------

describe('FieldCodeResolver', () => {
  const resolver = new FieldCodeResolver();

  function makeRunParser(): RunParser { return new RunParser(); }
  function makeContext(): IParseContext {
    const parsers = [makeRunParser()];
    return buildContext(parsers);
  }

  it('resolves PAGE complex field to PageNumberElement(current)', () => {
    const context = makeContext();
    const doc = parseXml(
      `<root xmlns:w="${W_NS}">` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>3</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</root>`,
    );
    const raw = context.parseChildren(doc.documentElement);
    const resolved = resolver.resolve(raw);

    expect(resolved).toHaveLength(1);
    expect(resolved[0]).toBeInstanceOf(PageNumberElement);
    expect((resolved[0] as PageNumberElement).numberType).toBe('current');
  });

  it('resolves NUMPAGES complex field to PageNumberElement(total)', () => {
    const context = makeContext();
    const doc = parseXml(
      `<root xmlns:w="${W_NS}">` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>10</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</root>`,
    );
    const raw = context.parseChildren(doc.documentElement);
    const resolved = resolver.resolve(raw);

    expect(resolved).toHaveLength(1);
    expect(resolved[0]).toBeInstanceOf(PageNumberElement);
    expect((resolved[0] as PageNumberElement).numberType).toBe('total');
  });

  it('passes display text through for PAGEREF fields', () => {
    const context = makeContext();
    const doc = parseXml(
      `<root xmlns:w="${W_NS}">` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc123 \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>5</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</root>`,
    );
    const raw = context.parseChildren(doc.documentElement);
    const resolved = resolver.resolve(raw);

    expect(resolved).toHaveLength(1);
    expect(resolved[0]).toBeInstanceOf(RunElement);
    expect((resolved[0] as RunElement).text).toBe('5');
  });

  it('skips orphaned FieldCharMarker elements', () => {
    const context = makeContext();
    const doc = parseXml(
      `<root xmlns:w="${W_NS}">` +
      `<w:r><w:t>hello</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</root>`,
    );
    const raw = context.parseChildren(doc.documentElement);
    const resolved = resolver.resolve(raw);

    expect(resolved).toHaveLength(1);
    expect((resolved[0] as RunElement).text).toBe('hello');
  });
});

// ---------------------------------------------------------------------------
// ParagraphParser: tab stop parsing
// ---------------------------------------------------------------------------

describe('ParagraphParser – tab stops', () => {
  const parsers = [new ParagraphParser(), new RunParser()];
  const context = buildContext(parsers);
  const paragraphParser = new ParagraphParser();

  it('parses a right-aligned dot-leader tab stop', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:pPr>` +
      `<w:tabs>` +
      `<w:tab w:val="right" w:leader="dot" w:pos="8748"/>` +
      `</w:tabs>` +
      `</w:pPr>` +
      `<w:r><w:t>Introduction</w:t></w:r>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    expect(result.tabStops).toHaveLength(1);
    expect(result.tabStops![0].leader).toBe('dot');
    expect(result.tabStops![0].alignment).toBe('right');
    expect(result.tabStops![0].position).toBe(8748);
  });

  it('returns undefined tabStops when no tab stops defined', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:r><w:t>Hello</w:t></w:r>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;
    expect(result.tabStops).toBeUndefined();
  });

  it('parses multiple tab stops', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:pPr>` +
      `<w:tabs>` +
      `<w:tab w:val="left" w:leader="none" w:pos="1440"/>` +
      `<w:tab w:val="right" w:leader="dot" w:pos="8748"/>` +
      `</w:tabs>` +
      `</w:pPr>` +
      `<w:r><w:t>text</w:t></w:r>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    expect(result.tabStops).toHaveLength(2);
    expect(result.tabStops![0].alignment).toBe('left');
    expect(result.tabStops![0].leader).toBe('none');
    expect(result.tabStops![1].alignment).toBe('right');
    expect(result.tabStops![1].leader).toBe('dot');
  });
});

// ---------------------------------------------------------------------------
// HyperlinkParser: w:anchor support
// ---------------------------------------------------------------------------

describe('HyperlinkParser – internal anchor links', () => {
  it('uses w:anchor to build internal href', () => {
    const relMap = new Map<string, string>();
    const hyperlinkParser = new HyperlinkParser(relMap);
    const parsers = [hyperlinkParser, new RunParser()];
    const context = buildContext(parsers);

    const doc = parseXml(
      `<w:hyperlink xmlns:w="${W_NS}" w:anchor="_Toc123456">` +
      `<w:r><w:t>Chapter 1</w:t></w:r>` +
      `</w:hyperlink>`,
    );

    const result = hyperlinkParser.parse(doc.documentElement, context) as HyperlinkElement;

    expect(result).toBeInstanceOf(HyperlinkElement);
    expect(result.href).toBe('#_Toc123456');
  });

  it('prefers r:id over w:anchor when both present', () => {
    const relMap = new Map([['rId1', 'https://example.com']]);
    const hyperlinkParser = new HyperlinkParser(relMap);
    const parsers = [hyperlinkParser, new RunParser()];
    const context = buildContext(parsers);

    const doc = parseXml(
      `<w:hyperlink xmlns:w="${W_NS}" xmlns:r="${R_NS}" r:id="rId1" w:anchor="_Toc123">` +
      `<w:r><w:t>link</w:t></w:r>` +
      `</w:hyperlink>`,
    );

    const result = hyperlinkParser.parse(doc.documentElement, context) as HyperlinkElement;
    expect(result.href).toBe('https://example.com');
  });

  it('resolves PAGEREF field inside hyperlink to display text', () => {
    const relMap = new Map<string, string>();
    const hyperlinkParser = new HyperlinkParser(relMap);
    const parsers = [hyperlinkParser, new RunParser()];
    const context = buildContext(parsers);

    const doc = parseXml(
      `<w:hyperlink xmlns:w="${W_NS}" w:anchor="_Toc999">` +
      `<w:r><w:t>Introduction</w:t></w:r>` +
      `<w:r><w:tab/></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc999 \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>7</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</w:hyperlink>`,
    );

    const result = hyperlinkParser.parse(doc.documentElement, context) as HyperlinkElement;

    // Should have: RunElement("Introduction"), TabElement, RunElement("7")
    // (FieldCharMarker/InstrTextMarker are resolved away)
    const types = result.children.map((c) => c.type);
    expect(types).toContain(ElementType.Run);
    expect(types).toContain(ElementType.Tab);

    // No orphaned field markers remain
    const texts = result.children
      .filter((c) => c.type === ElementType.Run)
      .map((c) => (c as RunElement).text);
    expect(texts).toContain('Introduction');
    expect(texts).toContain('7');
    // Should not contain empty field marker runs
    const nonEmptyTexts = texts.filter((t) => t !== '');
    expect(nonEmptyTexts).toHaveLength(2);
  });
});

// ---------------------------------------------------------------------------
// TOC paragraph: full integration (paragraph with TOC-style hyperlink)
// ---------------------------------------------------------------------------

describe('TOC paragraph integration', () => {
  it('parses a TOC entry paragraph with dot-leader tab and internal anchor link', () => {
    const relMap = new Map<string, string>();
    const parsers = [
      new FieldParser(),
      new HyperlinkParser(relMap),
      new ParagraphParser(),
      new RunParser(),
    ];
    const context = buildContext(parsers);
    const paragraphParser = new ParagraphParser();

    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:pPr>` +
      `<w:pStyle w:val="TOC1"/>` +
      `<w:tabs>` +
      `<w:tab w:val="right" w:leader="dot" w:pos="8748"/>` +
      `</w:tabs>` +
      `</w:pPr>` +
      `<w:hyperlink w:anchor="_Toc111">` +
      `<w:r><w:t>Introduction</w:t></w:r>` +
      `<w:r><w:tab/></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc111 \\h </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>1</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</w:hyperlink>` +
      `</w:p>`,
    );

    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    // Paragraph has dot-leader tab stop
    expect(result.tabStops).toBeDefined();
    expect(result.tabStops!.some((t) => t.leader === 'dot')).toBe(true);

    // The hyperlink child is present
    expect(result.children).toHaveLength(1);
    expect(result.children[0].type).toBe(ElementType.Hyperlink);

    const hyperlink = result.children[0] as HyperlinkElement;
    expect(hyperlink.href).toBe('#_Toc111');

    // Hyperlink children: Introduction, Tab, "1" (PAGEREF resolved to display text)
    const childTypes = hyperlink.children.map((c) => c.type);
    expect(childTypes).toContain(ElementType.Run);
    expect(childTypes).toContain(ElementType.Tab);

    const texts = hyperlink.children
      .filter((c) => c.type === ElementType.Run)
      .map((c) => (c as RunElement).text)
      .filter((t) => t !== '');
    expect(texts).toContain('Introduction');
    expect(texts).toContain('1');
  });
});

// ---------------------------------------------------------------------------
// ParagraphParser: bookmark extraction
// ---------------------------------------------------------------------------

describe('ParagraphParser – bookmark extraction', () => {
  const parsers = [new ParagraphParser(), new RunParser()];
  const context = buildContext(parsers);
  const paragraphParser = new ParagraphParser();

  it('extracts a single w:bookmarkStart name', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:bookmarkStart w:id="0" w:name="_Toc123456789"/>` +
      `<w:r><w:t>Chapter 1</w:t></w:r>` +
      `<w:bookmarkEnd w:id="0"/>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    expect(result.bookmarkNames).toEqual(['_Toc123456789']);
  });

  it('extracts multiple w:bookmarkStart names', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:bookmarkStart w:id="1" w:name="_Toc111"/>` +
      `<w:bookmarkStart w:id="2" w:name="_Ref222"/>` +
      `<w:r><w:t>Section A</w:t></w:r>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    expect(result.bookmarkNames).toContain('_Toc111');
    expect(result.bookmarkNames).toContain('_Ref222');
    expect(result.bookmarkNames).toHaveLength(2);
  });

  it('returns undefined bookmarkNames when no bookmarks present', () => {
    const doc = parseXml(
      `<w:p xmlns:w="${W_NS}">` +
      `<w:r><w:t>No bookmarks here</w:t></w:r>` +
      `</w:p>`,
    );
    const result = paragraphParser.parse(doc.documentElement, context) as ParagraphElement;

    expect(result.bookmarkNames).toBeUndefined();
  });
});

// ---------------------------------------------------------------------------
// ParagraphRenderer: bookmark id attribute
// ---------------------------------------------------------------------------

describe('ParagraphRenderer – bookmark id attribute', () => {
  // Import dynamically to avoid top-level import coupling
  it('sets id attribute to first bookmark name on rendered paragraph', async () => {
    const { ParagraphRenderer } = await import('../../../src/word/renderers/ParagraphRenderer');
    const { ParagraphElement, RunElement } = await import('../../../src/word/models');

    const renderer = new ParagraphRenderer();
    const el = new ParagraphElement(
      [new RunElement('Intro')],
      {},
      undefined, undefined, undefined, undefined, undefined, undefined,
      ['_Toc123456789', '_Ref999'],
    );

    const rendered = renderer.render(el, (child) => {
      const span = document.createElement('span');
      span.textContent = (child as RunElement).text;
      return span;
    }) as HTMLElement;

    expect(rendered.id).toBe('_Toc123456789');
    expect(rendered.dataset.bookmarkAliases).toBe('_Ref999');
  });

  it('does not set id when no bookmarks', async () => {
    const { ParagraphRenderer } = await import('../../../src/word/renderers/ParagraphRenderer');
    const { ParagraphElement, RunElement } = await import('../../../src/word/models');

    const renderer = new ParagraphRenderer();
    const el = new ParagraphElement([new RunElement('Text')]);

    const rendered = renderer.render(el, (child) => {
      const span = document.createElement('span');
      span.textContent = (child as RunElement).text;
      return span;
    }) as HTMLElement;

    expect(rendered.id).toBe('');
    expect(rendered.dataset.bookmarkAliases).toBeUndefined();
  });
});
