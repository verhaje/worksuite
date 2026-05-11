import { describe, it, expect } from 'vitest';
import { StyleResolver } from '../../../src/word/parsers/StyleResolver';
import { RunParser } from '../../../src/word/parsers/RunParser';
import { ParagraphParser } from '../../../src/word/parsers/ParagraphParser';
import { RunElement } from '../../../src/word/models';
import { IParseContext, IElementParser, IDocumentElement, IStyleResolver } from '../../../src/word/interfaces';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

function createResolver(
  stylesXml: string,
  themeColorMap?: ReadonlyMap<string, string>,
  themeFontMap?: ReadonlyMap<string, string>,
): StyleResolver {
  const resolver = new StyleResolver();
  resolver.load(parseXml(stylesXml), themeColorMap, themeFontMap);
  return resolver;
}

function createContext(
  resolver: IStyleResolver,
  parsers?: IElementParser[],
  themeColorMap?: ReadonlyMap<string, string>,
  themeFontMap?: ReadonlyMap<string, string>,
): IParseContext {
  const elementParsers = parsers ?? [new ParagraphParser(), new RunParser()];
  const context: IParseContext = {
    styleMap: new Map(),
    styleResolver: resolver,
    imageMap: new Map(),
    themeColorMap,
    themeFontMap,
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

describe('StyleResolver', () => {
  describe('docDefaults', () => {
    it('parses default run properties from docDefaults', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:docDefaults>
            <w:rPrDefault>
              <w:rPr>
                <w:rFonts w:ascii="Calibri" />
                <w:sz w:val="22" />
              </w:rPr>
            </w:rPrDefault>
          </w:docDefaults>
        </w:styles>
      `);

      const defaults = resolver.getDocDefaultRunProps();
      expect(defaults.fontFamily).toBe('Calibri');
      expect(defaults.fontSize).toBe('11pt');
    });

    it('parses default paragraph properties from docDefaults', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:docDefaults>
            <w:pPrDefault>
              <w:pPr>
                <w:spacing w:after="200" w:line="276" />
              </w:pPr>
            </w:pPrDefault>
          </w:docDefaults>
        </w:styles>
      `);

      const defaults = resolver.getDocDefaultParagraphProps();
      expect(defaults.marginBottom).toBe('10pt');
      expect(defaults.lineHeight).toBeDefined();
    });
  });

  describe('basedOn inheritance', () => {
    it('inherits run properties from parent style', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="BaseChar">
            <w:rPr>
              <w:b />
              <w:sz w:val="28" />
              <w:color w:val="FF0000" />
            </w:rPr>
          </w:style>
          <w:style w:type="character" w:styleId="ChildChar">
            <w:basedOn w:val="BaseChar" />
            <w:rPr>
              <w:i />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('ChildChar');
      expect(resolved.fontWeight).toBe('bold');
      expect(resolved.fontStyle).toBe('italic');
      expect(resolved.fontSize).toBe('14pt');
      expect(resolved.color).toBe('#FF0000');
    });

    it('child property overrides parent property', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="Parent">
            <w:rPr>
              <w:sz w:val="24" />
              <w:color w:val="FF0000" />
            </w:rPr>
          </w:style>
          <w:style w:type="character" w:styleId="Child">
            <w:basedOn w:val="Parent" />
            <w:rPr>
              <w:sz w:val="32" />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Child');
      expect(resolved.fontSize).toBe('16pt');
      expect(resolved.color).toBe('#FF0000');
    });

    it('resolves themeColor against the parsed document theme', () => {
      const resolver = createResolver(
        `
          <w:styles xmlns:w="${W_NS}">
            <w:style w:type="character" w:styleId="ThemeAccent">
              <w:rPr>
                <w:color w:themeColor="accent2" />
              </w:rPr>
            </w:style>
          </w:styles>
        `,
        new Map<string, string>([['accent2', '#ED7D31']]),
      );

      const resolved = resolver.resolveRunStyle('ThemeAccent');
      expect(resolved.color).toBe('#ED7D31');
    });

    it('resolves theme fonts from rFonts theme attributes', () => {
      const resolver = createResolver(
        `
          <w:styles xmlns:w="${W_NS}">
            <w:style w:type="character" w:styleId="ThemeFont">
              <w:rPr>
                <w:rFonts w:asciiTheme="majorHAnsi" />
              </w:rPr>
            </w:style>
          </w:styles>
        `,
        undefined,
        new Map<string, string>([['majorHAnsi', 'Aptos Display']]),
      );

      const resolved = resolver.resolveRunStyle('ThemeFont');
      expect(resolved.fontFamily).toBe('Aptos Display');
    });

    it('resolves +mj/+mn theme font tokens used as explicit font values', () => {
      const resolver = createResolver(
        `
          <w:styles xmlns:w="${W_NS}">
            <w:style w:type="character" w:styleId="ThemeTokenFont">
              <w:rPr>
                <w:rFonts w:ascii="+mj-lt" />
              </w:rPr>
            </w:style>
          </w:styles>
        `,
        undefined,
        new Map<string, string>([
          ['majorAscii', 'Aptos Display'],
          ['+mj-lt', 'Aptos Display'],
        ]),
      );

      const resolved = resolver.resolveRunStyle('ThemeTokenFont');
      expect(resolved.fontFamily).toBe('Aptos Display');
    });

    it('supports multi-level inheritance chains', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="paragraph" w:styleId="Normal">
            <w:pPr>
              <w:spacing w:after="200" />
            </w:pPr>
            <w:rPr>
              <w:rFonts w:ascii="Calibri" />
              <w:sz w:val="22" />
            </w:rPr>
          </w:style>
          <w:style w:type="paragraph" w:styleId="Heading">
            <w:basedOn w:val="Normal" />
            <w:pPr>
              <w:jc w:val="center" />
            </w:pPr>
            <w:rPr>
              <w:b />
              <w:sz w:val="28" />
            </w:rPr>
          </w:style>
          <w:style w:type="paragraph" w:styleId="Title">
            <w:basedOn w:val="Heading" />
            <w:rPr>
              <w:sz w:val="48" />
              <w:color w:val="2E74B5" />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveParagraphStyle('Title');
      expect(resolved.textAlign).toBe('center');
      expect(resolved.marginBottom).toBe('10pt');

      const runProps = resolver.resolveRunStyle('Title');
      expect(runProps.fontFamily).toBe('Calibri');
      expect(runProps.fontWeight).toBe('bold');
      expect(runProps.fontSize).toBe('24pt');
      expect(runProps.color).toBe('#2E74B5');
    });

    it('handles circular basedOn references gracefully', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="A">
            <w:basedOn w:val="B" />
            <w:rPr><w:b /></w:rPr>
          </w:style>
          <w:style w:type="character" w:styleId="B">
            <w:basedOn w:val="A" />
            <w:rPr><w:i /></w:rPr>
          </w:style>
        </w:styles>
      `);

      // Should not throw or loop infinitely
      const resolved = resolver.resolveRunStyle('A');
      expect(resolved.fontWeight).toBe('bold');
    });
  });

  describe('docDefaults merged with style chain', () => {
    it('docDefaults are the base for all style resolution', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:docDefaults>
            <w:rPrDefault>
              <w:rPr>
                <w:rFonts w:ascii="Times New Roman" />
                <w:sz w:val="24" />
              </w:rPr>
            </w:rPrDefault>
          </w:docDefaults>
          <w:style w:type="character" w:styleId="Emphasis">
            <w:rPr>
              <w:i />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Emphasis');
      expect(resolved.fontFamily).toBe('Times New Roman');
      expect(resolved.fontSize).toBe('12pt');
      expect(resolved.fontStyle).toBe('italic');
    });
  });

  describe('paragraph style run property inheritance', () => {
    it('returns run properties defined on a paragraph style', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="paragraph" w:styleId="Heading1">
            <w:pPr>
              <w:jc w:val="center" />
            </w:pPr>
            <w:rPr>
              <w:b />
              <w:sz w:val="32" />
              <w:color w:val="1F4E79" />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const runProps = resolver.getDefaultRunPropsForParagraphStyle('Heading1');
      expect(runProps.fontWeight).toBe('bold');
      expect(runProps.fontSize).toBe('16pt');
      expect(runProps.color).toBe('#1F4E79');
    });

    it('returns inherited run properties through basedOn chain', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="paragraph" w:styleId="Normal">
            <w:rPr>
              <w:rFonts w:ascii="Calibri" />
              <w:sz w:val="22" />
            </w:rPr>
          </w:style>
          <w:style w:type="paragraph" w:styleId="Heading1">
            <w:basedOn w:val="Normal" />
            <w:rPr>
              <w:b />
              <w:sz w:val="32" />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const runProps = resolver.getDefaultRunPropsForParagraphStyle('Heading1');
      expect(runProps.fontFamily).toBe('Calibri');
      expect(runProps.fontWeight).toBe('bold');
      expect(runProps.fontSize).toBe('16pt');
    });

    it('applies paragraph margins, indents, and border spacing from styles and defaults', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:docDefaults>
            <w:pPrDefault>
              <w:pPr>
                <w:spacing w:after="160" />
              </w:pPr>
            </w:pPrDefault>
          </w:docDefaults>
          <w:style w:type="paragraph" w:styleId="BasePara">
            <w:pPr>
              <w:ind w:left="720" w:right="360" />
              <w:pBdr>
                <w:left w:val="single" w:sz="8" w:space="6" w:color="1F4E79" />
              </w:pBdr>
            </w:pPr>
          </w:style>
          <w:style w:type="paragraph" w:styleId="ChildPara">
            <w:basedOn w:val="BasePara" />
            <w:pPr>
              <w:spacing w:before="240" />
            </w:pPr>
          </w:style>
        </w:styles>
      `);

      const context = createContext(resolver, [new ParagraphParser(), new RunParser()]);
      const paragraphDoc = parseXml(`
        <w:p xmlns:w="${W_NS}">
          <w:pPr>
            <w:pStyle w:val="ChildPara" />
          </w:pPr>
          <w:r><w:t>Styled paragraph</w:t></w:r>
        </w:p>
      `);

      const paragraph = new ParagraphParser().parse(paragraphDoc.documentElement, context);

      expect(paragraph.style.marginTop).toBe('12pt');
      expect(paragraph.style.marginBottom).toBe('8pt');
      expect(paragraph.style.marginLeft).toBe('36pt');
      expect(paragraph.style.marginRight).toBe('18pt');
      expect(paragraph.style.paddingLeft).toBe('6pt');
      expect(paragraph.style.borderLeft).toBe('1pt solid #1F4E79');
    });
  });

  describe('shading support', () => {
    it('parses shading fill as backgroundColor for run styles', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="Marked">
            <w:rPr>
              <w:shd w:fill="FFFF00" />
            </w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Marked');
      expect(resolved.backgroundColor).toBe('#FFFF00');
    });

    it('parses shading fill as backgroundColor for paragraph styles', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="paragraph" w:styleId="Shaded">
            <w:pPr>
              <w:shd w:fill="E0E0E0" />
            </w:pPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveParagraphStyle('Shaded');
      expect(resolved.backgroundColor).toBe('#E0E0E0');
    });
  });

  describe('additional run property extraction', () => {
    it('parses underline', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="Underlined">
            <w:rPr><w:u w:val="single" /></w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Underlined');
      expect(resolved.textDecoration).toBe('underline');
    });

    it('parses strikethrough', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="Struck">
            <w:rPr><w:strike /></w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Struck');
      expect(resolved.textDecoration).toContain('line-through');
    });

    it('parses letter spacing', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="Spaced">
            <w:rPr><w:spacing w:val="40" /></w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('Spaced');
      expect(resolved.letterSpacing).toBe('2pt');
    });

    it('parses all caps', () => {
      const resolver = createResolver(`
        <w:styles xmlns:w="${W_NS}">
          <w:style w:type="character" w:styleId="AllCaps">
            <w:rPr><w:caps /></w:rPr>
          </w:style>
        </w:styles>
      `);

      const resolved = resolver.resolveRunStyle('AllCaps');
      expect(resolved.textTransform).toBe('uppercase');
    });
  });
});

describe('RunParser', () => {
  it('resolves explicit +mn-lt token through theme font map', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}" />`);
    const parser = new RunParser();
    const context = createContext(
      resolver,
      [parser],
      undefined,
      new Map<string, string>([
        ['minorAscii', 'Aptos'],
        ['+mn-lt', 'Aptos'],
      ]),
    );

    const runNode = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr>
          <w:rFonts w:ascii="+mn-lt" />
        </w:rPr>
        <w:t>Theme</w:t>
      </w:r>
    `).documentElement;

    const parsed = parser.parse(runNode, context);
    expect(parsed).toBeInstanceOf(RunElement);
    expect((parsed as RunElement).style.fontFamily).toBe('Aptos');
  });
});

describe('RunParser - rStyle resolution', () => {
  it('applies resolved named run style properties', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="character" w:styleId="Strong">
          <w:rPr>
            <w:b />
            <w:color w:val="CC0000" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr><w:rStyle w:val="Strong" /></w:rPr>
        <w:t>Bold Red</w:t>
      </w:r>
    `);

    const parser = new RunParser();
    const context = createContext(resolver, [parser]);
    const result = parser.parse(doc.documentElement, context) as RunElement;

    expect(result.text).toBe('Bold Red');
    expect(result.style.fontWeight).toBe('bold');
    expect(result.style.color).toBe('#CC0000');
  });

  it('direct formatting overrides named run style', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="character" w:styleId="Strong">
          <w:rPr>
            <w:b />
            <w:color w:val="CC0000" />
            <w:sz w:val="24" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr>
          <w:rStyle w:val="Strong" />
          <w:color w:val="0000FF" />
        </w:rPr>
        <w:t>Override</w:t>
      </w:r>
    `);

    const parser = new RunParser();
    const context = createContext(resolver, [parser]);
    const result = parser.parse(doc.documentElement, context) as RunElement;

    expect(result.style.fontWeight).toBe('bold');
    expect(result.style.color).toBe('#0000FF');
    expect(result.style.fontSize).toBe('12pt');
  });

  it('parses shading on direct run formatting', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}"></w:styles>`);

    const doc = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr>
          <w:shd w:fill="FFFF00" />
        </w:rPr>
        <w:t>Shaded</w:t>
      </w:r>
    `);

    const parser = new RunParser();
    const context = createContext(resolver, [parser]);
    const result = parser.parse(doc.documentElement, context) as RunElement;

    expect(result.style.backgroundColor).toBe('#FFFF00');
  });

  it('resolves themeColor on direct run formatting', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}"></w:styles>`);

    const doc = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr>
          <w:color w:themeColor="accent1" />
        </w:rPr>
        <w:t>Themed</w:t>
      </w:r>
    `);

    const parser = new RunParser();
    const context = createContext(resolver, [parser], new Map<string, string>([['accent1', '#4472C4']]));
    const result = parser.parse(doc.documentElement, context) as RunElement;

    expect(result.style.color).toBe('#4472C4');
  });

  it('resolves theme fonts on direct run formatting', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}"></w:styles>`);

    const doc = parseXml(`
      <w:r xmlns:w="${W_NS}">
        <w:rPr>
          <w:rFonts w:hAnsiTheme="minorHAnsi" />
        </w:rPr>
        <w:t>Themed font</w:t>
      </w:r>
    `);

    const parser = new RunParser();
    const context = createContext(
      resolver,
      [parser],
      undefined,
      new Map<string, string>([['minorHAnsi', 'Aptos']]),
    );
    const result = parser.parse(doc.documentElement, context) as RunElement;

    expect(result.style.fontFamily).toBe('Aptos');
  });
});

describe('ParagraphParser - style inheritance to runs', () => {
  it('inherits paragraph-style run properties to child runs', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="paragraph" w:styleId="Heading1">
          <w:rPr>
            <w:b />
            <w:sz w:val="32" />
            <w:rFonts w:ascii="Arial" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:pPr><w:pStyle w:val="Heading1" /></w:pPr>
        <w:r><w:t>Heading text</w:t></w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const context = createContext(resolver, [parser, new RunParser()]);
    const result = parser.parse(doc.documentElement, context);

    const run = result.children[0] as RunElement;
    expect(run.style.fontWeight).toBe('bold');
    expect(run.style.fontSize).toBe('16pt');
    expect(run.style.fontFamily).toBe('Arial');
  });

  it('direct run formatting takes priority over paragraph-style inheritance', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="paragraph" w:styleId="Heading1">
          <w:rPr>
            <w:b />
            <w:sz w:val="32" />
            <w:color w:val="000000" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:pPr><w:pStyle w:val="Heading1" /></w:pPr>
        <w:r>
          <w:rPr>
            <w:color w:val="FF0000" />
          </w:rPr>
          <w:t>Red heading</w:t>
        </w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const context = createContext(resolver, [parser, new RunParser()]);
    const result = parser.parse(doc.documentElement, context);

    const run = result.children[0] as RunElement;
    expect(run.style.fontWeight).toBe('bold');
    expect(run.style.fontSize).toBe('16pt');
    expect(run.style.color).toBe('#FF0000');
  });

  it('parses paragraph shading', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}"></w:styles>`);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:pPr>
          <w:shd w:fill="E2EFDA" />
        </w:pPr>
        <w:r><w:t>Shaded paragraph</w:t></w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const context = createContext(resolver, [parser, new RunParser()]);
    const result = parser.parse(doc.documentElement, context);

    expect(result.style.backgroundColor).toBe('#E2EFDA');
  });
});

describe('ParagraphParser - defaultParagraphStyleId', () => {
  it('applies defaultParagraphStyleId when paragraph has no explicit w:pStyle', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="paragraph" w:styleId="Header">
          <w:pPr>
            <w:jc w:val="center" />
          </w:pPr>
          <w:rPr>
            <w:rFonts w:ascii="Arial" />
            <w:sz w:val="20" />
            <w:color w:val="666666" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:t>Header text</w:t></w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const elementParsers = [parser, new RunParser()];
    const context: IParseContext = {
      ...createContext(resolver, elementParsers),
      defaultParagraphStyleId: 'Header',
    };

    const result = parser.parse(doc.documentElement, context);
    expect(result.style.textAlign).toBe('center');

    const run = result.children[0] as RunElement;
    expect(run.style.fontFamily).toBe('Arial');
    expect(run.style.fontSize).toBe('10pt');
    expect(run.style.color).toBe('#666666');
  });

  it('explicit w:pStyle takes priority over defaultParagraphStyleId', () => {
    const resolver = createResolver(`
      <w:styles xmlns:w="${W_NS}">
        <w:style w:type="paragraph" w:styleId="Header">
          <w:rPr>
            <w:rFonts w:ascii="Arial" />
            <w:sz w:val="20" />
          </w:rPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="CustomStyle">
          <w:rPr>
            <w:rFonts w:ascii="Times New Roman" />
            <w:sz w:val="24" />
          </w:rPr>
        </w:style>
      </w:styles>
    `);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:pPr><w:pStyle w:val="CustomStyle" /></w:pPr>
        <w:r><w:t>Custom text</w:t></w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const elementParsers = [parser, new RunParser()];
    const context: IParseContext = {
      ...createContext(resolver, elementParsers),
      defaultParagraphStyleId: 'Header',
    };

    const result = parser.parse(doc.documentElement, context);
    const run = result.children[0] as RunElement;
    // Should use CustomStyle, not Header
    expect(run.style.fontFamily).toBe('Times New Roman');
    expect(run.style.fontSize).toBe('12pt');
  });

  it('gracefully ignores unknown defaultParagraphStyleId', () => {
    const resolver = createResolver(`<w:styles xmlns:w="${W_NS}" />`);

    const doc = parseXml(`
      <w:p xmlns:w="${W_NS}">
        <w:r><w:t>Plain text</w:t></w:r>
      </w:p>
    `);

    const parser = new ParagraphParser();
    const elementParsers = [parser, new RunParser()];
    const context: IParseContext = {
      ...createContext(resolver, elementParsers),
      defaultParagraphStyleId: 'NonExistentStyle',
    };

    // Should not throw; paragraph should parse normally
    expect(() => parser.parse(doc.documentElement, context)).not.toThrow();
  });
});
