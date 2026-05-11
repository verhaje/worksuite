import { describe, it, expect } from 'vitest';
import { VmlPictParser } from '../../../src/word/parsers/VmlPictParser';
import { ElementType, type IParseContext, type IStyleResolver } from '../../../src/word/interfaces';
import { ParagraphElement, RunElement } from '../../../src/word/models';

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
  parseChildren: () => [new ParagraphElement([new RunElement('VML Text')])],
};

describe('VmlPictParser', () => {
  it('maps VML geometry/fill/line/style into a ShapeElement', () => {
    const xml = `
      <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:v="urn:schemas-microsoft-com:vml"
              xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shapetype id="_x0000_t5" o:spt="5" />
        <v:shape type="#_x0000_t5"
                 style="position:absolute;margin-left:116.2pt;margin-top:0;width:167.4pt;height:161.8pt"
                 fillcolor="#d2eaf1"
                 strokecolor="#224466"
                 strokeweight="2pt">
          <v:stroke dashstyle="dash" />
          <v:textbox>
            <w:txbxContent>
              <w:p><w:r><w:t>text</w:t></w:r></w:p>
            </w:txbxContent>
          </v:textbox>
        </v:shape>
      </w:pict>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new VmlPictParser();
    const result = parser.parse(node, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Shape);
    expect(result && 'geometry' in result ? result.geometry : '').toBe('triangle');
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.left).toBe('116.2pt');
    expect(result?.style.width).toBe('167.4pt');
    expect(result?.style.backgroundColor).toBe('#d2eaf1');
    expect(result?.style.borderTop).toContain('#224466');
    expect(result?.style.borderTop).toContain('dashed');
    expect(result && 'richText' in result ? result.richText.length : 0).toBe(1);
  });

  it('returns a shape without text when no textbox content exists', () => {
    const xml = `
      <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:v="urn:schemas-microsoft-com:vml"
              xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shapetype id="_x0000_t3" o:spt="3" />
        <v:shape type="#_x0000_t3" fillcolor="FF0000" stroked="f" />
      </w:pict>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new VmlPictParser();
    const result = parser.parse(node, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Shape);
    expect(result && 'geometry' in result ? result.geometry : '').toBe('ellipse');
    expect(result?.style.backgroundColor).toBe('#FF0000');
    expect(result?.style.borderTop).toContain('transparent');
    expect(result && 'richText' in result ? result.richText.length : 0).toBe(0);
  });

  it('maps VML startarrow/endarrow into shape arrow metadata', () => {
    const xml = `
      <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:v="urn:schemas-microsoft-com:vml"
              xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shapetype id="_x0000_t20" o:spt="20" />
        <v:shape type="#_x0000_t20" strokeweight="1pt" strokecolor="#222222">
          <v:stroke startarrow="diamond" endarrow="open" />
        </v:shape>
      </w:pict>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new VmlPictParser();
    const result = parser.parse(node, context) as any;

    expect(result).toBeTruthy();
    expect(result.type).toBe(ElementType.Shape);
    expect(result.geometry).toBe('line');
    expect(result.hasArrowHead).toBe(true);
    expect(result.hasArrowTail).toBe(true);
    expect(result.arrowHeadType).toBe('arrow');
    expect(result.arrowTailType).toBe('diamond');
  });

  it('maps connector spt values so fallback connectors can render markers', () => {
    const xml = `
      <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:v="urn:schemas-microsoft-com:vml"
              xmlns:o="urn:schemas-microsoft-com:office:office">
        <v:shapetype id="_x0000_t32" o:spt="32" />
        <v:shape type="#_x0000_t32">
          <v:stroke endarrow="classic" />
        </v:shape>
      </w:pict>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new VmlPictParser();
    const result = parser.parse(node, context) as any;

    expect(result).toBeTruthy();
    expect(result.type).toBe(ElementType.Shape);
    expect(result.geometry).toBe('straightConnector1');
    expect(result.hasArrowHead).toBe(true);
    expect(result.arrowHeadType).toBe('triangle');
  });
});
