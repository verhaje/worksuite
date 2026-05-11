import { describe, it, expect } from 'vitest';
import { ShapeParser } from '../../../src/word/parsers/ShapeParser';
import { TextBoxParser } from '../../../src/word/parsers/TextBoxParser';
import { DiagramParser } from '../../../src/word/parsers/DiagramParser';
import { WordprocessingGroupParser } from '../../../src/word/parsers/WordprocessingGroupParser';
import { ElementType, type IParseContext, type IStyleResolver } from '../../../src/word/interfaces';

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

describe('ShapeParser', () => {
  it('parses shape drawing into shape element', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:solidFill><a:srgbClr val="ABCDEF" /></a:solidFill>
            <a:ln w="9525"><a:solidFill><a:srgbClr val="123456" /></a:solidFill></a:ln>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:t>My Shape</a:t>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Shape);
    expect(result?.style.width).toBe('20px');
    expect(result?.style.height).toBe('10px');
    expect(result?.style.backgroundColor).toBe('#ABCDEF');
    expect(result?.style.borderTop).toContain('#123456');
    expect(result && 'geometry' in result ? result.geometry : '').toBe('rect');
  });

  it('uses wp14 relative size percentages when shape anchor sizeRel is present', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:anchor>
          <wp:extent cx="190500" cy="95250" />
          <wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>40000</wp14:pctWidth></wp14:sizeRelH>
          <wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>30000</wp14:pctHeight></wp14:sizeRelV>
        </wp:anchor>
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="rect"><a:avLst /></a:prstGeom>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.width).toBe('40%');
    expect(result?.style.height).toBe('30%');
  });

  it('maps rightArrowCallout geometry to rightArrow for rendering', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:inline>
          <wp:extent cx="952500" cy="285750" />
        </wp:inline>
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="rightArrowCallout"><a:avLst /></a:prstGeom>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:p><a:r><a:t>Callout</a:t></a:r></a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result && 'geometry' in result ? result.geometry : '').toBe('rightArrow');
  });

  it('preserves thin line widths instead of snapping to 1px', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="line"><a:avLst /></a:prstGeom>
            <a:ln w="3175"><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:ln>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    const parsedWidth = Number.parseFloat(result?.style.borderTop ?? '0');
    expect(parsedWidth).toBeGreaterThan(0);
    expect(parsedWidth).toBeLessThan(1);
  });

  it('extracts rich text from w:txbxContent paragraphs in callout shapes', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:inline>
          <wp:extent cx="952500" cy="285750" />
        </wp:inline>
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="rightArrowCallout"><a:avLst /></a:prstGeom>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <w:p><w:r><w:t>Geef voor elke stap</w:t></w:r></w:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    const shapeText = result && 'richText' in result
      ? result.richText
          .map((paragraph) =>
            paragraph.children
              .map((child) => ('text' in child ? child.text : ''))
              .join('')
          )
          .join('\n')
      : '';
    expect(shapeText).toContain('Geef voor elke stap');
  });

  it('resolves PAGE fields inside w:txbxContent runs to PageNumber elements', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:inline>
          <wp:extent cx="952500" cy="285750" />
        </wp:inline>
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="triangle"><a:avLst /></a:prstGeom>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <w:p>
                <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:r><w:t>2</w:t></w:r>
                <w:r><w:fldChar w:fldCharType="end"/></w:r>
              </w:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    const firstParagraph = result && 'richText' in result ? result.richText[0] : null;
    expect(firstParagraph).toBeTruthy();
    expect(firstParagraph?.children[0]?.type).toBe(ElementType.PageNumber);
    const pageNumber = firstParagraph?.children[0] as { numberType?: string };
    expect(pageNumber.numberType).toBe('current');
  });

  it('parses arrow shape geometry, border style, margins, padding and multiline text', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:anchor distT="95250" distR="190500" distB="95250" distL="95250">
          <wp:extent cx="952500" cy="285750" />
        </wp:anchor>
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="rightArrow"><a:avLst /></a:prstGeom>
            <a:solidFill><a:srgbClr val="FFE599" /></a:solidFill>
            <a:ln w="19050" cmpd="dbl">
              <a:solidFill><a:srgbClr val="AA0000" /></a:solidFill>
              <a:prstDash val="dash" />
              <a:headEnd type="triangle" />
            </a:ln>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:bodyPr lIns="19050" tIns="9525" rIns="19050" bIns="9525" anchor="b" />
              <a:p>
                <a:pPr algn="r" />
                <a:r>
                  <a:rPr sz="1800" b="1" i="1" u="sng">
                    <a:solidFill><a:srgbClr val="1F4E79" /></a:solidFill>
                    <a:latin typeface="Arial" />
                  </a:rPr>
                  <a:t>Move</a:t>
                </a:r>
              </a:p>
              <a:p><a:r><a:t>Forward</a:t></a:r></a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result && 'geometry' in result ? result.geometry : '').toBe('rightArrow');
    expect(result && 'hasArrowHead' in result ? result.hasArrowHead : false).toBe(true);
    expect(result?.style.marginTop).toBe('10px');
    expect(result?.style.marginRight).toBe('20px');
    expect(result?.style.paddingLeft).toBe('2px');
    expect(result?.style.paddingTop).toBe('1px');
    expect(result?.style.borderTop).toContain('double');
    expect(result?.style.borderTop).toContain('#AA0000');
    expect(result?.style.textAlign).toBe('right');
    expect(result?.style.verticalAlign).toBe('bottom');
    expect(result?.style.fontSize).toBe('18pt');
    expect(result?.style.color).toBe('#1F4E79');
    expect(result?.style.fontFamily).toBe('Arial');
    expect(result?.style.fontWeight).toBe('700');
    expect(result?.style.fontStyle).toBe('italic');
    expect(result?.style.textDecoration).toBe('underline');
    const shapeText = result && 'richText' in result
      ? result.richText
          .map((paragraph) =>
            paragraph.children
              .map((child) => ('text' in child ? child.text : ''))
              .join('')
          )
          .join('\n')
      : '';
    expect(shapeText).toBe('Move\nForward');
  });

  it('parses rotation and flip from xfrm attributes', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="952500" cy="285750" />
        <wps:wsp>
          <wps:spPr>
            <a:xfrm rot="5400000" flipH="1" flipV="0" />
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;
    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result && 'rotation' in result ? result.rotation : -1).toBe(90);
    expect(result && 'flipH' in result ? result.flipH : false).toBe(true);
    expect(result && 'flipV' in result ? result.flipV : true).toBe(false);
  });

  it('parses straightConnector1 as a line geometry with arrowhead and arrowtail', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="952500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="straightConnector1" />
            <a:ln w="12700">
              <a:solidFill><a:srgbClr val="FF0000" /></a:solidFill>
              <a:headEnd type="triangle" />
              <a:tailEnd type="arrow" />
            </a:ln>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;
    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result && 'geometry' in result ? result.geometry : '').toBe('straightConnector1');
    expect(result && 'hasArrowHead' in result ? result.hasArrowHead : false).toBe(true);
    expect(result && 'hasArrowTail' in result ? result.hasArrowTail : false).toBe(true);
    expect(result && 'arrowHeadType' in result ? result.arrowHeadType : null).toBe('triangle');
    expect(result && 'arrowTailType' in result ? result.arrowTailType : null).toBe('arrow');
    expect(result?.style.borderTop).toContain('#FF0000');
  });

  it('resolves scheme colors via theme map for fills and text', () => {
    const themedContext: IParseContext = {
      ...context,
      themeColorMap: new Map<string, string>([
        ['accent1', '#1188CC'],
        ['tx1', '#222222'],
      ]),
    };

    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:solidFill><a:schemeClr val="accent1" /></a:solidFill>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:p>
                <a:r>
                  <a:rPr>
                    <a:solidFill><a:schemeClr val="tx1" /></a:solidFill>
                  </a:rPr>
                  <a:t>Themed</a:t>
                </a:r>
              </a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, themedContext);

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#1188CC');
    expect(result?.style.color).toBe('#222222');
  });

  it('applies shade transform to scheme colors', () => {
    const themedContext: IParseContext = {
      ...context,
      themeColorMap: new Map<string, string>([['accent1', '#1188CC']]),
    };

    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:solidFill>
              <a:schemeClr val="accent1">
                <a:shade val="50000" />
              </a:schemeClr>
            </a:solidFill>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:p><a:r><a:t>Shaded</a:t></a:r></a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, themedContext);

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#094466');
  });

  it('extracts gradient fill stops and angle from DrawingML gradFill', () => {
    const themedContext: IParseContext = {
      ...context,
      themeColorMap: new Map<string, string>([
        ['accent1', '#1188CC'],
        ['accent2', '#FF6600'],
      ]),
    };

    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:gradFill>
              <a:gsLst>
                <a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>
                <a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs>
              </a:gsLst>
              <a:lin ang="5400000" scaled="1"/>
            </a:gradFill>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:p><a:r><a:t>Gradient</a:t></a:r></a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, themedContext);

    expect(result).not.toBeNull();
    expect(result?.style.gradientStartColor).toBe('#1188CC');
    expect(result?.style.gradientEndColor).toBe('#FF6600');
    expect(result?.style.gradientAngle).toBe('90');
  });

  it('uses theme format scheme fillRef and lnRef from a:style when spPr has no direct fill/line', () => {
    const themedContext: IParseContext = {
      ...context,
      themeColorMap: new Map<string, string>([['accent1', '#336699']]),
      themeFormatScheme: {
        fillStyles: [
          { type: 'solid', color: '#336699' },
        ],
        lineStyles: [
          { widthPx: 2, color: '#336699', borderStyle: 'dashed' },
        ],
        effectStyles: [],
      },
    };

    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:style>
              <a:lnRef idx="1"><a:schemeClr val="accent1" /></a:lnRef>
              <a:fillRef idx="1"><a:schemeClr val="accent1" /></a:fillRef>
            </a:style>
          </wps:spPr>
          <wps:txbx>
            <w:txbxContent>
              <a:p><a:r><a:t>Matrix Styled</a:t></a:r></a:p>
            </w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, themedContext);

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#336699');
    expect(result?.style.borderTop).toBe('2px dashed #336699');
    expect(result?.style.borderDash).toBe('solid');
  });

  it('preserves exact dash preset names from direct line properties', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="952500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:prstGeom prst="straightConnector1" />
            <a:ln w="19050">
              <a:solidFill><a:srgbClr val="225588" /></a:solidFill>
              <a:prstDash val="lgDashDotDot" />
            </a:ln>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.borderDash).toBe('lgDashDotDot');
    expect(result?.style.borderTop).toContain('#225588');
  });

  it('applies themed effectRef shadow metadata to shape styles', () => {
    const themedContext: IParseContext = {
      ...context,
      themeColorMap: new Map<string, string>([['accent1', '#336699']]),
      themeFormatScheme: {
        fillStyles: [],
        lineStyles: [],
        effectStyles: [
          {
            shadowColor: '#123456',
            shadowOpacity: 0.4,
            shadowOffsetX: 3,
            shadowOffsetY: 4,
            shadowBlurPx: 6,
          },
        ],
      },
    };

    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:style>
              <a:effectRef idx="1"><a:schemeClr val="accent1" /></a:effectRef>
            </a:style>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, themedContext);

    expect(result).not.toBeNull();
    expect(result?.style.shadowColor).toBe('#336699');
    expect(result?.style.shadowOpacity).toBe('0.4');
    expect(result?.style.shadowOffsetX).toBe('3px');
    expect(result?.style.shadowOffsetY).toBe('4px');
    expect(result?.style.shadowBlur).toBe('6px');
  });

  it('extracts direct outer shadow metadata from shape effects', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:extent cx="190500" cy="95250" />
        <wps:wsp>
          <wps:spPr>
            <a:effectLst>
              <a:outerShdw blurRad="57150" dist="38100" dir="5400000">
                <a:srgbClr val="112233"><a:alpha val="50000" /></a:srgbClr>
              </a:outerShdw>
            </a:effectLst>
          </wps:spPr>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.shadowColor).toBe('#112233');
    expect(result?.style.shadowOpacity).toBe('0.5');
    expect(result?.style.shadowOffsetX).toBe('0px');
    expect(result?.style.shadowOffsetY).toBe('4px');
    expect(result?.style.shadowBlur).toBe('6px');
  });
});

describe('TextBoxParser', () => {
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

  function buildDrawingXml(anchorContent: string): Element {
    const xml = `<w:drawing
        xmlns:w="${W}"
        xmlns:wp="${WP}"
        xmlns:wps="${WPS}"
        xmlns:mc="${MC}">
      <wp:anchor>
        ${anchorContent}
        <wp:extent cx="914400" cy="457200"/>
        <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp>
              <wps:txbx>
                <w:txbxContent><w:p><w:r><w:t>hi</w:t></w:r></w:p></w:txbxContent>
              </wps:txbx>
            </wps:wsp>
          </a:graphicData>
        </a:graphic>
      </wp:anchor>
    </w:drawing>`;
    return new DOMParser().parseFromString(xml, 'text/xml').documentElement;
  }

  it('does not claim non-rectangular callout shapes with text boxes', () => {
    const xml = `
      <w:drawing xmlns:w="${W}" xmlns:wp="${WP}" xmlns:wps="${WPS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:inline>
          <wp:extent cx="914400" cy="457200"/>
          <a:graphic>
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <wps:wsp>
                <wps:spPr><a:prstGeom prst="rightArrowCallout"><a:avLst/></a:prstGeom></wps:spPr>
                <wps:txbx><w:txbxContent><w:p><w:r><w:t>Callout</w:t></w:r></w:p></w:txbxContent></wps:txbx>
              </wps:wsp>
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TextBoxParser();

    expect(parser.canParse(drawing)).toBe(false);
  });

  it('sets position:absolute with right:0 and bottom:0 for page-relative align right/bottom anchor', () => {
    const drawing = buildDrawingXml(`
      <wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>
    `);
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.right).toBe('0');
    expect(result?.style.bottom).toBe('0');
    expect(result?.style.left).toBeUndefined();
    expect(result?.style.top).toBeUndefined();
  });

  it('uses wp14 relative size percentages when textbox anchor sizeRel is present', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:anchor>
          <wp:extent cx="190500" cy="95250" />
          <wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>60000</wp14:pctWidth></wp14:sizeRelH>
          <wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>20000</wp14:pctHeight></wp14:sizeRelV>
        </wp:anchor>
        <wps:wsp>
          <wps:spPr><a:prstGeom prst="rect"><a:avLst /></a:prstGeom></wps:spPr>
          <wps:txbx>
            <w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent>
          </wps:txbx>
        </wps:wsp>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.width).toBe('60%');
    expect(result?.style.height).toBe('20%');
  });

  it('sets position:absolute with left:50% and top:50% for page-relative align center anchor', () => {
    const drawing = buildDrawingXml(`
      <wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:align>center</wp:align></wp:positionV>
    `);
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.left).toBe('50%');
    expect(result?.style.top).toBe('50%');
  });

  it('sets position:absolute with left and top from posOffset in EMU', () => {
    // 914400 EMU = 1 inch = 96px
    const drawing = buildDrawingXml(`
      <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>
    `);
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.left).toBe('96px');
    expect(result?.style.top).toBe('96px');
  });

  it('prefers mc:Fallback posOffset over mc:Choice pctPosVOffset', () => {
    // 457200 EMU = 0.5 inch = 48px
    const drawing = buildDrawingXml(`
      <mc:AlternateContent xmlns:mc="${MC}" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordml/wordprocessingDrawing">
        <mc:Choice Requires="wp14">
          <wp:positionV relativeFrom="page">
            <wp14:pctPosVOffset>500000</wp14:pctPosVOffset>
          </wp:positionV>
        </mc:Choice>
        <mc:Fallback>
          <wp:positionV relativeFrom="page">
            <wp:posOffset>457200</wp:posOffset>
          </wp:positionV>
        </mc:Fallback>
      </mc:AlternateContent>
      <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
    `);
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    // Should use Fallback's posOffset (48px), not Choice's percentage
    expect(result?.style.top).toBe('48px');
    expect(result?.style.left).toBe('0px');
  });

  it('does not set position:absolute when anchor is column-relative', () => {
    const drawing = buildDrawingXml(`
      <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="line"><wp:posOffset>0</wp:posOffset></wp:positionV>
    `);
    const parser = new TextBoxParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBeUndefined();
  });
});

describe('ShapeParser - anchor position', () => {
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

  function buildShapeDrawingXml(anchorContent: string): Element {
    const xml = `<w:drawing
        xmlns:w="${W}"
        xmlns:wp="${WP}"
        xmlns:wps="${WPS}"
        xmlns:a="${A}"
        xmlns:mc="${MC}">
      <wp:anchor>
        ${anchorContent}
        <wp:extent cx="914400" cy="457200"/>
        <a:graphic>
          <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp>
              <wps:spPr>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                <a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>
              </wps:spPr>
            </wps:wsp>
          </a:graphicData>
        </a:graphic>
      </wp:anchor>
    </w:drawing>`;
    return new DOMParser().parseFromString(xml, 'text/xml').documentElement;
  }

  it('sets position:absolute with right:0 and bottom:0 for page-relative align right/bottom shape anchor', () => {
    const drawing = buildShapeDrawingXml(`
      <wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>
    `);
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.right).toBe('0');
    expect(result?.style.bottom).toBe('0');
  });

  it('sets left and top from posOffset in EMU for page-relative shape anchor', () => {
    // 914400 EMU = 96px
    const drawing = buildShapeDrawingXml(`
      <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionV>
    `);
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.left).toBe('96px');
    expect(result?.style.top).toBe('48px');
  });

  it('does not set position:absolute when shape anchor is column-relative', () => {
    const drawing = buildShapeDrawingXml(`
      <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="line"><wp:posOffset>0</wp:posOffset></wp:positionV>
    `);
    const parser = new ShapeParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.style.position).toBeUndefined();
  });
});

describe('DiagramParser', () => {
  it('parses diagram drawing metadata and labels', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:docPr name="Org Chart" />
        <wp:extent cx="285750" cy="190500" />
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
            <a:t>CEO</a:t>
            <a:t>Engineering</a:t>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new DiagramParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Diagram);
    expect(result && 'title' in result ? result.title : '').toBe('Org Chart');
    expect(result && 'items' in result ? result.items : []).toEqual(['CEO', 'Engineering']);
  });
});

describe('WordprocessingGroupParser', () => {
  it('maps page-relative anchor position and spacing onto group style', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <wp:anchor distT="9525" distL="19050" behindDoc="0">
          <wp:positionH relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionH>
          <wp:positionV relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionV>
          <wp:extent cx="1905000" cy="952500"/>
          <a:graphic>
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
              <wpg:wgp>
                <wpg:grpSpPr><a:xfrm><a:chOff x="0" y="0"/></a:xfrm></wpg:grpSpPr>
                <wps:wsp>
                  <wps:spPr>
                    <a:xfrm><a:off x="0" y="0"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </wps:spPr>
                </wps:wsp>
              </wpg:wgp>
            </a:graphicData>
          </a:graphic>
        </wp:anchor>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new WordprocessingGroupParser();
    const result = parser.parse(drawing, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.ShapeGroup);
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.isPageRelative).toBe(true);
    expect(result?.style.left).toBe('48px');
    expect(result?.style.top).toBe('96px');
    expect(result?.style.marginTop).toBe('1px');
    expect(result?.style.marginLeft).toBe('2px');
    expect(result?.style.zIndex).toBe('1');
  });
});
