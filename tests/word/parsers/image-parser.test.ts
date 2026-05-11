import { describe, it, expect } from 'vitest';
import { ImageParser } from '../../../src/word/parsers/ImageParser';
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

function createContext(imageId: string, imageSrc: string, themeColorMap?: Map<string, string>): IParseContext {
  return {
    styleMap: new Map(),
    styleResolver: stubStyleResolver,
    imageMap: new Map([[imageId, imageSrc]]),
    themeColorMap,
    numberingMap: new Map(),
    elementParsers: [],
    parseChildren: () => [],
  };
}

describe('ImageParser', () => {
  it('parses image size, position, border and background styles', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <wp:anchor distT="9525" distB="19050" distL="28575" distR="38100">
          <wp:positionH>
            <wp:align>center</wp:align>
            <wp:posOffset>9525</wp:posOffset>
          </wp:positionH>
          <wp:positionV>
            <wp:posOffset>19050</wp:posOffset>
          </wp:positionV>
        </wp:anchor>
        <wp:extent cx="95250" cy="190500" />
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdImg1" />
              </pic:blipFill>
              <pic:spPr>
                <a:solidFill>
                  <a:srgbClr val="00FF00" />
                </a:solidFill>
                <a:ln w="9525">
                  <a:solidFill>
                    <a:srgbClr val="FF0000" />
                  </a:solidFill>
                  <a:prstDash val="dash" />
                </a:ln>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();

    const result = parser.parse(drawing, createContext('rIdImg1', 'blob:img-src'));

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Image);
    expect(result?.style.width).toBe('10px');
    expect(result?.style.height).toBe('20px');
    expect(result?.style.marginTop).toBe('1px');
    expect(result?.style.marginBottom).toBe('2px');
    expect(result?.style.marginLeft).toBe('auto');
    expect(result?.style.marginRight).toBe('auto');
    expect(result?.style.left).toBe('1px');
    expect(result?.style.top).toBe('2px');
    expect(result?.style.backgroundColor).toBe('#00FF00');
    expect(result?.style.borderTop).toContain('dashed');
    expect(result?.style.borderTop).toContain('#FF0000');
    expect(result?.style.float).toBe('none');
  });

  it('parses absolute positioning and right alignment for anchored image layout', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <wp:anchor simplePos="1" distL="9525" distR="9525">
          <wp:simplePos x="19050" y="28575" />
          <wp:positionH>
            <wp:align>right</wp:align>
          </wp:positionH>
          <wp:positionV>
            <wp:posOffset>9525</wp:posOffset>
          </wp:positionV>
        </wp:anchor>
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdImg2" />
              </pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdImg2', 'blob:right-image'));

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.left).toBe('2px');
    expect(result?.style.top).toBe('1px');
    expect(result?.style.float).toBe('right');
  });

  it('resolves scheme colors using theme color map when provided', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdImg3" />
              </pic:blipFill>
              <pic:spPr>
                <a:solidFill>
                  <a:schemeClr val="accent2" />
                </a:solidFill>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const themeMap = new Map<string, string>([['accent2', '#00AACC']]);

    const result = parser.parse(drawing, createContext('rIdImg3', 'blob:theme-img', themeMap));

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#00AACC');
  });

  it('uses wp14 relative size percentages when sizeRelH/sizeRelV are present', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <wp:anchor>
          <wp:extent cx="95250" cy="190500" />
          <wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>50000</wp14:pctWidth></wp14:sizeRelH>
          <wp14:sizeRelV relativeFrom="page"><wp14:pctHeight>25000</wp14:pctHeight></wp14:sizeRelV>
        </wp:anchor>
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill><a:blip r:embed="rIdImgRel" /></pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdImgRel', 'blob:relative-size'));

    expect(result).not.toBeNull();
    expect(result?.style.width).toBe('50%');
    expect(result?.style.height).toBe('25%');
  });

  it('marks page-relative anchored images and maps right/bottom alignments', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <wp:anchor behindDoc="0">
          <wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH>
          <wp:positionV relativeFrom="page"><wp:align>bottom</wp:align></wp:positionV>
        </wp:anchor>
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill><a:blip r:embed="rIdImgPageRel" /></pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdImgPageRel', 'blob:page-rel'));

    expect(result).not.toBeNull();
    expect(result?.style.position).toBe('absolute');
    expect(result?.style.isPageRelative).toBe(true);
    expect(result?.style.right).toBe('0');
    expect(result?.style.bottom).toBe('0');
    expect(result?.style.zIndex).toBe('1');
  });

  it('applies tint transform to scheme colors', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdImg4" />
              </pic:blipFill>
              <pic:spPr>
                <a:solidFill>
                  <a:schemeClr val="accent1">
                    <a:tint val="50000" />
                  </a:schemeClr>
                </a:solidFill>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const themeMap = new Map<string, string>([['accent1', '#1188CC']]);

    const result = parser.parse(drawing, createContext('rIdImg4', 'blob:tint-img', themeMap));

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#88C4E6');
  });

  it('uses theme format scheme fillRef and lnRef from a:style when pic spPr has no direct fill/line', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdImg5" />
              </pic:blipFill>
              <pic:spPr>
                <a:style>
                  <a:lnRef idx="1"><a:schemeClr val="accent2" /></a:lnRef>
                  <a:fillRef idx="1"><a:schemeClr val="accent2" /></a:fillRef>
                </a:style>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();

    const result = parser.parse(
      drawing,
      {
        ...createContext('rIdImg5', 'blob:style-ref-img', new Map<string, string>([['accent2', '#CC6600']])),
        themeFormatScheme: {
          fillStyles: [{ type: 'solid', color: '#CC6600' }],
          lineStyles: [{ widthPx: 3, color: '#CC6600', borderStyle: 'dashed' }],
          effectStyles: [],
        },
      },
    );

    expect(result).not.toBeNull();
    expect(result?.style.backgroundColor).toBe('#CC6600');
    expect(result?.style.borderTop).toBe('3px dashed #CC6600');
  });

  it('parses outer shadow effect from <a:effectLst><a:outerShdw>', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill><a:blip r:embed="rIdShadow" /></pic:blipFill>
              <pic:spPr>
                <a:effectLst>
                  <a:outerShdw blurRad="38100" dist="28575" dir="2700000" rotWithShape="0">
                    <a:srgbClr val="FF0000">
                      <a:alpha val="50000" />
                    </a:srgbClr>
                  </a:outerShdw>
                </a:effectLst>
              </pic:spPr>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdShadow', 'blob:shadow-img'));

    expect(result).not.toBeNull();
    expect(result?.style.shadowColor).toBe('#FF0000');
    expect(result?.style.shadowOpacity).toBe('0.50');
    expect(result?.style.shadowBlur).toBe('4px');
  });

  it('parses crop values from <a:srcRect>', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdCrop" />
                <a:srcRect l="10000" t="20000" r="5000" b="15000" />
              </pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdCrop', 'blob:crop-img'));

    expect(result).not.toBeNull();
    expect(result?.style.cropLeft).toBe(10);
    expect(result?.style.cropTop).toBe(20);
    expect(result?.style.cropRight).toBe(5);
    expect(result?.style.cropBottom).toBe(15);
  });

  it('parses transparency from <a:alphaModFix> on the blip', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:blipFill>
                <a:blip r:embed="rIdTransp">
                  <a:alphaModFix amt="70000" />
                </a:blip>
              </pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new ImageParser();
    const result = parser.parse(drawing, createContext('rIdTransp', 'blob:transp-img'));

    expect(result).not.toBeNull();
    expect(result?.style.opacity).toBe('0.70');
  });

  it('parses hyperlink from <a:hlinkClick> using relMap', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <a:graphic>
          <a:graphicData>
            <pic:pic>
              <pic:nvPicPr>
                <pic:cNvPr id="1" name="Picture 1">
                  <a:hlinkClick r:id="rIdLink" />
                </pic:cNvPr>
              </pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdLink2" /></pic:blipFill>
            </pic:pic>
          </a:graphicData>
        </a:graphic>
      </w:drawing>
    `;

    const drawing = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const relMap = new Map([['rIdLink', 'https://example.com'], ['rIdLink2', 'blob:hyperlink-img']]);
    const parser = new ImageParser(relMap);
    const result = parser.parse(drawing, createContext('rIdLink2', 'blob:hyperlink-img'));

    expect(result).not.toBeNull();
    expect(result?.style.hyperlinkHref).toBe('https://example.com');
  });
});
