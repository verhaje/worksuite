import { describe, it, expect } from 'vitest';
import { WordChartParser } from '../../../src/word/parsers/WordChartParser';
import { ElementType, type IParseContext, type IStyleResolver } from '../../../src/word/interfaces';
import { ChartElement } from '../../../src/word/models';
import type { ChartData } from '../../../src/spreadsheet/types';

const stubStyleResolver: IStyleResolver = {
  load() {},
  resolveRunStyle() { return {}; },
  resolveParagraphStyle() { return {}; },
  getDocDefaultRunProps() { return {}; },
  getDocDefaultParagraphProps() { return {}; },
  getDefaultRunPropsForParagraphStyle() { return {}; },
  resolveTableStyle() { return null; },
};

const stubChartData: ChartData = {
  type: 'bar',
  title: 'Test Chart',
  series: [{ name: 'Series 1', points: [{ label: 'A', value: 10 }], color: '#4472C4' }],
  categories: ['A'],
  usesCache: true,
};

const chartMap = new Map<string, ChartData>([['rId5', stubChartData]]);

const context: IParseContext = {
  styleMap: new Map(),
  styleResolver: stubStyleResolver,
  imageMap: new Map(),
  chartMap,
  numberingMap: new Map(),
  elementParsers: [],
  parseChildren: () => [],
};

describe('WordChartParser', () => {
  const parser = new WordChartParser();

  function makeDrawingXml(relId: string, cx = '4572000', cy = '2743200'): Element {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <wp:inline>
          <wp:extent cx="${cx}" cy="${cy}" />
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart r:id="${relId}" />
            </a:graphicData>
          </a:graphic>
        </wp:inline>
      </w:drawing>
    `;
    return new DOMParser().parseFromString(xml, 'text/xml').documentElement;
  }

  it('canParse returns true for a drawing with chart graphicData URI', () => {
    const node = makeDrawingXml('rId5');
    expect(parser.canParse(node)).toBe(true);
  });

  it('canParse returns false for a non-drawing node', () => {
    const xml = `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" />`;
    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    expect(parser.canParse(node)).toBe(false);
  });

  it('canParse returns false for a drawing with non-chart graphicData URI', () => {
    const xml = `
      <w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram" />
        </a:graphic>
      </w:drawing>
    `;
    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    expect(parser.canParse(node)).toBe(false);
  });

  it('parse returns a ChartElement with chart data from context.chartMap', () => {
    const node = makeDrawingXml('rId5');
    const result = parser.parse(node, context);

    expect(result).not.toBeNull();
    expect(result?.type).toBe(ElementType.Chart);
    const chart = result as ChartElement;
    expect(chart.chartData).toBe(stubChartData);
    expect(chart.chartData.type).toBe('bar');
    expect(chart.chartData.title).toBe('Test Chart');
  });

  it('parse sets width and height from extent EMU values', () => {
    // cx=4572000 EMU → 480px, cy=2743200 EMU → 288px
    const node = makeDrawingXml('rId5', '4572000', '2743200');
    const result = parser.parse(node, context) as ChartElement;

    expect(result.style.width).toBe('480px');
    expect(result.style.height).toBe('288px');
  });

  it('parse returns null when relId is not found in chartMap', () => {
    const node = makeDrawingXml('rId99');
    const result = parser.parse(node, context);
    expect(result).toBeNull();
  });

  it('parse returns null when context has no chartMap', () => {
    const noChartContext: IParseContext = { ...context, chartMap: undefined };
    const node = makeDrawingXml('rId5');
    const result = parser.parse(node, noChartContext);
    expect(result).toBeNull();
  });
});
