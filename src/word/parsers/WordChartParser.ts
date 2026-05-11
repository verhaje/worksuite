import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { ChartElement } from '../models';
import { NAMESPACES } from './namespaces';

const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/**
 * Parses <w:drawing> nodes that reference DOCX chart parts (c:chart r:id="rIdN").
 * Requires the IParseContext to contain a pre-resolved chartMap (relId → ChartData).
 */
export class WordChartParser implements IElementParser {
  canParse(node: Element): boolean {
    if (node.localName !== 'drawing' || node.namespaceURI !== NAMESPACES.w) return false;
    const graphicData = node.getElementsByTagNameNS(NAMESPACES.a, 'graphicData').item(0);
    return graphicData?.getAttribute('uri') === CHART_URI;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    if (!context.chartMap) return null;

    const graphicData = node.getElementsByTagNameNS(NAMESPACES.a, 'graphicData').item(0);
    if (!graphicData) return null;

    // <c:chart r:id="rId5" xmlns:c="...chart" xmlns:r="...relationships" />
    const chartRef = graphicData.getElementsByTagNameNS(NAMESPACES.c, 'chart').item(0);
    if (!chartRef) return null;

    const relId =
      chartRef.getAttributeNS(NAMESPACES.r, 'id') ??
      chartRef.getAttribute('r:id');
    if (!relId) return null;

    const chartData = context.chartMap.get(relId);
    if (!chartData) return null;

    const style: IStyleProperties = {};

    const extent = node.getElementsByTagNameNS(NAMESPACES.wp, 'extent').item(0);
    if (extent) {
      const cx = extent.getAttribute('cx');
      const cy = extent.getAttribute('cy');
      // EMU → pixels (914400 EMU per inch, 96 px per inch → 9525 EMU per pixel)
      if (cx) style.width = `${Math.round(parseInt(cx, 10) / 9525)}px`;
      if (cy) style.height = `${Math.round(parseInt(cy, 10) / 9525)}px`;
    }

    return new ChartElement(chartData, style);
  }
}
