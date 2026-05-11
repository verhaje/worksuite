// @vitest-environment jsdom
import { describe, it, expect } from 'vitest';
import { SheetParser } from '../../src/spreadsheet/workbook/SheetParser';

const drawingXml = `
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:row>3</xdr:row></xdr:to>
    <xdr:pic>
      <xdr:blipFill><a:blip r:embed="rId1" /></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:row>4</xdr:row></xdr:from>
    <xdr:to><xdr:col>5</xdr:col><xdr:row>7</xdr:row></xdr:to>
    <xdr:sp>
      <xdr:spPr>
        <a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="FFE599" /></a:solidFill>
        <a:ln w="12700"><a:solidFill><a:srgbClr val="AA0000" /></a:solidFill></a:ln>
      </xdr:spPr>
      <xdr:txBody>
        <a:p><a:r><a:t>Go</a:t></a:r></a:p>
      </xdr:txBody>
    </xdr:sp>
  </xdr:twoCellAnchor>
</xdr:wsDr>`;

const sheetXml = `
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="2" max="3" width="20" />
  </cols>
  <sheetData>
    <row r="1" ht="15" />
    <row r="3" ht="30" />
  </sheetData>
</worksheet>`;

describe('SheetParser drawing shape support', () => {
  it('parses image and geometric shape anchors from drawing XML', () => {
    const drawingDoc = new DOMParser().parseFromString(drawingXml, 'text/xml');
    const parsed = (SheetParser as any).parseDrawing(drawingDoc) as {
      images: Array<{ embed: string; from: { col: number; row: number }; to: { col: number; row: number }; type: string }>;
      shapes: Array<{
        shapeType: string;
        from: { col: number; row: number };
        to: { col: number; row: number };
        fillColor?: string;
        strokeColor?: string;
        strokeWidth?: number;
        text?: string;
      }>;
    };

    expect(parsed.images).toHaveLength(1);
    expect(parsed.images[0]).toMatchObject({
      embed: 'rId1',
      from: { col: 1, row: 1 },
      to: { col: 3, row: 4 },
      type: 'twoCellAnchor',
    });

    expect(parsed.shapes).toHaveLength(1);
    expect(parsed.shapes[0]).toMatchObject({
      shapeType: 'rightArrow',
      from: { col: 4, row: 5 },
      to: { col: 6, row: 8 },
      fillColor: 'FFE599',
      strokeColor: 'AA0000',
      text: 'Go',
    });
    expect(parsed.shapes[0].strokeWidth).toBe(1);
  });

  it('parses column widths and row heights to pixel maps', () => {
    const sheetDoc = new DOMParser().parseFromString(sheetXml, 'text/xml');

    const columnWidths = SheetParser.parseColumnWidths(sheetDoc);
    const rowHeights = SheetParser.parseRowHeights(sheetDoc);

    expect(columnWidths.get(2)).toBe(140); // width 20 * 7px
    expect(columnWidths.get(3)).toBe(140);
    expect(columnWidths.get(1)).toBeUndefined();

    expect(rowHeights.get(1)).toBe(20); // 15pt -> 20px
    expect(rowHeights.get(3)).toBe(40); // 30pt -> 40px
    expect(rowHeights.get(2)).toBeUndefined();
  });
});
