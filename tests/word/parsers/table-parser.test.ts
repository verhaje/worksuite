import { describe, it, expect } from 'vitest';
import { TableParser } from '../../../src/word/parsers/TableParser';
import type { IParseContext, IStyleResolver } from '../../../src/word/interfaces';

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

describe('TableParser', () => {
  it('parses table borders and shading from tblPr', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblW w:w="5000" w:type="dxa"/>
          <w:shd w:fill="EEF2FF"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="16" w:color="336699"/>
            <w:left w:val="dashed" w:sz="8" w:color="00AA00"/>
            <w:bottom w:val="double" w:sz="12" w:color="AA0000"/>
            <w:right w:val="dotted" w:sz="8" w:color="555555"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    expect(result.style.width).toBe('250pt');
    expect(result.style.backgroundColor).toBe('#EEF2FF');
    expect(result.style.borderTop).toContain('#336699');
    expect(result.style.borderLeft).toContain('dashed');
    expect(result.style.borderBottom).toContain('double');
    expect(result.style.borderRight).toContain('dotted');
  });

  it('parses table alignment and indentation from tblPr', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblW w:w="2400" w:type="dxa"/>
          <w:tblInd w:w="720" w:type="dxa"/>
          <w:jc w:val="left"/>
        </w:tblPr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    expect(result.style.width).toBe('120pt');
    expect(result.style.marginLeft).toBe('36pt');
    expect(result.style.marginRight).toBe('auto');
  });

  it('parses floating table offsets from tblpPr', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblW w:w="5000" w:type="dxa"/>
          <w:tblpPr w:horzAnchor="margin" w:vertAnchor="text" w:tblpY="-74" w:leftFromText="141" w:rightFromText="141"/>
        </w:tblPr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    expect(result.style.position).toBe('relative');
    expect(result.style.top).toBe('-3.7pt');
    expect(result.style.marginLeft).toBe('7.05pt');
    expect(result.style.marginRight).toBe('7.05pt');
  });

  it('preserves table style identity from tblPr', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblStyle w:val="TableGrid"/>
        </w:tblPr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    expect(result.tableStyleId).toBe('TableGrid');
  });

  it('parses cell borders and fills from tcPr', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblBorders>
            <w:top w:val="single" w:sz="8" w:color="000000"/>
            <w:left w:val="single" w:sz="8" w:color="000000"/>
            <w:bottom w:val="single" w:sz="8" w:color="000000"/>
            <w:right w:val="single" w:sz="8" w:color="000000"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tr>
          <w:tc>
            <w:tcPr>
              <w:tcBorders>
                <w:top w:val="double" w:sz="16" w:color="AA0000"/>
                <w:left w:val="dashed" w:sz="8" w:color="00AA00"/>
              </w:tcBorders>
              <w:tcMar>
                <w:top w:w="40" w:type="dxa"/>
                <w:right w:w="120" w:type="dxa"/>
                <w:bottom w:w="80" w:type="dxa"/>
                <w:left w:w="160" w:type="dxa"/>
              </w:tcMar>
              <w:shd w:fill="FFF2CC"/>
              <w:vAlign w:val="center"/>
            </w:tcPr>
            <w:p/>
          </w:tc>
        </w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);
    const row = result.children[0];
    const cell = row.children[0];

    expect(cell.style.borderTop).toContain('double');
    expect(cell.style.borderTop).toContain('#AA0000');
    expect(cell.style.borderLeft).toContain('dashed');
    expect(cell.style.borderLeft).toContain('#00AA00');
    expect(cell.style.backgroundColor).toBe('#FFF2CC');
    expect(cell.style.verticalAlign).toBe('center');
    expect(cell.style.paddingTop).toBe('2pt');
    expect(cell.style.paddingRight).toBe('6pt');
    expect(cell.style.paddingBottom).toBe('4pt');
    expect(cell.style.paddingLeft).toBe('8pt');
  });

  it('marks header and footer table rows for styling hooks', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tr>
          <w:trPr><w:tblHeader/></w:trPr>
          <w:tc><w:p/></w:tc>
        </w:tr>
        <w:tr>
          <w:trPr><w:cnfStyle w:lastRow="1"/></w:trPr>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    expect((result.children[0] as any).isHeader).toBe(true);
    expect((result.children[0] as any).isFooter).toBe(false);
    expect((result.children[1] as any).isFooter).toBe(true);
  });

  it('parses vertical merge metadata and computes row span for restart cells', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tr>
          <w:tc>
            <w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
            <w:p/>
          </w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
        <w:tr>
          <w:tc>
            <w:tcPr><w:vMerge/></w:tcPr>
            <w:p/>
          </w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    const firstRow = result.children[0] as any;
    const secondRow = result.children[1] as any;
    const restartCell = firstRow.children[0];
    const continuationCell = secondRow.children[0];

    expect(restartCell.verticalMerge).toBe('restart');
    expect(restartCell.rowSpan).toBe(2);
    expect(continuationCell.verticalMerge).toBe('continue');
    expect(continuationCell.rowSpan).toBe(1);
  });

  it('parses table grid column widths and row heights', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblGrid>
          <w:gridCol w:w="2400"/>
          <w:gridCol w:w="3600"/>
        </w:tblGrid>
        <w:tr>
          <w:trPr><w:trHeight w:val="480" w:hRule="exact"/></w:trPr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);
    const row = result.children[0] as any;

    expect(result.columnWidths).toEqual(['120pt', '180pt']);
    expect(row.style.height).toBe('24pt');
    expect(row.heightRule).toBe('exact');
  });

  it('applies insideH/insideV borders to interior cells based on position', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblBorders>
            <w:top    w:val="single" w:sz="8" w:color="111111"/>
            <w:bottom w:val="single" w:sz="8" w:color="222222"/>
            <w:left   w:val="single" w:sz="8" w:color="333333"/>
            <w:right  w:val="single" w:sz="8" w:color="444444"/>
            <w:insideH w:val="single" w:sz="4" w:color="AAAAAA"/>
            <w:insideV w:val="single" w:sz="4" w:color="BBBBBB"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;

    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const parser = new TableParser();
    const result = parser.parse(node, context);

    const topLeftCell    = (result.children[0] as any).children[0];
    const topRightCell   = (result.children[0] as any).children[1];
    const bottomLeftCell = (result.children[1] as any).children[0];

    // Top-left: outer top + outer left
    expect(topLeftCell.style.borderTop).toContain('#111111');
    expect(topLeftCell.style.borderLeft).toContain('#333333');
    expect(topLeftCell.style.borderBottom).toContain('#AAAAAA'); // insideH
    expect(topLeftCell.style.borderRight).toContain('#BBBBBB');  // insideV

    // Top-right: outer top + outer right
    expect(topRightCell.style.borderTop).toContain('#111111');
    expect(topRightCell.style.borderRight).toContain('#444444');
    expect(topRightCell.style.borderLeft).toContain('#BBBBBB');  // insideV

    // Bottom-left: outer bottom + outer left
    expect(bottomLeftCell.style.borderBottom).toContain('#222222');
    expect(bottomLeftCell.style.borderLeft).toContain('#333333');
    expect(bottomLeftCell.style.borderTop).toContain('#AAAAAA'); // insideH
  });

  it('resolves borders from a named table style when no inline tblBorders are present', () => {
    const resolvedStyle = {
      borders: {
        borderTop: '2px solid #0000FF',
        borderBottom: '2px solid #0000FF',
        borderLeft: '2px solid #0000FF',
        borderRight: '2px solid #0000FF',
        borderInsideH: '1px solid #0000FF',
        borderInsideV: '1px solid #0000FF',
      },
      cellMargins: { paddingTop: '5pt', paddingLeft: '5pt', paddingBottom: '5pt', paddingRight: '5pt' },
      conditionalFormats: new Map(),
    };
    const styleResolver: IStyleResolver = {
      ...stubStyleResolver,
      resolveTableStyle() { return resolvedStyle; },
    };
    const ctx = { ...context, styleResolver };

    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblStyle w:val="MyStyle"/>
        </w:tblPr>
        <w:tr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;
    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const result = new TableParser().parse(node, ctx);

    // Table style borders applied to table-style object
    expect(result.style.borderTop).toBe('2px solid #0000FF');
    // Cell should use style borders with position-aware selection
    const leftCell  = (result.children[0] as any).children[0];
    const rightCell = (result.children[0] as any).children[1];
    expect(leftCell.style.borderLeft).toBe('2px solid #0000FF');   // outer
    expect(leftCell.style.borderRight).toBe('1px solid #0000FF');  // insideV
    expect(rightCell.style.borderRight).toBe('2px solid #0000FF'); // outer
    // Cell margins from style
    expect(leftCell.style.paddingTop).toBe('5pt');
  });

  it('applies firstRow conditional format slot to header row cells', () => {
    const resolvedStyle = {
      borders: {
        borderTop: '1px solid #000000',
        borderBottom: '1px solid #000000',
        borderLeft: '1px solid #000000',
        borderRight: '1px solid #000000',
        borderInsideH: '1px solid #888888',
        borderInsideV: '1px solid #888888',
      },
      cellMargins: {},
      conditionalFormats: new Map([
        ['firstRow', {
          borders: { borderBottom: '3px solid #FF0000', borderInsideV: 'none' },
          backgroundColor: '#FFEEEE',
        }],
      ]),
    };
    const styleResolver: IStyleResolver = {
      ...stubStyleResolver,
      resolveTableStyle() { return resolvedStyle; },
    };
    const ctx = { ...context, styleResolver };

    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr>
          <w:tblStyle w:val="MyStyle"/>
          <w:tblLook w:firstRow="1"/>
        </w:tblPr>
        <w:tr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p/></w:tc>
          <w:tc><w:p/></w:tc>
        </w:tr>
      </w:tbl>
    `;
    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const result = new TableParser().parse(node, ctx);

    const headerLeft  = (result.children[0] as any).children[0];
    const headerRight = (result.children[0] as any).children[1];
    const bodyLeft    = (result.children[1] as any).children[0];

    // firstRow slot: thicker bottom border + insideV=none
    expect(headerLeft.style.borderBottom).toBe('3px solid #FF0000');
    expect(headerLeft.style.backgroundColor).toBe('#FFEEEE');
    // Interior columns get insideV from slot ('none'), not the style's #888888
    expect(headerRight.style.borderLeft).toBe('none');
    // Body row NOT affected by firstRow slot
    expect(bodyLeft.style.borderTop).toContain('#888888'); // insideH separates rows
  });

  it('does not treat nested table rows/cells as columns of the parent table', () => {
    const xml = `
      <w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tblPr/>
        <w:tblGrid>
          <w:gridCol w:w="5000"/>
        </w:tblGrid>
        <w:tr>
          <w:tc>
            <w:tbl>
              <w:tblPr/>
              <w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>
              <w:tr>
                <w:tc><w:p/></w:tc>
                <w:tc><w:p/></w:tc>
              </w:tr>
            </w:tbl>
          </w:tc>
        </w:tr>
      </w:tbl>
    `;
    const node = new DOMParser().parseFromString(xml, 'text/xml').documentElement;
    const tableParser = new TableParser();
    // parseChildren needs to parse the nested tbl
    const ctxWithParser: IParseContext = {
      ...context,
      elementParsers: [tableParser],
      parseChildren(parent) {
        const results: any[] = [];
        for (const child of Array.from(parent.childNodes)) {
          if (!(child instanceof Element)) continue;
          if (tableParser.canParse(child)) {
            const el = tableParser.parse(child, ctxWithParser);
            if (el) results.push(el);
          }
        }
        return results;
      },
    };
    const result = tableParser.parse(node, ctxWithParser);

    // Outer table should have exactly 1 row (NOT 2 - the nested row must not leak)
    expect(result.children).toHaveLength(1);

    // The one outer row should have exactly 1 cell (NOT 3)
    const outerRow = result.children[0] as any;
    expect(outerRow.children).toHaveLength(1);
  });
});