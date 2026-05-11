import type {
  ShapeFill, TableShape, TableCell, TextDefaultsProvider, HexColor,
} from '../types';
import type { BackgroundExtractor } from './background-extractor';
import type { ThemeExtractor } from './theme-extractor';
import { ShapeParser } from './shape-parser';

interface TableStyleEntry {
  whole: ShapeFill;
  band1H: ShapeFill;
  band2H: ShapeFill;
  band1V: ShapeFill;
  band2V: ShapeFill;
  firstRow: ShapeFill;
  lastRow: ShapeFill;
  firstCol: ShapeFill;
  lastCol: ShapeFill;
}

interface StyleContext {
  tableStyle: TableStyleEntry | null;
  rowCount: number;
  colCount: number;
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  bandRow: boolean;
  bandCol: boolean;
  headerCount?: number;
}

interface CellBorders {
  left: { color: HexColor | null; width: number } | null;
  right: { color: HexColor | null; width: number } | null;
  top: { color: HexColor | null; width: number } | null;
  bottom: { color: HexColor | null; width: number } | null;
  all: { color: HexColor | null; width: number } | null;
}

interface CellMargins { l: number; r: number; t: number; b: number }

export class TableParser {
  private readonly tableStyles = new Map<string, TableStyleEntry>();
  private defaultTableStyleId: string | null = null;
  private _slideRels: Element[] | null = null;

  constructor(
    private readonly backgroundExtractor: BackgroundExtractor,
    private readonly themeExtractor: ThemeExtractor,
    private readonly shapeParser: ShapeParser,
  ) {}

  setTableStyles(xml: string, xmlParser: DOMParser = new DOMParser()): void {
    try {
      if (!xml) return;
      const doc = xmlParser.parseFromString(xml, 'text/xml');
      const styles = doc.getElementsByTagName('a:tblStyle');
      this.tableStyles.clear();
      this.defaultTableStyleId = doc.documentElement?.getAttribute('def') ?? null;

      const getFillFromTcStyle = (node: Element | undefined): ShapeFill => {
        if (!node) return null;
        const fill = node.getElementsByTagName('a:fill')[0];
        if (!fill) return null;
        const solid = fill.getElementsByTagName('a:solidFill')[0];
        if (solid) return this.backgroundExtractor.extractColor(solid);
        const grad = fill.getElementsByTagName('a:gradFill')[0];
        if (grad) return { type: 'gradient', gradient: this.backgroundExtractor.extractGradient(grad) };
        return null;
      };

      const section = (style: Element, name: string) =>
        style.getElementsByTagName(`a:${name}`)[0]?.getElementsByTagName('a:tcStyle')[0];

      for (const style of styles) {
        const id = style.getAttribute('styleId');
        if (!id) continue;
        this.tableStyles.set(id.toLowerCase(), {
          whole: getFillFromTcStyle(section(style, 'wholeTbl')),
          band1H: getFillFromTcStyle(section(style, 'band1H')),
          band2H: getFillFromTcStyle(section(style, 'band2H')),
          band1V: getFillFromTcStyle(section(style, 'band1V')),
          band2V: getFillFromTcStyle(section(style, 'band2V')),
          firstRow: getFillFromTcStyle(section(style, 'firstRow')),
          lastRow: getFillFromTcStyle(section(style, 'lastRow')),
          firstCol: getFillFromTcStyle(section(style, 'firstCol')),
          lastCol: getFillFromTcStyle(section(style, 'lastCol')),
        });
      }
    } catch (e) {
      console.warn('Failed to parse tableStyles.xml', e);
    }
  }

  parseTable(
    graphicFrame: Element,
    slideRels: Element[] = [],
    textDefaultsProvider: TextDefaultsProvider | null = null,
  ): TableShape | null {
    const tbl = graphicFrame.getElementsByTagName('a:tbl')[0];
    if (!tbl) return null;

    this._slideRels = slideRels;

    const shape: TableShape = {
      type: 'table',
      x: 0, y: 0, width: 100, height: 100, rotation: 0,
      columnWidths: [], rowHeights: [], rows: [],
      borderColor: '#444', borderWidth: 1,
    };

    this.applyTransform(graphicFrame, shape);
    this.extractGrid(tbl, shape);
    this.extractRows(tbl, shape, textDefaultsProvider);
    this._slideRels = null;
    return shape;
  }

  applyTransform(graphicFrame: Element, shape: TableShape): void {
    let xfrm = graphicFrame.getElementsByTagName('p:xfrm')[0];
    if (!xfrm) xfrm = graphicFrame.getElementsByTagName('a:xfrm')[0];
    if (!xfrm) return;

    const slideWidthEmu = ShapeParser.SLIDE_WIDTH_EMU ?? 9144000;
    const slideHeightEmu = ShapeParser.SLIDE_HEIGHT_EMU ?? 5143500;

    const off = xfrm.getElementsByTagName('a:off')[0];
    const ext = xfrm.getElementsByTagName('a:ext')[0];

    if (off) {
      const x = parseInt(off.getAttribute('x') ?? '0', 10);
      const y = parseInt(off.getAttribute('y') ?? '0', 10);
      (shape as any).xEMU = x;
      (shape as any).yEMU = y;
      shape.x = (x / slideWidthEmu) * 100;
      shape.y = (y / slideHeightEmu) * 100;
    }

    if (ext) {
      const cx = parseInt(ext.getAttribute('cx') ?? '0', 10);
      const cy = parseInt(ext.getAttribute('cy') ?? '0', 10);
      (shape as any).cxEMU = cx;
      (shape as any).cyEMU = cy;
      shape.width = (cx / slideWidthEmu) * 100;
      shape.height = (cy / slideHeightEmu) * 100;
    }

    const rot = xfrm.getAttribute('rot');
    if (rot) shape.rotation = parseInt(rot, 10) / 60000;
  }

  extractGrid(tbl: Element, shape: TableShape): void {
    const grid = tbl.getElementsByTagName('a:tblGrid')[0];
    const gridCols = grid ? Array.from(grid.getElementsByTagName('a:gridCol')) : [];
    const colWidthsEmu = gridCols.map(col => parseInt(col.getAttribute('w') ?? '0', 10));
    const totalWidth = colWidthsEmu.reduce((sum, w) => sum + w, 0);
    if (colWidthsEmu.length > 0) {
      shape.columnWidths = colWidthsEmu.map(w => totalWidth > 0 ? (w / totalWidth) * 100 : 100 / colWidthsEmu.length);
    }
  }

  extractRows(tbl: Element, shape: TableShape, textDefaultsProvider: TextDefaultsProvider | null): void {
    const rows = Array.from(tbl.getElementsByTagName('a:tr'));
    if (rows.length === 0) return;

    const rowHeightsEmu = rows.map(r => parseInt(r.getAttribute('h') ?? '0', 10));
    const totalHeight = rowHeightsEmu.reduce((sum, h) => sum + h, 0);
    shape.rowHeights = rowHeightsEmu.map(h => totalHeight > 0 ? (h / totalHeight) * 100 : 100 / rows.length);

    const tblPr = tbl.getElementsByTagName('a:tblPr')[0];
    let tableStyleId = tblPr ? tblPr.getAttribute('tableStyleId') : null;
    if (!tableStyleId && this.defaultTableStyleId) tableStyleId = this.defaultTableStyleId;
    const tableStyle = tableStyleId ? this.tableStyles.get(tableStyleId.toLowerCase()) ?? null : null;

    const getBool = (val: string | null, defaultVal = false): boolean => {
      if (val === null || val === undefined) return defaultVal;
      const s = String(val).toLowerCase();
      return s === '1' || s === 'true' || s === 'on';
    };

    const firstRow = tblPr ? getBool(tblPr.getAttribute('firstRow'), true) : true;
    const lastRow = tblPr ? getBool(tblPr.getAttribute('lastRow'), false) : false;
    const firstCol = tblPr ? getBool(tblPr.getAttribute('firstCol'), false) : false;
    const lastCol = tblPr ? getBool(tblPr.getAttribute('lastCol'), false) : false;
    const bandRow = tblPr ? getBool(tblPr.getAttribute('bandRow'), false) : false;
    const bandCol = tblPr ? getBool(tblPr.getAttribute('bandCol'), false) : false;
    const headerCount = firstRow ? 1 : 0;
    const totalCols = rows[0]?.getElementsByTagName('a:tc')?.length ?? 0;

    for (let rowIdx = 0; rowIdx < rows.length; rowIdx++) {
      const row = rows[rowIdx];
      const cells = Array.from(row.children).filter(el => el.tagName === 'a:tc');
      const parsedCells: TableCell[] = cells.map((cell, colIdx) =>
        this.parseCell(cell, textDefaultsProvider, rowIdx, colIdx, headerCount, this._slideRels ?? [], {
          tableStyle,
          rowCount: rows.length,
          colCount: totalCols,
          firstRow, lastRow, firstCol, lastCol, bandRow, bandCol,
        }),
      );
      shape.rows.push({ cells: parsedCells } as any);
    }
  }

  parseCell(
    cell: Element,
    textDefaultsProvider: TextDefaultsProvider | null,
    rowIdx = 0,
    colIdx = 0,
    headerCount = 1,
    slideRels: Element[] = [],
    styleContext: StyleContext | null = null,
  ): TableCell {
    const tcPr = cell.getElementsByTagName('a:tcPr')[0];
    const txBody = cell.getElementsByTagName('a:txBody')[0];
    const level = (txBody && this.shapeParser.getParagraphLevel) ? this.shapeParser.getParagraphLevel(txBody) : 1;
    const textDefaults = textDefaultsProvider ? textDefaultsProvider('body', level) : null;
    const text: any = txBody ? this.shapeParser.extractShapeText(txBody, textDefaults, slideRels) : null;

    let fill = this.parseCellFill(tcPr);
    const borders = this.parseCellBorders(tcPr);
    const colSpan = tcPr ? parseInt(tcPr.getAttribute('gridSpan') ?? '1', 10) || 1 : 1;
    const rowSpan = tcPr ? parseInt(tcPr.getAttribute('rowSpan') ?? '1', 10) || 1 : 1;
    const margins = this.parseCellMargins(tcPr);
    const isHeader = rowIdx < headerCount;

    if ((!fill || fill === 'none') && styleContext?.tableStyle) {
      fill = this.getStyledFill(styleContext.tableStyle, {
        rowIdx, colIdx, headerCount,
        rowCount: styleContext.rowCount ?? 0,
        colCount: styleContext.colCount ?? 0,
        firstRow: styleContext.firstRow,
        lastRow: styleContext.lastRow,
        firstCol: styleContext.firstCol,
        lastCol: styleContext.lastCol,
        bandRow: styleContext.bandRow,
        bandCol: styleContext.bandCol,
      }) ?? null;
    }

    return {
      text: text ? { paragraphs: text } : null,
      fill,
      borders: {
        left: borders.left ?? undefined,
        right: borders.right ?? undefined,
        top: borders.top ?? undefined,
        bottom: borders.bottom ?? undefined,
      },
      colSpan,
      rowSpan,
      isHeader,
      marginTop: margins.t,
      marginBottom: margins.b,
      marginLeft: margins.l,
      marginRight: margins.r,
    };
  }

  getStyledFill(tableStyle: TableStyleEntry, ctx: {
    rowIdx: number; colIdx: number; headerCount?: number;
    rowCount: number; colCount: number;
    firstRow: boolean; lastRow: boolean; firstCol: boolean; lastCol: boolean;
    bandRow: boolean; bandCol: boolean;
  }): ShapeFill {
    if (!tableStyle) return null;
    const inFirstRow = ctx.firstRow && ctx.rowIdx === 0;
    const inLastRow = ctx.lastRow && ctx.rowIdx === ctx.rowCount - 1;
    const inFirstCol = ctx.firstCol && ctx.colIdx === 0;
    const inLastCol = ctx.lastCol && ctx.colIdx === ctx.colCount - 1;

    if (inFirstRow && tableStyle.firstRow) return tableStyle.firstRow;
    if (inLastRow && tableStyle.lastRow) return tableStyle.lastRow;
    if (inFirstCol && tableStyle.firstCol) return tableStyle.firstCol;
    if (inLastCol && tableStyle.lastCol) return tableStyle.lastCol;

    if (ctx.bandRow && ctx.rowIdx >= (ctx.headerCount ?? 0)) {
      const bandIndex = ctx.rowIdx - (ctx.headerCount ?? 0);
      if (bandIndex % 2 === 0 && tableStyle.band1H) return tableStyle.band1H;
      if (bandIndex % 2 === 1 && tableStyle.band2H) return tableStyle.band2H;
    }
    if (ctx.bandCol) {
      if (ctx.colIdx % 2 === 0 && tableStyle.band1V) return tableStyle.band1V;
      if (ctx.colIdx % 2 === 1 && tableStyle.band2V) return tableStyle.band2V;
    }
    return tableStyle.whole ?? null;
  }

  parseCellFill(tcPr: Element | undefined): ShapeFill {
    if (!tcPr) return null;
    if (tcPr.getElementsByTagName('a:noFill')[0]) return 'none';
    const solidFill = tcPr.getElementsByTagName('a:solidFill')[0];
    if (solidFill) return this.backgroundExtractor.extractColor(solidFill);
    const gradFill = tcPr.getElementsByTagName('a:gradFill')[0];
    if (gradFill) return { type: 'gradient', gradient: this.backgroundExtractor.extractGradient(gradFill) };
    return null;
  }

  parseCellBorders(tcPr: Element | undefined): CellBorders {
    const result: CellBorders = { left: null, right: null, top: null, bottom: null, all: null };
    if (!tcPr) return result;

    const borderMap: Record<string, keyof CellBorders> = {
      'a:lnL': 'left', 'a:lnR': 'right', 'a:lnT': 'top', 'a:lnB': 'bottom',
    };

    for (const [tag, side] of Object.entries(borderMap)) {
      const ln = tcPr.getElementsByTagName(tag)[0];
      if (ln) {
        const solidFill = ln.getElementsByTagName('a:solidFill')[0];
        const color = this.backgroundExtractor.extractColor(solidFill);
        const w = ln.getAttribute('w');
        const width = w ? (parseInt(w, 10) / 914400) * 96 : 1;
        result[side] = { color: color ?? '#444', width };
        if (!result.all) result.all = result[side];
      }
    }
    return result;
  }

  parseCellMargins(tcPr: Element | undefined): CellMargins {
    if (!tcPr) return { l: 8, r: 8, t: 4, b: 4 };
    const margins: CellMargins = { l: 8, r: 8, t: 4, b: 4 };
    const cellMar = tcPr.getElementsByTagName('a:cellMar')[0];
    if (cellMar) {
      const toPoints = (attr: string | null) => attr ? Math.round(parseInt(attr, 10) / 914400 * 72 * 16 / 10) : null;
      const l = toPoints(cellMar.getAttribute('l'));
      const r = toPoints(cellMar.getAttribute('r'));
      const t = toPoints(cellMar.getAttribute('t'));
      const b = toPoints(cellMar.getAttribute('b'));
      if (l !== null) margins.l = l;
      if (r !== null) margins.r = r;
      if (t !== null) margins.t = t;
      if (b !== null) margins.b = b;
    }
    return margins;
  }
}
