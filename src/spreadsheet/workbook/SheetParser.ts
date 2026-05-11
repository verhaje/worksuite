// SheetParser.ts - Parses sheet-level data structures

import type JSZip from 'jszip';
import type {
  SheetModel, ColumnStyleRange, ImageAnchor, ShapeAnchor, ChartAnchor,
  SharedFormulaEntry, SharedCellEntry, RangeRef,
  MergeAnchor, CellRef,
} from '../types';
import { mapOoxmlPresetShape } from '../../shared/shapes/ShapeGeometry';
import { XmlParser } from '../core/XmlParser';
import { CellReference } from '../core/CellReference';
import { ChartParser } from './ChartParser';

/**
 * Parses structural data from a sheet XML document: merge cells,
 * shared formulas, column styles, drawings, and images.
 */
export class SheetParser {
  /**
   * Build a complete SheetModel from a sheet XML document.
   */
  static buildSheetModel(sheetDoc: Document): SheetModel {
    const mergedRanges = SheetParser.parseMergeCells(sheetDoc);
    const { anchorMap, coveredMap } = SheetParser.buildMergedMaps(mergedRanges);
    const { sharedFormulas, sharedCells } = SheetParser.parseSharedFormulas(sheetDoc);
    const isProtected = SheetParser.parseSheetProtection(sheetDoc);
    return { mergedRanges, anchorMap, coveredMap, sharedFormulas, sharedCells, isProtected };
  }

  /**
   * Returns true when the worksheet XML contains a `<sheetProtection sheet="1">`
   * element (regardless of whether a password hash is also present).
   */
  static parseSheetProtection(sheetDoc: Document): boolean {
    const el = sheetDoc.getElementsByTagName('sheetProtection')[0];
    if (!el) return false;
    const sheet = el.getAttribute('sheet');
    // `sheet="1"` means the overall sheet layout is protected.  When the
    // attribute is absent but the element is present some tools still treat
    // the sheet as protected, so we treat presence of the element as sufficient.
    return sheet === '1' || sheet === null || sheet === undefined || sheet === '';
  }

  /**
   * Parse merge cell ranges from the sheet document.
   */
  static parseMergeCells(sheetDoc: Document): RangeRef[] {
    const mergeCellsNode = sheetDoc.getElementsByTagName('mergeCells')[0];
    if (!mergeCellsNode) return [];
    const mergeNodes = Array.from(mergeCellsNode.getElementsByTagName('mergeCell'));
    const ranges: RangeRef[] = [];
    mergeNodes.forEach((node) => {
      const sqref = node.getAttribute('ref') || node.getAttribute('sqref');
      if (!sqref) return;
      const parts = sqref.trim().split(/\s+/);
      parts.forEach((part) => {
        const { start, end } = CellReference.parseRangeRef(part);
        if (!start.row || !start.col || !end.row || !end.col) return;
        ranges.push({ start, end });
      });
    });
    return ranges;
  }

  /**
   * Build anchorMap and coveredMap from merge ranges.
   */
  static buildMergedMaps(mergedRanges: RangeRef[]): {
    anchorMap: Map<string, MergeAnchor>;
    coveredMap: Map<string, string>;
  } {
    const anchorMap = new Map<string, MergeAnchor>();
    const coveredMap = new Map<string, string>();
    mergedRanges.forEach(({ start, end }) => {
      const rowSpan = end.row - start.row + 1;
      const colSpan = end.col - start.col + 1;
      const anchorKey = CellReference.cellKey(start.row, start.col);
      anchorMap.set(anchorKey, { rowSpan, colSpan });
      for (let r = start.row; r <= end.row; r += 1) {
        for (let c = start.col; c <= end.col; c += 1) {
          if (r === start.row && c === start.col) continue;
          coveredMap.set(CellReference.cellKey(r, c), anchorKey);
        }
      }
    });
    return { anchorMap, coveredMap };
  }

  /**
   * Parse shared formulas and their cell associations.
   */
  static parseSharedFormulas(sheetDoc: Document): {
    sharedFormulas: Map<string, SharedFormulaEntry>;
    sharedCells: Map<string, SharedCellEntry>;
  } {
    const sharedFormulas = new Map<string, SharedFormulaEntry>();
    const sharedCells = new Map<string, SharedCellEntry>();
    const fNodes = Array.from(sheetDoc.getElementsByTagName('f'));

    fNodes.forEach((fNode) => {
      if (fNode.getAttribute('t') !== 'shared') return;
      const si = fNode.getAttribute('si');
      if (!si) return;
      const parent = fNode.parentNode as Element | null;
      if (!parent || parent.nodeName !== 'c') return;
      const cellRef = parent.getAttribute('r');
      if (!cellRef) return;
      const text = fNode.textContent || '';
      if (text && !sharedFormulas.has(si)) {
        sharedFormulas.set(si, { si, anchorRef: cellRef, baseFormula: text });
      }
      sharedCells.set(cellRef, { si });
    });

    sharedCells.forEach((info, cellRef) => {
      const entry = sharedFormulas.get(info.si);
      if (!entry) return;
      sharedCells.set(cellRef, { ...info, anchorRef: entry.anchorRef, baseFormula: entry.baseFormula });
    });

    return { sharedFormulas, sharedCells };
  }

  /**
   * Parse column widths from the sheet document.
   * Returns a map from 1-based column index to pixel width.
   * Excel stores column width in "character units" (~7px each).
   */
  static parseColumnWidths(sheetDoc: Document): Map<number, number> {
    const colsNode = sheetDoc.getElementsByTagName('cols')[0];
    const widths = new Map<number, number>();
    if (!colsNode) return widths;
    Array.from(colsNode.getElementsByTagName('col')).forEach((col) => {
      const min = parseInt(col.getAttribute('min') || '0', 10);
      const max = parseInt(col.getAttribute('max') || '0', 10);
      const w = parseFloat(col.getAttribute('width') || '0');
      if (!min || !max || !w) return;
      const px = Math.round(w * 7);
      for (let c = min; c <= max; c++) widths.set(c, px);
    });
    return widths;
  }

  /**
   * Parse row heights from the sheet document.
   * Returns a map from 1-based row index to pixel height.
   * Excel stores row height in points (1pt ≈ 1.333px).
   */
  static parseRowHeights(sheetDoc: Document): Map<number, number> {
    const heights = new Map<number, number>();
    Array.from(sheetDoc.getElementsByTagName('row')).forEach((row) => {
      const r = parseInt(row.getAttribute('r') || '0', 10);
      const ht = parseFloat(row.getAttribute('ht') || '0');
      if (r && ht) heights.set(r, Math.round(ht * 4 / 3));
    });
    return heights;
  }

  /**
   * Parse column style definitions from the sheet document.
   */
  static parseColumnStyles(sheetDoc: Document): ColumnStyleRange[] {
    const colsNode = sheetDoc.getElementsByTagName('cols')[0];
    if (!colsNode) return [];
    const colNodes = Array.from(colsNode.getElementsByTagName('col'));
    const ranges: ColumnStyleRange[] = [];
    colNodes.forEach((col) => {
      const min = parseInt(col.getAttribute('min') || '0', 10);
      const max = parseInt(col.getAttribute('max') || '0', 10);
      const style = col.getAttribute('style');
      if (!min || !max || style == null) return;
      ranges.push({ min, max, style });
    });
    return ranges;
  }

  /**
   * Load sheet-level relationships.
   */
  static async loadSheetRelationships(zip: JSZip, sheetTarget: string): Promise<Map<string, string>> {
    // OOXML stores relationship files in a _rels sub-directory alongside the
    // source file, e.g. xl/worksheets/_rels/sheet1.xml.rels
    const relsPath = sheetTarget.replace(/([^/]+)$/, '_rels/$1.rels');
    try {
      const relsDoc = await XmlParser.readZipXml(zip, relsPath);
      return XmlParser.buildRelationshipMap(relsDoc);
    } catch {
      return new Map();
    }
  }

  /**
   * Load drawing anchors from a drawing XML document.
   */
  static async loadDrawing(
    zip: JSZip,
    drawingTarget: string
  ): Promise<{ images: ImageAnchor[]; shapes: ShapeAnchor[] }> {
    try {
      const drawingDoc = await XmlParser.readZipXml(zip, drawingTarget);
      return SheetParser.parseDrawing(drawingDoc);
    } catch {
      return { images: [], shapes: [] };
    }
  }

  /**
   * Load a media file as a data URL.
   * @param mediaPath - fully resolved path inside the zip, e.g. "xl/media/image1.png"
   */
  static async loadMedia(zip: JSZip, mediaPath: string): Promise<string | null> {
    try {
      const mediaFile = zip.file(mediaPath);
      if (!mediaFile) return null;
      const data = await mediaFile.async('base64');
      const ext = mediaPath.split('.').pop()?.toLowerCase() || 'png';
      const mimeMap: Record<string, string> = {
        png: 'image/png',
        jpg: 'image/jpeg',
        jpeg: 'image/jpeg',
        gif: 'image/gif',
        bmp: 'image/bmp',
        svg: 'image/svg+xml',
        webp: 'image/webp',
        emf: 'image/x-emf',
        wmf: 'image/x-wmf',
        tiff: 'image/tiff',
        tif: 'image/tiff',
      };
      const mime = mimeMap[ext] || 'image/png';
      return `data:${mime};base64,${data}`;
    } catch {
      return null;
    }
  }

  /**
   * Load the relationship map for a drawing XML file.
   */
  static async loadDrawingRelationships(
    zip: JSZip,
    drawingTarget: string
  ): Promise<Map<string, string>> {
    const relsPath = drawingTarget.replace(/([^/]+)$/, '_rels/$1.rels');
    try {
      const relsDoc = await XmlParser.readZipXml(zip, relsPath);
      return XmlParser.buildRelationshipMap(relsDoc);
    } catch {
      return new Map();
    }
  }

  /**
   * Extract cell value from a cell element.
   */
  static extractCellValue(cell: Element, sharedStrings: string[]): string {
    const type = cell.getAttribute('t');
    if (type === 'inlineStr') {
      // Concatenate all <r><t> run texts; fall back to first bare <t> for plain inline strings
      const isEl = cell.getElementsByTagName('is')[0];
      if (isEl) {
        const runs = Array.from(isEl.getElementsByTagName('r'));
        if (runs.length > 0) {
          return runs.map((r) => r.getElementsByTagName('t')[0]?.textContent || '').join('');
        }
        // Plain inline string: <is><t>...</t></is>
        const tEl = isEl.getElementsByTagName('t')[0];
        return tEl?.textContent || '';
      }
      return '';
    }
    const valueNode = cell.getElementsByTagName('v')[0];
    if (!valueNode) return '';
    const rawValue = valueNode.textContent || '';
    if (type === 's') {
      const index = parseInt(rawValue, 10);
      return Number.isNaN(index) ? rawValue : sharedStrings[index] || '';
    }
    if (type === 'b') return rawValue === '1' ? 'TRUE' : 'FALSE';
    return rawValue;
  }

  /**
   * Evaluate a simple numeric formula (no cell refs).
   */
  static evalSimpleFormula(formula: string): number | null {
    if (!formula) return null;
    const f = formula.trim();
    const cleaned = f.replace(/^\(|\)$/g, '');
    const num = Number(cleaned);
    return Number.isNaN(num) ? null : num;
  }

  // ---- Private helpers ----

  /**
   * Load charts referenced by a drawing XML file.
   * Parses drawing rels for chart relationships and loads each chart XML.
   */
  static async loadDrawingCharts(zip: JSZip, drawingTarget: string): Promise<ChartAnchor[]> {
    try {
      const drawingDoc = await XmlParser.readZipXml(zip, drawingTarget);

      // Parse chart anchors from drawing
      const chartAnchors = ChartParser.parseChartAnchors(drawingDoc);
      if (chartAnchors.length === 0) return [];

      // Load drawing rels to resolve chart relationship IDs
      const relsPath = drawingTarget.replace(/([^/]+)$/, '_rels/$1.rels');
      let drawingRels = new Map<string, string>();
      try {
        const relsDoc = await XmlParser.readZipXml(zip, relsPath);
        drawingRels = XmlParser.buildRelationshipMap(relsDoc);
      } catch {
        return [];
      }

      const charts: ChartAnchor[] = [];
      for (const anchor of chartAnchors) {
        const chartTarget = drawingRels.get(anchor.relId);
        if (!chartTarget) continue;

        const chartPath = XmlParser.normalizeTargetPath(chartTarget);
        const chartData = await ChartParser.parseChart(zip, chartPath);
        if (!chartData) continue;

        charts.push({
          from: anchor.from,
          to: anchor.to,
          relId: anchor.relId,
          chartPath,
          chartData,
        });
      }

      return charts;
    } catch {
      return [];
    }
  }

  private static parseDrawing(drawingDoc: Document): { images: ImageAnchor[]; shapes: ShapeAnchor[] } {
    const images: ImageAnchor[] = [];
    const shapes: ShapeAnchor[] = [];
    const twoCellAnchors = Array.from(drawingDoc.getElementsByTagName('xdr:twoCellAnchor'));
    const oneCellAnchors = Array.from(drawingDoc.getElementsByTagName('xdr:oneCellAnchor'));

    const parseCellRef = (anchorEl: Element, tag: string): CellRef => {
      const el = anchorEl.getElementsByTagName(tag)[0];
      if (!el) return { col: 1, row: 1 };
      const col = parseInt(el.getElementsByTagName('xdr:col')[0]?.textContent || '0', 10) + 1;
      const row = parseInt(el.getElementsByTagName('xdr:row')[0]?.textContent || '0', 10) + 1;
      return { col, row };
    };

    const parseAnchorImage = (anchorEl: Element, anchorType: string): ImageAnchor | null => {
      const picEl = anchorEl.getElementsByTagName('xdr:pic')[0];
      if (!picEl) return null;
      const blipEl = picEl.getElementsByTagName('a:blip')[0];
      if (!blipEl) return null;
      const embed = blipEl.getAttribute('r:embed');
      if (!embed) return null;
      return {
        embed,
        from: parseCellRef(anchorEl, 'xdr:from'),
        to: parseCellRef(anchorEl, 'xdr:to'),
        type: anchorType,
      };
    };

    const parseAnchorShape = (anchorEl: Element): ShapeAnchor | null => {
      const spEl = anchorEl.getElementsByTagName('xdr:sp')[0];
      if (!spEl) return null;
      const spPr = spEl.getElementsByTagName('xdr:spPr')[0];
      if (!spPr) return null;

      const prstGeom = spPr.getElementsByTagName('a:prstGeom')[0];
      if (!prstGeom) return null;
      const prst = prstGeom.getAttribute('prst') || 'rect';
      const shapeType = mapOoxmlPresetShape(prst);

      // Fill color from solidFill (direct on spPr, not inside ln)
      let fillColor: string | undefined;
      const spPrChildren = Array.from(spPr.children);
      for (const child of spPrChildren) {
        if (child.tagName === 'a:solidFill' || child.tagName === 'solidFill') {
          const clr = child.getElementsByTagName('a:srgbClr')[0];
          if (clr) fillColor = clr.getAttribute('val') || undefined;
          break;
        }
      }

      // Stroke from a:ln
      let strokeColor: string | undefined;
      let strokeWidth: number | undefined;
      const lnEl = spPr.getElementsByTagName('a:ln')[0];
      if (lnEl) {
        const wAttr = lnEl.getAttribute('w');
        if (wAttr) strokeWidth = Math.round(parseInt(wAttr, 10) / 12700); // EMU to pt
        const lnClr = lnEl.getElementsByTagName('a:srgbClr')[0];
        if (lnClr) strokeColor = lnClr.getAttribute('val') || undefined;
      }

      // Text from txBody
      let text: string | undefined;
      const txBody = spEl.getElementsByTagName('xdr:txBody')[0];
      if (txBody) {
        const textParts: string[] = [];
        const tNodes = Array.from(txBody.getElementsByTagName('a:t'));
        tNodes.forEach((t) => {
          if (t.textContent) textParts.push(t.textContent);
        });
        if (textParts.length) text = textParts.join('');
      }

      return {
        shapeType,
        from: parseCellRef(anchorEl, 'xdr:from'),
        to: parseCellRef(anchorEl, 'xdr:to'),
        fillColor,
        strokeColor,
        strokeWidth,
        text,
      };
    };

    const processAnchor = (anchorEl: Element, anchorType: string): void => {
      const image = parseAnchorImage(anchorEl, anchorType);
      if (image) { images.push(image); return; }
      const shape = parseAnchorShape(anchorEl);
      if (shape) shapes.push(shape);
    };

    twoCellAnchors.forEach((anchor) => processAnchor(anchor, 'twoCellAnchor'));
    oneCellAnchors.forEach((anchor) => processAnchor(anchor, 'oneCellAnchor'));

    return { images, shapes };
  }
}
