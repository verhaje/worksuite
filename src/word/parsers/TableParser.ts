import { IElementParser, IParseContext, IDocumentElement, IStyleProperties, ITableStyleDefinition, ITableConditionalFormat } from '../interfaces';
import { TableElement, TableRowElement, TableCellElement } from '../models';
import { NAMESPACES, getFirstElement, getAttributeNS, getElements, getDirectChildElements } from './namespaces';
import { parseBorderElement } from './borderUtils';
import { resolveShading } from './colorUtils';

interface TblLook {
  firstRow: boolean;
  lastRow: boolean;
  firstCol: boolean;
  lastCol: boolean;
  /** true = suppress horizontal (row) banding */
  noHBand: boolean;
  /** true = suppress vertical (column) banding */
  noVBand: boolean;
}

const DEFAULT_TBL_LOOK: TblLook = {
  firstRow: false,
  lastRow: false,
  firstCol: false,
  lastCol: false,
  noHBand: false,
  noVBand: false,
};

const EMPTY_CONDITIONAL_FORMATS: ReadonlyMap<string, ITableConditionalFormat> = new Map();

/**
 * Single Responsibility: parses <w:tbl>, <w:tr>, <w:tc> elements.
 */
export class TableParser implements IElementParser {
  canParse(node: Element): boolean {
    return node.localName === 'tbl' && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, context: IParseContext): TableElement {
    const tblPr = getFirstElement(node, 'tblPr');

    // Resolve named table style from styles.xml (lowest priority layer)
    const tblStyleEl = tblPr ? getFirstElement(tblPr, 'tblStyle') : null;
    const tableStyleId = tblStyleEl ? (getAttributeNS(tblStyleEl, 'val') ?? undefined) : undefined;
    const resolvedDef = tableStyleId ? context.styleResolver.resolveTableStyle(tableStyleId) : null;

    // Parse tblLook flags (which conditional format slots are active)
    const tblLook = this.parseTblLook(tblPr);
    const conditionalFormats = resolvedDef?.conditionalFormats ?? EMPTY_CONDITIONAL_FORMATS;

    const { style, cellDefaults } = this.extractTableStyle(node, tblPr, resolvedDef, context.themeColorMap);
    const columnWidths = this.extractTableColumnWidths(node);
    const rowElements = getDirectChildElements(node, 'tr');
    const rows = rowElements.map((tr, index) =>
      this.parseRow(tr, context, style, cellDefaults, conditionalFormats, tblLook, index, rowElements.length),
    );
    this.resolveVerticalMerges(rows);
    return new TableElement(rows, style, columnWidths, tableStyleId);
  }

  private parseRow(
    node: Element,
    context: IParseContext,
    tableStyle: IStyleProperties,
    cellDefaults: IStyleProperties,
    conditionalFormats: ReadonlyMap<string, ITableConditionalFormat>,
    tblLook: TblLook,
    rowIndex: number,
    rowCount: number,
  ): TableRowElement {
    const rowMeta = this.extractRowMeta(node, rowIndex, rowCount);
    // Row-level tblPrEx can override table borders for this specific row
    const rowBorderOverrides = this.extractTblPrExBorders(node);
    const effectiveTableStyle = rowBorderOverrides ? { ...tableStyle, ...rowBorderOverrides } : tableStyle;
    const tcs = getDirectChildElements(node, 'tc');
    const cells = tcs.map((tc, colIndex) =>
      this.parseCell(
        tc, context, effectiveTableStyle, cellDefaults, conditionalFormats, tblLook,
        rowIndex, rowCount, colIndex, tcs.length,
      ),
    );
    return new TableRowElement(cells, rowMeta.style, rowMeta.isHeader, rowMeta.isFooter, rowMeta.heightRule);
  }

  private extractTableColumnWidths(node: Element): string[] {
    const tblGrid = getFirstElement(node, 'tblGrid');
    if (!tblGrid) {
      return [];
    }

    const columns = getElements(tblGrid, 'gridCol');
    return columns
      .map((gridCol) => {
        const widthTwips = getAttributeNS(gridCol, 'w');
        if (!widthTwips) {
          return null;
        }

        const parsed = Number.parseInt(widthTwips, 10);
        if (!Number.isFinite(parsed) || parsed <= 0) {
          return null;
        }

        return `${parsed / 20}pt`;
      })
      .filter((width): width is string => width !== null);
  }

  private parseCell(
    node: Element,
    context: IParseContext,
    tableStyle: IStyleProperties,
    cellDefaults: IStyleProperties,
    conditionalFormats: ReadonlyMap<string, ITableConditionalFormat>,
    tblLook: TblLook,
    rowIndex: number,
    rowCount: number,
    colIndex: number,
    colCount: number,
  ): TableCellElement {
    const style = this.extractCellStyle(
      node, tableStyle, cellDefaults, conditionalFormats, tblLook,
      rowIndex, rowCount, colIndex, colCount, context.themeColorMap,
    );
    const colSpan = this.extractColSpan(node);
    const verticalMerge = this.extractVerticalMerge(node);
    const children = context.parseChildren(node);
    return new TableCellElement(children, style, colSpan, 1, verticalMerge);
  }

  private extractTableStyle(
    node: Element,
    tblPr: Element | null,
    resolvedDef: ITableStyleDefinition | null,
    themeColorMap?: ReadonlyMap<string, string>,
  ): { style: IStyleProperties; cellDefaults: IStyleProperties } {
    const style: IStyleProperties = {};
    style.width = '100%';

    if (!tblPr) {
      // No inline tblPr — use resolved style borders or hard defaults
      if (resolvedDef) {
        Object.assign(style, resolvedDef.borders);
        if (resolvedDef.backgroundColor) style.backgroundColor = resolvedDef.backgroundColor;
      }
      style.borderTop ??= '1px solid #000000';
      style.borderBottom ??= '1px solid #000000';
      style.borderLeft ??= '1px solid #000000';
      style.borderRight ??= '1px solid #000000';
      style.borderInsideH ??= '1px solid #000000';
      style.borderInsideV ??= '1px solid #000000';
      const cellDefaults: IStyleProperties = {
        paddingTop: '2pt', paddingBottom: '2pt', paddingLeft: '4pt', paddingRight: '4pt',
        ...resolvedDef?.cellMargins,
      };
      return { style, cellDefaults };
    }

    const tblW = getFirstElement(tblPr, 'tblW');
    if (tblW) {
      const w = getAttributeNS(tblW, 'w');
      const type = getAttributeNS(tblW, 'type');
      if (w && type === 'dxa') {
        style.width = `${parseInt(w, 10) / 20}pt`;
      } else if (w && type === 'pct') {
        style.width = `${parseInt(w, 10) / 50}%`;
      }
    }

    const tableIndent = this.parseSpacingValue(getFirstElement(tblPr, 'tblInd'));
    if (tableIndent !== null) {
      style.marginLeft = tableIndent;
    }

    const tableAlignment = getFirstElement(tblPr, 'jc');
    const alignment = tableAlignment ? getAttributeNS(tableAlignment, 'val') : null;
    if (alignment === 'center') {
      style.marginLeft = 'auto';
      style.marginRight = 'auto';
    } else if (alignment === 'right') {
      style.marginLeft = 'auto';
      style.marginRight = '0pt';
    } else if (alignment === 'left') {
      style.marginRight = 'auto';
    }

    const floatingPosition = getFirstElement(tblPr, 'tblpPr');
    if (floatingPosition) {
      const tblpX = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'tblpX'));
      const tblpY = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'tblpY'));
      const horzAnchor = getAttributeNS(floatingPosition, 'horzAnchor');
      const vertAnchor = getAttributeNS(floatingPosition, 'vertAnchor');

      // For page anchors use absolute coordinates, otherwise keep relative offsets.
      style.position = horzAnchor === 'page' || vertAnchor === 'page' ? 'absolute' : 'relative';

      if (tblpX !== null) {
        style.left = `${tblpX / 20}pt`;
      }

      if (tblpY !== null) {
        style.top = `${tblpY / 20}pt`;
      }

      const leftFromText = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'leftFromText'));
      const rightFromText = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'rightFromText'));
      const topFromText = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'topFromText'));
      const bottomFromText = this.parseTwipsNumber(getAttributeNS(floatingPosition, 'bottomFromText'));

      if (leftFromText !== null) style.marginLeft = `${leftFromText / 20}pt`;
      if (rightFromText !== null) style.marginRight = `${rightFromText / 20}pt`;
      if (topFromText !== null) style.marginTop = `${topFromText / 20}pt`;
      if (bottomFromText !== null) style.marginBottom = `${bottomFromText / 20}pt`;
    }

    const shd = getFirstElement(tblPr, 'shd');
    if (shd) {
      const resolved = resolveShading(shd, themeColorMap);
      if (resolved) style.backgroundColor = resolved;
    }
    // Per OOXML §17, element-level properties override style properties per-property.
    if (resolvedDef) {
      Object.assign(style, resolvedDef.borders);
    }

    const tblBorders = getFirstElement(tblPr, 'tblBorders');
    if (tblBorders) {
      this.applyBorders(tblBorders, style);
      const insideH = parseBorderElement(getFirstElement(tblBorders, 'insideH'));
      const insideV = parseBorderElement(getFirstElement(tblBorders, 'insideV'));
      if (insideH !== null) style.borderInsideH = insideH;
      if (insideV !== null) style.borderInsideV = insideV;
    }

    // Final fallback for any still-undefined sides
    style.borderTop ??= '1px solid #000000';
    style.borderBottom ??= '1px solid #000000';
    style.borderLeft ??= '1px solid #000000';
    style.borderRight ??= '1px solid #000000';
    style.borderInsideH ??= '1px solid #000000';
    style.borderInsideV ??= '1px solid #000000';

    // Cell defaults: resolved style as base, inline tblCellMar overrides per-side
    const cellDefaults: IStyleProperties = {
      paddingTop: '2pt', paddingBottom: '2pt', paddingLeft: '4pt', paddingRight: '4pt',
      ...resolvedDef?.cellMargins,
    };
    const tblCellMar = getFirstElement(tblPr, 'tblCellMar');
    if (tblCellMar) {
      this.applyCellMargins(tblCellMar, cellDefaults);
    }

    return { style, cellDefaults };
  }

  private extractCellStyle(
    node: Element,
    tableStyle: IStyleProperties,
    cellDefaults: IStyleProperties,
    conditionalFormats: ReadonlyMap<string, ITableConditionalFormat>,
    tblLook: TblLook,
    rowIndex: number,
    rowCount: number,
    colIndex: number,
    colCount: number,
    themeColorMap?: ReadonlyMap<string, string>,
  ): IStyleProperties {
    const isFirstRow = rowIndex === 0;
    const isLastRow = rowIndex === rowCount - 1;
    const isFirstCol = colIndex === 0;
    const isLastCol = colIndex === colCount - 1;

    // 1. Position-aware base borders from table-level style
    const style: IStyleProperties = {
      borderTop: isFirstRow ? tableStyle.borderTop : tableStyle.borderInsideH,
      borderBottom: isLastRow ? tableStyle.borderBottom : tableStyle.borderInsideH,
      borderLeft: isFirstCol ? tableStyle.borderLeft : tableStyle.borderInsideV,
      borderRight: isLastCol ? tableStyle.borderRight : tableStyle.borderInsideV,
      paddingTop: cellDefaults.paddingTop,
      paddingBottom: cellDefaults.paddingBottom,
      paddingLeft: cellDefaults.paddingLeft,
      paddingRight: cellDefaults.paddingRight,
    };

    // 2. Conditional format slots (lower priority than inline, higher than base)
    if (conditionalFormats.size > 0) {
      // Build ordered list of slots to apply (lowest → highest priority, last writer wins)
      const slotsToApply: string[] = ['wholeTable'];

      if (!tblLook.noHBand) {
        // band1H = rows 1,3,5… band2H = rows 2,4,6… (1-based, after firstRow if active)
        const bandIdx = tblLook.firstRow && !isFirstRow ? rowIndex - 1 : rowIndex;
        slotsToApply.push(bandIdx % 2 === 0 ? 'band1H' : 'band2H');
      }
      if (!tblLook.noVBand) {
        const bandIdx = tblLook.firstCol && !isFirstCol ? colIndex - 1 : colIndex;
        slotsToApply.push(bandIdx % 2 === 0 ? 'band1V' : 'band2V');
      }
      // Position-specific slots (increasing priority)
      if (tblLook.lastCol && isLastCol) slotsToApply.push('lastCol');
      if (tblLook.firstCol && isFirstCol) slotsToApply.push('firstCol');
      if (tblLook.lastRow && isLastRow) slotsToApply.push('lastRow');
      if (tblLook.firstRow && isFirstRow) slotsToApply.push('firstRow');

      for (const slotName of slotsToApply) {
        const slot = conditionalFormats.get(slotName);
        if (slot) this.applyConditionalFormatToCell(slot, style, isFirstCol, isLastCol);
      }
    }

    // 3. Inline cell properties (highest priority)
    const tcPr = getFirstElement(node, 'tcPr');
    if (!tcPr) return style;

    const tcW = getFirstElement(tcPr, 'tcW');
    if (tcW) {
      const w = getAttributeNS(tcW, 'w');
      const type = getAttributeNS(tcW, 'type');
      if (w && type === 'dxa') {
        style.width = `${parseInt(w) / 20}pt`;
      } else if (w && type === 'pct') {
        style.width = `${parseInt(w) / 50}%`;
      }
    }

    const tcBorders = getFirstElement(tcPr, 'tcBorders');
    if (tcBorders) {
      this.applyBorders(tcBorders, style);
    }

    const tcMar = getFirstElement(tcPr, 'tcMar');
    if (tcMar) {
      this.applyCellMargins(tcMar, style);
    }

    // Shading
    const shd = getFirstElement(tcPr, 'shd');
    if (shd) {
      const resolved = resolveShading(shd, themeColorMap);
      if (resolved) style.backgroundColor = resolved;
    }

    // Vertical alignment
    const vAlign = getFirstElement(tcPr, 'vAlign');
    if (vAlign) {
      const val = getAttributeNS(vAlign, 'val');
      if (val) style.verticalAlign = val;
    }

    return style;
  }

  private applyCellMargins(tcMar: Element, style: IStyleProperties): void {
    const top = this.parseSpacingValue(getFirstElement(tcMar, 'top'));
    const bottom = this.parseSpacingValue(getFirstElement(tcMar, 'bottom'));
    const left = this.parseSpacingValue(getFirstElement(tcMar, 'left') ?? getFirstElement(tcMar, 'start'));
    const right = this.parseSpacingValue(getFirstElement(tcMar, 'right') ?? getFirstElement(tcMar, 'end'));

    if (top !== null) style.paddingTop = top;
    if (bottom !== null) style.paddingBottom = bottom;
    if (left !== null) style.paddingLeft = left;
    if (right !== null) style.paddingRight = right;
  }

  private parseSpacingValue(node: Element | null): string | null {
    if (!node) {
      return null;
    }

    const width = getAttributeNS(node, 'w');
    if (!width) {
      return null;
    }

    const parsed = Number.parseInt(width, 10);
    if (!Number.isFinite(parsed) || parsed < 0) {
      return null;
    }

    return `${parsed / 20}pt`;
  }

  private parseTwipsNumber(value: string | null): number | null {
    if (!value) {
      return null;
    }

    const parsed = Number.parseInt(value, 10);
    return Number.isFinite(parsed) ? parsed : null;
  }
  private extractColSpan(node: Element): number {
    const tcPr = getFirstElement(node, 'tcPr');
    if (!tcPr) return 1;
    const gridSpan = getFirstElement(tcPr, 'gridSpan');
    if (!gridSpan) return 1;
    const val = getAttributeNS(gridSpan, 'val');
    return val ? parseInt(val) : 1;
  }

  private extractVerticalMerge(node: Element): 'restart' | 'continue' | undefined {
    const tcPr = getFirstElement(node, 'tcPr');
    if (!tcPr) return undefined;

    const vMerge = getFirstElement(tcPr, 'vMerge');
    if (!vMerge) return undefined;

    const val = getAttributeNS(vMerge, 'val');
    if (val === 'restart') {
      return 'restart';
    }

    return 'continue';
  }

  private resolveVerticalMerges(rows: TableRowElement[]): void {
    const activeMerges = new Map<number, TableCellElement>();

    for (const row of rows) {
      let column = 0;
      for (const child of row.children) {
        if (!(child instanceof TableCellElement)) {
          continue;
        }

        const span = Math.max(1, child.colSpan);
        const touched = new Set<TableCellElement>();

        if (child.verticalMerge === 'restart') {
          for (let offset = 0; offset < span; offset++) {
            activeMerges.set(column + offset, child);
          }
        } else if (child.verticalMerge === 'continue') {
          for (let offset = 0; offset < span; offset++) {
            const owner = activeMerges.get(column + offset);
            if (owner) {
              touched.add(owner);
            }
          }

          touched.forEach((owner) => {
            owner.rowSpan += 1;
          });
        } else {
          for (let offset = 0; offset < span; offset++) {
            activeMerges.delete(column + offset);
          }
        }

        column += span;
      }
    }
  }

  private extractRowMeta(
    node: Element,
    rowIndex: number,
    rowCount: number,
  ): { isHeader: boolean; isFooter: boolean; style: IStyleProperties; heightRule?: 'auto' | 'atLeast' | 'exact' } {
    const style: IStyleProperties = {};
    const trPr = getFirstElement(node, 'trPr');
    const isHeader = !!trPr && !!getFirstElement(trPr, 'tblHeader');
    let isFooter = false;
    let heightRule: 'auto' | 'atLeast' | 'exact' | undefined;

    const trHeight = trPr ? getFirstElement(trPr, 'trHeight') : null;
    if (trHeight) {
      const val = getAttributeNS(trHeight, 'val');
      const hRule = getAttributeNS(trHeight, 'hRule');
      const parsedVal = val ? Number.parseInt(val, 10) : NaN;
      if (Number.isFinite(parsedVal) && parsedVal > 0) {
        style.height = `${parsedVal / 20}pt`;
      }

      if (hRule === 'atLeast' || hRule === 'exact' || hRule === 'auto') {
        heightRule = hRule;
      }
    }

    const cnfStyle = trPr ? getFirstElement(trPr, 'cnfStyle') : null;
    if (cnfStyle) {
      const lastRow = getAttributeNS(cnfStyle, 'lastRow') ?? cnfStyle.getAttribute('w:lastRow') ?? cnfStyle.getAttribute('lastRow');
      isFooter = this.isOn(lastRow);
    }

    // Practical fallback: if the source marks a distinct header row and no explicit footer flag exists,
    // treat the final row as footer for visual styling parity.
    if (!isFooter && rowCount > 1 && rowIndex === rowCount - 1 && isHeader) {
      isFooter = true;
    }

    return { isHeader, isFooter, style, heightRule };
  }

  /**
   * Parses the w:tblLook element from tblPr.
   * tblLook flags control which conditional format slots from the named table style are applied.
   */
  private parseTblLook(tblPr: Element | null): TblLook {
    if (!tblPr) return DEFAULT_TBL_LOOK;
    const el = getFirstElement(tblPr, 'tblLook');
    if (!el) return DEFAULT_TBL_LOOK;
    return {
      firstRow: this.isOn(getAttributeNS(el, 'firstRow') ?? '0'),
      lastRow: this.isOn(getAttributeNS(el, 'lastRow') ?? '0'),
      firstCol: this.isOn(getAttributeNS(el, 'firstColumn') ?? getAttributeNS(el, 'firstCol') ?? '0'),
      lastCol: this.isOn(getAttributeNS(el, 'lastColumn') ?? getAttributeNS(el, 'lastCol') ?? '0'),
      noHBand: this.isOn(getAttributeNS(el, 'noHBand') ?? '0'),
      noVBand: this.isOn(getAttributeNS(el, 'noVBand') ?? '0'),
    };
  }

  /**
   * Applies a conditional format slot's borders/background to a cell style.
   * Position booleans (isFirstCol, isLastCol) are used for left/right border selection
   * since insideV in a slot defines interior vertical borders within the slot's area.
   */
  private applyConditionalFormatToCell(
    slot: ITableConditionalFormat,
    style: IStyleProperties,
    isFirstCol: boolean,
    isLastCol: boolean,
  ): void {
    const b = slot.borders;
    // Top / bottom: direct application (the slot specifies these absolutely)
    if (b.borderTop !== undefined) style.borderTop = b.borderTop;
    if (b.borderBottom !== undefined) style.borderBottom = b.borderBottom;
    // Left: outer for first column, insideV for interior columns
    if (isFirstCol) {
      if (b.borderLeft !== undefined) style.borderLeft = b.borderLeft;
    } else {
      const leftBorder = b.borderInsideV ?? b.borderLeft;
      if (leftBorder !== undefined) style.borderLeft = leftBorder;
    }
    // Right: outer for last column, insideV for interior columns
    if (isLastCol) {
      if (b.borderRight !== undefined) style.borderRight = b.borderRight;
    } else {
      const rightBorder = b.borderInsideV ?? b.borderRight;
      if (rightBorder !== undefined) style.borderRight = rightBorder;
    }
    if (slot.backgroundColor !== undefined) style.backgroundColor = slot.backgroundColor;
  }

  /**
   * Extracts row-level tblPrEx border overrides if present.
   * Returns a partial style with only the overridden sides, or null if no tblPrEx.
   */
  private extractTblPrExBorders(trNode: Element): Partial<IStyleProperties> | null {
    const trPr = getFirstElement(trNode, 'trPr');
    if (!trPr) return null;
    const tblPrEx = getFirstElement(trPr, 'tblPrEx');
    if (!tblPrEx) return null;
    const tblBorders = getFirstElement(tblPrEx, 'tblBorders');
    if (!tblBorders) return null;
    const overrides: Partial<IStyleProperties> = {};
    this.applyBorders(tblBorders, overrides);
    const insideH = parseBorderElement(getFirstElement(tblBorders, 'insideH'));
    const insideV = parseBorderElement(getFirstElement(tblBorders, 'insideV'));
    if (insideH !== null) overrides.borderInsideH = insideH;
    if (insideV !== null) overrides.borderInsideV = insideV;
    return overrides;
  }

  private applyBorders(parent: Element, style: Partial<IStyleProperties>): void {
    const top = parseBorderElement(getFirstElement(parent, 'top'));
    const bottom = parseBorderElement(getFirstElement(parent, 'bottom'));
    const left = parseBorderElement(getFirstElement(parent, 'left') ?? getFirstElement(parent, 'start'));
    const right = parseBorderElement(getFirstElement(parent, 'right') ?? getFirstElement(parent, 'end'));
    if (top !== null) style.borderTop = top;
    if (bottom !== null) style.borderBottom = bottom;
    if (left !== null) style.borderLeft = left;
    if (right !== null) style.borderRight = right;
  }

  private isOn(value: string | null): boolean {
    return value === '1' || value === 'true' || value === 'on';
  }
}
