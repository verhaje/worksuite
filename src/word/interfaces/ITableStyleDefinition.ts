import type { IStyleProperties } from './IStyleProperties';

/**
 * Properties resolved from a single w:tblStylePr conditional format slot.
 * The borders object uses the same keys as IStyleProperties.
 */
export interface ITableConditionalFormat {
  /** Cell border overrides from tcPr/tcBorders (and insideH/V from tblPr/tblBorders) in this slot */
  borders: Partial<IStyleProperties>;
  /** Cell background color from tcPr/shd */
  backgroundColor?: string;
}

/**
 * Fully-resolved table style definition built from a <w:style type="table"> element,
 * including basedOn inheritance.
 */
export interface ITableStyleDefinition {
  /** Table-level border defaults (outer edges + insideH/V) from tblPr/tblBorders */
  borders: Partial<IStyleProperties>;
  /** Table background from tblPr/shd */
  backgroundColor?: string;
  /** Default cell padding from tblPr/tblCellMar */
  cellMargins: Partial<IStyleProperties>;
  /**
   * Conditional format slots keyed by w:tblStylePr w:type value:
   * 'wholeTable' | 'firstRow' | 'lastRow' | 'firstCol' | 'lastCol' |
   * 'band1H' | 'band2H' | 'band1V' | 'band2V'
   */
  conditionalFormats: ReadonlyMap<string, ITableConditionalFormat>;
}
