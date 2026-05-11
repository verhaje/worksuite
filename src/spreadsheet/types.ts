// types.ts - All shared types and interfaces for the xlsx_reader application

import type JSZip from 'jszip';

// ---- Named Range Types ----

export interface NamedRange {
  /** User-facing name (case-insensitive key). */
  name: string;
  /** Reference string, e.g. "Sheet1!$A$1:$A$10" (no leading "="). */
  refersTo: string;
  /** Sheet name for sheet-scoped names; undefined = workbook-scoped. */
  scope?: string;
  /** Optional user annotation. */
  comment?: string;
}

// ---- Cell Reference Types ----

export interface CellRef {
  row: number;
  col: number;
}

export interface RangeRef {
  start: CellRef;
  end: CellRef;
}

// ---- Workbook / Sheet Types ----

export interface SheetInfo {
  name: string;
  relId: string;
  target: string | null;
}

// ---- Token Types (Formula Engine) ----

export type TokenType = 'NUMBER' | 'STRING' | 'BOOL' | 'CELL' | 'RANGE' | 'FUNC' | 'OP' | 'IDENT' | 'EOF';

export interface Token {
  type: TokenType;
  value: string | number | boolean;
  sheet?: string;
}

// ---- Font / Color / Style Types ----

export interface ColorObject {
  rgb?: string | null;
  theme?: string | null;
  indexed?: string | null;
  tint?: string | null;
}

export interface FontInfo {
  name?: string;
  pt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  rgb?: string | null;
  theme?: string | null;
  indexed?: string | null;
  tint?: string | null;
}

export interface FillInfo {
  patternType?: string | null;
  fg?: ColorObject;
  bg?: ColorObject;
}

export interface BorderSide {
  style: string | null;
  rgb?: string | null;
  theme?: string | null;
  indexed?: string | null;
}

export interface BorderDef {
  left?: BorderSide;
  right?: BorderSide;
  top?: BorderSide;
  bottom?: BorderSide;
  diagonal?: BorderSide;
  [key: string]: BorderSide | undefined;
}

export interface CellAlignment {
  horizontal?: string | null;
  vertical?: string | null;
  wrapText?: boolean;
  indent?: number;
  textRotation?: number;
  shrinkToFit?: boolean;
}

export interface CellXf {
  fontId: string | null;
  applyFont: string | null;
  fillId: string | null;
  applyFill: string | null;
  borderId: string | null;
  applyBorder: string | null;
  xfId?: string | null;
  numFmtId?: string | null;
  applyAlignment?: string | null;
  alignment?: CellAlignment;
}

export interface DxfStyle {
  font?: FontInfo;
  fill?: ColorObject;
  border?: BorderDef;
}

export interface StyleResult {
  fonts: FontInfo[];
  cellXfs: CellXf[];
  cellStyleXfs: CellXf[];
  themeColors: Record<number, string>;
  dxfs: DxfStyle[];
  fills: FillInfo[];
  borders: BorderDef[];
  /** Map of numFmtId → Excel format string, e.g. { '164': '#,##0.00' } */
  numFmts: Record<string, string>;
}

/**
 * A single run of rich text with inline character formatting.
 * Mirrors the OOXML `<r>` element inside `<is>` or `<si>`.
 */
export interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;       // hex WITHOUT leading #, e.g. "FF0000" (full ARGB or RGB)
  fontSize?: number;    // points (half-points ÷ 2)
  fontName?: string;
}

/**
 * An item from the shared-strings table.
 * Simple strings have only `text`; rich-text items also have `runs`.
 */
export interface SharedStringItem {
  text: string;
  runs?: RichTextRun[];
}

/**
 * A single run of rich text with inline character formatting.
 * Mirrors the OOXML `<r>` element inside `<is>` or `<si>`.
 */
export interface RichTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;       // hex WITHOUT leading #, e.g. "FF0000" (full ARGB or RGB)
  fontSize?: number;    // points (half-points ÷ 2)
  fontName?: string;
}

/**
 * An item from the shared-strings table.
 * Simple strings have only `text`; rich-text items also have `runs`.
 */
export interface SharedStringItem {
  text: string;
  runs?: RichTextRun[];
}

export interface CellStyleRuns {
  type: 'runs';
  runs: Array<{ text: string; style: CssProperties }>;
  baseline: CssProperties;
  style?: CssProperties;
}

export interface CellStyleSingle {
  type: 'single';
  style: CssProperties;
}

export type CellStyleResult = CellStyleRuns | CellStyleSingle;

export type CssProperties = Record<string, string>;

// ---- Shared Formula Types ----

export interface SharedFormulaEntry {
  si: string;
  anchorRef: string;
  baseFormula: string;
}

export interface SharedCellEntry {
  si: string;
  anchorRef?: string;
  baseFormula?: string;
}

// ---- Sheet Model ----

export interface MergeAnchor {
  rowSpan: number;
  colSpan: number;
}

export interface SheetModel {
  mergedRanges: RangeRef[];
  anchorMap: Map<string, MergeAnchor>;
  coveredMap: Map<string, string>;
  sharedFormulas: Map<string, SharedFormulaEntry>;
  sharedCells: Map<string, SharedCellEntry>;
  /** True when `<sheetProtection sheet="1">` is present in the worksheet XML. */
  isProtected?: boolean;
}

export interface ColumnStyleRange {
  min: number;
  max: number;
  style: string;
}

// ---- Image / Drawing Types ----

export interface ImageAnchor {
  embed: string;
  from: CellRef;
  to: CellRef;
  type: string;
  dataUrl?: string;
}

export interface ShapeAnchor {
  shapeType: string;
  from: CellRef;
  to: CellRef;
  fillColor?: string;
  strokeColor?: string;
  strokeWidth?: number;
  text?: string;
}

// ---- Chart / Graph Types ----

export type ChartType = 'bar' | 'col' | 'line' | 'pie' | 'area' | 'scatter' | 'doughnut' | 'radar' | 'bubble' | 'stock' | 'unknown';

export interface ChartSeriesPoint {
  category: string;
  value: number;
}

export interface ChartSeries {
  name: string;
  points: ChartSeriesPoint[];
  color?: string;
}

export interface ChartAxisInfo {
  title: string;
  id: string;
}

export interface ChartData {
  type: ChartType;
  title: string;
  series: ChartSeries[];
  categoryAxis?: ChartAxisInfo;
  valueAxis?: ChartAxisInfo;
  /** True when the chart XML uses cached values rather than live cell refs */
  usesCache: boolean;
}

export interface ChartAnchor {
  from: CellRef;
  to: CellRef;
  relId: string;
  chartPath?: string;
  chartData?: ChartData;
}

// ---- User-created Chart Types ----

export type LegendPosition = 'top' | 'bottom' | 'left' | 'right' | 'none';

export interface UserChartSeries {
  /** Display name shown in legend */
  name: string;
  /** Optional cell ref for the series name, e.g. "Sheet1!B1" */
  nameRef?: string;
  /** Range ref for series values, e.g. "Sheet1!B2:B10" */
  dataRef: string;
  /** Color override for this series */
  color?: string;
}

export interface UserChartAxes {
  xTitle: string;
  yTitle: string;
  yMin?: number;
  yMax?: number;
  showXGridlines: boolean;
  showYGridlines: boolean;
  xNumberFormat: string;
  yNumberFormat: string;
}

export interface UserChart {
  id: string;
  type: ChartType;
  title: string;
  series: UserChartSeries[];
  /** Range for category labels, e.g. "Sheet1!A2:A10" */
  categoryRef: string;

  // Position & dimensions in pixels (relative to tableContainer)
  left: number;
  top: number;
  width: number;
  height: number;
  rotation: number; // degrees

  // Palette – each series picks from this in order
  colors: string[];
  backgroundColor: string;
  borderColor: string;
  showLegend: boolean;
  legendPosition: LegendPosition;

  // Sub-type options
  stacked: boolean;
  stacked100: boolean;
  showDataLabels: boolean;
  smoothLines: boolean; // line/area charts

  axes: UserChartAxes;
}

// ---- Formula Engine Types ----

export type FormulaValue = string | number | boolean;

/** Context passed to formula functions that need to resolve cell references at runtime. */
export interface FunctionContext {
  resolveCell: (ref: string) => Promise<any>;
  resolveRange?: (
    sheetName: string | undefined,
    startRow: number, startCol: number,
    endRow: number, endCol: number,
  ) => Promise<any[]>;
}

export type BuiltinFunction = (args: any[], meta?: any[], ctx?: FunctionContext) => Promise<any>;

export interface FormulaContext {
  resolveCell: (ref: string) => Promise<any>;
  resolveCellsBatch?: (refs: string[]) => Promise<any[]>;
  /** Resolve a contiguous range of cells by numeric coordinates (avoids A1 string overhead). */
  resolveRange?: (sheetName: string | undefined, startRow: number, startCol: number, endRow: number, endCol: number) => Promise<any[]>;
  sharedStrings?: string[];
  zip?: JSZip;
  /** Shared cache for resolved range arrays (keyed by canonical range string). */
  rangeCache?: Map<string, any[]>;
  /** Return the maximum populated row for a given sheet name (used for whole-column ranges). */
  getSheetMaxRow?: (sheetName?: string) => number;
  /** Resolve a named range to its refersTo string for formula evaluation. */
  resolveNamedRange?: (name: string) => string | undefined;
}

export interface IFormulaEngine {
  evaluateFormula(text: string, context?: FormulaContext): Promise<any>;
  registerFunction(name: string, fn: BuiltinFunction): void;
  clearCache(): void;
  ERRORS: Record<string, string>;
}

export interface FormulaEngineOptions {
  localeMap?: Record<string, string>;
}

export interface ParserOptions {
  resolveFunction: (name: string) => string;
  customFunctions: Record<string, BuiltinFunction>;
  builtins: Record<string, BuiltinFunction>;
  resolveCellsBatch?: (refs: string[]) => Promise<any[]>;
  /** Shared cache for resolved range arrays (keyed by canonical range string). */
  rangeCache?: Map<string, any[]>;
  /** Return the maximum populated row for a given sheet name (used for whole-column ranges). */
  getSheetMaxRow?: (sheetName?: string) => number;
}

// ---- Conditional Formatting Types ----

export interface CfvoInfo {
  type: string;
  val: string | null;
  gte: boolean;
}

export interface CfColorInfo {
  rgb?: string | null;
  theme?: string | null;
  tint?: string | null;
}

export interface ColorScaleInfo {
  cfvos: CfvoInfo[];
  colors: CfColorInfo[];
}

export interface DataBarInfo {
  cfvos: CfvoInfo[];
  color: CfColorInfo | null;
  showValue: boolean;
}

export interface IconSetInfo {
  cfvos: CfvoInfo[];
  iconSet: string;
  showValue: boolean;
}

export interface CfRule {
  type: string | null;
  operator: string | null;
  formula: string | null;
  formula1: string | null;
  formula2: string | null;
  formulas: string[];
  css: CssProperties | null;
  priority: number;
  stopIfTrue: boolean;
  text: string | null;
  top: string | null;
  bottom: string | null;
  percent: string | null;
  rank: string | null;
  aboveAverage: string | null;
  equalAverage: string | null;
  colorScale: ColorScaleInfo | null;
  dataBar: DataBarInfo | null;
  iconSet: IconSetInfo | null;
  order: number;
  targets: Map<string, { row: number; col: number; key: string }>;
  _targetCells?: Array<{ row: number; col: number; key: string }>;
  _numericValues?: number[];
}

export interface CfEntry {
  rule: CfRule;
  anchor: CellRef;
}

export interface CfResult {
  matched: boolean;
  css?: CssProperties;
  icon?: { icon: string; color: string };
  hideValue?: boolean;
}

// ---- Render Types ----

export interface RenderSheetOptions {
  zip: JSZip;
  sheet: SheetInfo;
  sharedStrings: string[];
  /** Rich-text metadata for shared-string items (index-aligned with sharedStrings). */
  sharedStringItems?: SharedStringItem[];
  styles: StyleResult;
  tableContainer: HTMLElement;
  sheetNameEl: HTMLElement;
  formulaEngine: IFormulaEngine;
  sheets: SheetInfo[];
  /** Pre-built SheetModel from WorkbookManager (avoids re-parsing XML) */
  sheetModel?: SheetModel;
  /**
   * When set, only the first N rows are rendered synchronously.
   * VirtualRowRenderer will append the remainder on scroll.
   */
  maxInitialRows?: number;
  /**
   * When set, only the first N columns are rendered synchronously.
   * VirtualRowRenderer will append the remainder on horizontal scroll.
   */
  maxInitialCols?: number;
  /** Visibility manager for hidden rows/columns (optional) */
  visibilityManager?: import('./data/VisibilityManager').VisibilityManager;
  /** Freeze pane manager for frozen rows/columns (optional) */
  freezePaneManager?: import('./data/FreezePaneManager').FreezePaneManager;
}

/**
 * Options for rendering a sheet from in-memory CellStore data (used by XLS path).
 */
export interface RenderSheetFromStoreOptions {
  sheetName: string;
  store: import('./data/CellStore').CellStore;
  styles: StyleResult;
  sheetModel: SheetModel;
  tableContainer: HTMLElement;
  sheetNameEl: HTMLElement;
  formulaEngine: IFormulaEngine;
  sharedStrings: string[];
  sheets: SheetInfo[];
  /**
   * When set, only the first N rows are rendered synchronously.
   * VirtualRowRenderer will append the remainder on scroll.
   */
  maxInitialRows?: number;
  /**
   * When set, only the first N columns are rendered synchronously.
   * VirtualRowRenderer will append the remainder on horizontal scroll.
   */
  maxInitialCols?: number;
  /** Visibility manager for hidden rows/columns (optional) */
  visibilityManager?: import('./data/VisibilityManager').VisibilityManager;
  /** Freeze pane manager for frozen rows/columns (optional) */
  freezePaneManager?: import('./data/FreezePaneManager').FreezePaneManager;
}

export interface SheetCacheEntry {
  cellMap?: Map<string, Element>;
  sheetDoc?: Document | null;
  maxRow: number;
  maxCol: number;
  sheetModel?: SheetModel;
}

// ---- Range Dimensions (formula engine) ----

export interface RangeDimensions {
  rows: number;
  cols: number;
}

export interface ParsedRef {
  col: number;
  row: number;
}

// ---- Pivot Table Types ----

export type PivotAggregation = 'sum' | 'count' | 'average' | 'min' | 'max' | 'count-numbers';

export interface PivotField {
  /** Column index in the source range (0-based). */
  fieldIndex: number;
  /** Display name (taken from header row). */
  name: string;
}

export interface PivotValueField {
  fieldIndex: number;
  name: string;
  aggregation: PivotAggregation;
  /** Custom display name override (e.g. "Sum of Sales"). */
  displayName?: string;
}

export interface PivotTable {
  id: string;
  /** Cell reference for the source data range, e.g. "Sheet1!A1:D20". */
  sourceRef: string;
  /** The sheet name where the pivot table is displayed. */
  targetSheet: string;
  /** Top-left cell of the rendered pivot table output, e.g. "F2". */
  targetCell: string;

  rowFields: PivotField[];
  colFields: PivotField[];
  valueFields: PivotValueField[];
  filterFields: PivotField[];

  // Position in pixels (relative to tableContainer) for the floating overlay
  left: number;
  top: number;

  // Runtime filter selections: fieldIndex → Set of allowed values (undefined = all)
  activeFilters?: Map<number, Set<string>>;
}

/** A built (computed) pivot table result ready for rendering. */
export interface PivotTableData {
  /** Column labels (from colFields unique values, or value field names if no colField). */
  colHeaders: string[][];
  /** Row labels (from rowFields unique values). */
  rowHeaders: string[][];
  /** Aggregated values [rowIndex][colIndex]. */
  cells: (number | string | null)[][];
  /** Row field names (for header display). */
  rowFieldNames: string[];
  /** Col field names (for header display). */
  colFieldNames: string[];
}
