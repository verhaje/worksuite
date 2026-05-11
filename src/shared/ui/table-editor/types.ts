// types.ts — Data model for the shared TableEditor component.

export interface TableEditorCellBorder {
  color?: string;
  width?: number;
  style?: 'solid' | 'dashed' | 'dotted' | 'none';
}

// ── Cell content types ────────────────────────────────────────────────────────

/** Rich text content rendered as a contenteditable region. */
export interface TextContent {
  type: 'text';
  /** HTML string for rich text, or plain text. */
  html: string;
}

/** An inline image inside a cell. */
export interface ImageContent {
  type: 'image';
  /** Image source URL or data URI. */
  src: string;
  /** CSS width (e.g. '100px', '50%'). */
  width: string;
  /** CSS height (e.g. 'auto', '80px'). */
  height: string;
  /** Alt text for accessibility. */
  alt?: string;
}

/** An inline shape rendered as SVG inside a cell. */
export interface ShapeContent {
  type: 'shape';
  /** Shape type identifier from ShapeDefinitions. */
  shapeType: string;
  /** SVG markup for the shape. */
  svg: string;
  /** CSS width. */
  width: string;
  /** CSS height. */
  height: string;
}

/** A nested table inside a cell (recursive). */
export interface InlineTableContent {
  type: 'table';
  /** Nested table data — uses the same TableEditorData model. */
  data: TableEditorData;
}

/** Union of all cell content types. */
export type CellContent = TextContent | ImageContent | ShapeContent | InlineTableContent;

// ── Theme ─────────────────────────────────────────────────────────────────────

/** Style properties that can be applied to a themed region of a table. */
export interface TableEditorThemeStyle {
  /** Background fill color (CSS color string or null for transparent). */
  backgroundColor?: string | null;
  /** Text color (CSS color string or null to inherit). */
  textColor?: string | null;
  /** Font weight. */
  fontWeight?: 'normal' | 'bold';
  /** Border color for the region. */
  borderColor?: string;
  /** Border width in px for the region. */
  borderWidth?: number;
  /** Border style for the region. */
  borderStyle?: 'solid' | 'dashed' | 'dotted' | 'none';
}

/**
 * Defines region-specific styling for a table (header, footer, banding, etc.).
 * Priority (lowest → highest): whole → banding → region → cell-level overrides.
 */
export interface TableEditorTheme {
  /** Primary accent color used for header borders and highlights. */
  accentColor?: string;
  /** Style applied to the first (header) row. */
  headerRow?: TableEditorThemeStyle;
  /** Style applied to the last (footer) row. */
  footerRow?: TableEditorThemeStyle;
  /** Style applied to the first column. */
  firstColumn?: TableEditorThemeStyle;
  /** Style applied to the last column. */
  lastColumn?: TableEditorThemeStyle;
  /** Style for odd-numbered body rows (banding). */
  bandedRowOdd?: TableEditorThemeStyle;
  /** Style for even-numbered body rows (banding). */
  bandedRowEven?: TableEditorThemeStyle;
  /** Default style applied to all cells (lowest priority). */
  whole?: TableEditorThemeStyle;
}

export interface TableEditorCell {
  /**
   * Plain-text or HTML content shown in the cell.
   * @deprecated Use `children` array for rich content. Kept for backward compat.
   */
  content: string;
  /** Rich content items rendered inside the cell (text, images, shapes, nested tables). */
  children: CellContent[];
  /** Number of columns this cell spans (default 1). */
  colSpan: number;
  /** Number of rows this cell spans (default 1). */
  rowSpan: number;
  /** Whether the cell is a header (<th>). */
  isHeader: boolean;
  /** Background fill color (CSS color string or null for transparent). */
  backgroundColor: string | null;
  /** Text color (CSS color string or null to inherit). */
  textColor: string | null;
  /** Font weight ('normal' | 'bold'). */
  fontWeight: 'normal' | 'bold';
  /** Font style ('normal' | 'italic'). */
  fontStyle?: 'normal' | 'italic';
  /** Text decoration ('none' | 'underline'). */
  textDecoration?: 'none' | 'underline';
  /** Font family for the cell text. */
  fontFamily?: string | null;
  /** Font size as CSS value (for example '12pt'). */
  fontSize?: string | null;
  /** Text alignment. */
  textAlign: 'left' | 'center' | 'right';
  /** Vertical alignment inside the cell. */
  verticalAlign: 'top' | 'middle' | 'bottom';
  /** Per-side cell padding/margins in px. */
  padding?: {
    top?: number;
    right?: number;
    bottom?: number;
    left?: number;
  };
  /** Per-side borders; undefined = inherit from table default. */
  borders: {
    top?: TableEditorCellBorder;
    bottom?: TableEditorCellBorder;
    left?: TableEditorCellBorder;
    right?: TableEditorCellBorder;
  };
  /** True when the cell is hidden because another cell spans over it. */
  hidden: boolean;
}

export interface TableEditorColumn {
  /** Width as a CSS value, e.g. '150px' or '20%'. */
  width: string;
  /** Optional column label used in the column header UI. */
  label?: string;
}

export interface TableEditorRow {
  cells: TableEditorCell[];
  /** Row height as a CSS value, e.g. '40px'. null = auto. */
  height: string | null;
}

export interface TableEditorData {
  rows: TableEditorRow[];
  columns: TableEditorColumn[];
  /** Default border applied to all cells unless overridden. */
  defaultBorder?: TableEditorCellBorder;
  /** Optional theme for region-based styling (header, footer, banding, etc.). */
  theme?: TableEditorTheme;
  /** ID of the applied style preset (if any). */
  presetId?: string;
  /** Show alternating row background colors using theme.bandedRowOdd/Even. */
  showBandedRows?: boolean;
  /** Show alternating column background colors using theme.bandedRowOdd/Even rotated. */
  showBandedColumns?: boolean;
  /** Treat the first row as a styled header row (uses theme.headerRow). */
  hasHeaderRow?: boolean;
  /** Treat the last row as a styled footer row (uses theme.footerRow). */
  hasFooterRow?: boolean;
  /** Treat the first column as a styled header column (uses theme.firstColumn). */
  hasFirstColumn?: boolean;
  /** Treat the last column as a styled header column (uses theme.lastColumn). */
  hasLastColumn?: boolean;
}

// ── Style presets ─────────────────────────────────────────────────────────────

/** A named style preset that can be applied to a table. */
export interface TableStylePreset {
  /** Unique identifier for the preset. */
  id: string;
  /** Display name for the preset. */
  name: string;
  /** Theme definition applied by this preset. */
  theme: TableEditorTheme;
  /** Whether the preset enables a styled header row. */
  hasHeaderRow: boolean;
  /** Whether the preset enables a styled footer row. */
  hasFooterRow: boolean;
  /** Whether the preset enables alternating row banding. */
  showBandedRows: boolean;
  /** Whether the preset enables alternating column banding. */
  showBandedColumns: boolean;
  /** Whether the preset styles the first column. */
  hasFirstColumn: boolean;
  /** Whether the preset styles the last column. */
  hasLastColumn: boolean;
}

// ── Selection ─────────────────────────────────────────────────────────────────

export interface CellCoord {
  row: number;
  col: number;
}

export interface SelectionRange {
  start: CellCoord;
  end: CellCoord;
}

// ── Events ────────────────────────────────────────────────────────────────────

export interface TableEditorChangeEvent {
  data: TableEditorData;
}

export interface TableEditorCellClickEvent {
  coord: CellCoord;
  cell: TableEditorCell;
}

export interface TableEditorSelectionEvent {
  /** Current selection range, or null when no cells are selected. */
  selection: SelectionRange | null;
  /** True when more than one cell is currently selected. */
  isMultiCell: boolean;
  /**
   * True when the top-left cell of the selection has rowSpan or colSpan > 1
   * (i.e. it is itself a merged cell that can be unmerged).
   */
  anchorIsMerged: boolean;
}
