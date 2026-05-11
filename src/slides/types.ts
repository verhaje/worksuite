/**
 * Shared TypeScript types for the PowerPoint viewer
 */

// ─────────────────────────── Primitives ──────────────────────────────────────

/** Hex colour string, e.g. '#FF0000' */
export type HexColor = string;

// ─────────────────────────── Relationships ───────────────────────────────────

export interface Relationship {
  id: string;
  type: string;
  target: string;
  targetMode?: string;
}

// ─────────────────────────── Theme ───────────────────────────────────────────

export interface ThemeColors {
  dk1?: HexColor;
  lt1?: HexColor;
  dk2?: HexColor;
  lt2?: HexColor;
  accent1?: HexColor;
  accent2?: HexColor;
  accent3?: HexColor;
  accent4?: HexColor;
  accent5?: HexColor;
  accent6?: HexColor;
  hlink?: HexColor;
  folHlink?: HexColor;
  [key: string]: HexColor | undefined;
}

export interface ThemeFonts {
  majorFont: string;
  minorFont: string;
}

// ─────────────────────────── Fill ────────────────────────────────────────────

export interface GradientStop {
  color: HexColor;
  position: number;
  opacity?: number;
}

export interface GradientFill {
  type: 'linear' | 'radial';
  angle?: number;
  stops: GradientStop[];
}

export interface SolidFillObject {
  type: 'solid';
  color: HexColor;
  opacity: number;
}

export interface GradientFillObject {
  type: 'gradient';
  gradient: GradientFill;
}

export interface ImageFillObject {
  type: 'image';
  url: string;
}

export type ShapeFill =
  | HexColor
  | SolidFillObject
  | GradientFillObject
  | ImageFillObject
  | 'none'
  | null;

// ─────────────────────────── Background ──────────────────────────────────────

export interface Background {
  type: 'solid' | 'gradient' | 'image' | 'pattern' | null;
  color: HexColor | null;
  gradient: GradientFill | null;
  image: string | null;
}

// ─────────────────────────── Shadow ──────────────────────────────────────────

export interface Shadow {
  blur: number;
  distance: number;
  angle: number;
  color: HexColor;
  opacity: number;
}

export interface GlowEffect {
  radius: number;
  color: HexColor;
  opacity: number;
}

export interface InnerShadow {
  blur: number;
  distance: number;
  angle: number;
  color: HexColor;
  opacity: number;
}

export interface ReflectionEffect {
  blur: number;
  distance: number;
  size: number;
  startOpacity: number;
  endOpacity: number;
}

// ─────────────────────────── Text ────────────────────────────────────────────

export interface BulletInfo {
  type: 'none' | 'auto' | 'char' | 'picture';
  char?: string;
  numType?: string | null;
  startAt?: number | null;
  imageSrc?: string | null;
  font?: string | null;
  color?: HexColor | null;
  sizePct?: number;
  sizePts?: number;
  followTextFont?: boolean;
  followTextColor?: boolean;
  followTextSize?: boolean;
}

export interface TextRun {
  text: string;
  color?: HexColor | null;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  textTransform?: string;
  fontSize?: number | null;
  fontFamily?: string | null;
  align?: string;
  highlight?: HexColor | null;
  shadow?: Shadow | null;
  glow?: GlowEffect | null;
  link?: string | null;
  bullet?: BulletInfo | null;
  indentLevel?: number;
  marLEm?: number;
  indentEm?: number;
  spaceBeforeEm?: number;
  spaceAfterEm?: number;
  lineHeight?: number | null;
}

export interface TextContent {
  paragraphs: TextRun[][];
}

export interface TextInsetsEMU {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

export type TextAutoFitMode = 'norm' | 'none' | 'shape';

// ─────────────────────────── Custom Geometry ─────────────────────────────────

export interface CustomGeometryPath {
  d: string;
  w: number;
  h: number;
  fill?: string;
  stroke?: string;
}

export type CustomGeometry = CustomGeometryPath[];

// ─────────────────────────── Connector endpoints ─────────────────────────────

export interface ConnectorEndpoint {
  shapeId: number;
  idx: number;
}

export interface LinePoints {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

// ─────────────────────────── Table ───────────────────────────────────────────

export interface TableCellBorder {
  color?: HexColor | null;
  width?: number;
  style?: string;
}

export interface TableCell {
  text: TextContent | null;
  fill: ShapeFill;
  borders: {
    top?: TableCellBorder;
    bottom?: TableCellBorder;
    left?: TableCellBorder;
    right?: TableCellBorder;
  };
  colSpan: number;
  rowSpan: number;
  isHeader: boolean;
  verticalAlign?: 'top' | 'middle' | 'bottom';
  marginTop?: number;
  marginBottom?: number;
  marginLeft?: number;
  marginRight?: number;
}

export interface TableRow {
  cells: TableCell[];
}

// ─────────────────────────── Chart ───────────────────────────────────────────

export interface ChartSeries {
  name: string;
  values: (number | null)[];
  color?: HexColor | null;
  dataPointColors?: (HexColor | null)[];
}

export interface ChartAxisSettings {
  min?: number | null;
  max?: number | null;
  formatCode?: string | null;
}

export interface ChartData {
  chartType: string;
  categories: string[];
  series: ChartSeries[];
  holeSize?: number;
  stacking?: string | null;
  barDir?: string;
  gapWidth?: number;
  overlap?: number;
  legend?: { position?: string; overlay?: boolean } | null;
  axes?: { value?: ChartAxisSettings };
}

// ─────────────────────────── Shapes ──────────────────────────────────────────

export interface ShapeBase {
  type: string;
  x: number;
  y: number;
  width: number;
  height: number;
  xEMU?: number;
  yEMU?: number;
  cxEMU?: number;
  cyEMU?: number;
  rotation?: number;
  fill?: ShapeFill;
  stroke?: HexColor | 'none' | null;
  strokeWidth?: number;
  strokeDash?: 'solid' | 'dot' | 'sysDot' | 'dash' | 'sysDash' | 'dashDot' | 'sysDashDot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot';
  shadow?: Shadow | null;
  glow?: GlowEffect | null;
  innerShadow?: InnerShadow | null;
  reflection?: ReflectionEffect | null;
  cornerRadius?: number | null;
  text?: TextContent | null;
  zIndex?: number;
  _treeOrder?: number;
  layer?: 'slide' | 'layout' | 'master' | 'bg' | string;
  shapeId?: number;
  isPlaceholder?: boolean;
  placeholderType?: string;
  placeholderIdx?: string | null;
  flipH?: boolean;
  flipV?: boolean;
  textVAlign?: 'top' | 'middle' | 'bottom';
  textWrap?: boolean;
  textAutoFit?: TextAutoFitMode;
  textInsetsEMU?: TextInsetsEMU;
  textVertical?: string;
  textColumns?: number;
  textColumnSpacingEMU?: number;
  textBodyRotation?: number;
  name?: string;
  _groupIsBackground?: boolean;
  _hasExplicitTransform?: boolean;
}

export interface PictureShape extends ShapeBase {
  type: 'picture';
  src: string | null;
}

export interface VideoShape extends ShapeBase {
  type: 'video';
  src: string | null;
  mimeType: string | null;
  poster: string | null;
  isAudio: boolean;
}

export interface LineShape extends ShapeBase {
  type: 'line' | 'straightConnector1' | 'bentConnector2' | 'bentConnector3' | 'bentConnector4' | 'bentConnector5' | 'curvedConnector2' | 'curvedConnector3' | 'curvedConnector4' | 'curvedConnector5';
  arrowHead?: string;
  arrowTail?: string;
  startCxn?: ConnectorEndpoint | null;
  endCxn?: ConnectorEndpoint | null;
  linePoints?: LinePoints;
}

export interface TableShape extends ShapeBase {
  type: 'table';
  columnWidths: number[];
  rowHeights: number[];
  rows: TableRow[];
  borderColor?: HexColor;
  borderWidth?: number;
  /** True when the first row should be styled as a header row. */
  hasHeaderRow?: boolean;
  /** True when the last row should be styled as a footer row. */
  hasFooterRow?: boolean;
  /** True when alternating row colours (banding) should be applied. */
  showBandedRows?: boolean;
  /** True when alternating column colours (banding) should be applied. */
  showBandedColumns?: boolean;
  /** True when the first column has a distinct style. */
  hasFirstColumn?: boolean;
  /** True when the last column has a distinct style. */
  hasLastColumn?: boolean;
  /** ID of the applied table style preset, if any. */
  tablePresetId?: string;
}

export interface ChartShape extends ShapeBase {
  type: 'chart';
  chartRelId?: string | null;
  chartTarget?: string | null;
  chartData?: ChartData | null;
  /** User-created static chart data (not from a PPTX file). */
  userChart?: import('@/shared/chart/types').StaticUserChart | null;
}

export interface CustomShape extends ShapeBase {
  type: 'custom';
  customGeometry: CustomGeometry;
}

// ─────────────────────────── Diagram / SmartArt ───────────────────────────────

/** Supported SmartArt diagram layout types. */
export type DiagramType = 'list' | 'process' | 'hierarchy' | 'cycle';

/** A single node inside a SmartArt diagram. */
export interface DiagramNode {
  id: string;
  text: string;
  /** ID of the parent node (hierarchy diagrams). Null/undefined = root. */
  parentId?: string | null;
  /** Depth level from root (computed during parsing). */
  level?: number;
}

/** A SmartArt / diagram shape. */
export interface DiagramShape extends ShapeBase {
  type: 'diagram';
  diagramType: DiagramType;
  nodes: DiagramNode[];
  accentColor?: string;
  /** @internal rel IDs resolved asynchronously during parsing; deleted after. */
  _diagramRelIds?: { dm: string; lo: string } | null;
}

export type AnyShape =
  | ShapeBase
  | PictureShape
  | VideoShape
  | LineShape
  | TableShape
  | ChartShape
  | CustomShape
  | DiagramShape;

// ─────────────────────────── Slide ───────────────────────────────────────────

/** Direction used by push/wipe/cover/fly slide transitions. */
export type TransitionDirection = 'l' | 'r' | 'u' | 'd';

/** A parsed slide transition (from &lt;p:transition&gt;). */
export interface SlideTransition {
  /** Visual transition type. 'none' = instant cut. */
  type: 'fade' | 'push' | 'wipe' | 'cover' | 'zoom' | 'fly' | 'none';
  direction?: TransitionDirection;
  /** Duration in milliseconds. */
  duration: number;
  /** True if clicking advances the transition. */
  advanceOnClick: boolean;
  /** Auto-advance after N ms (undefined = no auto-advance). */
  advanceAfterMs?: number;
}

/** Type of shape animation effect. */
export type AnimationType = 'entrance' | 'exit' | 'emphasis';

/**
 * A single parsed shape animation (from &lt;p:timing&gt;).
 * clickStep=0 means the animation auto-plays on slide entry.
 * clickStep≥1 means it triggers on the Nth user click inside the slide.
 */
export interface ShapeAnimation {
  shapeId: number;
  type: AnimationType;
  /**
   * CSS-friendly effect identifier:
   * 'appear' | 'fade' | 'dissolve' | 'zoom' | 'spin' | 'bounce' |
   * 'fly-left' | 'fly-right' | 'fly-top' | 'fly-bottom' |
   * 'wipe-right' | 'wipe-left' | 'wipe-down' | 'wipe-up' |
   * 'split-h' | 'split-v' | 'blinds-h' | 'blinds-v'
   */
  effect: string;
  duration: number;
  delay: number;
  clickStep: number;
}

export interface SlideSize {
  cx: number;
  cy: number;
  ratio: number;
  invRatio: number;
}

export interface HeaderFooterSettings {
  showSlideNumber: boolean;
  showFooter: boolean;
  showDate: boolean;
  /** Footer text shown in footer placeholders (type='ftr'). */
  footerText: string;
  /** Date text shown in date/time placeholders (type='dt'). */
  dateText: string;
}

export interface ParsedSlide {
  background: Background | null;
  shapes: AnyShape[];
  layoutPath: string | null;
  textStyles: unknown | null;
  masterPath: string | null;
  slideSize: SlideSize | null;
  sourceSlidePath?: string | null;
  sourceSlideRelsPath?: string | null;
  /** Display name for the layout template (e.g. "Title Slide", "Blank"). Only set on layout templates. */
  layoutName?: string | null;
  /** Parsed slide transition (from &lt;p:transition&gt;). Null if not specified. */
  transition?: SlideTransition | null;
  /** Parsed entrance/exit/emphasis animations for shapes on this slide. */
  animations?: ShapeAnimation[];
  /** Plain-text speaker notes (from &lt;p:notes&gt; / notesSlide). Null if none. */
  speakerNotes?: string | null;
  /** Header/footer visibility + text state for this slide. */
  headerFooter?: HeaderFooterSettings | null;
}

// ─────────────────────────── Presentation ────────────────────────────────────

export interface SlideIdEntry {
  id: string | null;
  rId: string | null;
}

export interface ParsedPresentation {
  slideCount: number;
  slideIds: SlideIdEntry[];
  slideSize: SlideSize | null;
  /** Presentation-wide default header/footer settings from p:pres > p:hf. */
  headerFooter?: HeaderFooterSettings | null;
}

// ─────────────────────────── Text Defaults ───────────────────────────────────

export interface LevelFormatting {
  fontSize?: number | null;
  fontFamily?: string | null;
  color?: HexColor | null;
  bold?: boolean | null;
  italic?: boolean | null;
  align?: string | null;
  marLEm?: number | null;
  indentEm?: number | null;
  spaceBeforeEm?: number | null;
  spaceAfterEm?: number | null;
  lineHeight?: number | null;
  bullet?: BulletInfo | null;
}

export interface TextStyles {
  titleStyle?: Record<number | 'default', LevelFormatting> | null;
  bodyStyle?: Record<number | 'default', LevelFormatting> | null;
  otherStyle?: Record<number | 'default', LevelFormatting> | null;
  textStyles?: Record<string, Record<number | 'default', LevelFormatting>>;
}

export type TextDefaultsProvider = (
  placeholderType: string,
  level: number,
  placeholderIdx?: string | null
) => LevelFormatting | null;

// ─────────────────────────── EMF ─────────────────────────────────────────────

export interface EmfConversionResult {
  svgText: string;
  width: number;
  height: number;
}
