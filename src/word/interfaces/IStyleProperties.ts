/**
 * Style properties applicable to paragraphs and runs.
 * Interface Segregation: only style concerns live here.
 */
export interface IStyleProperties {
  fontFamily?: string;
  fontSize?: string;
  fontWeight?: string;
  fontStyle?: string;
  textDecoration?: string;
  color?: string;
  backgroundColor?: string;
  gradientStartColor?: string;
  gradientEndColor?: string;
  gradientAngle?: string;
  textAlign?: string;
  lineHeight?: string;
  letterSpacing?: string;
  textTransform?: string;
  fontVariant?: string;
  marginTop?: string;
  marginBottom?: string;
  marginLeft?: string;
  marginRight?: string;
  paddingTop?: string;
  paddingBottom?: string;
  paddingLeft?: string;
  paddingRight?: string;
  borderTop?: string;
  borderBottom?: string;
  borderLeft?: string;
  borderRight?: string;
  borderInsideH?: string;
  borderInsideV?: string;
  borderStyle?: string;
  borderDash?: string;
  borderWidth?: string;
  borderColor?: string;
  backgroundImage?: string;
  shadowColor?: string;
  shadowOpacity?: string;
  shadowOffsetX?: string;
  shadowOffsetY?: string;
  shadowBlur?: string;
  /** CSS opacity value (e.g. "0.7" = 30% transparency). */
  opacity?: string;
  /** Crop offsets as percentages (0–100) from each edge. */
  cropLeft?: number;
  cropTop?: number;
  cropRight?: number;
  cropBottom?: number;
  /** Hyperlink URL applied to the image. */
  hyperlinkHref?: string;
  verticalAlign?: string;
  textIndent?: string;
  display?: string;
  flexDirection?: string;
  justifyContent?: string;
  position?: string;
  left?: string;
  top?: string;
  right?: string;
  bottom?: string;
  width?: string;
  height?: string;
  transform?: string;
  float?: string;
  direction?: string;
  unicodeBidi?: string;
  /** True when the element is positioned relative to the page (wp:anchor with relativeFrom="page"). */
  isPageRelative?: boolean;
  /** z-index value as a string (e.g. '1') for page-relative elements. */
  zIndex?: string;
}
