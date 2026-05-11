/**
 * Layout metrics derived from section/page settings.
 */
export interface IDocumentLayout {
  readonly pageWidthPx: number;
  readonly pageHeightPx: number;
  readonly marginTopPx: number;
  readonly marginRightPx: number;
  readonly marginBottomPx: number;
  readonly marginLeftPx: number;
  readonly paddingTopPx?: number;
  readonly paddingRightPx?: number;
  readonly paddingBottomPx?: number;
  readonly paddingLeftPx?: number;
  readonly columnCount?: number;
  readonly columnGapPx?: number;
  readonly columnSeparator?: boolean;
  readonly headerDistancePx: number;
  readonly footerDistancePx: number;
  /**
   * Word section break type.  'continuous' means no new page should be started —
   * the section transition happens mid-page (e.g. for column changes).
   */
  readonly sectionType?: 'continuous' | 'nextPage' | 'oddPage' | 'evenPage' | 'nextColumn';
}
