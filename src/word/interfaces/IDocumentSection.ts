import { IDocumentLayout } from './IDocumentLayout';
import { IHeaderFooterSet } from './IHeaderFooterSet';

/**
 * A section range in the document body with section-specific layout and header/footer variants.
 */
export interface IDocumentSection {
  readonly startBodyIndex: number;
  readonly endBodyIndex: number;
  readonly headers: IHeaderFooterSet;
  readonly footers: IHeaderFooterSet;
  readonly hasFirstPageHeaderFooter: boolean;
  readonly layout?: IDocumentLayout;
}