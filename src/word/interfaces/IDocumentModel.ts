import { IDocumentElement } from './IDocumentElement';
import { IDocumentLayout } from './IDocumentLayout';
import { IHeaderFooterSet } from './IHeaderFooterSet';
import { IDocumentSection } from './IDocumentSection';
import { IThemeFormatScheme } from './IThemeFormatScheme';
import type { INamedStyle } from './INamedStyle';

export interface IAttachedTemplateMetadata {
  readonly relationshipId: string;
  readonly target: string;
  readonly targetMode?: 'External' | 'Internal';
  readonly relationshipType?: string;
}

/**
 * Represents the full parsed document model.
 */
export interface IDocumentModel {
  readonly body: IDocumentElement[];
  readonly headers: IHeaderFooterSet;
  readonly footers: IHeaderFooterSet;
  readonly hasFirstPageHeaderFooter: boolean;
  readonly hasEvenOddHeaderFooter: boolean;
  readonly layout?: IDocumentLayout;
  readonly sections?: IDocumentSection[];
  readonly comments?: ReadonlyMap<string, IDocumentElement[]>;
  readonly footnotes?: ReadonlyMap<string, IDocumentElement[]>;
  readonly endnotes?: ReadonlyMap<string, IDocumentElement[]>;
  readonly themeColorMap?: ReadonlyMap<string, string>;
  readonly themeFontMap?: ReadonlyMap<string, string>;
  readonly themeFormatScheme?: IThemeFormatScheme;
  readonly attachedTemplate?: IAttachedTemplateMetadata;
  readonly coverPageRanges?: ReadonlyArray<{ startBodyIndex: number; endBodyIndex: number }>;
  /** Named styles from styles.xml, keyed by styleId. */
  readonly namedStyles?: ReadonlyMap<string, INamedStyle>;
  /** True when `<w:documentProtection w:enforcement="1"/>` is present in word/settings.xml. */
  readonly isProtected?: boolean;
}
