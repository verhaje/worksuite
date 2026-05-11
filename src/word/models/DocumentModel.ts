import { IDocumentModel, IDocumentElement, IDocumentLayout, IDocumentSection } from '../interfaces';
import { IHeaderFooterSet } from '../interfaces/IHeaderFooterSet';
import { IThemeFormatScheme } from '../interfaces/IThemeFormatScheme';
import type { INamedStyle } from '../interfaces/INamedStyle';

/**
 * Immutable document model holding the parsed body elements.
 */
export class DocumentModel implements IDocumentModel {
  constructor(
    public readonly body: IDocumentElement[],
    public readonly headers: IHeaderFooterSet = { default: [] },
    public readonly footers: IHeaderFooterSet = { default: [] },
    public readonly hasFirstPageHeaderFooter: boolean = false,
    public readonly hasEvenOddHeaderFooter: boolean = false,
    public readonly layout?: IDocumentLayout,
    public readonly sections?: IDocumentSection[],
    public readonly comments?: ReadonlyMap<string, IDocumentElement[]>,
    public readonly footnotes?: ReadonlyMap<string, IDocumentElement[]>,
    public readonly endnotes?: ReadonlyMap<string, IDocumentElement[]>,
    public readonly themeColorMap?: ReadonlyMap<string, string>,
    public readonly themeFontMap?: ReadonlyMap<string, string>,
    public readonly coverPageRanges?: ReadonlyArray<{ startBodyIndex: number; endBodyIndex: number }>,
    public readonly attachedTemplate?: import('../interfaces').IAttachedTemplateMetadata,
    public readonly themeFormatScheme?: IThemeFormatScheme,
    public readonly namedStyles?: ReadonlyMap<string, INamedStyle>,
    public readonly isProtected: boolean = false,
  ) {}
}
