import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export type TabStopLeader = 'none' | 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot';
export type TabStopAlignment = 'left' | 'right' | 'center' | 'decimal' | 'num' | 'bar' | 'clear';

export interface ITabStop {
  /** Tab stop position in twips. */
  position: number;
  alignment: TabStopAlignment;
  leader: TabStopLeader;
}

export class ParagraphElement extends DocumentElement {
  constructor(
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
    public readonly numberingId?: string,
    public readonly numberingLevel?: number,
    public readonly numberingFormat?: string,
    public readonly numberingText?: string,
    public readonly numberingStart?: number,
    public readonly tabStops?: ITabStop[],
    public readonly bookmarkNames?: string[],
    public readonly numberingFont?: string,
    /** The w:styleId of the named paragraph style applied to this paragraph, if any. */
    public readonly styleId?: string,
    /** w:keepNext — keep this paragraph on the same page as the next. */
    public readonly keepNext?: boolean,
    /** w:keepLines — keep all lines of this paragraph on the same page. */
    public readonly keepLines?: boolean,
  ) {
    super(ElementType.Paragraph, children, style);
  }
}
