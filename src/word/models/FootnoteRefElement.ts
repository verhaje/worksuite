import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export type FootnoteNoteType = 'footnote' | 'endnote';

export class FootnoteRefElement extends DocumentElement {
  constructor(
    public readonly refId: string,
    public readonly noteType: FootnoteNoteType,
    public readonly noteIndex: number,
    public readonly noteContent: IDocumentElement[],
    style: IStyleProperties = {},
  ) {
    super(ElementType.FootnoteRef, [], style);
  }
}
