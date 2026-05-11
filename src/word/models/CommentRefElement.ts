import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class CommentRefElement extends DocumentElement {
  constructor(
    public readonly commentId: string,
    public readonly commentIndex: number,
    public readonly commentContent: IDocumentElement[],
    public readonly author: string = '',
    public readonly date: string = '',
    style: IStyleProperties = {},
  ) {
    super(ElementType.CommentRef, [], style);
  }
}
