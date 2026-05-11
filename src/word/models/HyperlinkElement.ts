import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class HyperlinkElement extends DocumentElement {
  constructor(
    public readonly href: string,
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
  ) {
    super(ElementType.Hyperlink, children, style);
  }
}
