import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class TextBoxElement extends DocumentElement {
  constructor(
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
  ) {
    super(ElementType.TextBox, children, style);
  }
}
