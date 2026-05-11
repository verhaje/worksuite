import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';

export type PageNumberType = 'current' | 'total';

export class PageNumberElement extends DocumentElement {
  constructor(
    public readonly numberType: PageNumberType = 'current',
    style: IStyleProperties = {},
  ) {
    super(ElementType.PageNumber, [], style);
  }
}
