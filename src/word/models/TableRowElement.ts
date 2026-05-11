import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class TableRowElement extends DocumentElement {
  constructor(
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
    public readonly isHeader: boolean = false,
    public readonly isFooter: boolean = false,
    public readonly heightRule?: 'auto' | 'atLeast' | 'exact',
  ) {
    super(ElementType.TableRow, children, style);
  }
}
