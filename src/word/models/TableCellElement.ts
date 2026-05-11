import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class TableCellElement extends DocumentElement {
  constructor(
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
    public readonly colSpan: number = 1,
    public rowSpan: number = 1,
    public readonly verticalMerge?: 'restart' | 'continue',
  ) {
    super(ElementType.TableCell, children, style);
  }
}
