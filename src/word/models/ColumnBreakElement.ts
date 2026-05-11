import { DocumentElement } from './DocumentElement';
import { ElementType } from '../interfaces';

export class ColumnBreakElement extends DocumentElement {
  constructor() {
    super(ElementType.ColumnBreak, [], {});
  }
}