import { DocumentElement } from './DocumentElement';
import { ElementType } from '../interfaces';

export class LineBreakElement extends DocumentElement {
  constructor() {
    super(ElementType.LineBreak, [], {});
  }
}
