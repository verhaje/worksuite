import { DocumentElement } from './DocumentElement';
import { ElementType } from '../interfaces';

export class PageBreakElement extends DocumentElement {
  constructor() {
    super(ElementType.PageBreak, [], {});
  }
}