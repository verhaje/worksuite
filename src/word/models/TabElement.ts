import { DocumentElement } from './DocumentElement';
import { ElementType } from '../interfaces';

export class TabElement extends DocumentElement {
  constructor() {
    super(ElementType.Tab, [], {});
  }
}
