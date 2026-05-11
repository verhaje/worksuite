import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';

export class RunElement extends DocumentElement {
  constructor(
    public readonly text: string,
    style: IStyleProperties = {},
  ) {
    super(ElementType.Run, [], style);
  }
}
