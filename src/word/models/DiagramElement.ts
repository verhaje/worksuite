import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';

export class DiagramElement extends DocumentElement {
  constructor(
    public readonly title: string,
    public readonly items: string[] = [],
    style: IStyleProperties = {},
  ) {
    super(ElementType.Diagram, [], style);
  }
}