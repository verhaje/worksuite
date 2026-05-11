import { IDocumentElement, ElementType, IStyleProperties } from '../interfaces';

/**
 * Base class for all document elements.
 * Liskov Substitution: any subclass can be used wherever IDocumentElement is expected.
 */
export abstract class DocumentElement implements IDocumentElement {
  public readonly children: IDocumentElement[];
  public readonly style: IStyleProperties;

  constructor(
    public readonly type: ElementType,
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
  ) {
    this.children = children;
    this.style = style;
  }
}
