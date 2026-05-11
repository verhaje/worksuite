import { ElementType } from './ElementType';
import { IStyleProperties } from './IStyleProperties';

/**
 * Interface Segregation: minimal contract for any document element.
 */
export interface IDocumentElement {
  readonly type: ElementType;
  readonly children: IDocumentElement[];
  readonly style: IStyleProperties;
}
