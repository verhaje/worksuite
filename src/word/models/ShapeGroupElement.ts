import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

/** Container for all shapes in a wordprocessing group (wpg:wgp). */
export class ShapeGroupElement extends DocumentElement {
  constructor(
    children: IDocumentElement[],
    /** Overall width of the group in CSS pixels */
    public readonly width: number,
    /** Overall height of the group in CSS pixels */
    public readonly height: number,
    /** Page-relative position and other layout styles for the group container */
    style: IStyleProperties = {},
  ) {
    super(ElementType.ShapeGroup, children, style);
  }
}
