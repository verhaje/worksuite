import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';

export class ImageElement extends DocumentElement {
  constructor(
    public readonly src: string,
    public readonly alt: string = '',
    style: IStyleProperties = {},
    public readonly rotation: number = 0,
  ) {
    super(ElementType.Image, [], style);
  }
}
