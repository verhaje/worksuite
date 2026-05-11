import { DocumentElement } from './DocumentElement';
import { ElementType, IStyleProperties } from '../interfaces';

/**
 * Holds a converted MathML string for a single m:oMath expression.
 * `isDisplay` reflects m:oMathPara display context.
 */
export class MathElement extends DocumentElement {
  constructor(
    public readonly mathml: string,
    public readonly isDisplay: boolean = false,
    style: IStyleProperties = {},
  ) {
    super(ElementType.Math, [], style);
  }
}
