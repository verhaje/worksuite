import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export type TrackedChangeType = 'insert' | 'delete';

export class TrackedChangeElement extends DocumentElement {
  constructor(
    public readonly changeType: TrackedChangeType,
    children: IDocumentElement[] = [],
    public readonly author: string = '',
    public readonly date: string = '',
    style: IStyleProperties = {},
  ) {
    super(changeType === 'insert' ? ElementType.TrackedInsert : ElementType.TrackedDelete, children, style);
  }
}
