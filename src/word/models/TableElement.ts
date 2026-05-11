import { DocumentElement } from './DocumentElement';
import { ElementType, IDocumentElement, IStyleProperties } from '../interfaces';

export class TableElement extends DocumentElement {
  constructor(
    children: IDocumentElement[] = [],
    style: IStyleProperties = {},
    public readonly columnWidths: readonly string[] = [],
    public readonly tableStyleId?: string,
    /** CSS class name applied for visual theme (e.g. 'word-table-theme-blue'). */
    public readonly cssThemeClass?: string,
  ) {
    super(ElementType.Table, children, style);
  }
}
