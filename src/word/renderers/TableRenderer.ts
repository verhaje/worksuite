import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { TableElement, TableRowElement, TableCellElement } from '../models';

function normalizeVerticalAlign(value: string | undefined): string | undefined {
  switch (value) {
    case 'center':
      return 'middle';
    case 'middle':
    case 'bottom':
    case 'top':
      return value;
    default:
      return undefined;
  }
}

/**
 * Single Responsibility: renders Table, TableRow and TableCell elements.
 */
export class TableRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return (
      element.type === ElementType.Table ||
      element.type === ElementType.TableRow ||
      element.type === ElementType.TableCell
    );
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    switch (element.type) {
      case ElementType.Table:
        return this.renderTable(element as TableElement, renderChild);
      case ElementType.TableRow:
        return this.renderRow(element as TableRowElement, renderChild);
      case ElementType.TableCell:
        return this.renderCell(element as TableCellElement, renderChild);
      default:
        return document.createElement('div');
    }
  }

  private renderTable(
    table: TableElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = 'docx-table-wrapper';
    if (table.cssThemeClass) wrapper.classList.add(table.cssThemeClass);

    const tableEl = document.createElement('table');
    tableEl.style.borderCollapse = 'collapse';
    tableEl.style.width = table.style.width ?? '100%';
    if (table.style.position) tableEl.style.position = table.style.position;
    if (table.style.left) tableEl.style.left = table.style.left;
    if (table.style.top) tableEl.style.top = table.style.top;
    if (table.style.right) tableEl.style.right = table.style.right;
    if (table.style.bottom) tableEl.style.bottom = table.style.bottom;
    if (table.style.float) tableEl.style.float = table.style.float;
    if (table.style.marginTop) tableEl.style.marginTop = table.style.marginTop;
    if (table.style.marginBottom) tableEl.style.marginBottom = table.style.marginBottom;
    if (table.style.marginLeft) tableEl.style.marginLeft = table.style.marginLeft;
    if (table.style.marginRight) tableEl.style.marginRight = table.style.marginRight;
    // Table-level borders are applied here for programmatically constructed TableElements.
    // When tables are parsed from XML, borders are distributed to individual cells by position
    // (see TableParser). With border-collapse:collapse, cell borders always take priority
    // over the table element's border, so there is no double-border issue.
    if (table.style.borderTop) tableEl.style.borderTop = table.style.borderTop;
    if (table.style.borderBottom) tableEl.style.borderBottom = table.style.borderBottom;
    if (table.style.borderLeft) tableEl.style.borderLeft = table.style.borderLeft;
    if (table.style.borderRight) tableEl.style.borderRight = table.style.borderRight;
    if (table.style.backgroundColor) tableEl.style.backgroundColor = table.style.backgroundColor;
    if (table.style.color) tableEl.style.color = table.style.color;

    if (table.columnWidths.length > 0) {
      const colGroup = document.createElement('colgroup');
      table.columnWidths.forEach((width) => {
        const col = document.createElement('col');
        col.style.width = width;
        colGroup.appendChild(col);
      });
      tableEl.appendChild(colGroup);
    }

    const tbody = document.createElement('tbody');
    table.children.forEach((child, childIndex) => {
      const rendered = renderChild(child, childIndex);
      tbody.appendChild(rendered);
    });
    tableEl.appendChild(tbody);

    wrapper.appendChild(tableEl);
    // Top-level tables get default vertical spacing; the wrapper is unstyled
    // so the caller (or outer CSS) can control it. Set a default margin on the
    // wrapper that nested tables will override in renderCell.
    wrapper.style.marginTop = '8pt';
    wrapper.style.marginBottom = '8pt';
    return wrapper;
  }

  private renderRow(
    row: TableRowElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const tr = document.createElement('tr');
    if (row.isHeader) tr.classList.add('docx-table-row--header');
    if (row.isFooter) tr.classList.add('docx-table-row--footer');
    if (row.style.height) tr.style.height = row.style.height;
    if (row.style.backgroundColor) tr.style.backgroundColor = row.style.backgroundColor;
    if (row.style.color) tr.style.color = row.style.color;
    row.children.forEach((child, childIndex) => {
      if (child.type === ElementType.TableCell) {
        const cell = child as TableCellElement;
        if (cell.verticalMerge === 'continue') {
          return;
        }
      }

      const rendered = renderChild(child, childIndex);
      tr.appendChild(rendered);
    });
    return tr;
  }

  private renderCell(
    cell: TableCellElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const td = document.createElement('td');
    if (cell.colSpan > 1) td.colSpan = cell.colSpan;
    if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;

    const style = cell.style;
    if (style.width) td.style.width = style.width;
    if (style.borderTop) td.style.borderTop = style.borderTop;
    if (style.borderBottom) td.style.borderBottom = style.borderBottom;
    if (style.borderLeft) td.style.borderLeft = style.borderLeft;
    if (style.borderRight) td.style.borderRight = style.borderRight;
    if (style.paddingTop) td.style.paddingTop = style.paddingTop;
    if (style.paddingBottom) td.style.paddingBottom = style.paddingBottom;
    if (style.paddingLeft) td.style.paddingLeft = style.paddingLeft;
    if (style.paddingRight) td.style.paddingRight = style.paddingRight;
    if (style.backgroundColor) td.style.backgroundColor = style.backgroundColor;
    const verticalAlign = normalizeVerticalAlign(style.verticalAlign);
    if (verticalAlign) td.style.verticalAlign = verticalAlign;
    if (style.color) td.style.color = style.color;
    td.style.overflowWrap = 'anywhere';
    td.style.wordBreak = 'break-word';

    cell.children.forEach((child, childIndex) => {
      const rendered = renderChild(child, childIndex) as HTMLElement;
      // Nested tables: suppress the default 8pt wrapper margins that are
      // applied in renderTable, since cell padding already provides spacing.
      if (child.type === ElementType.Table && rendered instanceof HTMLElement) {
        rendered.style.marginTop = '0';
        rendered.style.marginBottom = '0';
      }
      td.appendChild(rendered);
    });

    return td;
  }
}
