export type TableCellPath = [number, number, number];
export type TableRowPath = [number, number];
export type TableColumnSelection = { tableIndex: number; columnIndexes: number[] };

export interface TableSelectionControllerHost {
  parsePath(rawPath: string | undefined): number[] | null;
  getRootElement(): HTMLElement;
  getTableCellType(): string;
  getTableRowType(): string;
  getSelectedTableCellPaths(): TableCellPath[];
  setSelectedTableCellPaths(paths: TableCellPath[]): void;
  getSelectedTableRowPaths(): TableRowPath[];
  setSelectedTableRowPaths(paths: TableRowPath[]): void;
  getSelectedTableColumnSelection(): TableColumnSelection | null;
  setSelectedTableColumnSelection(selection: TableColumnSelection | null): void;
  getSelectedTableCellPath(): TableCellPath | null;
  setSelectedPath(path: number[] | null): void;
  setSelectedType(type: string | null): void;
  setSelectedParagraphIndexes(indexes: number[]): void;
  setLastParagraphRangeSelection(indexes: number[]): void;
  refreshSelectionUi(renderedDocument: HTMLElement): void;
}

export class TableSelectionController {
  constructor(private readonly host: TableSelectionControllerHost) {}

  selectTableCellRange(anchor: TableCellPath, target: TableCellPath, additive = false): void {
    if (anchor[0] !== target[0]) {
      this.selectTableCell(target, additive);
      return;
    }

    const tableIndex = anchor[0];
    const minRow = Math.min(anchor[1], target[1]);
    const maxRow = Math.max(anchor[1], target[1]);
    const minCol = Math.min(anchor[2], target[2]);
    const maxCol = Math.max(anchor[2], target[2]);

    const rangePaths: TableCellPath[] = [];
    for (let rowIndex = minRow; rowIndex <= maxRow; rowIndex++) {
      for (let colIndex = minCol; colIndex <= maxCol; colIndex++) {
        rangePaths.push([tableIndex, rowIndex, colIndex]);
      }
    }

    if (additive) {
      const merged = new Map<string, TableCellPath>();
      this.host.getSelectedTableCellPaths().forEach((path) => merged.set(path.join('.'), path));
      rangePaths.forEach((path) => merged.set(path.join('.'), path));
      this.host.setSelectedTableCellPaths(Array.from(merged.values()));
    } else {
      this.host.setSelectedTableCellPaths(rangePaths);
    }

    this.host.setSelectedTableRowPaths([]);
    this.host.setSelectedTableColumnSelection({ tableIndex, columnIndexes: [minCol, maxCol].sort((a, b) => a - b) });
    this.host.setSelectedPath([...target]);
    this.host.setSelectedType(this.host.getTableCellType());
    this.host.setSelectedParagraphIndexes([]);
    this.host.setLastParagraphRangeSelection([]);
  }

  promoteSelectionToRow(): void {
    const cellPath = this.host.getSelectedTableCellPaths()[0] ?? this.host.getSelectedTableCellPath();
    if (!cellPath) {
      return;
    }

    this.selectTableRow(cellPath[0], cellPath[1], false);
    this.refreshSelectionUiIfRendered();
  }

  promoteSelectionToColumn(): void {
    const cellPath = this.host.getSelectedTableCellPaths()[0] ?? this.host.getSelectedTableCellPath();
    if (!cellPath) {
      return;
    }

    this.selectTableColumn(cellPath[0], cellPath[2], false);
    this.refreshSelectionUiIfRendered();
  }

  captureTableSelectionFromPointer(
    target: HTMLElement,
    multiSelect: boolean,
    selectColumn: boolean,
    selectRow: boolean,
  ): boolean {
    const cellHost = target.closest<HTMLElement>('[data-doc-type="tableCell"]');
    const rowHost = target.closest<HTMLElement>('[data-doc-type="tableRow"]');

    if (cellHost?.dataset.docPath) {
      const cellPath = this.host.parsePath(cellHost.dataset.docPath);
      if (!cellPath || cellPath.length !== 3) {
        return false;
      }

      if (selectColumn) {
        this.selectTableColumn(cellPath[0], cellPath[2], multiSelect);
        return true;
      }

      if (selectRow) {
        this.selectTableRow(cellPath[0], cellPath[1], multiSelect);
        return true;
      }

      this.selectTableCell(cellPath as TableCellPath, multiSelect);
      return true;
    }

    if (rowHost?.dataset.docPath) {
      const rowPath = this.host.parsePath(rowHost.dataset.docPath);
      if (!rowPath || rowPath.length !== 2) {
        return false;
      }

      this.selectTableRow(rowPath[0], rowPath[1], multiSelect);
      return true;
    }

    return false;
  }

  selectTableCell(path: TableCellPath, multiSelect: boolean): void {
    const key = path.join('.');
    const currentPaths = this.host.getSelectedTableCellPaths();
    const existingKeys = new Set(currentPaths.map((item) => item.join('.')));
    if (!multiSelect) {
      this.host.setSelectedTableCellPaths([path]);
    } else if (existingKeys.has(key)) {
      this.host.setSelectedTableCellPaths(currentPaths.filter((item) => item.join('.') !== key));
    } else {
      this.host.setSelectedTableCellPaths([...currentPaths, path]);
    }

    this.host.setSelectedTableRowPaths([]);
    this.host.setSelectedTableColumnSelection({ tableIndex: path[0], columnIndexes: [path[2]] });
    this.host.setSelectedPath([...path]);
    this.host.setSelectedType(this.host.getTableCellType());
    this.host.setSelectedParagraphIndexes([]);
    this.host.setLastParagraphRangeSelection([]);
  }

  selectTableRow(tableIndex: number, rowIndex: number, multiSelect: boolean): void {
    const key = `${tableIndex}.${rowIndex}`;
    const currentRows = this.host.getSelectedTableRowPaths();
    const existingKeys = new Set(currentRows.map((item) => item.join('.')));
    if (!multiSelect) {
      this.host.setSelectedTableRowPaths([[tableIndex, rowIndex]]);
    } else if (existingKeys.has(key)) {
      this.host.setSelectedTableRowPaths(currentRows.filter((item) => item.join('.') !== key));
    } else {
      this.host.setSelectedTableRowPaths([...currentRows, [tableIndex, rowIndex]]);
    }

    this.host.setSelectedTableCellPaths([]);
    this.host.setSelectedTableColumnSelection(null);
    this.host.setSelectedPath([tableIndex, rowIndex]);
    this.host.setSelectedType(this.host.getTableRowType());
    this.host.setSelectedParagraphIndexes([]);
    this.host.setLastParagraphRangeSelection([]);
  }

  selectTableColumn(tableIndex: number, columnIndex: number, multiSelect: boolean): void {
    const current = this.host.getSelectedTableColumnSelection();
    if (!current || current.tableIndex !== tableIndex || !multiSelect) {
      this.host.setSelectedTableColumnSelection({ tableIndex, columnIndexes: [columnIndex] });
    } else {
      const normalized = current.columnIndexes.includes(columnIndex)
        ? current.columnIndexes.filter((index) => index !== columnIndex)
        : [...current.columnIndexes, columnIndex];
      this.host.setSelectedTableColumnSelection({ tableIndex, columnIndexes: normalized.sort((a, b) => a - b) });
    }

    this.host.setSelectedTableCellPaths([]);
    this.host.setSelectedTableRowPaths([]);
    this.host.setSelectedPath([tableIndex, 0, columnIndex]);
    this.host.setSelectedType(this.host.getTableCellType());
    this.host.setSelectedParagraphIndexes([]);
    this.host.setLastParagraphRangeSelection([]);
  }

  private refreshSelectionUiIfRendered(): void {
    const renderedDocument = this.host.getRootElement().querySelector<HTMLElement>('.docx-pages');
    if (renderedDocument) {
      this.host.refreshSelectionUi(renderedDocument);
    }
  }
}
