import { ElementType } from '../interfaces';
import type { IEditCommand } from '../interfaces';
import { TableElement, TableRowElement, TableCellElement, RunElement } from '../models';
import type { TableEditorData, TableEditorCell, TableEditorCellBorder } from '../../shared/ui/table-editor/types';

function normalizeVerticalAlign(value: string | undefined): TableEditorCell['verticalAlign'] {
  switch (value) {
    case 'center':
    case 'middle':
      return 'middle';
    case 'bottom':
      return 'bottom';
    default:
      return 'top';
  }
}

function parseCssLengthToPixels(value: string | undefined): number | undefined {
  if (!value) {
    return undefined;
  }

  const normalized = value.trim().toLowerCase();
  if (normalized.endsWith('px')) {
    const px = Number.parseFloat(normalized.slice(0, -2));
    return Number.isFinite(px) ? px : undefined;
  }

  if (normalized.endsWith('pt')) {
    const pt = Number.parseFloat(normalized.slice(0, -2));
    return Number.isFinite(pt) ? (pt * 96) / 72 : undefined;
  }

  return undefined;
}

function extractCellPadding(style: TableCellElement['style']): TableEditorCell['padding'] | undefined {
  const top = parseCssLengthToPixels(style.paddingTop);
  const right = parseCssLengthToPixels(style.paddingRight);
  const bottom = parseCssLengthToPixels(style.paddingBottom);
  const left = parseCssLengthToPixels(style.paddingLeft);

  if (top === undefined && right === undefined && bottom === undefined && left === undefined) {
    return undefined;
  }

  return { top, right, bottom, left };
}

function extractCellText(cell: TableCellElement): string {
  return cell.children
    .filter((child) => child.type === ElementType.Paragraph)
    .map((para) =>
      para.children
        .filter((run) => run.type === ElementType.Run)
        .map((run) => (run as RunElement).text)
        .join(''),
    )
    .join('\n');
}

function parseBorderString(borderStr: string | undefined): TableEditorCellBorder | undefined {
  if (!borderStr) return undefined;
  const parts = borderStr.trim().split(/\s+/);
  const width = parseInt(parts[0] ?? '1', 10);
  const style = (parts[1] ?? 'solid') as TableEditorCellBorder['style'];
  const color = parts[2] ?? '#000000';
  return { width: Number.isNaN(width) ? 1 : width, style, color };
}

export function tableElementToEditorData(table: TableElement, tableWidthPx: number): TableEditorData {
  const rows = table.children as TableRowElement[];
  if (rows.length === 0) {
    return { rows: [], columns: [] };
  }

  const firstRow = rows[0];
  const firstRowCells = firstRow.children as TableCellElement[];
  const colCount = firstRowCells.reduce((sum, cell) => sum + (cell.colSpan ?? 1), 0);
  const defaultColWidthPx = colCount > 0 ? Math.round(tableWidthPx / colCount) : Math.round(tableWidthPx);

  const inferredColumns = firstRowCells.map((cell) => {
    const w = cell.style.width;
    if (w && w.endsWith('%')) {
      const pct = parseFloat(w) / 100;
      return { width: `${Math.round(pct * tableWidthPx)}px` };
    }
    if (w && (w.endsWith('px') || w.endsWith('pt'))) {
      return { width: w };
    }
    return { width: `${defaultColWidthPx}px` };
  });

  const columns = table.columnWidths.length > 0
    ? table.columnWidths.map((width) => ({ width }))
    : inferredColumns;

  const editorRows = rows.map((rowEl) => {
    const tr = rowEl as TableRowElement;
    const cells: TableEditorCell[] = (tr.children as TableCellElement[]).map((cell) => ({
      content: extractCellText(cell),
      children: [],
      colSpan: cell.colSpan ?? 1,
      rowSpan: cell.rowSpan ?? 1,
      isHeader: tr.isHeader,
      backgroundColor: cell.style.backgroundColor ?? null,
      textColor: cell.style.color ?? null,
      fontWeight: (cell.style.fontWeight === 'bold' ? 'bold' : 'normal') as 'normal' | 'bold',
      textAlign: ((cell.style.textAlign ?? 'left') as 'left' | 'center' | 'right'),
      verticalAlign: normalizeVerticalAlign(cell.style.verticalAlign),
      padding: extractCellPadding(cell.style),
      borders: {
        top: parseBorderString(cell.style.borderTop),
        bottom: parseBorderString(cell.style.borderBottom),
        left: parseBorderString(cell.style.borderLeft),
        right: parseBorderString(cell.style.borderRight),
      },
      hidden: cell.verticalMerge === 'continue',
    }));
    return { cells, height: tr.style.height ?? null };
  });

  return {
    rows: editorRows,
    columns,
    hasHeaderRow: rows.some((r) => (r as TableRowElement).isHeader),
  };
}

export function editorDataToCellTextCommands(
  after: TableEditorData,
  before: TableElement,
  tableIndex: number,
): IEditCommand[] {
  const commands: IEditCommand[] = [];
  const beforeRows = before.children as TableRowElement[];

  after.rows.forEach((editorRow, rowIndex) => {
    const modelRow = beforeRows[rowIndex] as TableRowElement | undefined;
    if (!modelRow) return;

    editorRow.cells.forEach((editorCell, cellIndex) => {
      if (editorCell.hidden) return;
      const modelCell = modelRow.children[cellIndex] as TableCellElement | undefined;
      if (!modelCell) return;

      const oldText = extractCellText(modelCell);
      if (editorCell.content !== oldText) {
        commands.push({
          type: 'updateTableCellText',
          path: [tableIndex, rowIndex, cellIndex],
          text: editorCell.content,
        });
      }
    });
  });

  return commands;
}

export function editorDataToDimensionCommands(
  after: TableEditorData,
  before: TableElement,
  tableIndex: number,
): IEditCommand[] {
  const commands: IEditCommand[] = [];

  const beforeColumns = before.columnWidths.length > 0
    ? before.columnWidths
    : after.columns.map(() => undefined);

  after.columns.forEach((column, columnIndex) => {
    const previous = beforeColumns[columnIndex];
    if (column.width && column.width !== previous) {
      commands.push({
        type: 'setTableColumnWidth',
        tableIndex,
        columnIndex,
        width: column.width,
      });
    }
  });

  const beforeRows = before.children as TableRowElement[];
  after.rows.forEach((row, rowIndex) => {
    const previous = beforeRows[rowIndex]?.style.height ?? null;
    if (row.height !== previous) {
      commands.push({
        type: 'setTableRowHeight',
        tableIndex,
        rowIndex,
        height: row.height,
      });
    }
  });

  return commands;
}
