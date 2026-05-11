import type { TableShape, TableCell, TableRow, TableCellBorder } from '../types.js';
import type { TableEditorData, TableEditorCell } from '../../shared/ui/table-editor/types.js';

// ── Helpers ───────────────────────────────────────────────────────────────────

function extractCellText(cell: TableCell): string {
  if (!cell.text?.paragraphs) return '';
  return cell.text.paragraphs
    .map(para => para.map(run => run.text).join(''))
    .join('\n');
}

function extractCellTextColor(cell: TableCell): string | null {
  return cell.text?.paragraphs?.[0]?.[0]?.color ?? null;
}

function extractCellBold(cell: TableCell): boolean {
  return cell.text?.paragraphs?.[0]?.[0]?.bold ?? false;
}

function extractCellItalic(cell: TableCell): boolean {
  return cell.text?.paragraphs?.[0]?.[0]?.italic ?? false;
}

function extractCellUnderline(cell: TableCell): boolean {
  return cell.text?.paragraphs?.[0]?.[0]?.underline ?? false;
}

function extractCellFontFamily(cell: TableCell): string | null {
  return cell.text?.paragraphs?.[0]?.[0]?.fontFamily ?? null;
}

function extractCellFontSize(cell: TableCell): string | null {
  const size = cell.text?.paragraphs?.[0]?.[0]?.fontSize;
  if (size == null || !Number.isFinite(size)) return null;
  // Slides TextRun.fontSize is in px-equivalent units where 12pt = 16.
  return `${Math.round(size * 0.75)}pt`;
}

function extractCellTextAlign(cell: TableCell): 'left' | 'center' | 'right' {
  const align = cell.text?.paragraphs?.[0]?.[0]?.align;
  if (align === 'ctr') return 'center';
  if (align === 'r') return 'right';
  return 'left';
}

function resolveFillColor(fill: unknown): string | null {
  if (!fill || fill === 'none') return null;
  if (typeof fill === 'string') return fill;
  const f = fill as { type?: string; color?: string };
  if (f.type === 'solid' && f.color) return f.color;
  return null;
}

function convertBorder(
  border: TableCellBorder | undefined,
): { color: string; width: number; style: 'solid' | 'dashed' | 'dotted' | 'none' } | undefined {
  if (!border?.color) return undefined;
  const style = (border.style ?? 'solid') as 'solid' | 'dashed' | 'dotted' | 'none';
  return { color: border.color, width: border.width ?? 1, style };
}

function deriveCellVerticalAlign(cell: TableCell): 'top' | 'middle' | 'bottom' {
  if (cell.verticalAlign) return cell.verticalAlign;
  // Heuristic: use margin bias to infer alignment
  const top = cell.marginTop ?? 0;
  const bottom = cell.marginBottom ?? 0;
  if (bottom > top) return 'top';
  if (top > bottom) return 'bottom';
  return 'top';
}

// ── Public API ────────────────────────────────────────────────────────────────

/**
 * Convert a TableShape to TableEditorData for use with the shared TableEditor.
 *
 * @param shape - The slides TableShape model.
 * @param shapeWidthPx - Rendered pixel width of the shape element (for column sizing).
 * @param shapeHeightPx - Rendered pixel height of the shape element (for row sizing).
 */
export function tableShapeToEditorData(
  shape: TableShape,
  shapeWidthPx: number,
  shapeHeightPx = 0,
): TableEditorData {
  const numCols = shape.rows[0]?.cells.length ?? 1;
  const fallbackColWidth = Math.round(shapeWidthPx / Math.max(1, numCols));

  const columns = shape.columnWidths.length > 0
    ? shape.columnWidths.map(pct => ({ width: `${Math.round(pct / 100 * shapeWidthPx)}px` }))
    : Array.from({ length: numCols }, () => ({ width: `${fallbackColWidth}px` }));

  const hasRowHeights = shape.rowHeights?.length === shape.rows.length && shapeHeightPx > 0;

  const rows = shape.rows.map((row, rowIdx) => ({
    height: hasRowHeights
      ? `${Math.round((shape.rowHeights[rowIdx] / 100) * shapeHeightPx)}px`
      : null as string | null,
    cells: row.cells.map((cell): TableEditorCell => ({
      content: extractCellText(cell),
      children: [],
      colSpan: cell.colSpan ?? 1,
      rowSpan: cell.rowSpan ?? 1,
      isHeader: cell.isHeader ?? false,
      backgroundColor: resolveFillColor(cell.fill),
      textColor: extractCellTextColor(cell),
      fontWeight: extractCellBold(cell) ? 'bold' : 'normal',
      fontStyle: extractCellItalic(cell) ? 'italic' : 'normal',
      textDecoration: extractCellUnderline(cell) ? 'underline' : 'none',
      fontFamily: extractCellFontFamily(cell),
      fontSize: extractCellFontSize(cell),
      textAlign: extractCellTextAlign(cell),
      verticalAlign: deriveCellVerticalAlign(cell),
      padding: cell.marginTop != null ? {
        top: cell.marginTop,
        right: cell.marginRight ?? cell.marginTop,
        bottom: cell.marginBottom ?? cell.marginTop,
        left: cell.marginLeft ?? cell.marginTop,
      } : undefined,
      borders: {
        top: convertBorder(cell.borders?.top),
        bottom: convertBorder(cell.borders?.bottom),
        left: convertBorder(cell.borders?.left),
        right: convertBorder(cell.borders?.right),
      },
      hidden: false,
    })),
  }));

  return {
    columns,
    rows,
    hasHeaderRow: shape.hasHeaderRow ?? false,
    hasFooterRow: shape.hasFooterRow ?? false,
    showBandedRows: shape.showBandedRows ?? false,
    showBandedColumns: shape.showBandedColumns ?? false,
    hasFirstColumn: shape.hasFirstColumn ?? false,
    hasLastColumn: shape.hasLastColumn ?? false,
    presetId: shape.tablePresetId ?? undefined,
  };
}

/**
 * Convert updated TableEditorData back to the parts of TableShape that can change.
 *
 * @param data - Updated data from the TableEditor's onChange event.
 * @param original - Original TableShape (to preserve unchanged fields like margins).
 * @param shapeWidthPx - Rendered pixel width of the shape element.
 * @param shapeHeightPx - Rendered pixel height of the shape element (for row height round-trip).
 */
export function editorDataToTableShapeParts(
  data: TableEditorData,
  original: TableShape,
  shapeWidthPx: number,
  shapeHeightPx = 0,
): Pick<TableShape, 'rows' | 'columnWidths' | 'rowHeights' | 'hasHeaderRow' | 'hasFooterRow' | 'showBandedRows' | 'showBandedColumns' | 'hasFirstColumn' | 'hasLastColumn' | 'tablePresetId'> {
  const columnWidths = data.columns.map(col => {
    const px = parseFloat(col.width);
    return shapeWidthPx > 0 ? (px / shapeWidthPx) * 100 : (100 / data.columns.length);
  });

  const rowHeights: number[] = data.rows.map((row, rowIdx) => {
    if (row.height && shapeHeightPx > 0) {
      const px = parseFloat(row.height);
      if (!isNaN(px) && px > 0) return (px / shapeHeightPx) * 100;
    }
    // Preserve original row height if available, else distribute evenly
    return original.rowHeights?.[rowIdx] ?? (100 / data.rows.length);
  });

  const rows: TableRow[] = data.rows.map((row, rowIdx) => ({
    cells: row.cells.map((cell, cellIdx): TableCell => {
      const origCell = original.rows[rowIdx]?.cells[cellIdx];
      const parsedFontSize = cell.fontSize ? parseFloat(cell.fontSize) : Number.NaN;
      return {
        text: cell.content
          ? {
              paragraphs: [[{
                text: cell.content,
                ...(cell.fontWeight === 'bold' ? { bold: true } : {}),
                ...(cell.fontStyle === 'italic' ? { italic: true } : {}),
                ...(cell.textDecoration === 'underline' ? { underline: true } : {}),
                ...(cell.textColor ? { color: cell.textColor } : {}),
                ...(cell.fontFamily ? { fontFamily: cell.fontFamily } : {}),
                ...(Number.isFinite(parsedFontSize) ? { fontSize: Math.round(parsedFontSize * (4 / 3)) } : {}),
                ...(cell.textAlign !== 'left' ? { align: cell.textAlign === 'center' ? 'ctr' : 'r' } : {}),
              }]],
            }
          : null,
        fill: cell.backgroundColor ?? 'none',
        borders: {
          top: cell.borders.top
            ? { color: cell.borders.top.color, width: cell.borders.top.width, style: cell.borders.top.style }
            : origCell?.borders?.top,
          bottom: cell.borders.bottom
            ? { color: cell.borders.bottom.color, width: cell.borders.bottom.width, style: cell.borders.bottom.style }
            : origCell?.borders?.bottom,
          left: cell.borders.left
            ? { color: cell.borders.left.color, width: cell.borders.left.width, style: cell.borders.left.style }
            : origCell?.borders?.left,
          right: cell.borders.right
            ? { color: cell.borders.right.color, width: cell.borders.right.width, style: cell.borders.right.style }
            : origCell?.borders?.right,
        },
        colSpan: cell.colSpan,
        rowSpan: cell.rowSpan,
        isHeader: cell.isHeader,
        verticalAlign: cell.verticalAlign ?? 'top',
        ...(cell.padding != null ? {
          marginTop: cell.padding.top,
          marginRight: cell.padding.right,
          marginBottom: cell.padding.bottom,
          marginLeft: cell.padding.left,
        } : {
          ...(origCell?.marginTop !== undefined ? { marginTop: origCell.marginTop } : {}),
          ...(origCell?.marginBottom !== undefined ? { marginBottom: origCell.marginBottom } : {}),
          ...(origCell?.marginLeft !== undefined ? { marginLeft: origCell.marginLeft } : {}),
          ...(origCell?.marginRight !== undefined ? { marginRight: origCell.marginRight } : {}),
        }),
      };
    }),
  }));

  return {
    rows,
    columnWidths,
    rowHeights,
    hasHeaderRow: data.hasHeaderRow ?? false,
    hasFooterRow: data.hasFooterRow ?? false,
    showBandedRows: data.showBandedRows ?? false,
    showBandedColumns: data.showBandedColumns ?? false,
    hasFirstColumn: data.hasFirstColumn ?? false,
    hasLastColumn: data.hasLastColumn ?? false,
    tablePresetId: data.presetId ?? undefined,
  };
}
