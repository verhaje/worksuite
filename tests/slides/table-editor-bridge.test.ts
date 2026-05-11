import { describe, it, expect } from 'vitest';
import { tableShapeToEditorData, editorDataToTableShapeParts } from '../../src/slides/edit/tableEditorBridge';
import type { TableShape } from '../../src/slides/types';

function makeShape(overrides: Partial<TableShape> = {}): TableShape {
  return {
    type: 'table',
    x: 0, y: 0, width: 600, height: 200,
    columnWidths: [50, 50],
    rowHeights: [50, 50],
    rows: [
      {
        cells: [
          {
            text: { paragraphs: [[{ text: 'A', bold: true, italic: true, underline: true, color: '#ff0000', fontFamily: 'Calibri', fontSize: 16, align: 'ctr' }]] },
            fill: '#eeeeee',
            borders: { top: { color: '#000000', width: 1 } },
            colSpan: 1, rowSpan: 1, isHeader: true,
            verticalAlign: 'middle',
            marginTop: 8, marginBottom: 8, marginLeft: 4, marginRight: 4,
          },
          {
            text: null, fill: 'none', borders: {},
            colSpan: 1, rowSpan: 1, isHeader: false,
          },
        ],
      },
      {
        cells: [
          { text: null, fill: 'none', borders: {}, colSpan: 1, rowSpan: 1, isHeader: false },
          { text: null, fill: 'none', borders: {}, colSpan: 1, rowSpan: 1, isHeader: false },
        ],
      },
    ],
    hasHeaderRow: true,
    showBandedRows: true,
    tablePresetId: 'preset-blue',
    ...overrides,
  };
}

describe('tableShapeToEditorData', () => {
  it('converts column widths from percent to px', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    expect(data.columns[0].width).toBe('200px');
    expect(data.columns[1].width).toBe('200px');
  });

  it('converts row heights from percent to px when shapeHeightPx provided', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400, 300);
    expect(data.rows[0].height).toBe('150px');
    expect(data.rows[1].height).toBe('150px');
  });

  it('sets row height to null when no shapeHeightPx', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    expect(data.rows[0].height).toBeNull();
  });

  it('maps cell text, style and textAlign', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    const cell = data.rows[0].cells[0];
    expect(cell.content).toBe('A');
    expect(cell.fontWeight).toBe('bold');
    expect(cell.fontStyle).toBe('italic');
    expect(cell.textDecoration).toBe('underline');
    expect(cell.fontFamily).toBe('Calibri');
    expect(cell.fontSize).toBe('12pt');
    expect(cell.textColor).toBe('#ff0000');
    expect(cell.textAlign).toBe('center');
  });

  it('maps cell verticalAlign from shape cell field', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    expect(data.rows[0].cells[0].verticalAlign).toBe('middle');
  });

  it('maps cell padding from margins', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    const cell = data.rows[0].cells[0];
    expect(cell.padding).toEqual({ top: 8, right: 4, bottom: 8, left: 4 });
  });

  it('maps backgroundColor from fill', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    expect(data.rows[0].cells[0].backgroundColor).toBe('#eeeeee');
  });

  it('maps theme flags from shape', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    expect(data.hasHeaderRow).toBe(true);
    expect(data.showBandedRows).toBe(true);
    expect(data.presetId).toBe('preset-blue');
    expect(data.hasFooterRow).toBe(false);
  });

  it('maps top border', () => {
    const data = tableShapeToEditorData(makeShape(), 400);
    expect(data.rows[0].cells[0].borders.top?.color).toBe('#000000');
  });
});

describe('editorDataToTableShapeParts', () => {
  it('round-trips column widths', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    const parts = editorDataToTableShapeParts(data, shape, 400);
    // Should roughly equal original percentages
    expect(parts.columnWidths[0]).toBeCloseTo(50, 0);
    expect(parts.columnWidths[1]).toBeCloseTo(50, 0);
  });

  it('round-trips row heights when shapeHeightPx is provided', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400, 200);
    const parts = editorDataToTableShapeParts(data, shape, 400, 200);
    expect(parts.rowHeights[0]).toBeCloseTo(50, 0);
    expect(parts.rowHeights[1]).toBeCloseTo(50, 0);
  });

  it('preserves original row heights when editor rows have no height', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400); // no shapeHeightPx → null heights
    const parts = editorDataToTableShapeParts(data, shape, 400);
    expect(parts.rowHeights[0]).toBeCloseTo(50, 0);
    expect(parts.rowHeights[1]).toBeCloseTo(50, 0);
  });

  it('writes back verticalAlign', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    const parts = editorDataToTableShapeParts(data, shape, 400);
    expect(parts.rows[0].cells[0].verticalAlign).toBe('middle');
  });

  it('round-trips padding as margins', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    const parts = editorDataToTableShapeParts(data, shape, 400);
    expect(parts.rows[0].cells[0].marginTop).toBe(8);
    expect(parts.rows[0].cells[0].marginLeft).toBe(4);
  });

  it('round-trips theme flags', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    const parts = editorDataToTableShapeParts(data, shape, 400);
    expect(parts.hasHeaderRow).toBe(true);
    expect(parts.showBandedRows).toBe(true);
    expect(parts.tablePresetId).toBe('preset-blue');
  });

  it('round-trips cell text and formatting', () => {
    const shape = makeShape();
    const data = tableShapeToEditorData(shape, 400);
    const parts = editorDataToTableShapeParts(data, shape, 400);
    const para = parts.rows[0].cells[0].text?.paragraphs?.[0]?.[0];
    expect(para?.text).toBe('A');
    expect(para?.bold).toBe(true);
    expect(para?.italic).toBe(true);
    expect(para?.underline).toBe(true);
    expect(para?.fontFamily).toBe('Calibri');
    expect(para?.fontSize).toBe(16);
    expect(para?.color).toBe('#ff0000');
    expect(para?.align).toBe('ctr');
  });
});
