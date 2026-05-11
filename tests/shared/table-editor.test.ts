import { describe, it, expect, beforeEach } from 'vitest';
import {
  addRow,
  deleteRow,
  addColumn,
  deleteColumn,
  updateColumn,
  updateCell,
  mergeCells,
  unmergeCells,
  resizeColumn,
  resizeRow,
  clearSelectedCells,
  resolveEffectiveCellStyle,
  normalizeRange,
  coordInRange,
  isMultiCellSelection,
  isSingleCell,
  createEmptyTable,
  createEmptyCell,
  cloneData,
  insertCellContent,
  removeCellContent,
  applyPreset,
  canMergeCells,
  expandSelectionToMergedRegions,
  mergeRows,
  mergeColumns,
} from '@/shared/ui/table-editor/TableEditorUtils';
import type { TableEditorData, TableEditorTheme, SelectionRange, CellContent, TableStylePreset } from '@/shared/ui/table-editor/types';
import { getTableStylePresets, getPresetById, resolvePresetWithThemeColors } from '@/shared/ui/table-editor/TableStylePresets';

// ── Fixtures ────────────────────────────────────────────────────────────────

function makeTable(rows = 3, cols = 3): TableEditorData {
  return createEmptyTable(rows, cols);
}

// ── createEmptyTable ────────────────────────────────────────────────────────

describe('createEmptyTable', () => {
  it('creates the correct number of rows and columns', () => {
    const data = makeTable(2, 4);
    expect(data.rows).toHaveLength(2);
    expect(data.columns).toHaveLength(4);
    expect(data.rows[0].cells).toHaveLength(4);
  });

  it('marks the first row as header', () => {
    const data = makeTable(3, 3);
    expect(data.rows[0].cells.every(c => c.isHeader)).toBe(true);
    expect(data.rows[1].cells.every(c => c.isHeader)).toBe(false);
  });

  it('initialises all cells with colSpan=1, rowSpan=1, hidden=false', () => {
    const data = makeTable(2, 2);
    for (const row of data.rows) {
      for (const cell of row.cells) {
        expect(cell.colSpan).toBe(1);
        expect(cell.rowSpan).toBe(1);
        expect(cell.hidden).toBe(false);
      }
    }
  });
});

// ── cloneData ───────────────────────────────────────────────────────────────

describe('cloneData', () => {
  it('returns a deep copy (mutations do not affect the original)', () => {
    const data = makeTable(2, 2);
    const clone = cloneData(data);
    clone.rows[0].cells[0].content = 'mutated';
    expect(data.rows[0].cells[0].content).toBe('');
  });
});

// ── addRow ──────────────────────────────────────────────────────────────────

describe('addRow', () => {
  it('inserts a row after the specified index', () => {
    const data = makeTable(3, 2);
    const result = addRow(data, 1);
    expect(result.rows).toHaveLength(4);
    // Original rows at 0 and 1 are unchanged; new row is at index 2
    expect(result.rows[2].cells).toHaveLength(2);
    expect(result.rows[2].cells[0].content).toBe('');
  });

  it('appending after last index adds a row at the end', () => {
    const data = makeTable(2, 2);
    const result = addRow(data, 1);
    expect(result.rows).toHaveLength(3);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(2, 2);
    addRow(data, 0);
    expect(data.rows).toHaveLength(2);
  });
});

// ── deleteRow ───────────────────────────────────────────────────────────────

describe('deleteRow', () => {
  it('removes the specified row', () => {
    const data = makeTable(3, 2);
    const result = deleteRow(data, 1);
    expect(result.rows).toHaveLength(2);
  });

  it('will not delete the last remaining row', () => {
    const data = makeTable(1, 2);
    const result = deleteRow(data, 0);
    expect(result.rows).toHaveLength(1);
  });

  it('reduces rowSpan of cells that span into the deleted row', () => {
    const data = makeTable(3, 2);
    // Make cell at row=0 span 2 rows
    data.rows[0].cells[0].rowSpan = 2;
    data.rows[1].cells[0].hidden = true;

    const result = deleteRow(data, 1); // delete the row that was spanned into
    expect(result.rows[0].cells[0].rowSpan).toBe(1);
  });
});

// ── addColumn ───────────────────────────────────────────────────────────────

describe('addColumn', () => {
  it('inserts a column after the specified index', () => {
    const data = makeTable(2, 3);
    const result = addColumn(data, 1);
    expect(result.columns).toHaveLength(4);
    expect(result.rows[0].cells).toHaveLength(4);
  });

  it('new column cells inherit header status from the row', () => {
    const data = makeTable(3, 2);
    const result = addColumn(data, 0);
    expect(result.rows[0].cells[1].isHeader).toBe(true);
    expect(result.rows[1].cells[1].isHeader).toBe(false);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(2, 2);
    addColumn(data, 0);
    expect(data.columns).toHaveLength(2);
  });
});

// ── deleteColumn ─────────────────────────────────────────────────────────────

describe('deleteColumn', () => {
  it('removes the specified column from all rows', () => {
    const data = makeTable(2, 3);
    const result = deleteColumn(data, 1);
    expect(result.columns).toHaveLength(2);
    expect(result.rows[0].cells).toHaveLength(2);
    expect(result.rows[1].cells).toHaveLength(2);
  });

  it('will not delete the last remaining column', () => {
    const data = makeTable(2, 1);
    const result = deleteColumn(data, 0);
    expect(result.columns).toHaveLength(1);
  });

  it('reduces colSpan of cells that span into the deleted column', () => {
    const data = makeTable(2, 3);
    data.rows[0].cells[0].colSpan = 2;
    data.rows[0].cells[1].hidden = true;

    const result = deleteColumn(data, 1);
    expect(result.rows[0].cells[0].colSpan).toBe(1);
  });
});

// ── updateColumn ─────────────────────────────────────────────────────────────

describe('updateColumn', () => {
  it('patches the width and label of the column', () => {
    const data = makeTable(1, 2);
    const result = updateColumn(data, 0, { width: '200px', label: 'Name' });
    expect(result.columns[0].width).toBe('200px');
    expect(result.columns[0].label).toBe('Name');
    // Other columns unaffected
    expect(result.columns[1].width).toBe('120px');
  });
});

// ── updateCell ───────────────────────────────────────────────────────────────

describe('updateCell', () => {
  it('patches only the targeted cell', () => {
    const data = makeTable(2, 2);
    const result = updateCell(data, { row: 0, col: 1 }, { content: 'Hello', fontWeight: 'bold' });
    expect(result.rows[0].cells[1].content).toBe('Hello');
    expect(result.rows[0].cells[1].fontWeight).toBe('bold');
    // Neighbours unchanged
    expect(result.rows[0].cells[0].content).toBe('');
  });

  it('returns original data for an out-of-bounds coord', () => {
    const data = makeTable(1, 1);
    const result = updateCell(data, { row: 99, col: 99 }, { content: 'X' });
    expect(result.rows[0].cells[0].content).toBe('');
  });
});

// ── mergeCells ───────────────────────────────────────────────────────────────

describe('mergeCells', () => {
  it('merges a 2×2 selection into the anchor cell', () => {
    const data = makeTable(3, 3);
    data.rows[0].cells[0].content = 'A';
    data.rows[0].cells[1].content = 'B';
    data.rows[1].cells[0].content = 'C';
    data.rows[1].cells[1].content = 'D';

    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const result = mergeCells(data, sel);

    const anchor = result.rows[0].cells[0];
    expect(anchor.colSpan).toBe(2);
    expect(anchor.rowSpan).toBe(2);
    expect(anchor.hidden).toBe(false);
    expect(anchor.content).toBe('A B C D');

    expect(result.rows[0].cells[1].hidden).toBe(true);
    expect(result.rows[1].cells[0].hidden).toBe(true);
    expect(result.rows[1].cells[1].hidden).toBe(true);
  });

  it('is a no-op for a single-cell selection', () => {
    const data = makeTable(2, 2);
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const result = mergeCells(data, sel);
    expect(result.rows[0].cells[0].colSpan).toBe(1);
  });

  it('normalises reversed selections (end < start)', () => {
    const data = makeTable(2, 2);
    const sel: SelectionRange = { start: { row: 1, col: 1 }, end: { row: 0, col: 0 } };
    const result = mergeCells(data, sel);
    const anchor = result.rows[0].cells[0];
    expect(anchor.colSpan).toBe(2);
    expect(anchor.rowSpan).toBe(2);
  });
});

// ── unmergeCells ─────────────────────────────────────────────────────────────

describe('unmergeCells', () => {
  it('restores colSpan and rowSpan to 1 and un-hides covered cells', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const merged = mergeCells(data, sel);
    const unmerged = unmergeCells(merged, { row: 0, col: 0 });

    expect(unmerged.rows[0].cells[0].colSpan).toBe(1);
    expect(unmerged.rows[0].cells[0].rowSpan).toBe(1);
    expect(unmerged.rows[0].cells[1].hidden).toBe(false);
    expect(unmerged.rows[1].cells[0].hidden).toBe(false);
    expect(unmerged.rows[1].cells[1].hidden).toBe(false);
  });

  it('is a no-op when the cell is not merged', () => {
    const data = makeTable(2, 2);
    const result = unmergeCells(data, { row: 0, col: 0 });
    expect(result.rows[0].cells[0].colSpan).toBe(1);
  });
});

// ── Selection helpers ─────────────────────────────────────────────────────────

describe('normalizeRange', () => {
  it('swaps start / end when end is before start', () => {
    const range: SelectionRange = { start: { row: 2, col: 3 }, end: { row: 0, col: 1 } };
    const norm = normalizeRange(range);
    expect(norm.start).toEqual({ row: 0, col: 1 });
    expect(norm.end).toEqual({ row: 2, col: 3 });
  });
});

describe('coordInRange', () => {
  it('returns true for a coord inside the range', () => {
    const range: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } };
    expect(coordInRange({ row: 1, col: 1 }, range)).toBe(true);
  });

  it('returns false for a coord outside the range', () => {
    const range: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    expect(coordInRange({ row: 2, col: 2 }, range)).toBe(false);
  });
});

describe('isSingleCell / isMultiCellSelection', () => {
  it('identifies a single-cell selection', () => {
    const range: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    expect(isSingleCell(range)).toBe(true);
    expect(isMultiCellSelection(range)).toBe(false);
  });

  it('identifies a multi-cell selection', () => {
    const range: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    expect(isSingleCell(range)).toBe(false);
    expect(isMultiCellSelection(range)).toBe(true);
  });
});

// ── resizeColumn ─────────────────────────────────────────────────────────────

describe('resizeColumn', () => {
  it('updates the width of the specified column', () => {
    const data = makeTable(2, 3);
    const result = resizeColumn(data, 1, '200px');
    expect(result.columns[1].width).toBe('200px');
    // Other columns unchanged
    expect(result.columns[0].width).toBe('120px');
    expect(result.columns[2].width).toBe('120px');
  });

  it('does not mutate the original data', () => {
    const data = makeTable(1, 2);
    resizeColumn(data, 0, '999px');
    expect(data.columns[0].width).toBe('120px');
  });

  it('accepts percentage widths', () => {
    const data = makeTable(1, 2);
    const result = resizeColumn(data, 0, '30%');
    expect(result.columns[0].width).toBe('30%');
  });
});

// ── resizeRow ─────────────────────────────────────────────────────────────────

describe('resizeRow', () => {
  it('updates the height of the specified row', () => {
    const data = makeTable(3, 2);
    const result = resizeRow(data, 1, '80px');
    expect(result.rows[1].height).toBe('80px');
    // Other rows unchanged
    expect(result.rows[0].height).toBeNull();
    expect(result.rows[2].height).toBeNull();
  });

  it('accepts null to reset height to auto', () => {
    const data = makeTable(2, 2);
    const withHeight = resizeRow(data, 0, '60px');
    const reset = resizeRow(withHeight, 0, null);
    expect(reset.rows[0].height).toBeNull();
  });

  it('does not mutate the original data', () => {
    const data = makeTable(2, 2);
    resizeRow(data, 0, '999px');
    expect(data.rows[0].height).toBeNull();
  });
});

// ── clearSelectedCells ───────────────────────────────────────────────────────

describe('clearSelectedCells', () => {
  it('clears content of all cells in the selection', () => {
    const data = makeTable(3, 3);
    // populate some content
    data.rows[0].cells[0].content = 'A';
    data.rows[0].cells[1].content = 'B';
    data.rows[1].cells[0].content = 'C';
    data.rows[1].cells[1].content = 'D';
    data.rows[2].cells[0].content = 'E'; // outside selection

    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const result = clearSelectedCells(data, sel);

    expect(result.rows[0].cells[0].content).toBe('');
    expect(result.rows[0].cells[1].content).toBe('');
    expect(result.rows[1].cells[0].content).toBe('');
    expect(result.rows[1].cells[1].content).toBe('');
    // Outside the selection: untouched
    expect(result.rows[2].cells[0].content).toBe('E');
  });

  it('skips hidden (merged-over) cells', () => {
    const data = makeTable(2, 2);
    data.rows[0].cells[0].colSpan = 2;
    data.rows[0].cells[1].hidden = true;

    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } };
    const result = clearSelectedCells(data, sel);
    // Should not throw and hidden flag should remain
    expect(result.rows[0].cells[1].hidden).toBe(true);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(2, 2);
    data.rows[0].cells[0].content = 'X';
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    clearSelectedCells(data, sel);
    expect(data.rows[0].cells[0].content).toBe('X');
  });
});

// ── resolveEffectiveCellStyle ─────────────────────────────────────────────────

describe('resolveEffectiveCellStyle', () => {
  function makeThemedTable(): TableEditorData {
    const data = makeTable(4, 3);
    const theme: TableEditorTheme = {
      whole: { backgroundColor: '#ffffff', fontWeight: 'normal' },
      headerRow: { backgroundColor: '#3b82f6', textColor: '#ffffff', fontWeight: 'bold' },
      footerRow: { backgroundColor: '#f1f5f9' },
      bandedRowOdd: { backgroundColor: '#f8fafc' },
      bandedRowEven: { backgroundColor: '#f1f5f9' },
      firstColumn: { fontWeight: 'bold' },
    };
    return {
      ...data,
      theme,
      hasHeaderRow: true,
      hasFooterRow: true,
      showBandedRows: true,
      hasFirstColumn: true,
    };
  }

  it('applies whole theme as baseline', () => {
    const data: TableEditorData = {
      ...makeTable(2, 2),
      theme: { whole: { backgroundColor: '#aabbcc' } },
    };
    const style = resolveEffectiveCellStyle(data, 1, 1);
    expect(style.backgroundColor).toBe('#aabbcc');
  });

  it('applies header row style to the first row', () => {
    const data = makeThemedTable();
    const style = resolveEffectiveCellStyle(data, 0, 1);
    expect(style.backgroundColor).toBe('#3b82f6');
    expect(style.textColor).toBe('#ffffff');
    expect(style.fontWeight).toBe('bold');
  });

  it('applies footer row style to the last row', () => {
    const data = makeThemedTable();
    const lastRow = data.rows.length - 1;
    const style = resolveEffectiveCellStyle(data, lastRow, 1);
    expect(style.backgroundColor).toBe('#f1f5f9');
  });

  it('applies banded row styles to body rows', () => {
    const data = makeThemedTable();
    // Row 1 is first body row (index 0 in body), should be bandedRowOdd
    const styleOdd = resolveEffectiveCellStyle(data, 1, 1);
    expect(styleOdd.backgroundColor).toBe('#f8fafc');

    // Row 2 is second body row (index 1 in body), should be bandedRowEven
    const styleEven = resolveEffectiveCellStyle(data, 2, 1);
    expect(styleEven.backgroundColor).toBe('#f1f5f9');
  });

  it('applies first column style', () => {
    const data = makeThemedTable();
    // Row 1 (body row), col 0 — should get firstColumn (fontWeight bold)
    const style = resolveEffectiveCellStyle(data, 1, 0);
    expect(style.fontWeight).toBe('bold');
  });

  it('lets cell-level backgroundColor override the theme', () => {
    const data = makeThemedTable();
    data.rows[0].cells[1].backgroundColor = '#ff0000';
    const style = resolveEffectiveCellStyle(data, 0, 1);
    expect(style.backgroundColor).toBe('#ff0000');
  });

  it('returns null for backgroundColor when no theme and no cell value', () => {
    const data = makeTable(2, 2); // no theme
    const style = resolveEffectiveCellStyle(data, 0, 0);
    expect(style.backgroundColor).toBeNull();
    expect(style.textColor).toBeNull();
    expect(style.fontWeight).toBe('normal');
  });
});

// ── createEmptyCell ───────────────────────────────────────────────────────────

describe('createEmptyCell', () => {
  it('creates a default non-header cell', () => {
    const cell = createEmptyCell();
    expect(cell.isHeader).toBe(false);
    expect(cell.colSpan).toBe(1);
    expect(cell.rowSpan).toBe(1);
    expect(cell.hidden).toBe(false);
    expect(cell.content).toBe('');
  });

  it('creates a header cell when isHeader=true', () => {
    const cell = createEmptyCell(true);
    expect(cell.isHeader).toBe(true);
  });

  it('initialises empty children array and verticalAlign', () => {
    const cell = createEmptyCell();
    expect(cell.children).toEqual([]);
    expect(cell.verticalAlign).toBe('top');
  });
});

// ── insertCellContent ────────────────────────────────────────────────────────

describe('insertCellContent', () => {
  it('appends content to the end by default', () => {
    const data = makeTable(2, 2);
    const content: CellContent = { type: 'text', html: 'Hello' };
    const result = insertCellContent(data, { row: 0, col: 0 }, content);
    expect(result.rows[0].cells[0].children).toHaveLength(1);
    expect(result.rows[0].cells[0].children[0]).toEqual(content);
  });

  it('inserts at a specific index', () => {
    const data = makeTable(2, 2);
    const textA: CellContent = { type: 'text', html: 'A' };
    const textB: CellContent = { type: 'text', html: 'B' };
    let result = insertCellContent(data, { row: 0, col: 0 }, textA);
    result = insertCellContent(result, { row: 0, col: 0 }, textB, 0);
    expect(result.rows[0].cells[0].children[0]).toEqual(textB);
    expect(result.rows[0].cells[0].children[1]).toEqual(textA);
  });

  it('supports image content', () => {
    const data = makeTable(1, 1);
    const img: CellContent = { type: 'image', src: 'data:image/png;base64,ABC', width: '100px', height: 'auto' };
    const result = insertCellContent(data, { row: 0, col: 0 }, img);
    expect(result.rows[0].cells[0].children[0].type).toBe('image');
  });

  it('supports shape content', () => {
    const data = makeTable(1, 1);
    const shape: CellContent = { type: 'shape', shapeType: 'rect', svg: '<svg></svg>', width: '40px', height: '40px' };
    const result = insertCellContent(data, { row: 0, col: 0 }, shape);
    expect(result.rows[0].cells[0].children[0].type).toBe('shape');
  });

  it('supports nested table content', () => {
    const data = makeTable(1, 1);
    const nestedTable = createEmptyTable(2, 2);
    const nested: CellContent = { type: 'table', data: nestedTable };
    const result = insertCellContent(data, { row: 0, col: 0 }, nested);
    expect(result.rows[0].cells[0].children[0].type).toBe('table');
  });

  it('returns original data for out-of-bounds coord', () => {
    const data = makeTable(1, 1);
    const content: CellContent = { type: 'text', html: 'X' };
    const result = insertCellContent(data, { row: 99, col: 99 }, content);
    expect(result).toBe(data);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(1, 1);
    const content: CellContent = { type: 'text', html: 'X' };
    insertCellContent(data, { row: 0, col: 0 }, content);
    expect(data.rows[0].cells[0].children).toHaveLength(0);
  });
});

// ── removeCellContent ────────────────────────────────────────────────────────

describe('removeCellContent', () => {
  it('removes content at the specified index', () => {
    const data = makeTable(1, 1);
    const textA: CellContent = { type: 'text', html: 'A' };
    const textB: CellContent = { type: 'text', html: 'B' };
    let withContent = insertCellContent(data, { row: 0, col: 0 }, textA);
    withContent = insertCellContent(withContent, { row: 0, col: 0 }, textB);
    const result = removeCellContent(withContent, { row: 0, col: 0 }, 0);
    expect(result.rows[0].cells[0].children).toHaveLength(1);
    expect(result.rows[0].cells[0].children[0]).toEqual(textB);
  });

  it('returns original data for negative index', () => {
    const data = makeTable(1, 1);
    const content: CellContent = { type: 'text', html: 'X' };
    const withContent = insertCellContent(data, { row: 0, col: 0 }, content);
    const result = removeCellContent(withContent, { row: 0, col: 0 }, -1);
    expect(result).toBe(withContent);
  });

  it('returns original data for out-of-bounds index', () => {
    const data = makeTable(1, 1);
    const result = removeCellContent(data, { row: 0, col: 0 }, 5);
    expect(result).toBe(data);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(1, 1);
    const content: CellContent = { type: 'text', html: 'X' };
    const withContent = insertCellContent(data, { row: 0, col: 0 }, content);
    removeCellContent(withContent, { row: 0, col: 0 }, 0);
    expect(withContent.rows[0].cells[0].children).toHaveLength(1);
  });
});

// ── applyPreset ──────────────────────────────────────────────────────────────

describe('applyPreset', () => {
  function getAccentBluePreset(): TableStylePreset {
    const preset = getPresetById('accent-blue');
    expect(preset).toBeDefined();
    return preset!;
  }

  it('sets the presetId on the data', () => {
    const data = makeTable(3, 3);
    const preset = getAccentBluePreset();
    const result = applyPreset(data, preset);
    expect(result.presetId).toBe('accent-blue');
  });

  it('applies the preset theme to the data', () => {
    const data = makeTable(3, 3);
    const preset = getAccentBluePreset();
    const result = applyPreset(data, preset);
    expect(result.theme).toEqual(preset.theme);
  });

  it('applies all preset flags', () => {
    const data = makeTable(3, 3);
    const preset = getAccentBluePreset();
    const result = applyPreset(data, preset);
    expect(result.hasHeaderRow).toBe(preset.hasHeaderRow);
    expect(result.hasFooterRow).toBe(preset.hasFooterRow);
    expect(result.showBandedRows).toBe(preset.showBandedRows);
    expect(result.showBandedColumns).toBe(preset.showBandedColumns);
    expect(result.hasFirstColumn).toBe(preset.hasFirstColumn);
    expect(result.hasLastColumn).toBe(preset.hasLastColumn);
  });

  it('does not mutate the original data', () => {
    const data = makeTable(2, 2);
    const preset = getAccentBluePreset();
    applyPreset(data, preset);
    expect(data.presetId).toBeUndefined();
    expect(data.theme).toBeUndefined();
  });

  it('replaces an existing theme', () => {
    const data = makeTable(2, 2);
    data.theme = { whole: { backgroundColor: '#aaa' } };
    const preset = getAccentBluePreset();
    const result = applyPreset(data, preset);
    expect(result.theme).toEqual(preset.theme);
  });
});

// ── canMergeCells ────────────────────────────────────────────────────────────

describe('canMergeCells', () => {
  it('returns true for a valid multi-cell selection', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    expect(canMergeCells(data, sel)).toBe(true);
  });

  it('returns false for a single-cell selection', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    expect(canMergeCells(data, sel)).toBe(false);
  });

  it('returns true when fully containing an existing merged region', () => {
    const data = makeTable(4, 4);
    // Merge cells [0,0]–[1,1] first
    const mergedSel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const merged = mergeCells(data, mergedSel);

    // Now try to merge [0,0]–[2,2], which fully contains the first merge
    const bigSel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } };
    expect(canMergeCells(merged, bigSel)).toBe(true);
  });

  it('returns false when partially overlapping an existing merge', () => {
    const data = makeTable(4, 4);
    // Merge [0,0]–[1,1] (2x2 region)
    const mergedSel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const merged = mergeCells(data, mergedSel);

    // [0,0]–[0,2] partially catches the merge (only first row of the 2x2)
    const partialSel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 2 } };
    expect(canMergeCells(merged, partialSel)).toBe(false);
  });

  it('works with reversed selection', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 1, col: 1 }, end: { row: 0, col: 0 } };
    expect(canMergeCells(data, sel)).toBe(true);
  });
});

// ── expandSelectionToMergedRegions ────────────────────────────────────────────

describe('expandSelectionToMergedRegions', () => {
  it('returns same range when no merged cells', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const expanded = expandSelectionToMergedRegions(data, sel);
    expect(expanded).toEqual(sel);
  });

  it('expands to include a merged cell that extends beyond selection', () => {
    const data = makeTable(4, 4);
    // Merge [1,1]–[2,2]
    const mergeSel: SelectionRange = { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } };
    const merged = mergeCells(data, mergeSel);

    // Select [0,0]–[1,1]: touches the merged region, should expand to include it
    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const expanded = expandSelectionToMergedRegions(merged, sel);
    expect(expanded.end.row).toBe(2);
    expect(expanded.end.col).toBe(2);
  });

  it('expands from a hidden cell to include the merge anchor', () => {
    const data = makeTable(3, 3);
    // Merge [0,0]–[1,1]
    const mergeSel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    const merged = mergeCells(data, mergeSel);

    // Select [1,1]–[2,2]: cell [1,1] is hidden (part of the merge)
    const sel: SelectionRange = { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } };
    const expanded = expandSelectionToMergedRegions(merged, sel);
    expect(expanded.start.row).toBe(0);
    expect(expanded.start.col).toBe(0);
  });

  it('handles reversed selection', () => {
    const data = makeTable(3, 3);
    const sel: SelectionRange = { start: { row: 2, col: 2 }, end: { row: 0, col: 0 } };
    const expanded = expandSelectionToMergedRegions(data, sel);
    expect(expanded.start.row).toBe(0);
    expect(expanded.end.row).toBe(2);
  });
});

// ── clearSelectedCells with children ─────────────────────────────────────────

describe('clearSelectedCells with children', () => {
  it('clears both content and children', () => {
    const data = makeTable(2, 2);
    data.rows[0].cells[0].content = 'Hello';
    const child: CellContent = { type: 'text', html: 'World' };
    const withChild = insertCellContent(data, { row: 0, col: 0 }, child);

    const sel: SelectionRange = { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } };
    const result = clearSelectedCells(withChild, sel);
    expect(result.rows[0].cells[0].content).toBe('');
    expect(result.rows[0].cells[0].children).toHaveLength(0);
  });
});

// ── TableStylePresets ────────────────────────────────────────────────────────

describe('TableStylePresets', () => {
  it('returns a non-empty array of presets', () => {
    const presets = getTableStylePresets();
    expect(presets.length).toBeGreaterThan(0);
  });

  it('each preset has required fields', () => {
    const presets = getTableStylePresets();
    for (const preset of presets) {
      expect(preset.id).toBeTruthy();
      expect(preset.name).toBeTruthy();
      expect(preset.theme).toBeDefined();
      expect(typeof preset.hasHeaderRow).toBe('boolean');
      expect(typeof preset.hasFooterRow).toBe('boolean');
      expect(typeof preset.showBandedRows).toBe('boolean');
      expect(typeof preset.showBandedColumns).toBe('boolean');
      expect(typeof preset.hasFirstColumn).toBe('boolean');
      expect(typeof preset.hasLastColumn).toBe('boolean');
    }
  });

  it('each preset has a unique id', () => {
    const presets = getTableStylePresets();
    const ids = presets.map(p => p.id);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('getPresetById finds existing preset', () => {
    const preset = getPresetById('plain');
    expect(preset).toBeDefined();
    expect(preset!.name).toBe('Plain');
  });

  it('getPresetById returns undefined for unknown id', () => {
    expect(getPresetById('non-existent')).toBeUndefined();
  });

  it('resolvePresetWithThemeColors replaces accent color in header', () => {
    const preset = getPresetById('accent-blue');
    expect(preset).toBeDefined();
    const originalAccent = preset!.theme.accentColor;

    const resolved = resolvePresetWithThemeColors(preset!, { accent1: '#ff0000' });
    expect(resolved.theme.accentColor).toBe('#ff0000');

    // If the header had the original accent as background, it should now be replaced
    if (preset!.theme.headerRow?.backgroundColor === originalAccent) {
      expect(resolved.theme.headerRow?.backgroundColor).toBe('#ff0000');
    }
  });

  it('resolvePresetWithThemeColors returns unchanged preset when no accent1', () => {
    const preset = getPresetById('plain');
    expect(preset).toBeDefined();
    const resolved = resolvePresetWithThemeColors(preset!, {});
    // plain has no accentColor, so it should be returned as-is
    expect(resolved.theme).toEqual(preset!.theme);
  });
});

// ── mergeRows ─────────────────────────────────────────────────────────────────

describe('mergeRows', () => {
  it('merges two consecutive rows into a single span across the full width', () => {
    const data = createEmptyTable(3, 3);
    data.rows[0].cells[0].content = 'R0C0';
    data.rows[1].cells[0].content = 'R1C0';
    const result = mergeRows(data, [0, 1]);
    // Anchor cell spans all 3 columns and 2 rows
    expect(result.rows[0].cells[0].colSpan).toBe(3);
    expect(result.rows[0].cells[0].rowSpan).toBe(2);
    // Remaining cells in row 0 are hidden
    expect(result.rows[0].cells[1].hidden).toBe(true);
    expect(result.rows[0].cells[2].hidden).toBe(true);
  });

  it('no-ops when fewer than 2 row indices provided', () => {
    const data = createEmptyTable(3, 3);
    expect(mergeRows(data, [0])).toBe(data);
  });

  it('no-ops for non-consecutive row indices', () => {
    const data = createEmptyTable(4, 3);
    expect(mergeRows(data, [0, 2])).toBe(data);
  });
});

// ── mergeColumns ──────────────────────────────────────────────────────────────

describe('mergeColumns', () => {
  it('merges two consecutive columns into a single span across the full height', () => {
    const data = createEmptyTable(3, 3);
    const result = mergeColumns(data, [1, 2]);
    // Anchor cell at row 0, col 1 spans 2 columns and 3 rows
    expect(result.rows[0].cells[1].colSpan).toBe(2);
    expect(result.rows[0].cells[1].rowSpan).toBe(3);
  });

  it('no-ops when fewer than 2 column indices provided', () => {
    const data = createEmptyTable(3, 3);
    expect(mergeColumns(data, [1])).toBe(data);
  });

  it('no-ops for non-consecutive column indices', () => {
    const data = createEmptyTable(3, 4);
    expect(mergeColumns(data, [0, 2])).toBe(data);
  });
});
