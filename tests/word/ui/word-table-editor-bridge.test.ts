import { describe, it, expect } from 'vitest';
import {
  tableElementToEditorData,
  editorDataToCellTextCommands,
} from '../../../src/word/ui/WordTableEditorBridge';
import { TableElement, TableRowElement, TableCellElement, ParagraphElement, RunElement } from '../../../src/word/models';

function makeCell(text: string, style: Record<string, string> = {}, colSpan = 1, rowSpan = 1): TableCellElement {
  return new TableCellElement([new ParagraphElement([new RunElement(text)])], style, colSpan, rowSpan);
}

function makeRow(cells: TableCellElement[], isHeader = false): TableRowElement {
  return new TableRowElement(cells, {}, isHeader);
}

function makeTable(rows: TableRowElement[]): TableElement {
  return new TableElement(rows);
}

describe('tableElementToEditorData', () => {
  it('converts a simple 2x2 table', () => {
    const table = makeTable([
      makeRow([makeCell('A'), makeCell('B')], true),
      makeRow([makeCell('C'), makeCell('D')]),
    ]);
    const data = tableElementToEditorData(table, 200);

    expect(data.rows).toHaveLength(2);
    expect(data.rows[0].cells).toHaveLength(2);
    expect(data.rows[0].cells[0].content).toBe('A');
    expect(data.rows[0].cells[1].content).toBe('B');
    expect(data.rows[1].cells[0].content).toBe('C');
    expect(data.rows[1].cells[1].content).toBe('D');
  });

  it('detects header rows', () => {
    const table = makeTable([
      makeRow([makeCell('H1'), makeCell('H2')], true),
      makeRow([makeCell('D1'), makeCell('D2')]),
    ]);
    const data = tableElementToEditorData(table, 200);

    expect(data.rows[0].cells[0].isHeader).toBe(true);
    expect(data.rows[1].cells[0].isHeader).toBe(false);
    expect(data.hasHeaderRow).toBe(true);
  });

  it('marks cells with verticalMerge="continue" as hidden', () => {
    const topCell = new TableCellElement([new ParagraphElement([new RunElement('Merged')])], {}, 1, 2, 'restart');
    const continuedCell = new TableCellElement([new ParagraphElement([new RunElement('')])], {}, 1, 1, 'continue');
    const table = makeTable([
      makeRow([topCell, makeCell('B')]),
      makeRow([continuedCell, makeCell('D')]),
    ]);

    const data = tableElementToEditorData(table, 200);

    expect(data.rows[0].cells[0].rowSpan).toBe(2);
    expect(data.rows[0].cells[0].hidden).toBe(false);
    expect(data.rows[1].cells[0].hidden).toBe(true);
  });

  it('returns equal column widths when no width style set', () => {
    const table = makeTable([makeRow([makeCell('A'), makeCell('B'), makeCell('C')])]);
    const data = tableElementToEditorData(table, 300);

    expect(data.columns).toHaveLength(3);
    expect(data.columns[0].width).toBe('100px');
    expect(data.columns[1].width).toBe('100px');
    expect(data.columns[2].width).toBe('100px');
  });

  it('respects percentage-based cell width styles', () => {
    const table = makeTable([
      makeRow([
        makeCell('A', { width: '30%' }),
        makeCell('B', { width: '70%' }),
      ]),
    ]);
    const data = tableElementToEditorData(table, 200);

    expect(data.columns[0].width).toBe('60px');
    expect(data.columns[1].width).toBe('140px');
  });

  it('extracts background colour from cell style', () => {
    const cell = makeCell('X', { backgroundColor: '#ff0000' });
    const table = makeTable([makeRow([cell])]);
    const data = tableElementToEditorData(table, 100);

    expect(data.rows[0].cells[0].backgroundColor).toBe('#ff0000');
  });

  it('normalizes Word vertical alignment values for the shared table editor', () => {
    const centered = makeCell('Centered', { verticalAlign: 'center' });
    const bottom = makeCell('Bottom', { verticalAlign: 'bottom' });
    const table = makeTable([makeRow([centered, bottom])]);

    const data = tableElementToEditorData(table, 200);

    expect(data.rows[0].cells[0].verticalAlign).toBe('middle');
    expect(data.rows[0].cells[1].verticalAlign).toBe('bottom');
  });

  it('maps parsed cell padding into table editor pixel padding', () => {
    const padded = makeCell('Padded', {
      paddingTop: '3pt',
      paddingRight: '6px',
      paddingBottom: '4.5pt',
      paddingLeft: '9pt',
    });
    const table = makeTable([makeRow([padded])]);

    const data = tableElementToEditorData(table, 100);

    expect(data.rows[0].cells[0].padding).toEqual({
      top: 4,
      right: 6,
      bottom: 6,
      left: 12,
    });
  });

  it('parses border shorthand strings', () => {
    const cell = makeCell('X', { borderTop: '2px solid #aabbcc' });
    const table = makeTable([makeRow([cell])]);
    const data = tableElementToEditorData(table, 100);

    expect(data.rows[0].cells[0].borders.top).toEqual({ width: 2, style: 'solid', color: '#aabbcc' });
    expect(data.rows[0].cells[0].borders.bottom).toBeUndefined();
  });

  it('returns empty rows and columns for an empty table', () => {
    const table = makeTable([]);
    const data = tableElementToEditorData(table, 200);

    expect(data.rows).toHaveLength(0);
    expect(data.columns).toHaveLength(0);
  });
});

describe('editorDataToCellTextCommands', () => {
  it('returns empty array when no cell text changed', () => {
    const table = makeTable([
      makeRow([makeCell('Hello'), makeCell('World')]),
    ]);
    const data = tableElementToEditorData(table, 200);
    const commands = editorDataToCellTextCommands(data, table, 0);

    expect(commands).toHaveLength(0);
  });

  it('produces a command for each changed cell', () => {
    const table = makeTable([
      makeRow([makeCell('A'), makeCell('B')]),
      makeRow([makeCell('C'), makeCell('D')]),
    ]);
    const data = tableElementToEditorData(table, 200);
    // mutate some cells
    data.rows[0].cells[0].content = 'A2';
    data.rows[1].cells[1].content = 'D2';

    const commands = editorDataToCellTextCommands(data, table, 2);

    expect(commands).toHaveLength(2);
    expect(commands[0]).toEqual({ type: 'updateTableCellText', path: [2, 0, 0], text: 'A2' });
    expect(commands[1]).toEqual({ type: 'updateTableCellText', path: [2, 1, 1], text: 'D2' });
  });

  it('skips hidden cells', () => {
    const topCell = new TableCellElement([new ParagraphElement([new RunElement('Merged')])], {}, 1, 2, 'restart');
    const continuedCell = new TableCellElement([new ParagraphElement([new RunElement('')])], {}, 1, 1, 'continue');
    const table = makeTable([
      makeRow([topCell]),
      makeRow([continuedCell]),
    ]);

    const data = tableElementToEditorData(table, 100);
    // mutate the hidden cell content (should be ignored)
    data.rows[1].cells[0].content = 'changed';

    const commands = editorDataToCellTextCommands(data, table, 0);
    expect(commands).toHaveLength(0);
  });
});
