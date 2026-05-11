import { describe, expect, it } from 'vitest';
import { DocumentEditSession } from '../../../src/word/services';
import {
  ChartElement,
  ColumnBreakElement,
  DocumentModel,
  HyperlinkElement,
  ImageElement,
  LineBreakElement,
  PageBreakElement,
  ParagraphElement,
  RunElement,
  ShapeElement,
  TabElement,
  TableCellElement,
  TableElement,
  TableRowElement,
} from '../../../src/word/models';
import { createDefaultStaticChart } from '../../../src/shared/chart/staticChartUtils';

function createSimpleModel(): DocumentModel {
  return new DocumentModel([
    new ParagraphElement([new RunElement('Hello')]),
    new ParagraphElement([new RunElement('World')]),
  ]);
}

describe('DocumentEditSession', () => {
  it('updates run text using a document path', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'updateRunText',
      path: [0, 0],
      text: 'Updated',
    });

    const model = session.getModel();
    const paragraph = model.body[0] as ParagraphElement;
    const run = paragraph.children[0] as RunElement;

    expect(run.text).toBe('Updated');
    expect(session.isDirty()).toBe(true);
  });

  it('toggles inline styles and keeps undo/redo history', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'toggleInlineStyle',
      path: [0, 0],
      style: 'bold',
    });

    let run = ((session.getModel().body[0] as ParagraphElement).children[0] as RunElement);
    expect(run.style.fontWeight).toBe('700');
    expect(session.canUndo()).toBe(true);

    session.undo();
    run = ((session.getModel().body[0] as ParagraphElement).children[0] as RunElement);
    expect(run.style.fontWeight).toBeUndefined();
    expect(session.canRedo()).toBe(true);

    session.redo();
    run = ((session.getModel().body[0] as ParagraphElement).children[0] as RunElement);
    expect(run.style.fontWeight).toBe('700');
  });

  it('inserts and deletes paragraphs at body level', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'insertParagraph',
      index: 1,
      text: 'Inserted',
    });

    let insertedParagraph = session.getModel().body[1] as ParagraphElement;
    expect((insertedParagraph.children[0] as RunElement).text).toBe('Inserted');

    session.execute({
      type: 'deleteParagraph',
      index: 1,
    });

    insertedParagraph = session.getModel().body[1] as ParagraphElement;
    expect((insertedParagraph.children[0] as RunElement).text).toBe('World');
  });

  it('updates table cell text', () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([
            new ParagraphElement([new RunElement('Cell A')]),
          ]),
        ]),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'updateTableCellText',
      path: [0, 0, 0],
      text: 'Cell Updated',
    });

    const table = session.getModel().body[0] as TableElement;
    const row = table.children[0] as TableRowElement;
    const cell = row.children[0] as TableCellElement;
    const paragraph = cell.children[0] as ParagraphElement;
    const run = paragraph.children[0] as RunElement;

    expect(run.text).toBe('Cell Updated');
  });

  it('applies run font family, size, and color', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'setRunFontFamily', path: [0, 0], fontFamily: 'Arial' });
    session.execute({ type: 'setRunFontSize', path: [0, 0], fontSize: '16pt' });
    session.execute({ type: 'setRunColor', path: [0, 0], color: '#336699' });

    const run = ((session.getModel().body[0] as ParagraphElement).children[0] as RunElement);
    expect(run.style.fontFamily).toBe('Arial');
    expect(run.style.fontSize).toBe('16pt');
    expect(run.style.color).toBe('#336699');
  });

  it('applies heading style presets to paragraph content', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'setParagraphHeaderStyle', index: 0, level: 'heading2' });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    const run = paragraph.children[0] as RunElement;
    expect(paragraph.style.marginTop).toBe('10pt');
    expect(run.style.fontWeight).toBe('700');
    expect(run.style.fontSize).toBe('18pt');
  });

  it('sets paragraph alignment', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'setParagraphAlignment', index: 1, alignment: 'center' });

    const paragraph = session.getModel().body[1] as ParagraphElement;
    expect(paragraph.style.textAlign).toBe('center');
  });

  it('applies paragraph layout range commands to all selected paragraphs', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'setParagraphAlignmentRange',
      indexes: [0, 1, 1],
      alignment: 'justify',
    });
    session.execute({
      type: 'setParagraphHeaderStyleRange',
      indexes: [0, 1],
      level: 'heading3',
    });
    session.execute({
      type: 'setParagraphListRange',
      indexes: [0, 1],
      listType: 'bullet',
      level: 1,
    });

    const firstParagraph = session.getModel().body[0] as ParagraphElement;
    const secondParagraph = session.getModel().body[1] as ParagraphElement;
    const firstRun = firstParagraph.children[0] as RunElement;
    const secondRun = secondParagraph.children[0] as RunElement;

    expect(firstParagraph.style.textAlign).toBe('justify');
    expect(secondParagraph.style.textAlign).toBe('justify');
    expect(firstParagraph.numberingFormat).toBe('bullet');
    expect(secondParagraph.numberingFormat).toBe('bullet');
    expect(firstParagraph.numberingLevel).toBe(1);
    expect(secondParagraph.numberingLevel).toBe(1);
    expect(firstRun.style.fontSize).toBe('14pt');
    expect(secondRun.style.fontSize).toBe('14pt');
  });

  it('creates an empty run when inserting an empty paragraph', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'insertParagraph',
      index: 1,
      text: '',
    });

    const insertedParagraph = session.getModel().body[1] as ParagraphElement;
    expect(insertedParagraph.children).toHaveLength(1);
    const run = insertedParagraph.children[0] as RunElement;
    expect(run.type).toBe('run');
    expect(run.text).toBe('');
  });

  it('inserts a structured cover page block at the requested index', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'insertCoverPage',
      index: 0,
      title: 'Proposal',
      subtitle: 'Q2 Planning',
    });

    const model = session.getModel();
    const titleParagraph = model.body[0] as ParagraphElement;
    const subtitleParagraph = model.body[1] as ParagraphElement;
    const metadataParagraph = model.body[2] as ParagraphElement;
    const pageBreakParagraph = model.body[3] as ParagraphElement;

    expect((titleParagraph.children[0] as RunElement).text).toBe('Proposal');
    expect((subtitleParagraph.children[0] as RunElement).text).toBe('Q2 Planning');
    expect((metadataParagraph.children[0] as RunElement).text.length).toBeGreaterThan(0);
    expect(pageBreakParagraph.children[0]).toBeInstanceOf(PageBreakElement);
    expect(model.coverPageRanges).toEqual([{ startBodyIndex: 0, endBodyIndex: 2 }]);
  });

  it('supports cover layout variants with richer author/date fields', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'insertCoverPage',
      index: 0,
      layout: 'sidebar',
      title: 'Architecture Review',
      subtitle: 'Q3 Plan',
      author: 'Team Docs',
      dateText: '2026-04-14',
    });

    const model = session.getModel();
    const identityParagraph = model.body[2] as ParagraphElement;
    expect((identityParagraph.children[0] as RunElement).text).toContain('Team Docs');
    expect((identityParagraph.children[0] as RunElement).text).toContain('2026-04-14');
    expect(model.coverPageRanges).toEqual([{ startBodyIndex: 0, endBodyIndex: 2 }]);
  });

  it('re-bases cover page ranges when body elements are inserted before a cover page', () => {
    const model = new DocumentModel(
      [
        new ParagraphElement([new RunElement('Cover Title')]),
        new ParagraphElement([new RunElement('Cover Subtitle')]),
        new ParagraphElement([new RunElement('Body')]),
      ],
      { default: [] },
      { default: [] },
      false,
      false,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      [{ startBodyIndex: 0, endBodyIndex: 1 }],
    );

    const session = new DocumentEditSession(model);
    session.execute({ type: 'insertParagraph', index: 0, text: 'Preface' });

    expect(session.getModel().coverPageRanges).toEqual([{ startBodyIndex: 1, endBodyIndex: 2 }]);
  });

  it('re-bases cover page ranges when body elements are deleted before a cover page', () => {
    const model = new DocumentModel(
      [
        new ParagraphElement([new RunElement('Preface')]),
        new ParagraphElement([new RunElement('Cover Title')]),
        new ParagraphElement([new RunElement('Cover Subtitle')]),
        new ParagraphElement([new RunElement('Body')]),
      ],
      { default: [] },
      { default: [] },
      false,
      false,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      [{ startBodyIndex: 1, endBodyIndex: 2 }],
    );

    const session = new DocumentEditSession(model);
    session.execute({ type: 'deleteParagraph', index: 0 });

    expect(session.getModel().coverPageRanges).toEqual([{ startBodyIndex: 0, endBodyIndex: 1 }]);
  });

  it('inserts line break and tab after selected run', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'insertLineBreak', path: [0, 0] });
    session.execute({ type: 'insertTab', path: [0, 0] });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children[1]).toBeInstanceOf(TabElement);
    expect(paragraph.children[2]).toBeInstanceOf(LineBreakElement);
  });

  it('inserts page and column breaks after selected run', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'insertPageBreak', path: [0, 0] });
    session.execute({ type: 'insertColumnBreak', path: [0, 0] });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children[1]).toBeInstanceOf(ColumnBreakElement);
    expect(paragraph.children[2]).toBeInstanceOf(PageBreakElement);
  });

  it('inserts an image after selected run', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'insertImage',
      path: [0, 0],
      dataUrl: 'data:image/png;base64,AAAA',
      alt: 'Sample',
      widthPx: 120,
      heightPx: 60,
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    const image = paragraph.children[1] as ImageElement;
    expect(image.type).toBe('image');
    expect(image.src).toBe('data:image/png;base64,AAAA');
    expect(image.alt).toBe('Sample');
    expect(image.style.width).toBe('120px');
    expect(image.style.height).toBe('60px');
  });

  it('moves image to another paragraph child position', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('A'), new ImageElement('data:image/png;base64,AAAA', 'Pic')]),
      new ParagraphElement([new RunElement('B')]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'moveImage',
      fromPath: [0, 1],
      toPath: [1, 1],
    });

    const first = session.getModel().body[0] as ParagraphElement;
    const second = session.getModel().body[1] as ParagraphElement;
    expect(first.children.some((child) => child.type === 'image')).toBe(false);
    expect(second.children[1].type).toBe('image');
  });

  it('resizes and deletes image', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('A'), new ImageElement('data:image/png;base64,AAAA', 'Pic')]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'resizeImage',
      path: [0, 1],
      widthPx: 200,
      heightPx: 100,
    });

    let paragraph = session.getModel().body[0] as ParagraphElement;
    let image = paragraph.children[1] as ImageElement;
    expect(image.style.width).toBe('200px');
    expect(image.style.height).toBe('100px');

    session.execute({
      type: 'deleteImage',
      path: [0, 1],
    });

    paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children.some((child) => child.type === 'image')).toBe(false);
  });

  it('inserts and deletes table rows', () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('A1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])]),
        ]),
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('B1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('B2')])]),
        ]),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({ type: 'insertTableRow', path: [0, 0] });

    let table = session.getModel().body[0] as TableElement;
    expect(table.children.length).toBe(3);

    const insertedRow = table.children[1] as TableRowElement;
    expect(insertedRow.children.length).toBe(2);
    const insertedCell = insertedRow.children[0] as TableCellElement;
    const insertedParagraph = insertedCell.children[0] as ParagraphElement;
    expect((insertedParagraph.children[0] as RunElement).text).toBe('');

    session.execute({ type: 'deleteTableRow', path: [0, 1] });
    table = session.getModel().body[0] as TableElement;
    expect(table.children.length).toBe(2);
  });

  it('prevents deleting the last table row', () => {
    const session = new DocumentEditSession(new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Only row')])]),
        ]),
      ]),
    ]));

    expect(() => {
      session.execute({ type: 'deleteTableRow', path: [0, 0] });
    }).toThrow('deleteTableRow requires at least one remaining row.');
  });

  it('updates table column width and row height metadata', () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('A1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])]),
        ]),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({ type: 'setTableColumnWidth', tableIndex: 0, columnIndex: 1, width: '180pt' });
    session.execute({ type: 'setTableRowHeight', tableIndex: 0, rowIndex: 0, height: '24pt', heightRule: 'exact' });

    const table = session.getModel().body[0] as TableElement;
    const row = table.children[0] as TableRowElement;
    expect(table.columnWidths[1]).toBe('180pt');
    expect(row.style.height).toBe('24pt');
    expect(row.heightRule).toBe('exact');
  });

  it('updates header/footer text at document level and section level', () => {
    const model = new DocumentModel(
      [new ParagraphElement([new RunElement('Body')])],
      { default: [new ParagraphElement([new RunElement('Old Header')])] },
      { default: [new ParagraphElement([new RunElement('Old Footer')])] },
      false,
      false,
      undefined,
      [
        {
          startBodyIndex: 0,
          endBodyIndex: 0,
          headers: { default: [new ParagraphElement([new RunElement('Section Header')])] },
          footers: { default: [new ParagraphElement([new RunElement('Section Footer')])] },
          hasFirstPageHeaderFooter: false,
        },
      ],
    );

    const session = new DocumentEditSession(model);
    session.execute({ type: 'setHeaderFooterText', target: 'header', variant: 'default', text: 'New Header' });
    session.execute({ type: 'setHeaderFooterText', target: 'footer', variant: 'default', text: 'New Section Footer', sectionIndex: 0 });

    const headerRun = ((session.getModel().headers.default[0] as ParagraphElement).children[0] as RunElement).text;
    const sectionFooterRun = ((session.getModel().sections?.[0].footers.default[0] as ParagraphElement).children[0] as RunElement).text;
    expect(headerRun).toBe('New Header');
    expect(sectionFooterRun).toBe('New Section Footer');
  });

  it('adds, updates, and removes hyperlinks', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'addHyperlink', path: [0, 0], href: 'https://example.com' });

    let paragraph = session.getModel().body[0] as ParagraphElement;
    let hyperlink = paragraph.children[0] as HyperlinkElement;
    expect(hyperlink.type).toBe('hyperlink');
    expect(hyperlink.href).toBe('https://example.com');

    session.execute({ type: 'updateHyperlink', path: [0, 0], href: 'https://contoso.com' });
    paragraph = session.getModel().body[0] as ParagraphElement;
    hyperlink = paragraph.children[0] as HyperlinkElement;
    expect(hyperlink.href).toBe('https://contoso.com');

    session.execute({ type: 'removeHyperlink', path: [0, 0] });
    paragraph = session.getModel().body[0] as ParagraphElement;
    const restoredRun = paragraph.children[0] as RunElement;
    expect(restoredRun.type).toBe('run');
    expect(restoredRun.text).toBe('Hello');
  });

  it('updates hyperlink display text when provided', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({
      type: 'addHyperlink',
      path: [0, 0],
      href: 'https://example.com',
      text: 'Example',
    });

    session.execute({
      type: 'updateHyperlink',
      path: [0, 0],
      href: 'https://example.com/docs',
      text: 'Docs',
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    const hyperlink = paragraph.children[0] as HyperlinkElement;
    const run = hyperlink.children[0] as RunElement;
    expect(hyperlink.href).toBe('https://example.com/docs');
    expect(run.text).toBe('Docs');
  });

  it('sets paragraph list style and clears it', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'setParagraphList', index: 0, listType: 'bullet', level: 1 });
    let paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.numberingId).toBe('manual-bullet');
    expect(paragraph.numberingFormat).toBe('bullet');
    expect(paragraph.numberingLevel).toBe(1);

    session.execute({ type: 'setParagraphList', index: 0, listType: 'none' });
    paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.numberingId).toBeUndefined();
    expect(paragraph.numberingFormat).toBeUndefined();
  });

  it('inserts and deletes table cells in a row', () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('A1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])]),
        ]),
      ]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({ type: 'insertTableCell', path: [0, 0, 0] });

    let table = session.getModel().body[0] as TableElement;
    let row = table.children[0] as TableRowElement;
    expect(row.children.length).toBe(3);

    const insertedCell = row.children[1] as TableCellElement;
    const insertedParagraph = insertedCell.children[0] as ParagraphElement;
    expect((insertedParagraph.children[0] as RunElement).text).toBe('');

    session.execute({ type: 'deleteTableCell', path: [0, 0, 1] });
    table = session.getModel().body[0] as TableElement;
    row = table.children[0] as TableRowElement;
    expect(row.children.length).toBe(2);
  });

  it('prevents deleting the last table cell in a row', () => {
    const model = new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('Only')])]),
        ]),
      ]),
    ]);
    const session = new DocumentEditSession(model);

    expect(() => {
      session.execute({ type: 'deleteTableCell', path: [0, 0, 0] });
    }).toThrow('deleteTableCell requires at least one remaining cell in the row.');
  });

  it('inserts a default table and supports column operations', () => {
    const session = new DocumentEditSession(createSimpleModel());

    session.execute({ type: 'insertTable', index: 1, rows: 3, columns: 3 });

    let table = session.getModel().body[1] as TableElement;
    expect(table.children.length).toBe(3);
    expect((table.children[0] as TableRowElement).children.length).toBe(3);
    expect(table.style.width).toBe('360pt');
    expect(table.columnWidths).toEqual(['120pt', '120pt', '120pt']);

    const firstRow = table.children[0] as TableRowElement;
    expect(firstRow.style.height).toBe('18pt');

    const firstCell = firstRow.children[0] as TableCellElement;
    expect(firstCell.style.width).toBe('120pt');

    session.execute({ type: 'insertTableColumn', tableIndex: 1, columnIndex: 1 });
    table = session.getModel().body[1] as TableElement;
    expect((table.children[0] as TableRowElement).children.length).toBe(4);

    session.execute({ type: 'deleteTableColumn', tableIndex: 1, columnIndex: 2 });
    table = session.getModel().body[1] as TableElement;
    expect((table.children[0] as TableRowElement).children.length).toBe(3);
  });

  it('merges selected table cells, rows, and columns', () => {
    const createMergeModel = (): DocumentModel => new DocumentModel([
      new TableElement([
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('A1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('A2')])]),
          new TableCellElement([new ParagraphElement([new RunElement('A3')])]),
        ]),
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('B1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('B2')])]),
          new TableCellElement([new ParagraphElement([new RunElement('B3')])]),
        ]),
        new TableRowElement([
          new TableCellElement([new ParagraphElement([new RunElement('C1')])]),
          new TableCellElement([new ParagraphElement([new RunElement('C2')])]),
          new TableCellElement([new ParagraphElement([new RunElement('C3')])]),
        ]),
      ]),
    ]);

    const cellMergeSession = new DocumentEditSession(createMergeModel());
    cellMergeSession.execute({
      type: 'mergeTableCells',
      tableIndex: 0,
      cellPaths: [[0, 0], [0, 1]],
    });

    let table = cellMergeSession.getModel().body[0] as TableElement;
    let firstRow = table.children[0] as TableRowElement;
    let firstCell = firstRow.children[0] as TableCellElement;
    expect(firstCell.colSpan).toBe(2);

    const rowMergeSession = new DocumentEditSession(createMergeModel());
    rowMergeSession.execute({ type: 'mergeTableRows', tableIndex: 0, rowIndexes: [0, 1] });
    table = rowMergeSession.getModel().body[0] as TableElement;
    firstRow = table.children[0] as TableRowElement;
    firstCell = firstRow.children[0] as TableCellElement;
    expect(firstCell.rowSpan).toBe(2);

    const columnMergeSession = new DocumentEditSession(createMergeModel());
    columnMergeSession.execute({ type: 'mergeTableColumns', tableIndex: 0, columnIndexes: [0, 1] });
    table = columnMergeSession.getModel().body[0] as TableElement;
    firstRow = table.children[0] as TableRowElement;
    firstCell = firstRow.children[0] as TableCellElement;
    expect(firstCell.colSpan).toBe(2);
  });

  it('splits a run at mid-offsets with styleRunRange', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello World')]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 2,
      endOffset: 7,
      style: { fontWeight: '700' },
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(3);

    const before = paragraph.children[0] as RunElement;
    const selected = paragraph.children[1] as RunElement;
    const after = paragraph.children[2] as RunElement;

    expect(before.text).toBe('He');
    expect(before.style.fontWeight).toBeUndefined();

    expect(selected.text).toBe('llo W');
    expect(selected.style.fontWeight).toBe('700');

    expect(after.text).toBe('orld');
    expect(after.style.fontWeight).toBeUndefined();
  });

  it('splits at start offset producing 2 runs', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 0,
      endOffset: 3,
      style: { color: '#ff0000' },
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(2);

    const selected = paragraph.children[0] as RunElement;
    const after = paragraph.children[1] as RunElement;

    expect(selected.text).toBe('Hel');
    expect(selected.style.color).toBe('#ff0000');

    expect(after.text).toBe('lo');
    expect(after.style.color).toBeUndefined();
  });

  it('splits at end offset producing 2 runs', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 3,
      endOffset: 5,
      style: { fontStyle: 'italic' },
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(2);

    const before = paragraph.children[0] as RunElement;
    const selected = paragraph.children[1] as RunElement;

    expect(before.text).toBe('Hel');
    expect(before.style.fontStyle).toBeUndefined();

    expect(selected.text).toBe('lo');
    expect(selected.style.fontStyle).toBe('italic');
  });

  it('applies to whole run without splitting when full range', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 0,
      endOffset: 5,
      style: { fontWeight: '700' },
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(1);

    const run = paragraph.children[0] as RunElement;
    expect(run.text).toBe('Hello');
    expect(run.style.fontWeight).toBe('700');
  });

  it('preserves existing styles on split segments', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello', { fontFamily: 'Arial', fontSize: '14pt' })]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 1,
      endOffset: 4,
      style: { color: '#0000ff' },
    });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(3);

    const before = paragraph.children[0] as RunElement;
    const selected = paragraph.children[1] as RunElement;
    const after = paragraph.children[2] as RunElement;

    expect(before.style.fontFamily).toBe('Arial');
    expect(before.style.fontSize).toBe('14pt');
    expect(before.style.color).toBeUndefined();

    expect(selected.style.fontFamily).toBe('Arial');
    expect(selected.style.fontSize).toBe('14pt');
    expect(selected.style.color).toBe('#0000ff');

    expect(after.style.fontFamily).toBe('Arial');
    expect(after.style.fontSize).toBe('14pt');
    expect(after.style.color).toBeUndefined();
  });

  it('undoes a styleRunRange command restoring the original run', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Hello')]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 1,
      endOffset: 4,
      style: { fontWeight: '700' },
    });

    session.undo();
    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(1);
    expect((paragraph.children[0] as RunElement).text).toBe('Hello');
    expect((paragraph.children[0] as RunElement).style.fontWeight).toBeUndefined();
  });

  it('applies multiple styleRunRange commands in reverse order across paragraphs', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('First paragraph text')]),
      new ParagraphElement([new RunElement('Second paragraph text')]),
    ]);
    const session = new DocumentEditSession(model);

    // Apply in reverse order (highest index first) to prevent index shifting
    session.execute({
      type: 'styleRunRange',
      path: [1, 0],
      startOffset: 0,
      endOffset: 6,
      style: { color: '#ff0000' },
    });

    session.execute({
      type: 'styleRunRange',
      path: [0, 0],
      startOffset: 6,
      endOffset: 15,
      style: { color: '#ff0000' },
    });

    const p0 = session.getModel().body[0] as ParagraphElement;
    expect(p0.children).toHaveLength(3);
    expect((p0.children[0] as RunElement).text).toBe('First ');
    expect((p0.children[0] as RunElement).style.color).toBeUndefined();
    expect((p0.children[1] as RunElement).text).toBe('paragraph');
    expect((p0.children[1] as RunElement).style.color).toBe('#ff0000');
    expect((p0.children[2] as RunElement).text).toBe(' text');
    expect((p0.children[2] as RunElement).style.color).toBeUndefined();

    const p1 = session.getModel().body[1] as ParagraphElement;
    expect(p1.children).toHaveLength(2);
    expect((p1.children[0] as RunElement).text).toBe('Second');
    expect((p1.children[0] as RunElement).style.color).toBe('#ff0000');
    expect((p1.children[1] as RunElement).text).toBe(' paragraph text');
    expect((p1.children[1] as RunElement).style.color).toBeUndefined();
  });

  it('applies styleRunRange to multiple runs within the same paragraph', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Hello '),
        new RunElement('beautiful '),
        new RunElement('world'),
      ]),
    ]);
    const session = new DocumentEditSession(model);

    // Style partial range in run index 2, then run index 1 (reverse order)
    session.execute({
      type: 'styleRunRange',
      path: [0, 2],
      startOffset: 0,
      endOffset: 5,
      style: { fontStyle: 'italic' },
    });

    session.execute({
      type: 'styleRunRange',
      path: [0, 1],
      startOffset: 4,
      endOffset: 10,
      style: { fontStyle: 'italic' },
    });

    const p = session.getModel().body[0] as ParagraphElement;
    expect(p.children).toHaveLength(4);
    expect((p.children[0] as RunElement).text).toBe('Hello ');
    expect((p.children[0] as RunElement).style.fontStyle).toBeUndefined();
    expect((p.children[1] as RunElement).text).toBe('beau');
    expect((p.children[1] as RunElement).style.fontStyle).toBeUndefined();
    expect((p.children[2] as RunElement).text).toBe('tiful ');
    expect((p.children[2] as RunElement).style.fontStyle).toBe('italic');
    expect((p.children[3] as RunElement).text).toBe('world');
    expect((p.children[3] as RunElement).style.fontStyle).toBe('italic');
  });

  describe('executeBatch', () => {
    it('applies multiple commands in one atomic undo step', () => {
      const session = new DocumentEditSession(createSimpleModel());

      // Apply bold to run in paragraph 0 and italic to run in paragraph 1 as one batch
      session.executeBatch([
        { type: 'toggleInlineStyle', path: [0, 0], style: 'bold' },
        { type: 'toggleInlineStyle', path: [1, 0], style: 'italic' },
      ]);

      const m1 = session.getModel();
      expect(((m1.body[0] as ParagraphElement).children[0] as RunElement).style.fontWeight).toBe('700');
      expect(((m1.body[1] as ParagraphElement).children[0] as RunElement).style.fontStyle).toBe('italic');

      // Only one undo step created
      expect(session.canUndo()).toBe(true);
      session.undo();
      expect(session.canUndo()).toBe(false); // Both changes undone in one step

      const m2 = session.getModel();
      expect(((m2.body[0] as ParagraphElement).children[0] as RunElement).style.fontWeight).toBeUndefined();
      expect(((m2.body[1] as ParagraphElement).children[0] as RunElement).style.fontStyle).toBeUndefined();
    });

    it('redo restores all batch changes in one step', () => {
      const session = new DocumentEditSession(createSimpleModel());

      session.executeBatch([
        { type: 'toggleInlineStyle', path: [0, 0], style: 'bold' },
        { type: 'toggleInlineStyle', path: [1, 0], style: 'italic' },
      ]);

      session.undo();
      expect(session.canRedo()).toBe(true);
      session.redo();

      const m = session.getModel();
      expect(((m.body[0] as ParagraphElement).children[0] as RunElement).style.fontWeight).toBe('700');
      expect(((m.body[1] as ParagraphElement).children[0] as RunElement).style.fontStyle).toBe('italic');
    });

    it('returns the current model without adding to undo stack if no commands change anything', () => {
      const session = new DocumentEditSession(createSimpleModel());
      const before = session.getModel();

      session.executeBatch([]);
      expect(session.canUndo()).toBe(false);
      expect(session.getModel()).toBe(before);
    });
  });

  describe('inline element insertion inside table cells', () => {
    function createTableModel(): DocumentModel {
      return new DocumentModel([
        new TableElement([
          new TableRowElement([
            new TableCellElement([new ParagraphElement([new RunElement('Cell A1')])]),
            new TableCellElement([new ParagraphElement([new RunElement('Cell A2')])]),
          ]),
        ]),
      ]);
    }

    it('inserts an image after a run in a table cell using a 5-element path', () => {
      const session = new DocumentEditSession(createTableModel());

      // Path: [tableIdx=0, rowIdx=0, cellIdx=0, paraIdx=0, runIdx=0]
      session.execute({
        type: 'insertImage',
        path: [0, 0, 0, 0, 0],
        dataUrl: 'data:image/png;base64,AAAA',
        alt: 'CellImage',
        widthPx: 80,
        heightPx: 40,
      });

      const table = session.getModel().body[0] as TableElement;
      const row = table.children[0] as TableRowElement;
      const cell = row.children[0] as TableCellElement;
      const paragraph = cell.children[0] as ParagraphElement;

      expect(paragraph.children).toHaveLength(2);
      const image = paragraph.children[1] as ImageElement;
      expect(image.type).toBe('image');
      expect(image.src).toBe('data:image/png;base64,AAAA');
      expect(image.alt).toBe('CellImage');
      expect(image.style.width).toBe('80px');
    });

    it('inserts a shape after a run in a table cell using a 5-element path', () => {
      const session = new DocumentEditSession(createTableModel());

      session.execute({
        type: 'insertShape',
        path: [0, 0, 1, 0, 0],
        geometry: 'rect',
      });

      const table = session.getModel().body[0] as TableElement;
      const row = table.children[0] as TableRowElement;
      const cell = row.children[1] as TableCellElement;
      const paragraph = cell.children[0] as ParagraphElement;

      expect(paragraph.children).toHaveLength(2);
      const shape = paragraph.children[1] as ShapeElement;
      expect(shape.type).toBe('shape');
      expect(shape.geometry).toBe('rect');
    });

    it('inserts a user chart after a run in a table cell using insertChart', () => {
      const session = new DocumentEditSession(createTableModel());
      const chart = createDefaultStaticChart('line', { title: 'In Cell Chart' });

      session.execute({
        type: 'insertChart',
        path: [0, 0, 1, 0, 0],
        userChart: chart,
        widthPx: 420,
        heightPx: 220,
      });

      const table = session.getModel().body[0] as TableElement;
      const row = table.children[0] as TableRowElement;
      const cell = row.children[1] as TableCellElement;
      const paragraph = cell.children[0] as ParagraphElement;

      expect(paragraph.children).toHaveLength(2);
      const chartEl = paragraph.children[1] as ChartElement;
      expect(chartEl.type).toBe('chart');
      expect(chartEl.userChart?.title).toBe('In Cell Chart');
      expect(chartEl.style.width).toBe('420px');
      expect(chartEl.style.height).toBe('220px');
    });

    it('updates an inserted chart user data using updateChart', () => {
      const session = new DocumentEditSession(createSimpleModel());
      const initial = createDefaultStaticChart('col', { title: 'Initial' });
      session.execute({ type: 'insertChart', path: [0, 0], userChart: initial });

      const updated = createDefaultStaticChart('pie', { title: 'Updated Chart' });
      session.execute({ type: 'updateChart', path: [0, 1], userChart: updated });

      const paragraph = session.getModel().body[0] as ParagraphElement;
      const chartEl = paragraph.children[1] as ChartElement;

      expect(chartEl.type).toBe('chart');
      expect(chartEl.userChart?.type).toBe('pie');
      expect(chartEl.userChart?.title).toBe('Updated Chart');
    });

    it('updates an inserted table-cell chart using full nested path', () => {
      const session = new DocumentEditSession(createTableModel());
      session.execute({
        type: 'insertChart',
        path: [0, 0, 0, 0, 0],
        userChart: createDefaultStaticChart('line', { title: 'Nested Initial' }),
      });

      session.execute({
        type: 'updateChart',
        path: [0, 0, 0, 0, 1],
        userChart: createDefaultStaticChart('doughnut', { title: 'Nested Updated' }),
      });

      const table = session.getModel().body[0] as TableElement;
      const row = table.children[0] as TableRowElement;
      const cell = row.children[0] as TableCellElement;
      const paragraph = cell.children[0] as ParagraphElement;
      const chartEl = paragraph.children[1] as ChartElement;

      expect(chartEl.type).toBe('chart');
      expect(chartEl.userChart?.type).toBe('doughnut');
      expect(chartEl.userChart?.title).toBe('Nested Updated');
    });

    it('rotates chart using rotateChart command', () => {
      const session = new DocumentEditSession(createSimpleModel());
      session.execute({ type: 'insertChart', path: [0, 0], userChart: createDefaultStaticChart('line') });
      session.execute({ type: 'rotateChart', path: [0, 1], degrees: 90 });

      const paragraph = session.getModel().body[0] as ParagraphElement;
      const chartEl = paragraph.children[1] as ChartElement;
      expect(chartEl.rotation).toBe(90);
    });

    it('moves chart within paragraph using moveChart command', () => {
      const session = new DocumentEditSession(new DocumentModel([
        new ParagraphElement([new RunElement('A'), new RunElement('B')]),
      ]));

      session.execute({ type: 'insertChart', path: [0, 0], userChart: createDefaultStaticChart('col') });
      session.execute({ type: 'moveChart', fromPath: [0, 1], toPath: [0, 3] });

      const paragraph = session.getModel().body[0] as ParagraphElement;
      expect((paragraph.children[0] as RunElement).text).toBe('A');
      expect((paragraph.children[1] as RunElement).text).toBe('B');
      expect((paragraph.children[2] as ChartElement).type).toBe('chart');
    });

    it('preserves other cells and rows unchanged after table cell inline insert', () => {
      const session = new DocumentEditSession(createTableModel());

      session.execute({
        type: 'insertImage',
        path: [0, 0, 0, 0, 0],
        dataUrl: 'data:image/png;base64,BBBB',
        alt: 'Img',
      });

      const table = session.getModel().body[0] as TableElement;
      const row = table.children[0] as TableRowElement;
      // Cell at index 1 must be untouched
      const otherCell = row.children[1] as TableCellElement;
      const otherParagraph = otherCell.children[0] as ParagraphElement;
      expect(otherParagraph.children).toHaveLength(1);
      expect((otherParagraph.children[0] as RunElement).text).toBe('Cell A2');
    });
  });

  // ── setSectionColumns ──────────────────────────────────────────────────────

  describe('setSectionColumns', () => {
    it('updates document-level layout when no sections are defined', () => {
      const model = new DocumentModel([
        new ParagraphElement([new RunElement('Para 0')]),
        new ParagraphElement([new RunElement('Para 1')]),
      ]);
      const session = new DocumentEditSession(model);

      session.execute({ type: 'setSectionColumns', paragraphIndex: 0, columnCount: 2 });

      expect(session.getModel().layout?.columnCount).toBe(2);
    });

    it('accepts optional gap and separator values', () => {
      const model = new DocumentModel([new ParagraphElement([new RunElement('Para')])]);
      const session = new DocumentEditSession(model);

      session.execute({
        type: 'setSectionColumns',
        paragraphIndex: 0,
        columnCount: 3,
        columnGapPx: 24,
        columnSeparator: true,
      });

      const layout = session.getModel().layout;
      expect(layout?.columnCount).toBe(3);
      expect(layout?.columnGapPx).toBe(24);
      expect(layout?.columnSeparator).toBe(true);
    });

    it('updates section-level layout when sections are defined', () => {
      const layout = {
        pageWidthPx: 794,
        pageHeightPx: 1123,
        marginTopPx: 96,
        marginRightPx: 96,
        marginBottomPx: 96,
        marginLeftPx: 96,
        headerDistancePx: 48,
        footerDistancePx: 48,
        columnCount: 1,
      };
      const model = new DocumentModel(
        [
          new ParagraphElement([new RunElement('A')]),
          new ParagraphElement([new RunElement('B')]),
        ],
        undefined,
        undefined,
        false,
        false,
        layout,
        [
          {
            startBodyIndex: 0,
            endBodyIndex: 0,
            headers: { default: [] },
            footers: { default: [] },
            hasFirstPageHeaderFooter: false,
            layout,
          },
          {
            startBodyIndex: 1,
            endBodyIndex: 1,
            headers: { default: [] },
            footers: { default: [] },
            hasFirstPageHeaderFooter: false,
            layout,
          },
        ],
      );

      const session = new DocumentEditSession(model);
      session.execute({ type: 'setSectionColumns', paragraphIndex: 1, columnCount: 2 });

      const sections = session.getModel().sections!;
      expect(sections[0].layout?.columnCount).toBe(1); // unchanged
      expect(sections[1].layout?.columnCount).toBe(2); // updated
    });

    it('supports undo', () => {
      const model = new DocumentModel([new ParagraphElement([new RunElement('Para')])]);
      const session = new DocumentEditSession(model);

      session.execute({ type: 'setSectionColumns', paragraphIndex: 0, columnCount: 3 });
      expect(session.getModel().layout?.columnCount).toBe(3);

      session.undo();
      expect(session.getModel().layout?.columnCount).toBeUndefined();
    });
  });

  // ── applyNamedStyle ────────────────────────────────────────────────────────

  describe('applyNamedStyle', () => {
    function makeModelWithStyles(): DocumentModel {
      const namedStyles = new Map([
        [
          'Heading1',
          {
            id: 'Heading1',
            name: 'Heading 1',
            type: 'paragraph' as const,
            paragraphProperties: { fontWeight: '700', fontSize: '24pt' },
          },
        ],
      ]);
      return new DocumentModel(
        [
          new ParagraphElement([new RunElement('Hello')]),
          new ParagraphElement([new RunElement('World')]),
        ],
        undefined,
        undefined,
        false,
        false,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        undefined,
        namedStyles,
      );
    }

    it('sets the styleId on targeted paragraphs', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'Heading1' });

      const p0 = session.getModel().body[0] as ParagraphElement;
      expect(p0.styleId).toBe('Heading1');
    });

    it('applies style properties to the paragraph', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'Heading1' });

      const p0 = session.getModel().body[0] as ParagraphElement;
      expect(p0.style.fontWeight).toBe('700');
    });

    it('leaves un-targeted paragraphs unchanged', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'Heading1' });

      const p1 = session.getModel().body[1] as ParagraphElement;
      expect(p1.styleId).toBeUndefined();
    });

    it('applies style to multiple paragraphs', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0, 1], styleId: 'Heading1' });

      const p0 = session.getModel().body[0] as ParagraphElement;
      const p1 = session.getModel().body[1] as ParagraphElement;
      expect(p0.styleId).toBe('Heading1');
      expect(p1.styleId).toBe('Heading1');
    });

    it('tags paragraph with styleId even when style definition is not in namedStyles', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'nonexistent' });

      const p0 = session.getModel().body[0] as ParagraphElement;
      expect(p0.styleId).toBe('nonexistent');
    });

    it('tags paragraph with styleId for documents without any namedStyles', () => {
      const model = new DocumentModel([
        new ParagraphElement([new RunElement('Hello')]),
      ]);
      const session = new DocumentEditSession(model);

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'normal' });

      const p0 = session.getModel().body[0] as ParagraphElement;
      expect(p0.styleId).toBe('normal');
    });

    it('supports undo', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'applyNamedStyle', indexes: [0], styleId: 'Heading1' });
      session.undo();

      const p0 = session.getModel().body[0] as ParagraphElement;
      expect(p0.styleId).toBeUndefined();
    });
  });

  // ── updateNamedStyle ───────────────────────────────────────────────────────

  describe('updateNamedStyle', () => {
    function makeModelWithStyles(): DocumentModel {
      const namedStyles = new Map([
        ['Normal', { id: 'Normal', name: 'Normal', type: 'paragraph' as const }],
        ['Heading1', { id: 'Heading1', name: 'Heading 1', type: 'paragraph' as const }],
      ]);
      return new DocumentModel(
        [new ParagraphElement([new RunElement('Text')])],
        undefined, undefined, false, false, undefined, undefined, undefined,
        undefined, undefined, undefined, undefined, undefined, undefined, undefined,
        namedStyles,
      );
    }

    it('renames an existing style', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'updateNamedStyle', styleId: 'Heading1', name: 'H1 Custom' });

      expect(session.getModel().namedStyles?.get('Heading1')?.name).toBe('H1 Custom');
    });

    it('leaves other styles untouched', () => {
      const session = new DocumentEditSession(makeModelWithStyles());

      session.execute({ type: 'updateNamedStyle', styleId: 'Heading1', name: 'H1 Custom' });

      expect(session.getModel().namedStyles?.get('Normal')?.name).toBe('Normal');
    });

    it('is a no-op for an unknown styleId', () => {
      const session = new DocumentEditSession(makeModelWithStyles());
      const before = session.getModel();

      session.execute({ type: 'updateNamedStyle', styleId: 'ghost', name: 'Ghost' });

      expect(session.getModel()).toBe(before);
    });
  });

  // ── createNamedStyle ───────────────────────────────────────────────────────

  describe('createNamedStyle', () => {
    it('adds a new style to the namedStyles map', () => {
      const model = new DocumentModel([new ParagraphElement([new RunElement('Para')])]);
      const session = new DocumentEditSession(model);

      session.execute({ type: 'createNamedStyle', id: 'MyStyle', name: 'My Style' });

      const style = session.getModel().namedStyles?.get('MyStyle');
      expect(style).toBeDefined();
      expect(style?.name).toBe('My Style');
      expect(style?.type).toBe('paragraph');
    });

    it('stores the basedOn reference when provided', () => {
      const model = new DocumentModel([new ParagraphElement([new RunElement('Para')])]);
      const session = new DocumentEditSession(model);

      session.execute({ type: 'createNamedStyle', id: 'Derived', name: 'Derived', basedOn: 'Normal' });

      expect(session.getModel().namedStyles?.get('Derived')?.basedOn).toBe('Normal');
    });

    it('is a no-op when the id already exists', () => {
      const namedStyles = new Map([
        ['existing', { id: 'existing', name: 'Existing', type: 'paragraph' as const }],
      ]);
      const model = new DocumentModel(
        [new ParagraphElement([new RunElement('Para')])],
        undefined, undefined, false, false, undefined, undefined, undefined,
        undefined, undefined, undefined, undefined, undefined, undefined, undefined,
        namedStyles,
      );
      const session = new DocumentEditSession(model);
      const before = session.getModel();

      session.execute({ type: 'createNamedStyle', id: 'existing', name: 'New Name' });

      expect(session.getModel()).toBe(before);
    });
  });
});
