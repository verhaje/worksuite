import { describe, expect, it } from 'vitest';
import { DocumentEditSession } from '../../../src/word/services/DocumentEditSession';
import {
  ChartElement,
  DocumentModel,
  ParagraphElement,
  RunElement,
  ShapeElement,
  TableCellElement,
  TableElement,
  TableRowElement,
} from '../../../src/word/models';

function makeRun(text: string): RunElement {
  return new RunElement(text);
}

function makeParagraph(text: string): ParagraphElement {
  return new ParagraphElement([makeRun(text)]);
}

function threeParaModel(): DocumentModel {
  return new DocumentModel([
    makeParagraph('Alpha'),
    makeParagraph('Beta'),
    makeParagraph('Gamma'),
  ]);
}

function modelWithTable(): DocumentModel {
  const table = new TableElement(
    [new TableRowElement([new TableCellElement([makeParagraph('cell')], {})], {})],
    {},
  );
  return new DocumentModel([makeParagraph('Before'), table, makeParagraph('After')]);
}

// ---------------------------------------------------------------------------
// deleteBodyElement
// ---------------------------------------------------------------------------

describe('deleteBodyElement', () => {
  it('removes a paragraph by index regardless of content', () => {
    const session = new DocumentEditSession(threeParaModel());

    session.execute({ type: 'deleteBodyElement', index: 1 });

    const model = session.getModel();
    expect(model.body).toHaveLength(2);
    expect((model.body[0] as ParagraphElement).children[0]).toMatchObject({ text: 'Alpha' });
    expect((model.body[1] as ParagraphElement).children[0]).toMatchObject({ text: 'Gamma' });
  });

  it('removes a table body element', () => {
    const session = new DocumentEditSession(modelWithTable());

    session.execute({ type: 'deleteBodyElement', index: 1 });

    const model = session.getModel();
    expect(model.body).toHaveLength(2);
    expect((model.body[0] as ParagraphElement).children[0]).toMatchObject({ text: 'Before' });
    expect((model.body[1] as ParagraphElement).children[0]).toMatchObject({ text: 'After' });
  });

  it('inserts an empty paragraph when the last body element is deleted', () => {
    const session = new DocumentEditSession(
      new DocumentModel([makeParagraph('Only')]),
    );

    session.execute({ type: 'deleteBodyElement', index: 0 });

    const model = session.getModel();
    expect(model.body).toHaveLength(1);
    const para = model.body[0] as ParagraphElement;
    expect((para.children[0] as RunElement).text).toBe('');
  });

  it('throws for an out-of-range index', () => {
    const session = new DocumentEditSession(threeParaModel());

    expect(() => session.execute({ type: 'deleteBodyElement', index: 5 })).toThrow();
  });

  it('is undoable', () => {
    const session = new DocumentEditSession(threeParaModel());

    session.execute({ type: 'deleteBodyElement', index: 1 });
    expect(session.getModel().body).toHaveLength(2);

    session.undo();
    expect(session.getModel().body).toHaveLength(3);
  });
});

describe('inline object delete commands', () => {
  it('deletes a selected shape from a paragraph', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        makeRun('A'),
        new ShapeElement([], {
          width: '120px',
          height: '80px',
          borderTop: '2px solid #1e40af',
          borderRight: '2px solid #1e40af',
          borderBottom: '2px solid #1e40af',
          borderLeft: '2px solid #1e40af',
        }, 'rect'),
      ]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({ type: 'deleteShape', path: [0, 1] });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(1);
    expect(paragraph.children[0].type).toBe('run');
  });

  it('deletes a selected chart from a paragraph', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        makeRun('A'),
        new ChartElement(null, { width: '500px', height: '300px' }, {
          type: 'col',
          categories: ['A'],
          series: [{ name: 'Series 1', data: [1], color: '#4472C4' }],
          title: 'Chart',
          colors: ['#4472C4'],
          legend: { show: true, position: 'bottom' },
          axes: { xTitle: '', yTitle: '', yMin: null, yMax: null, gridlines: true },
          bg: '#ffffff',
        }, 0),
      ]),
    ]);
    const session = new DocumentEditSession(model);

    session.execute({ type: 'deleteChart', path: [0, 1] });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    expect(paragraph.children).toHaveLength(1);
    expect(paragraph.children[0].type).toBe('run');
  });
});

// ---------------------------------------------------------------------------
// deleteRange — cross-paragraph
// ---------------------------------------------------------------------------

describe('deleteRange (cross-paragraph)', () => {
  it('merges two paragraphs and keeps text outside the selection', () => {
    // Para 0: "Hello World"  — select from offset 5 (after "Hello") to end of "World" in para 1
    const model = new DocumentModel([
      new ParagraphElement([makeRun('Hello World')]),
      new ParagraphElement([makeRun('Foo Bar')]),
    ]);
    const session = new DocumentEditSession(model);

    // Delete from "Hello World"[5:] through "Foo Bar"[0:3] → "Hello Bar"
    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 5,
      endParagraphIndex: 1,
      endRunIndex: 0,
      endCharOffset: 3,
    });

    const result = session.getModel();
    expect(result.body).toHaveLength(1);
    const para = result.body[0] as ParagraphElement;
    // Two run segments: "Hello" + " Bar"
    const text = para.children.map((c) => (c as RunElement).text).join('');
    expect(text).toBe('Hello Bar');
  });

  it('deletes middle paragraphs entirely', () => {
    const session = new DocumentEditSession(threeParaModel());

    // Select all of "Alpha" from offset 0 through all of "Gamma" to offset 5
    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 0,
      endParagraphIndex: 2,
      endRunIndex: 0,
      endCharOffset: 5,
    });

    const result = session.getModel();
    // All content deleted → single empty merged paragraph
    expect(result.body).toHaveLength(1);
  });

  it('keeps paragraph style from the start paragraph after merge', () => {
    const styledParagraph = new ParagraphElement([makeRun('Styled')], { textAlign: 'center' });
    const plainParagraph = new ParagraphElement([makeRun('Plain')]);
    const session = new DocumentEditSession(
      new DocumentModel([styledParagraph, plainParagraph]),
    );

    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 2,
      endParagraphIndex: 1,
      endRunIndex: 0,
      endCharOffset: 2,
    });

    const result = session.getModel();
    expect(result.body).toHaveLength(1);
    const merged = result.body[0] as ParagraphElement;
    expect(merged.style.textAlign).toBe('center');
  });

  it('ensures merged paragraph has at least one run when content is empty', () => {
    const session = new DocumentEditSession(
      new DocumentModel([
        new ParagraphElement([makeRun('A')]),
        new ParagraphElement([makeRun('B')]),
      ]),
    );

    // Delete everything: start at offset 0 in para 0, end at offset 1 in para 1
    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 0,
      endParagraphIndex: 1,
      endRunIndex: 0,
      endCharOffset: 1,
    });

    const result = session.getModel();
    const para = result.body[0] as ParagraphElement;
    expect(para.children.length).toBeGreaterThanOrEqual(1);
  });

  it('is undoable', () => {
    const session = new DocumentEditSession(threeParaModel());

    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 0,
      endParagraphIndex: 1,
      endRunIndex: 0,
      endCharOffset: 0,
    });

    expect(session.getModel().body).toHaveLength(2);

    session.undo();
    expect(session.getModel().body).toHaveLength(3);
  });

  it('returns the model unchanged for invalid paragraph indexes', () => {
    const session = new DocumentEditSession(threeParaModel());

    const before = session.getModel();
    session.execute({
      type: 'deleteRange',
      startParagraphIndex: 0,
      startRunIndex: 0,
      startCharOffset: 0,
      endParagraphIndex: 99,
      endRunIndex: 0,
      endCharOffset: 0,
    });

    expect(session.getModel()).toBe(before);
  });
});
