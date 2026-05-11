import { describe, expect, it, beforeEach } from 'vitest';
import { DocumentReconciler } from '../../../src/word/services/DocumentReconciler';
import {
  ChartElement,
  DocumentModel,
  ParagraphElement,
  RunElement,
} from '../../../src/word/models';

function makeRun(text: string, style: Record<string, string> = {}): RunElement {
  const run = new RunElement(text);
  Object.assign(run.style, style);
  return run;
}

function makeParagraph(text: string, style: Record<string, string> = {}): ParagraphElement {
  const para = new ParagraphElement([makeRun(text)]);
  Object.assign(para.style, style);
  return para;
}

function makeMultiRunParagraph(texts: string[]): ParagraphElement {
  return new ParagraphElement(texts.map((t) => makeRun(t)));
}

function buildRenderedDom(model: DocumentModel): HTMLElement {
  const doc = document.createElement('div');
  model.body.forEach((element, bodyIndex) => {
    if (element.type === 'paragraph') {
      const para = element as ParagraphElement;
      const div = document.createElement('div');
      div.dataset.docType = 'paragraph';
      div.dataset.docPath = `${bodyIndex}`;
      Object.assign(div.style, para.style);

      para.children.forEach((child, childIndex) => {
        if (child.type === 'run') {
          const run = child as RunElement;
          const span = document.createElement('span');
          span.dataset.docType = 'run';
          span.dataset.docPath = `${bodyIndex}.${childIndex}`;
          span.textContent = run.text;
          Object.assign(span.style, run.style);
          div.appendChild(span);
        }
      });

      doc.appendChild(div);
    }
  });
  return doc;
}

describe('DocumentReconciler', () => {
  let reconciler: DocumentReconciler;

  beforeEach(() => {
    reconciler = new DocumentReconciler();
  });

  describe('canPatch', () => {
    it('returns true when models have same structure', () => {
      const oldModel = new DocumentModel([makeParagraph('Hello'), makeParagraph('World')]);
      const newModel = new DocumentModel([makeParagraph('Hello!'), makeParagraph('World!')]);

      expect(reconciler.canPatch(oldModel, newModel)).toBe(true);
    });

    it('returns false when paragraph count differs', () => {
      const oldModel = new DocumentModel([makeParagraph('Hello')]);
      const newModel = new DocumentModel([makeParagraph('Hello'), makeParagraph('World')]);

      expect(reconciler.canPatch(oldModel, newModel)).toBe(false);
    });

    it('returns false when run count in a paragraph differs', () => {
      const oldModel = new DocumentModel([makeMultiRunParagraph(['Hello', ' World'])]);
      const newModel = new DocumentModel([makeParagraph('Hello World')]);

      expect(reconciler.canPatch(oldModel, newModel)).toBe(false);
    });

    it('returns true for same structure with different styles', () => {
      const oldModel = new DocumentModel([makeParagraph('Hello')]);
      const newPara = makeParagraph('Hello');
      newPara.style.textAlign = 'center';
      const newModel = new DocumentModel([newPara]);

      expect(reconciler.canPatch(oldModel, newModel)).toBe(true);
    });

    it('returns true for identical models (same reference)', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      expect(reconciler.canPatch(model, model)).toBe(true);
    });

    it('returns true for empty models', () => {
      const oldModel = new DocumentModel([]);
      const newModel = new DocumentModel([]);
      expect(reconciler.canPatch(oldModel, newModel)).toBe(true);
    });

    it('returns false when a chart node changed and needs full re-render', () => {
      const oldModel = new DocumentModel([
        new ParagraphElement([
          new RunElement('chart'),
          new ChartElement(null, { width: '500px', height: '300px' }, {
            type: 'col',
            categories: ['A', 'B'],
            series: [{ name: 'Series 1', data: [10, 20], color: '#4472C4' }],
            title: 'Old',
            colors: ['#4472C4'],
            legend: { show: true, position: 'bottom' },
            axes: { xTitle: '', yTitle: '', yMin: null, yMax: null, gridlines: true },
            bg: '#ffffff',
          }, 0),
        ]),
      ]);

      const newModel = new DocumentModel([
        new ParagraphElement([
          new RunElement('chart'),
          new ChartElement(null, { width: '500px', height: '300px' }, {
            type: 'pie',
            categories: ['A', 'B'],
            series: [{ name: 'Series 1', data: [10, 20], color: '#4472C4' }],
            title: 'New',
            colors: ['#4472C4'],
            legend: { show: true, position: 'bottom' },
            axes: { xTitle: '', yTitle: '', yMin: null, yMax: null, gridlines: true },
            bg: '#ffffff',
          }, 0),
        ]),
      ]);

      expect(reconciler.canPatch(oldModel, newModel)).toBe(false);
    });
  });

  describe('patch', () => {
    it('updates run text content in the DOM', () => {
      const oldModel = new DocumentModel([makeParagraph('Hello')]);
      const newModel = new DocumentModel([makeParagraph('Hello World')]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      const runEl = dom.querySelector('[data-doc-path="0.0"]');
      expect(runEl?.textContent).toBe('Hello World');
    });

    it('does not clobber DOM text that already matches new model', () => {
      const oldModel = new DocumentModel([makeParagraph('Hello')]);
      const newModel = new DocumentModel([makeParagraph('Hello')]);
      const dom = buildRenderedDom(oldModel);
      const runEl = dom.querySelector('[data-doc-path="0.0"]')!;
      const originalTextNode = runEl.firstChild;

      reconciler.patch(dom, oldModel, newModel);

      // Text node should be the same reference (not replaced)
      expect(runEl.firstChild).toBe(originalTextNode);
    });

    it('patches multiple paragraphs independently', () => {
      const oldModel = new DocumentModel([makeParagraph('Alpha'), makeParagraph('Beta')]);
      const newModel = new DocumentModel([makeParagraph('Alpha!'), makeParagraph('Beta!')]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      expect(dom.querySelector('[data-doc-path="0.0"]')?.textContent).toBe('Alpha!');
      expect(dom.querySelector('[data-doc-path="1.0"]')?.textContent).toBe('Beta!');
    });

    it('patches run style changes', () => {
      const oldRun = makeRun('Hello', { color: 'red' });
      const newRun = makeRun('Hello', { color: 'blue' });
      const oldModel = new DocumentModel([new ParagraphElement([oldRun])]);
      const newModel = new DocumentModel([new ParagraphElement([newRun])]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      const runEl = dom.querySelector<HTMLElement>('[data-doc-path="0.0"]');
      expect(runEl?.style.color).toBe('blue');
    });

    it('removes a style property when new model clears it', () => {
      const oldRun = makeRun('Hello', { fontWeight: 'bold' });
      const newRun = makeRun('Hello');
      const oldModel = new DocumentModel([new ParagraphElement([oldRun])]);
      const newModel = new DocumentModel([new ParagraphElement([newRun])]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      const runEl = dom.querySelector<HTMLElement>('[data-doc-path="0.0"]');
      expect(runEl?.style.fontWeight).toBe('');
    });

    it('patches paragraph style changes', () => {
      const oldPara = makeParagraph('Hello', { textAlign: 'left' });
      const newPara = makeParagraph('Hello', { textAlign: 'center' });
      const oldModel = new DocumentModel([oldPara]);
      const newModel = new DocumentModel([newPara]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      const paraEl = dom.querySelector<HTMLElement>('[data-doc-path="0"]');
      expect(paraEl?.style.textAlign).toBe('center');
    });

    it('skips elements with same reference (no-op for unchanged)', () => {
      const sharedPara = makeParagraph('Unchanged');
      const changedPara = makeParagraph('Changed');
      const oldModel = new DocumentModel([sharedPara, makeParagraph('Old')]);
      const newModel = new DocumentModel([sharedPara, changedPara]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      // First paragraph DOM should be untouched, second should be updated
      expect(dom.querySelector('[data-doc-path="1.0"]')?.textContent).toBe('Changed');
    });

    it('sets data-word-style-id when a named style is applied', () => {
      const oldPara = new ParagraphElement([makeRun('Hello')]);
      const newPara = new ParagraphElement([makeRun('Hello')], {}, undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, 'heading1');
      const oldModel = new DocumentModel([oldPara]);
      const newModel = new DocumentModel([newPara]);
      const dom = buildRenderedDom(oldModel);

      reconciler.patch(dom, oldModel, newModel);

      const paraEl = dom.querySelector<HTMLElement>('[data-doc-path="0"]');
      expect(paraEl?.dataset.wordStyleId).toBe('heading1');
    });

    it('removes data-word-style-id when named style is cleared', () => {
      const oldPara = new ParagraphElement([makeRun('Hello')], {}, undefined, undefined, undefined, undefined, undefined, undefined, undefined, undefined, 'heading1');
      const newPara = new ParagraphElement([makeRun('Hello')]);
      const oldModel = new DocumentModel([oldPara]);
      const newModel = new DocumentModel([newPara]);
      const dom = buildRenderedDom(oldModel);
      // Simulate the DOM having the attribute set
      const paraEl = dom.querySelector<HTMLElement>('[data-doc-path="0"]')!;
      paraEl.dataset.wordStyleId = 'heading1';

      reconciler.patch(dom, oldModel, newModel);

      expect(paraEl.dataset.wordStyleId).toBeUndefined();
    });
  });
});
