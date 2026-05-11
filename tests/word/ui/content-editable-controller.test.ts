import { describe, expect, it, beforeEach, afterEach, vi } from 'vitest';
import {
  ContentEditableController,
  ContentEditableControllerHost,
} from '../../../src/word/ui/ContentEditableController';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
} from '../../../src/word/models';

function makeRun(text: string): RunElement {
  return new RunElement(text);
}

function makeParagraph(text: string): ParagraphElement {
  return new ParagraphElement([makeRun(text)]);
}

function buildRenderedDocument(model: DocumentModel): HTMLElement {
  const renderedDoc = document.createElement('div');
  const pageBody = document.createElement('div');
  pageBody.classList.add('docx-page-body');

  model.body.forEach((element, bodyIndex) => {
    if (element.type === 'paragraph') {
      const para = element as ParagraphElement;
      const div = document.createElement('div');
      div.dataset.docType = 'paragraph';
      div.dataset.docPath = `${bodyIndex}`;

      para.children.forEach((child, childIndex) => {
        if (child.type === 'run') {
          const run = child as RunElement;
          const span = document.createElement('span');
          span.dataset.docType = 'run';
          span.dataset.docPath = `${bodyIndex}.${childIndex}`;
          span.textContent = run.text;
          div.appendChild(span);
        }
      });

      pageBody.appendChild(div);
    }
  });

  renderedDoc.appendChild(pageBody);
  document.body.appendChild(renderedDoc);
  return renderedDoc;
}

function createMockHost(model: DocumentModel): ContentEditableControllerHost & {
  commands: unknown[];
  session: { getModel: () => DocumentModel; execute: (cmd: unknown) => DocumentModel };
} {
  const commands: unknown[] = [];
  const session = {
    getModel: () => model,
    execute: (cmd: unknown) => {
      commands.push(cmd);
      return model;
    },
    canUndo: () => false,
    canRedo: () => false,
    undo: () => model,
    redo: () => model,
    isDirty: () => false,
    getHistory: () => ({ undoStackSize: 0, redoStackSize: 0, entries: [] }),
    getAppliedHistory: () => [],
    getSourceFile: () => null,
  };

  return {
    commands,
    session,
    getEditMode: () => true,
    getActiveSession: () => session as never,
    getRenderedDocument: () => null,
    executeCommand: (cmd) => commands.push(cmd),
    insertParagraphAfterSelection: vi.fn(),
    insertLineBreakAfterSelection: vi.fn(),
    deleteTextRange: vi.fn(),
    deleteSelectedParagraph: vi.fn(),
    deleteSelectedBodyElements: vi.fn(),
    deleteSelectedImage: vi.fn(),
    getSelectedImagePath: () => null,
    hasExpandedSelectionInDocument: () => false,
    isParagraphContentEmpty: (para: ParagraphElement) => {
      return para.children.every((c) => c.type === 'run' && (c as RunElement).text.trim() === '');
    },
    setSelectedParagraphIndexes: vi.fn(),
    getSelectedParagraphIndexes: () => [],
    setSelectedPath: vi.fn(),
    setSelectedType: vi.fn(),
    refreshSelectionUi: vi.fn(),
    captureSelectionState: vi.fn(),
  };
}

describe('ContentEditableController', () => {
  let renderedDoc: HTMLElement;
  let controller: ContentEditableController;

  afterEach(() => {
    controller?.detach();
    if (renderedDoc?.parentNode) {
      renderedDoc.parentNode.removeChild(renderedDoc);
    }
  });

  describe('applyEditableHost', () => {
    it('sets contenteditable on page body in edit mode', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const pageBody = renderedDoc.querySelector('.docx-page-body') as HTMLElement;
      expect(pageBody.contentEditable).toBe('true');
      expect(pageBody.classList.contains('docx-editable-host')).toBe(true);
    });

    it('enables browser spellcheck on the editable page body in edit mode', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const pageBody = renderedDoc.querySelector('.docx-page-body') as HTMLElement;
      expect(pageBody.spellcheck).toBe(true);
    });

    it('removes contenteditable from page body when exiting edit mode', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);
      controller.applyEditableHost(renderedDoc, false);

      const pageBody = renderedDoc.querySelector('.docx-page-body') as HTMLElement;
      expect(pageBody.contentEditable).toBe('false');
      expect(pageBody.classList.contains('docx-editable-host')).toBe(false);
    });

    it('removes contenteditable from individual run spans', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      // Pre-set contenteditable on runs (simulating old behavior)
      renderedDoc.querySelectorAll('[data-doc-type="run"]').forEach((run) => {
        (run as HTMLElement).contentEditable = 'true';
      });

      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const runEl = renderedDoc.querySelector('[data-doc-type="run"]') as HTMLElement;
      expect(runEl.hasAttribute('contenteditable')).toBe(false);
    });

    it('adds docx-editable class to runs in edit mode', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const runEl = renderedDoc.querySelector('[data-doc-type="run"]') as HTMLElement;
      expect(runEl.classList.contains('docx-editable')).toBe(true);
    });

    it('sets display and min-width on empty runs', () => {
      const model = new DocumentModel([new ParagraphElement([makeRun('')])]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const runEl = renderedDoc.querySelector('[data-doc-type="run"]') as HTMLElement;
      expect(runEl.style.display).toBe('inline-block');
      expect(runEl.style.minWidth).toBe('0.5ch');
    });

    it('adds docx-edit-mode class to rendered document', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      expect(renderedDoc.classList.contains('docx-edit-mode')).toBe(true);
    });

    it('handles table elements as non-editable islands', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);

      // Add a mock table element
      const table = document.createElement('div');
      table.dataset.docType = 'table';
      renderedDoc.querySelector('.docx-page-body')!.appendChild(table);

      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      expect(table.contentEditable).toBe('false');
    });

    it('handles image elements as non-editable islands', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);

      const image = document.createElement('div');
      image.dataset.docType = 'image';
      renderedDoc.querySelector('.docx-page-body')!.appendChild(image);

      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      expect(image.contentEditable).toBe('false');
      expect(image.draggable).toBe(true);
    });
  });

  describe('detach', () => {
    it('cleans up all bound event listeners', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);
      expect(() => controller.detach()).not.toThrow();
    });

    it('is safe to call multiple times', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildRenderedDocument(model);
      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.detach();
      controller.detach();
    });
  });

  describe('multiple page bodies', () => {
    it('applies contenteditable to all page bodies', () => {
      const model = new DocumentModel([makeParagraph('Page 1'), makeParagraph('Page 2')]);
      renderedDoc = document.createElement('div');

      // Create two page bodies (simulating multi-page document)
      for (let i = 0; i < 2; i++) {
        const pageBody = document.createElement('div');
        pageBody.classList.add('docx-page-body');
        const para = document.createElement('div');
        para.dataset.docType = 'paragraph';
        para.dataset.docPath = `${i}`;
        const run = document.createElement('span');
        run.dataset.docType = 'run';
        run.dataset.docPath = `${i}.0`;
        run.textContent = `Page ${i + 1}`;
        para.appendChild(run);
        pageBody.appendChild(para);
        renderedDoc.appendChild(pageBody);
      }
      document.body.appendChild(renderedDoc);

      const host = createMockHost(model);
      controller = new ContentEditableController(host);

      controller.applyEditableHost(renderedDoc, true);

      const pageBodies = renderedDoc.querySelectorAll('.docx-page-body');
      pageBodies.forEach((pb) => {
        expect((pb as HTMLElement).contentEditable).toBe('true');
      });
    });
  });
});
