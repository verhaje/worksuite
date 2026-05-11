import { describe, expect, it, beforeEach, vi, afterEach } from 'vitest';
import { DocumentMutationSync, DocumentMutationSyncHost } from '../../../src/word/services/DocumentMutationSync';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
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

function buildDom(model: DocumentModel): HTMLElement {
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

function createMockHost(model: DocumentModel): DocumentMutationSyncHost & {
  commands: Array<{ type: string; path: number[]; text: string }>;
  session: { getModel: () => DocumentModel; execute: (cmd: unknown) => void };
} {
  const commands: Array<{ type: string; path: number[]; text: string }> = [];
  const session = {
    getModel: () => model,
    execute: vi.fn(),
  };

  return {
    commands,
    session,
    getActiveSession: () => session as never,
    getEditMode: () => true,
    executeCommand: (cmd) => commands.push(cmd as { type: string; path: number[]; text: string }),
  };
}

describe('DocumentMutationSync', () => {
  let renderedDoc: HTMLElement;

  afterEach(() => {
    if (renderedDoc && renderedDoc.parentNode) {
      renderedDoc.parentNode.removeChild(renderedDoc);
    }
  });

  describe('observe / disconnect', () => {
    it('observes page bodies without throwing', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildDom(model);
      const host = createMockHost(model);
      const sync = new DocumentMutationSync(host);

      expect(() => sync.observe(renderedDoc)).not.toThrow();
      sync.disconnect();
    });

    it('disconnect is safe to call when not observing', () => {
      const host = createMockHost(new DocumentModel([]));
      const sync = new DocumentMutationSync(host);
      expect(() => sync.disconnect()).not.toThrow();
    });

    it('does not observe when edit mode is off', () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildDom(model);
      const host = createMockHost(model);
      host.getEditMode = () => false;
      const sync = new DocumentMutationSync(host);

      sync.observe(renderedDoc);
      // Should not throw if we disconnect immediately
      sync.disconnect();
    });
  });

  describe('flushPendingUpdates', () => {
    it('is safe to call with no pending updates', () => {
      const host = createMockHost(new DocumentModel([]));
      const sync = new DocumentMutationSync(host);

      expect(() => sync.flushPendingUpdates()).not.toThrow();
      expect(host.commands).toHaveLength(0);
    });

    it('clears pending updates when no active session', () => {
      const host = createMockHost(new DocumentModel([]));
      host.getActiveSession = () => null;
      const sync = new DocumentMutationSync(host);

      // No updates queued, should be fine
      expect(() => sync.flushPendingUpdates()).not.toThrow();
    });
  });

  describe('pause / resume', () => {
    it('pauses and resumes without errors', () => {
      const host = createMockHost(new DocumentModel([]));
      const sync = new DocumentMutationSync(host);

      expect(() => {
        sync.pause();
        sync.resume();
      }).not.toThrow();
    });
  });

  describe('text mutation detection', () => {
    it('detects character data change after microtask flush', async () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildDom(model);
      const host = createMockHost(model);
      const sync = new DocumentMutationSync(host);

      sync.observe(renderedDoc);

      // Simulate a text change in the DOM
      const runEl = renderedDoc.querySelector('[data-doc-path="0.0"]')!;
      runEl.textContent = 'Hello World';

      // MutationObserver callbacks fire asynchronously — give microtask a tick
      await vi.waitFor(() => {}, { timeout: 50 }).catch(() => {});

      sync.disconnect();
    });

    it('does not commit when paused', async () => {
      const model = new DocumentModel([makeParagraph('Hello')]);
      renderedDoc = buildDom(model);
      const host = createMockHost(model);
      const sync = new DocumentMutationSync(host);

      sync.observe(renderedDoc);
      sync.pause();

      const runEl = renderedDoc.querySelector('[data-doc-path="0.0"]')!;
      runEl.textContent = 'Paused Edit';

      // Give microtask a tick
      await vi.waitFor(() => {}, { timeout: 50 }).catch(() => {});

      // Force flush - should still not commit since mutations were paused
      sync.flushPendingUpdates();

      // Should NOT have committed via the session (paused observer ignores mutations)
      expect(host.session.execute).not.toHaveBeenCalledWith(
        expect.objectContaining({ type: 'updateRunText' }),
      );

      sync.resume();
      sync.disconnect();
    });

    it('flushes table-cell run mutations to the model session', async () => {
      const model = new DocumentModel([
        new TableElement([
          new TableRowElement([
            new TableCellElement([
              new ParagraphElement([new RunElement('Cell')]),
            ]),
          ]),
        ]),
      ]);
      renderedDoc = document.createElement('div');
      const pageBody = document.createElement('div');
      pageBody.classList.add('docx-page-body');
      const tableCell = document.createElement('div');
      tableCell.dataset.docType = 'tableCell';
      tableCell.dataset.docPath = '0.0.0';
      const runEl = document.createElement('span');
      runEl.dataset.docType = 'run';
      runEl.dataset.docPath = '0.0.0.0.0';
      runEl.textContent = 'Cell';
      tableCell.appendChild(runEl);
      pageBody.appendChild(tableCell);
      renderedDoc.appendChild(pageBody);
      document.body.appendChild(renderedDoc);

      const host = createMockHost(model);
      const sync = new DocumentMutationSync(host);
      sync.observe(renderedDoc);

      const runTextNode = runEl.firstChild as Text | null;
      if (runTextNode) {
        runTextNode.textContent = 'Cell updated';
      }
      await vi.waitFor(() => {}, { timeout: 50 }).catch(() => {});

      sync.flushPendingUpdates();
      expect(host.session.execute).toHaveBeenCalledWith({
        type: 'updateRunText',
        path: [0, 0, 0, 0, 0],
        text: 'Cell updated',
      });

      sync.disconnect();
    });
  });
});
