import { ElementType, IDocumentEditSession, IEditCommand } from '../interfaces';
import { ParagraphElement, RunElement, TableCellElement, TableElement, TableRowElement } from '../models';
import { parseWordPath } from '../app/WordPathUtils';

export interface DocumentMutationSyncHost {
  getActiveSession(): IDocumentEditSession | null;
  getEditMode(): boolean;
  executeCommand(command: IEditCommand): void;
}

/**
 * Observes DOM mutations inside the single-contenteditable page body and
 * syncs character-level changes back to the document model without
 * triggering a full re-render.
 *
 * This replaces the old blur-based text commit strategy. Text edits are
 * debounced so rapid typing is batched into a single undo entry.
 */
export class DocumentMutationSync {
  private observers: MutationObserver[] = [];
  private flushTimer: ReturnType<typeof setTimeout> | null = null;
  private pendingRunUpdates = new Map<string, { path: number[]; text: string }>();
  private paused = false;

  /** Debounce interval in ms before committing typed text to the model. */
  private static readonly DEBOUNCE_MS = 300;

  constructor(private readonly host: DocumentMutationSyncHost) {}

  /**
   * Start observing all page bodies in the rendered document.
   */
  observe(renderedDocument: HTMLElement): void {
    this.disconnect();

    if (!this.host.getEditMode()) {
      return;
    }

    const pageBodies = renderedDocument.querySelectorAll<HTMLElement>('.docx-page-body');
    pageBodies.forEach((pageBody) => {
      const observer = new MutationObserver((mutations) => this.handleMutations(mutations, renderedDocument));
      observer.observe(pageBody, {
        characterData: true,
        characterDataOldValue: true,
        childList: true,
        subtree: true,
      });
      this.observers.push(observer);
    });
  }

  /**
   * Stop observing and flush any pending updates.
   */
  disconnect(): void {
    this.flushPendingUpdates();
    for (const observer of this.observers) {
      observer.disconnect();
    }
    this.observers = [];
  }

  /**
   * Temporarily pause mutation tracking (e.g. during model-driven DOM patches).
   */
  pause(): void {
    this.paused = true;
  }

  /**
   * Resume mutation tracking after a pause.
   */
  resume(): void {
    this.paused = false;
  }

  /**
   * Immediately flush any pending text updates to the model.
   * Call this before executing model commands to avoid losing in-flight text.
   */
  flushPendingUpdates(): void {
    if (this.flushTimer !== null) {
      clearTimeout(this.flushTimer);
      this.flushTimer = null;
    }

    if (this.pendingRunUpdates.size === 0) {
      return;
    }

    const session = this.host.getActiveSession();
    if (!session) {
      this.pendingRunUpdates.clear();
      return;
    }

    // Apply all pending text updates to the model
    for (const [, { path, text }] of this.pendingRunUpdates) {
      const model = session.getModel();
      const run = this.resolveRunAtPath(model, path);
      if (!run) continue;

      // Only commit if text actually changed
      if (run.text !== text) {
        session.execute({ type: 'updateRunText', path, text });
      }
    }

    this.pendingRunUpdates.clear();
  }

  private handleMutations(mutations: MutationRecord[], renderedDocument: HTMLElement): void {
    if (this.paused) return;

    const session = this.host.getActiveSession();
    if (!session || !this.host.getEditMode()) return;

    for (const mutation of mutations) {
      if (mutation.type === 'characterData') {
        this.handleCharacterDataMutation(mutation, renderedDocument);
      }
    }
  }

  private handleCharacterDataMutation(mutation: MutationRecord, renderedDocument: HTMLElement): void {
    const textNode = mutation.target;
    const parentEl = textNode.parentElement;
    if (!parentEl || !renderedDocument.contains(parentEl)) return;

    const runEl = parentEl.closest<HTMLElement>('[data-doc-type="run"]');
    if (!runEl) return;

    const path = parseWordPath(runEl.dataset.docPath);
    if (!path || (path.length !== 2 && path.length !== 5)) return;

    const text = runEl.textContent ?? '';
    const key = path.join('.');

    this.pendingRunUpdates.set(key, { path, text });
    this.scheduleDebouncedFlush();
  }

  private scheduleDebouncedFlush(): void {
    if (this.flushTimer !== null) {
      clearTimeout(this.flushTimer);
    }

    this.flushTimer = setTimeout(() => {
      this.flushTimer = null;
      this.flushPendingUpdates();
    }, DocumentMutationSync.DEBOUNCE_MS);
  }

  private resolveRunAtPath(model: ReturnType<IDocumentEditSession['getModel']>, path: number[]): RunElement | null {
    if (path.length === 2) {
      const paragraph = model.body[path[0]];
      if (!paragraph || paragraph.type !== ElementType.Paragraph) return null;
      const run = (paragraph as ParagraphElement).children[path[1]];
      return run && run.type === ElementType.Run ? run as RunElement : null;
    }

    if (path.length === 5) {
      const table = model.body[path[0]];
      if (!table || table.type !== ElementType.Table) return null;
      const row = (table as TableElement).children[path[1]];
      if (!row || row.type !== ElementType.TableRow) return null;
      const cell = (row as TableRowElement).children[path[2]];
      if (!cell || cell.type !== ElementType.TableCell) return null;
      const paragraph = (cell as TableCellElement).children[path[3]];
      if (!paragraph || paragraph.type !== ElementType.Paragraph) return null;
      const run = (paragraph as ParagraphElement).children[path[4]];
      return run && run.type === ElementType.Run ? run as RunElement : null;
    }

    return null;
  }
}
