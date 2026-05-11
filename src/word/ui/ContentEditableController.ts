import { ElementType, IDocumentEditSession, IEditCommand } from '../interfaces';
import { ParagraphElement, RunElement } from '../models';
import { parseWordPath } from '../app/WordPathUtils';

interface RunPosition {
  paragraphIndex: number;
  runIndex: number;
  charOffset: number;
}

export interface ContentEditableControllerHost {
  getEditMode(): boolean;
  getActiveSession(): IDocumentEditSession | null;
  getRenderedDocument(): HTMLElement | null;
  executeCommand(command: IEditCommand): void;
  insertParagraphAfterSelection(): void;
  splitParagraphAtCaret(paragraphIndex: number, runIndex: number, charOffset: number): void;
  insertLineBreakAfterSelection(): void;
  deleteTextRange(
    startParagraphIndex: number,
    startRunIndex: number,
    startCharOffset: number,
    endParagraphIndex: number,
    endRunIndex: number,
    endCharOffset: number,
  ): void;
  deleteSelectedParagraph(): void;
  deleteSelectedBodyElements(): void;
  deleteSelectedImage(): void;
  getSelectedImagePath(): [number, number] | null;
  hasExpandedSelectionInDocument(): boolean;
  isParagraphContentEmpty(paragraph: ParagraphElement): boolean;
  setSelectedParagraphIndexes(indexes: number[]): void;
  getSelectedParagraphIndexes(): number[];
  setSelectedPath(path: number[] | null): void;
  setSelectedType(type: string | null): void;
  refreshSelectionUi(renderedDocument: HTMLElement): void;
  captureSelectionState(renderedDocument: HTMLElement, target?: HTMLElement): void;
}

/**
 * Manages the single-contenteditable editing host on each page body.
 * Instead of making each <span data-doc-type="run"> contenteditable individually,
 * we make the `.docx-page-body` element contenteditable. This gives us native
 * cross-paragraph text selection, arrow-key navigation, and delete/backspace
 * across paragraph boundaries.
 *
 * Structural operations (Enter, cross-paragraph delete) are intercepted via
 * `beforeinput` and routed to model commands.
 */
export class ContentEditableController {
  private boundHandlers: { element: HTMLElement; cleanup: () => void }[] = [];

  constructor(private readonly host: ContentEditableControllerHost) {}

  /**
   * Activates the single-contenteditable host on all page bodies within the rendered document.
   */
  applyEditableHost(renderedDocument: HTMLElement, editMode: boolean): void {
    this.detach();

    renderedDocument.classList.toggle('docx-edit-mode', editMode);

    // Make each page body a single contenteditable host
    const pageBodies = renderedDocument.querySelectorAll<HTMLElement>('.docx-page-body');
    pageBodies.forEach((pageBody) => {
      pageBody.contentEditable = editMode ? 'true' : 'false';
      pageBody.spellcheck = editMode;
      pageBody.classList.toggle('docx-editable-host', editMode);

      if (editMode) {
        const cleanup = this.bindPageBodyEvents(pageBody, renderedDocument);
        this.boundHandlers.push({ element: pageBody, cleanup });
      }
    });

    // Runs inside the page body are NOT individually contenteditable anymore.
    // Instead they inherit editability from the page body host.
    const runs = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
    runs.forEach((run) => {
      const insideTableCell = run.closest('[data-doc-type="tableCell"]') !== null;
      // Runs inside tables are handled by the table cell's own contenteditable
      run.removeAttribute('contenteditable');
      run.spellcheck = editMode && !insideTableCell;
      run.classList.toggle('docx-editable', editMode && !insideTableCell);

      const isEmptyRun = (run.textContent ?? '').length === 0;
      if (editMode && !insideTableCell && isEmptyRun) {
        run.style.display = 'inline-block';
        run.style.minWidth = '0.5ch';
      } else {
        run.style.removeProperty('display');
        run.style.removeProperty('min-width');
      }
    });

    // Table cells remain individually contenteditable
    const tableCells = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="tableCell"]');
    tableCells.forEach((cell) => {
      cell.contentEditable = editMode ? 'true' : 'false';
      cell.spellcheck = editMode;
      cell.classList.toggle('docx-editable', editMode);
    });

    // Tables themselves are contenteditable=false islands inside the page body
    const tables = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="table"]');
    tables.forEach((table) => {
      if (editMode) {
        table.contentEditable = 'false';
      } else {
        table.removeAttribute('contenteditable');
      }
    });

    // Non-editable inline elements: images, shapes, diagrams
    const images = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="image"]');
    images.forEach((imageHost) => {
      imageHost.draggable = editMode;
      imageHost.classList.toggle('docx-image-editable', editMode);
      if (editMode) {
        imageHost.contentEditable = 'false';
      } else {
        imageHost.removeAttribute('contenteditable');
      }
    });

    const shapes = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="shape"]');
    shapes.forEach((shapeHost) => {
      shapeHost.classList.toggle('docx-shape-editable', editMode);
      if (editMode) {
        shapeHost.contentEditable = 'false';
        shapeHost.style.cursor = 'pointer';
      } else {
        shapeHost.removeAttribute('contenteditable');
        shapeHost.style.removeProperty('cursor');
      }
    });

    const diagrams = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="diagram"]');
    diagrams.forEach((diagram) => {
      if (editMode) {
        diagram.contentEditable = 'false';
      } else {
        diagram.removeAttribute('contenteditable');
      }
    });

    const charts = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="chart"]');
    charts.forEach((chartHost) => {
      chartHost.draggable = editMode;
      chartHost.classList.toggle('docx-chart-editable', editMode);
      if (editMode) {
        chartHost.contentEditable = 'false';
        chartHost.style.cursor = 'pointer';
      } else {
        chartHost.removeAttribute('contenteditable');
        chartHost.style.removeProperty('cursor');
      }
    });

    const textBoxes = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="textBox"]');
    textBoxes.forEach((textBox) => {
      if (editMode) {
        textBox.contentEditable = 'false';
      } else {
        textBox.removeAttribute('contenteditable');
      }
    });
  }

  detach(): void {
    for (const { cleanup } of this.boundHandlers) {
      cleanup();
    }
    this.boundHandlers = [];
  }

  /**
   * Re-applies run visibility styles (display/min-width) after incremental DOM patches.
   * Called by the reconciler fast-path in renderActiveDocument to ensure newly inserted
   * empty runs are visible in edit mode.
   */
  refreshRunStyles(renderedDocument: HTMLElement, editMode: boolean): void {
    const runs = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
    runs.forEach((run) => {
      const insideTableCell = run.closest('[data-doc-type="tableCell"]') !== null;
      run.spellcheck = editMode && !insideTableCell;
      run.classList.toggle('docx-editable', editMode && !insideTableCell);
      const isEmptyRun = (run.textContent ?? '').length === 0;
      if (editMode && !insideTableCell && isEmptyRun) {
        run.style.display = 'inline-block';
        run.style.minWidth = '0.5ch';
      } else {
        run.style.removeProperty('display');
        run.style.removeProperty('min-width');
      }
    });
  }

  private bindPageBodyEvents(pageBody: HTMLElement, renderedDocument: HTMLElement): () => void {
    const onBeforeInput = (event: InputEvent): void => {
      this.handleBeforeInput(event, pageBody, renderedDocument);
    };

    const onKeyDown = (event: KeyboardEvent): void => {
      this.handleKeyDown(event, pageBody, renderedDocument);
    };

    pageBody.addEventListener('beforeinput', onBeforeInput);
    pageBody.addEventListener('keydown', onKeyDown);

    return () => {
      pageBody.removeEventListener('beforeinput', onBeforeInput);
      pageBody.removeEventListener('keydown', onKeyDown);
    };
  }

  private handleBeforeInput(event: InputEvent, _pageBody: HTMLElement, renderedDocument: HTMLElement): void {
    const session = this.host.getActiveSession();
    if (!this.host.getEditMode() || !session) {
      return;
    }

    switch (event.inputType) {
      case 'insertParagraph':
      case 'insertLineBreak': {
        event.preventDefault();
        this.flushActiveRunToSession(renderedDocument);
        if (event.inputType === 'insertLineBreak') {
          this.host.insertLineBreakAfterSelection();
        } else {
          this.handleInsertParagraph(renderedDocument);
        }
        return;
      }

      case 'deleteContentBackward':
      case 'deleteContentForward': {
        // Check if we're inside a table cell — let it handle natively
        const target = this.getEventTarget(event);
        if (target?.closest('[data-doc-type="tableCell"]')) {
          return;
        }

        // Handle selected image
        const selectedImagePath = this.host.getSelectedImagePath();
        if (selectedImagePath && !this.host.hasExpandedSelectionInDocument()) {
          event.preventDefault();
          this.host.deleteSelectedImage();
          return;
        }

        // Handle cross-paragraph text selection deletion
        const selection = window.getSelection();
        if (selection && !selection.isCollapsed && selection.rangeCount > 0) {
          const domRange = selection.getRangeAt(0);
          const startPos = this.resolveRunPosition(domRange.startContainer, domRange.startOffset, renderedDocument);
          const endPos = this.resolveRunPosition(domRange.endContainer, domRange.endOffset, renderedDocument);

          if (startPos && endPos && startPos.paragraphIndex !== endPos.paragraphIndex) {
            event.preventDefault();
            this.flushActiveRunToSession(renderedDocument);
            const [rangeStart, rangeEnd] = startPos.paragraphIndex < endPos.paragraphIndex
              ? [startPos, endPos]
              : [endPos, startPos];
            this.host.deleteTextRange(
              rangeStart.paragraphIndex,
              rangeStart.runIndex,
              rangeStart.charOffset,
              rangeEnd.paragraphIndex,
              rangeEnd.runIndex,
              rangeEnd.charOffset,
            );
            return;
          }
        }

        // Handle multi-element block selection
        const paragraphIndexes = this.host.getSelectedParagraphIndexes();
        if (paragraphIndexes.length > 1) {
          event.preventDefault();
          this.host.setSelectedParagraphIndexes(paragraphIndexes);
          this.host.deleteSelectedBodyElements();
          return;
        }

        // Handle single empty paragraph delete
        if (paragraphIndexes.length === 1) {
          const paragraph = session.getModel().body[paragraphIndexes[0]];
          if (
            paragraph?.type === ElementType.Paragraph
            && this.host.isParagraphContentEmpty(paragraph as ParagraphElement)
          ) {
            event.preventDefault();
            this.host.setSelectedParagraphIndexes(paragraphIndexes);
            this.host.deleteSelectedParagraph();
            return;
          }
        }

        // Handle backspace at start of paragraph (merge with previous)
        if (event.inputType === 'deleteContentBackward' && selection && selection.isCollapsed) {
          const caretPos = this.resolveRunPosition(
            selection.anchorNode!, selection.anchorOffset, renderedDocument,
          );
          if (caretPos && caretPos.charOffset === 0 && caretPos.runIndex === 0 && caretPos.paragraphIndex > 0) {
            const prevParagraph = session.getModel().body[caretPos.paragraphIndex - 1];
            if (prevParagraph?.type === ElementType.Paragraph) {
              const prevChildren = (prevParagraph as ParagraphElement).children;
              const lastRunIndex = prevChildren.length - 1;
              const lastRun = prevChildren[lastRunIndex];
              const endCharOffset = lastRun?.type === ElementType.Run
                ? (lastRun as RunElement).text.length
                : 0;
              event.preventDefault();
              this.flushActiveRunToSession(renderedDocument);
              this.host.deleteTextRange(
                caretPos.paragraphIndex - 1,
                Math.max(0, lastRunIndex),
                endCharOffset,
                caretPos.paragraphIndex,
                0,
                0,
              );
              return;
            }
          }
        }

        // Handle delete at end of paragraph (merge with next)
        if (event.inputType === 'deleteContentForward' && selection && selection.isCollapsed) {
          const caretPos = this.resolveRunPosition(
            selection.anchorNode!, selection.anchorOffset, renderedDocument,
          );
          if (caretPos) {
            const paragraph = session.getModel().body[caretPos.paragraphIndex];
            if (paragraph?.type === ElementType.Paragraph) {
              const pChildren = (paragraph as ParagraphElement).children;
              const isAtEnd = this.isCaretAtEndOfParagraph(caretPos, pChildren);
              if (isAtEnd && caretPos.paragraphIndex < session.getModel().body.length - 1) {
                const nextParagraph = session.getModel().body[caretPos.paragraphIndex + 1];
                if (nextParagraph?.type === ElementType.Paragraph) {
                  event.preventDefault();
                  this.flushActiveRunToSession(renderedDocument);
                  this.host.deleteTextRange(
                    caretPos.paragraphIndex,
                    caretPos.runIndex,
                    caretPos.charOffset,
                    caretPos.paragraphIndex + 1,
                    0,
                    0,
                  );
                  return;
                }
              }
            }
          }
        }

        // Otherwise: same-paragraph single-character delete — let browser handle natively
        return;
      }

      case 'insertText':
        // Let browser handle native text insertion. The MutationObserver (Phase 2)
        // will sync changes back to the model.
        return;

      default:
        // For other input types (formatBold etc.), let them pass through
        return;
    }
  }

  private handleKeyDown(event: KeyboardEvent, _pageBody: HTMLElement, renderedDocument: HTMLElement): void {
    if (!this.host.getEditMode() || !this.host.getActiveSession()) {
      return;
    }

    // Tab key handling for lists
    if (event.key === 'Tab') {
      const target = event.target;
      if (target instanceof HTMLElement && target.closest('[data-doc-type="tableCell"]')) {
        return; // Let tab navigate table cells
      }
    }
  }

  /**
   * Handle Enter key to split a paragraph at the caret position.
   */
  private handleInsertParagraph(renderedDocument: HTMLElement): void {
    const session = this.host.getActiveSession();
    if (!session) return;

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) {
      this.host.insertParagraphAfterSelection();
      return;
    }

    // If there's a cross-paragraph selection, delete it first then insert
    if (!selection.isCollapsed) {
      const domRange = selection.getRangeAt(0);
      const startPos = this.resolveRunPosition(domRange.startContainer, domRange.startOffset, renderedDocument);
      const endPos = this.resolveRunPosition(domRange.endContainer, domRange.endOffset, renderedDocument);

      if (startPos && endPos) {
        if (startPos.paragraphIndex !== endPos.paragraphIndex) {
          const [rangeStart, rangeEnd] = startPos.paragraphIndex < endPos.paragraphIndex
            ? [startPos, endPos]
            : [endPos, startPos];
          this.host.deleteTextRange(
            rangeStart.paragraphIndex,
            rangeStart.runIndex,
            rangeStart.charOffset,
            rangeEnd.paragraphIndex,
            rangeEnd.runIndex,
            rangeEnd.charOffset,
          );
        }
        // After delete, insert paragraph at the caret position
      }
      this.host.insertParagraphAfterSelection();
      return;
    }

    // Collapsed caret — resolve position and split the paragraph at the caret
    const anchorPos = this.resolveRunPosition(selection.anchorNode!, selection.anchorOffset, renderedDocument);
    if (!anchorPos) {
      this.host.insertParagraphAfterSelection();
      return;
    }

    this.flushActiveRunToSession(renderedDocument);
    this.host.splitParagraphAtCaret(anchorPos.paragraphIndex, anchorPos.runIndex, anchorPos.charOffset);
  }

  /**
   * Reads in-flight text from the currently focused run element and
   * pushes it into the session model without triggering a re-render.
   * Also flushes any other runs in the same paragraph that differ between DOM and model.
   */
  private flushActiveRunToSession(renderedDocument: HTMLElement): void {
    const session = this.host.getActiveSession();
    if (!session) return;

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return;

    const anchorEl = selection.anchorNode instanceof HTMLElement
      ? selection.anchorNode
      : selection.anchorNode?.parentElement ?? null;
    if (!anchorEl || !renderedDocument.contains(anchorEl)) return;

    // Try to flush the specific run under the caret first
    const runEl = anchorEl.closest<HTMLElement>('[data-doc-type="run"]');
    if (runEl) {
      const path = parseWordPath(runEl.dataset.docPath);
      if (path && path.length >= 2) {
        const text = runEl.textContent ?? '';
        const model = session.getModel();
        const paragraph = model.body[path[0]];
        if (paragraph && paragraph.type === ElementType.Paragraph) {
          const run = (paragraph as ParagraphElement).children[path[1]];
          if (run && run.type === ElementType.Run && (run as RunElement).text !== text) {
            session.execute({ type: 'updateRunText', path, text });
          }
        }
      }
    }

    // Also flush any other runs in the same paragraph that differ (handles browser text-node placement quirks)
    const paraEl = anchorEl.closest<HTMLElement>('[data-doc-type="paragraph"]');
    if (paraEl) {
      const runEls = paraEl.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
      const model = session.getModel();
      runEls.forEach((el) => {
        const path = parseWordPath(el.dataset.docPath);
        if (!path || path.length < 2) return;
        const text = el.textContent ?? '';
        const paragraph = model.body[path[0]];
        if (!paragraph || paragraph.type !== ElementType.Paragraph) return;
        const run = (paragraph as ParagraphElement).children[path[1]];
        if (run && run.type === ElementType.Run && (run as RunElement).text !== text) {
          session.execute({ type: 'updateRunText', path, text });
        }
      });
    }
  }

  private resolveRunPosition(node: Node, offset: number, renderedDocument: HTMLElement): RunPosition | null {
    const el = node.nodeType === Node.ELEMENT_NODE
      ? node as HTMLElement
      : (node as Text).parentElement;
    if (!el || !renderedDocument.contains(el)) {
      return null;
    }

    if (el.closest('[data-doc-type="tableCell"]')) {
      return null;
    }

    const paraEl = el.closest<HTMLElement>('[data-doc-type="paragraph"]');
    if (!paraEl) {
      return null;
    }

    const paraPath = parseWordPath(paraEl.dataset.docPath);
    if (!paraPath || paraPath.length < 1) {
      return null;
    }

    const paragraphIndex = paraPath[0];

    const runEl = el.closest<HTMLElement>('[data-doc-type="run"]');
    if (!runEl) {
      return { paragraphIndex, runIndex: 0, charOffset: 0 };
    }

    const runPath = parseWordPath(runEl.dataset.docPath);
    const runIndex = runPath?.[1] ?? 0;
    const charOffset = node.nodeType === Node.TEXT_NODE ? offset : 0;

    return { paragraphIndex, runIndex, charOffset };
  }

  private isCaretAtEndOfParagraph(
    caretPos: RunPosition,
    children: readonly import('../interfaces').IDocumentElement[],
  ): boolean {
    const session = this.host.getActiveSession();
    if (!session) return false;

    // Caret must be at or past the last run
    if (caretPos.runIndex < children.length - 1) {
      return false;
    }

    const lastChild = children[caretPos.runIndex];
    if (!lastChild) return true;

    if (lastChild.type === ElementType.Run) {
      return caretPos.charOffset >= (lastChild as RunElement).text.length;
    }

    return true;
  }

  private getEventTarget(event: InputEvent): HTMLElement | null {
    const target = event.target;
    return target instanceof HTMLElement ? target : null;
  }
}
