import { ElementType, IEditCommand, IDocumentEditSession } from '../interfaces';
import { ParagraphElement } from '../models';
import { parseWordPath } from '../app/WordPathUtils';

interface RunPosition {
  paragraphIndex: number;
  runIndex: number;
  charOffset: number;
}

/**
 * Resolves the paragraph/run/character position for a DOM Selection boundary node.
 * Returns null if the node is not inside a rendered paragraph or table cell.
 */
function resolveRunPosition(node: Node, offset: number, renderedDocument: HTMLElement): RunPosition | null {
  const el = node.nodeType === Node.ELEMENT_NODE
    ? node as HTMLElement
    : (node as Text).parentElement;
  if (!el || !renderedDocument.contains(el)) {
    return null;
  }

  // Table-cell boundaries are not handled by deleteRange.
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
    // Not inside a run — treat as position 0 of the first run.
    return { paragraphIndex, runIndex: 0, charOffset: 0 };
  }

  const runPath = parseWordPath(runEl.dataset.docPath);
  const runIndex = runPath?.[1] ?? 0;
  const charOffset = node.nodeType === Node.TEXT_NODE ? offset : 0;

  return { paragraphIndex, runIndex, charOffset };
}

export interface WordInteractionControllerHost {
  getEditMode(): boolean;
  getActiveSession(): IDocumentEditSession | null;
  getDraggedImagePath(): [number, number] | null;
  setDraggedImagePath(path: [number, number] | null): void;
  getDraggedChartPath(): [number, number] | null;
  setDraggedChartPath(path: [number, number] | null): void;
  getParagraphDragSelectionStartIndex(): number | null;
  setParagraphDragSelectionStartIndex(index: number | null): void;
  getIsParagraphDragSelecting(): boolean;
  setIsParagraphDragSelecting(value: boolean): void;
  getSelectedTableCellPaths(): [number, number, number][];
  getSelectedParagraphIndexes(): number[];
  setSelectedPath(path: number[] | null): void;
  setSelectedType(type: string | null): void;
  setSelectedParagraphIndexes(indexes: number[]): void;
  setLastParagraphRangeSelection(indexes: number[]): void;
  setLastSelectedRunPaths(paths: number[][]): void;
  clearTableSelections(): void;
  resolveSelectedParagraphIndexes(renderedDocument: HTMLElement, target?: HTMLElement): number[];
  resolveSelectedRunPathsFromSelection(renderedDocument: HTMLElement, selection: Selection): number[][];
  resolveParagraphIndexFromTarget(renderedDocument: HTMLElement, target?: HTMLElement): number[];
  resolveSelectionTarget(renderedDocument: HTMLElement, target: HTMLElement | null): HTMLElement | null;
  createParagraphRangeSelection(startIndex: number, endIndex: number): number[];
  captureSelectionState(renderedDocument: HTMLElement, target?: HTMLElement): void;
  refreshSelectionUi(renderedDocument: HTMLElement): void;
  hideTableContextMenu(): void;
  showTableContextMenu(clientX: number, clientY: number): void;
  captureTableSelectionFromPointer(target: HTMLElement, multiSelect: boolean, selectColumn: boolean, selectRow: boolean): boolean;
  selectTableCellRange(anchorPath: [number, number, number], targetPath: [number, number, number], additive: boolean): void;
  getSelectedImagePath(): [number, number] | null;
  getSelectedShapePath(): [number, number] | null;
  getSelectedChartPath(): number[] | null;
  getSelectedTableIndex(): number | null;
  hasExpandedSelectionInDocument(): boolean;
  deleteSelectedImage(): void;
  deleteSelectedShape(): void;
  deleteSelectedChart(): void;
  deleteSelectedTable(): void;
  isParagraphContentEmpty(paragraph: ParagraphElement): boolean;
  deleteSelectedParagraph(): void;
  deleteSelectedBodyElements(): void;
  deleteTextRange(
    startParagraphIndex: number,
    startRunIndex: number,
    startCharOffset: number,
    endParagraphIndex: number,
    endRunIndex: number,
    endCharOffset: number,
  ): void;
  insertLineBreakAfterSelection(): void;
  insertParagraphAfterSelection(): void;
  executeCommand(command: IEditCommand): void;
}

export class WordInteractionController {
  constructor(private readonly host: WordInteractionControllerHost) {}

  bind(renderedDocument: HTMLElement): () => void {
    let tableDragAnchorPath: [number, number, number] | null = null;

    const onSelectionChange = (): void => {
      const selection = window.getSelection();
      if (!selection || selection.rangeCount === 0) {
        return;
      }

      const anchorElement = selection.anchorNode instanceof HTMLElement
        ? selection.anchorNode
        : selection.anchorNode?.parentElement ?? null;
      const focusElement = selection.focusNode instanceof HTMLElement
        ? selection.focusNode
        : selection.focusNode?.parentElement ?? null;

      const selectionInsideRenderedDocument =
        (anchorElement && renderedDocument.contains(anchorElement))
        || (focusElement && renderedDocument.contains(focusElement));
      if (!selectionInsideRenderedDocument) {
        return;
      }

      const paragraphIndexes = this.host.resolveSelectedParagraphIndexes(renderedDocument);
      const selectedRunPaths = this.host.resolveSelectedRunPathsFromSelection(renderedDocument, selection);
      if (selectedRunPaths.length > 0) {
        this.host.setLastSelectedRunPaths(selectedRunPaths);
      }
      if (paragraphIndexes.length === 0) {
        return;
      }

      // Preserve an active multi-paragraph block selection when the cursor moves back
      // to a single paragraph that is within the current selection. This prevents
      // incidental cursor placement (e.g. from focus restoration microtasks) from
      // clearing a block drag-selection before the user clicks a toolbar action.
      const currentSelection = this.host.getSelectedParagraphIndexes();
      if (
        currentSelection.length > 1
        && paragraphIndexes.length === 1
        && currentSelection.includes(paragraphIndexes[0])
      ) {
        return;
      }

      this.host.setSelectedParagraphIndexes(paragraphIndexes);
      if (paragraphIndexes.length > 1) {
        this.host.setLastParagraphRangeSelection([...paragraphIndexes]);
      }
      this.host.refreshSelectionUi(renderedDocument);
    };

    const onDocumentKeyDown = (event: KeyboardEvent): void => {
      const activeSession = this.host.getActiveSession();
      if (!this.host.getEditMode() || !activeSession) {
        return;
      }

      if (event.key !== 'Backspace' && event.key !== 'Delete') {
        return;
      }

      // Image selection delete (when no text selection spans the document)
      const selectedImagePath = this.host.getSelectedImagePath();
      if (selectedImagePath && !this.host.hasExpandedSelectionInDocument()) {
        event.preventDefault();
        this.host.deleteSelectedImage();
        return;
      }

      const selectedShapePath = this.host.getSelectedShapePath();
      if (selectedShapePath && !this.host.hasExpandedSelectionInDocument()) {
        event.preventDefault();
        this.host.deleteSelectedShape();
        return;
      }

      const selectedChartPath = this.host.getSelectedChartPath();
      if (selectedChartPath && !this.host.hasExpandedSelectionInDocument()) {
        event.preventDefault();
        this.host.deleteSelectedChart();
        return;
      }

      const selectedTableIndex = this.host.getSelectedTableIndex();
      if (selectedTableIndex !== null && !this.host.hasExpandedSelectionInDocument()) {
        event.preventDefault();
        this.host.deleteSelectedTable();
        return;
      }

      // Multi-element block selection: delete all selected body elements.
      // The ContentEditableController handles cross-paragraph text selection
      // via beforeinput; this handler covers block-level drag selection only.
      const paragraphIndexes = this.host.getSelectedParagraphIndexes();
      if (paragraphIndexes.length > 1) {
        event.preventDefault();
        this.host.setSelectedParagraphIndexes(paragraphIndexes);
        this.host.deleteSelectedBodyElements();
        return;
      }

      // Single empty paragraph delete
      if (paragraphIndexes.length === 1) {
        const paragraph = activeSession.getModel().body[paragraphIndexes[0]];
        if (
          paragraph?.type === ElementType.Paragraph
          && this.host.isParagraphContentEmpty(paragraph as ParagraphElement)
        ) {
          event.preventDefault();
          this.host.setSelectedParagraphIndexes(paragraphIndexes);
          this.host.deleteSelectedParagraph();
        }
      }
    };

    const refreshFromSelection = (target?: HTMLElement): void => {
      this.host.captureSelectionState(renderedDocument, target);
      this.host.refreshSelectionUi(renderedDocument);
    };

    const onContextMenu = (event: MouseEvent): void => {
      const target = event.target;
      const targetElement = target instanceof Element ? target : null;
      // Resolve SVG child elements (e.g. inside non-rect shapes) to their containing HTMLElement.
      const htmlTarget: HTMLElement | null =
        target instanceof HTMLElement
          ? target
          : (target instanceof Element ? (target.closest<HTMLElement>('[data-doc-type]') ?? null) : null);
      if (!htmlTarget) {
        this.host.hideTableContextMenu();
        return;
      }
      // Rebind target so all downstream code uses the resolved HTMLElement.
      const target2 = htmlTarget;

      const tableCellHost = target2.closest<HTMLElement>('[data-doc-type="tableCell"]');
      const tableRowHost = target2.closest<HTMLElement>('[data-doc-type="tableRow"]');
      const tableHost = target2.closest<HTMLElement>('[data-doc-type="table"]');
      const imageHost = target2.closest<HTMLElement>('[data-doc-type="image"]');
      const shapeHost = target2.closest<HTMLElement>('[data-doc-type="shape"]');
      if (!tableCellHost && !tableRowHost && !tableHost && !imageHost && !shapeHost) {
        this.host.hideTableContextMenu();
        return;
      }

      event.preventDefault();
      if (imageHost?.dataset.docPath) {
        const imagePath = parseWordPath(imageHost.dataset.docPath);
        if (imagePath?.length === 2) {
          this.host.setSelectedPath(imagePath);
          this.host.setSelectedType(ElementType.Image);
          this.host.setSelectedParagraphIndexes([imagePath[0]]);
          this.host.setLastParagraphRangeSelection([imagePath[0]]);
          this.host.clearTableSelections();
        }
      }

      if (shapeHost?.dataset.docPath) {
        const shapePath = parseWordPath(shapeHost.dataset.docPath);
        if (shapePath?.length === 2) {
          this.host.setSelectedPath(shapePath);
          this.host.setSelectedType(ElementType.Shape);
          this.host.setSelectedParagraphIndexes([shapePath[0]]);
          this.host.setLastParagraphRangeSelection([shapePath[0]]);
          this.host.clearTableSelections();
        }
      }

      const clickedCellPath = tableCellHost?.dataset.docPath ? parseWordPath(tableCellHost.dataset.docPath) : null;
      const shouldKeepCellMultiSelection =
        !!clickedCellPath
        && clickedCellPath.length === 3
        && this.host.getSelectedTableCellPaths().length > 1
        && this.host.getSelectedTableCellPaths().some((path) => path.join('.') === clickedCellPath.join('.'));

      if (!shouldKeepCellMultiSelection) {
        this.host.captureTableSelectionFromPointer(target2, event.ctrlKey || event.metaKey, event.altKey, event.shiftKey);
      }

      this.host.refreshSelectionUi(renderedDocument);
      this.host.showTableContextMenu(event.clientX, event.clientY);
    };

    const onMouseDown = (event: MouseEvent): void => {
      if (!this.host.getEditMode() || !this.host.getActiveSession() || event.button !== 0) {
        return;
      }

      const target = event.target;
      if (target instanceof HTMLElement) {
        const tableCellHost = target.closest<HTMLElement>('[data-doc-type="tableCell"]');
        if (tableCellHost?.dataset.docPath) {
          const tableCellPath = parseWordPath(tableCellHost.dataset.docPath);
          if (tableCellPath && tableCellPath.length === 3) {
            tableDragAnchorPath = [tableCellPath[0], tableCellPath[1], tableCellPath[2]];
          }
        }
      }

      if (target instanceof HTMLElement && this.host.captureTableSelectionFromPointer(target, event.ctrlKey || event.metaKey, event.altKey, event.shiftKey)) {
        this.host.setParagraphDragSelectionStartIndex(null);
        this.host.setIsParagraphDragSelecting(false);
        this.host.hideTableContextMenu();
        this.host.refreshSelectionUi(renderedDocument);
        return;
      }

      // Resize/rotate handle clicks should not start drag selection — the
      // WordObjectSelector's own pointer handler manages those interactions.
      if (target instanceof HTMLElement && target.closest('[data-word-handle]')) {
        this.host.setParagraphDragSelectionStartIndex(null);
        this.host.setIsParagraphDragSelecting(false);
        return;
      }

      if (
        !(target instanceof HTMLElement)
        || target.closest('[data-doc-type="tableCell"]')
        || target.closest('[data-doc-type="run"]')
        || target.closest('[data-doc-type="hyperlink"]')
      ) {
        this.host.setParagraphDragSelectionStartIndex(null);
        this.host.setIsParagraphDragSelecting(false);
        return;
      }

      // Clicking on a non-text element (image, paragraph whitespace, shape, etc.) in edit mode:
      // initiate block-level drag selection so the user can select multiple elements.
      const startIndexes = this.host.resolveParagraphIndexFromTarget(renderedDocument, target);
      this.host.setParagraphDragSelectionStartIndex(startIndexes.length > 0 ? startIndexes[0] : null);
      this.host.setIsParagraphDragSelecting(false);
    };

    const onMouseMove = (event: MouseEvent): void => {
      if (
        tableDragAnchorPath
        && (event.buttons & 1) === 1
        && event.target instanceof HTMLElement
      ) {
        const tableCellHost = event.target.closest<HTMLElement>('[data-doc-type="tableCell"]');
        const tableCellPath = tableCellHost?.dataset.docPath ? parseWordPath(tableCellHost.dataset.docPath) : null;
        if (tableCellPath && tableCellPath.length === 3 && tableCellPath[0] === tableDragAnchorPath[0]) {
          this.host.selectTableCellRange(
            tableDragAnchorPath,
            [tableCellPath[0], tableCellPath[1], tableCellPath[2]],
            event.ctrlKey || event.metaKey,
          );
          this.host.refreshSelectionUi(renderedDocument);
          return;
        }
      }

      const startIndex = this.host.getParagraphDragSelectionStartIndex();
      if (!this.host.getEditMode() || !this.host.getActiveSession() || startIndex === null) {
        return;
      }

      if ((event.buttons & 1) !== 1) {
        return;
      }

      const target = event.target;
      if (
        !(target instanceof HTMLElement)
        || target.closest('[data-doc-type="tableCell"]')
        || target.closest('[data-doc-type="run"]')
        || target.closest('[data-doc-type="hyperlink"]')
      ) {
        return;
      }

      const endIndexes = this.host.resolveParagraphIndexFromTarget(renderedDocument, target);
      if (endIndexes.length === 0) {
        return;
      }

      const nextRange = this.host.createParagraphRangeSelection(startIndex, endIndexes[0]);
      if (nextRange.length <= 1) {
        return;
      }

      this.host.setSelectedParagraphIndexes(nextRange);
      this.host.setLastParagraphRangeSelection([...nextRange]);
      this.host.setSelectedPath([endIndexes[0]]);
      this.host.setSelectedType(ElementType.Paragraph);
      this.host.setLastSelectedRunPaths([]);
      this.host.setIsParagraphDragSelecting(true);
      this.host.refreshSelectionUi(renderedDocument);
    };

    const onMouseUp = (event: MouseEvent): void => {
      tableDragAnchorPath = null;
      const wasParagraphDragSelection = this.host.getIsParagraphDragSelecting();
      this.host.setParagraphDragSelectionStartIndex(null);
      this.host.setIsParagraphDragSelecting(false);
      if (wasParagraphDragSelection) {
        this.host.refreshSelectionUi(renderedDocument);
        return;
      }

      const target = event.target;
      const targetElement = target instanceof Element ? target : null;
      // SVGElement children inside a shape (circle, path, polygon, etc.) are not
      // HTMLElements, but closest() works on all Elements — resolve the shape host first.
      if (target instanceof Element && !(target instanceof HTMLElement)) {
        const svgShapeHost = target.closest<HTMLElement>('[data-doc-type="shape"]');
        if (svgShapeHost?.dataset.docPath) {
          const shapePath = parseWordPath(svgShapeHost.dataset.docPath);
          if (shapePath?.length === 2) {
            this.host.setSelectedPath(shapePath);
            this.host.setSelectedType(ElementType.Shape);
            this.host.setSelectedParagraphIndexes([shapePath[0]]);
            this.host.setLastParagraphRangeSelection([shapePath[0]]);
            this.host.clearTableSelections();
            this.host.refreshSelectionUi(renderedDocument);
            return;
          }
        }
        refreshFromSelection();
        return;
      }

      // If a resize/rotate handle was clicked, find the real underlying element by
      // temporarily disabling pointer-events on all handles and using elementFromPoint.
      // This prevents handles extending beyond element bounds from blocking adjacent
      // element selection.
      const handleEl = targetElement?.closest<HTMLElement>('[data-word-handle]');
      if (handleEl) {
        const allHandles = Array.from(document.querySelectorAll<HTMLElement>('[data-word-handle]'));
        allHandles.forEach((h) => { h.style.pointerEvents = 'none'; });
        const elementBelow = document.elementFromPoint(event.clientX, event.clientY);
        allHandles.forEach((h) => { h.style.pointerEvents = ''; });
        if (elementBelow instanceof HTMLElement && renderedDocument.contains(elementBelow)) {
          refreshFromSelection(elementBelow);
        }
        return;
      }

      // Explicit image click handling (parallel to shape handling below).
      const imageHost = targetElement?.closest<HTMLElement>('[data-doc-type="image"]');
      if (imageHost?.dataset.docPath) {
        const imagePath = parseWordPath(imageHost.dataset.docPath);
        if (imagePath?.length === 2) {
          this.host.setSelectedPath(imagePath);
          this.host.setSelectedType(ElementType.Image);
          this.host.setSelectedParagraphIndexes([imagePath[0]]);
          this.host.setLastParagraphRangeSelection([imagePath[0]]);
          this.host.clearTableSelections();
          this.host.refreshSelectionUi(renderedDocument);
          return;
        }
      }

      const shapeHost = targetElement?.closest<HTMLElement>('[data-doc-type="shape"]');
      if (shapeHost?.dataset.docPath) {
        const shapePath = parseWordPath(shapeHost.dataset.docPath);
        if (shapePath?.length === 2) {
          this.host.setSelectedPath(shapePath);
          this.host.setSelectedType(ElementType.Shape);
          this.host.setSelectedParagraphIndexes([shapePath[0]]);
          this.host.setLastParagraphRangeSelection([shapePath[0]]);
          this.host.clearTableSelections();
          this.host.refreshSelectionUi(renderedDocument);
          return;
        }
      }

      // In edit mode, if the user clicked in paragraph whitespace (outside a run),
      // redirect the cursor to the nearest text position so typing starts immediately.
      if (this.host.getEditMode() && event.button === 0) {
        const insideRun = targetElement?.closest('[data-doc-type="run"]');
        const insideTableCell = targetElement?.closest('[data-doc-type="tableCell"]');
        const paragraphHost = !insideRun && !insideTableCell
          ? targetElement?.closest<HTMLElement>('[data-doc-type="paragraph"]') ?? null
          : null;

        if (paragraphHost) {
          const range = document.caretRangeFromPoint
            ? document.caretRangeFromPoint(event.clientX, event.clientY)
            : null;

          const rangeInsideRun = range?.startContainer
            ? (range.startContainer instanceof HTMLElement
              ? range.startContainer
              : range.startContainer.parentElement
            )?.closest('[data-doc-type="run"]')
            : null;

          if (range && rangeInsideRun) {
            const sel = window.getSelection();
            if (sel) {
              sel.removeAllRanges();
              sel.addRange(range);
            }
          } else {
            // Fall back: place cursor at the end of the last run in this paragraph
            const runs = paragraphHost.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
            const lastRun = runs[runs.length - 1];
            if (lastRun) {
              lastRun.focus();
              const sel = window.getSelection();
              if (sel) {
                const r = document.createRange();
                r.selectNodeContents(lastRun);
                r.collapse(false);
                sel.removeAllRanges();
                sel.addRange(r);
              }
            }
          }
          refreshFromSelection(targetElement instanceof HTMLElement ? targetElement : undefined);
          return;
        }
      }

      refreshFromSelection(targetElement instanceof HTMLElement ? targetElement : undefined);
    };

    const onKeyUp = (event: KeyboardEvent): void => {
      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        refreshFromSelection();
        return;
      }

      refreshFromSelection(target);
    };

    const onKeyDown = (event: KeyboardEvent): void => {
      if (!this.host.getEditMode() || !this.host.getActiveSession()) {
        return;
      }

      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        return;
      }

      const selectionTarget = this.host.resolveSelectionTarget(renderedDocument, target);
      if (!selectionTarget) {
        return;
      }

      if (selectionTarget.closest('[data-doc-type="tableCell"]')) {
        return;
      }

      const nextPath = parseWordPath(selectionTarget.dataset.docPath);
      const nextType = selectionTarget.dataset.docType ?? null;
      if (!nextPath || !nextType) {
        return;
      }

      this.host.setSelectedPath(nextPath);
      this.host.setSelectedType(nextType);
      const selectedParagraphIndexes = this.host.resolveSelectedParagraphIndexes(renderedDocument, target);
      this.host.setSelectedParagraphIndexes(selectedParagraphIndexes);
      if (selectedParagraphIndexes.length <= 1) {
        this.host.setLastParagraphRangeSelection([...selectedParagraphIndexes]);
      }

      // Enter is now handled by ContentEditableController via beforeinput
    };

    // The onBeforeInput for delete operations is now handled by ContentEditableController.
    // This handler is kept as a no-op placeholder for any future table-cell-specific interceptions.
    const onBeforeInput = (_event: InputEvent): void => {
      // ContentEditableController handles all beforeinput events on page bodies
    };

    const onBlur = (event: FocusEvent): void => {
      if (!this.host.getEditMode() || !this.host.getActiveSession()) {
        return;
      }

      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        return;
      }

      if (!document.body.contains(target)) {
        return;
      }

      const path = parseWordPath(target.dataset.docPath);
      const type = target.dataset.docType;
      if (!path || !type) {
        return;
      }

      // Run text commit is now handled by DocumentMutationSync (Phase 2).
      // Only table cell blur still commits directly since table cells
      // remain individually contenteditable.
      if (type === ElementType.TableCell) {
        const text = target.innerText.trim();
        this.host.executeCommand({ type: 'updateTableCellText', path, text });
      }
    };

    const onDragStart = (event: DragEvent): void => {
      if (!this.host.getEditMode()) {
        return;
      }

      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        return;
      }

      const imageHost = target.closest<HTMLElement>('[data-doc-type="image"]');
      const imagePath = imageHost?.dataset.docPath ? parseWordPath(imageHost.dataset.docPath) : null;
      if (!imagePath || imagePath.length !== 2) {
        const chartHost = target.closest<HTMLElement>('[data-doc-type="chart"]');
        const chartPath = chartHost?.dataset.docPath ? parseWordPath(chartHost.dataset.docPath) : null;
        if (!chartPath || chartPath.length !== 2) {
          return;
        }

        this.host.setDraggedChartPath([chartPath[0], chartPath[1]]);
        this.host.setDraggedImagePath(null);
        if (event.dataTransfer) {
          event.dataTransfer.effectAllowed = 'move';
          event.dataTransfer.setData('text/plain', chartPath.join('.'));
        }
        return;
      }

      this.host.setDraggedImagePath([imagePath[0], imagePath[1]]);
      this.host.setDraggedChartPath(null);
      if (event.dataTransfer) {
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('text/plain', imagePath.join('.'));
      }
    };

    const onDragOver = (event: DragEvent): void => {
      if (!this.host.getEditMode() || (!this.host.getDraggedImagePath() && !this.host.getDraggedChartPath())) {
        return;
      }

      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        return;
      }

      const dropHost = target.closest<HTMLElement>('[data-doc-type="run"], [data-doc-type="paragraph"], [data-doc-type="image"], [data-doc-type="chart"]');
      if (!dropHost) {
        return;
      }

      event.preventDefault();
      if (event.dataTransfer) {
        event.dataTransfer.dropEffect = 'move';
      }
    };

    const onDrop = (event: DragEvent): void => {
      const activeSession = this.host.getActiveSession();
      const draggedImagePath = this.host.getDraggedImagePath();
      const draggedChartPath = this.host.getDraggedChartPath();
      if (!this.host.getEditMode() || !activeSession || (!draggedImagePath && !draggedChartPath)) {
        return;
      }

      const target = event.target;
      if (!(target instanceof HTMLElement)) {
        this.host.setDraggedImagePath(null);
        this.host.setDraggedChartPath(null);
        return;
      }

      const dropHost = target.closest<HTMLElement>('[data-doc-type="run"], [data-doc-type="paragraph"], [data-doc-type="image"], [data-doc-type="chart"]');
      if (!dropHost) {
        this.host.setDraggedImagePath(null);
        this.host.setDraggedChartPath(null);
        return;
      }

      const dropPath = dropHost.dataset.docPath ? parseWordPath(dropHost.dataset.docPath) : null;
      const dropType = dropHost.dataset.docType;
      if (!dropPath || dropPath.length < 1 || !dropType) {
        this.host.setDraggedImagePath(null);
        this.host.setDraggedChartPath(null);
        return;
      }

      let targetPath: [number, number] | null = null;
      if ((dropType === ElementType.Run || dropType === ElementType.Image || dropType === ElementType.Chart) && dropPath.length >= 2) {
        targetPath = [dropPath[0], dropPath[1] + 1];
      } else if (dropType === ElementType.Paragraph && dropPath.length >= 1) {
        const paragraph = activeSession.getModel().body[dropPath[0]];
        if (paragraph && paragraph.type === ElementType.Paragraph) {
          targetPath = [dropPath[0], paragraph.children.length];
        }
      }

      if (!targetPath) {
        this.host.setDraggedImagePath(null);
        this.host.setDraggedChartPath(null);
        return;
      }

      event.preventDefault();
      const fromPath = draggedImagePath ?? draggedChartPath;
      this.host.setDraggedImagePath(null);
      this.host.setDraggedChartPath(null);
      if (!fromPath) {
        return;
      }

      if (draggedImagePath) {
        this.host.executeCommand({
          type: 'moveImage',
          fromPath,
          toPath: targetPath,
        });
        this.host.setSelectedType(ElementType.Image);
      } else {
        this.host.executeCommand({
          type: 'moveChart',
          fromPath,
          toPath: targetPath,
        });
        this.host.setSelectedType(ElementType.Chart);
      }
      this.host.setSelectedPath(targetPath);
    };

    const onDragEnd = (): void => {
      this.host.setDraggedImagePath(null);
      this.host.setDraggedChartPath(null);
    };

    const onLinkClick = (event: MouseEvent): void => {
      const anchor = (event.target as HTMLElement)?.closest<HTMLAnchorElement>('a[href]');
      if (!anchor) return;

      const href = anchor.getAttribute('href') ?? '';

      // Anchor links (TOC, internal bookmarks): scroll to target instead of browser navigation
      if (href.startsWith('#')) {
        event.preventDefault();
        const targetId = decodeURIComponent(href.slice(1));
        // Search by id or data-bookmark-aliases within the rendered document
        const escaped = CSS.escape(targetId);
        const target: Element | null =
          renderedDocument.querySelector(`#${escaped}`)
          ?? Array.from(renderedDocument.querySelectorAll('[data-bookmark-aliases]')).find(
              (el) => (el as HTMLElement).dataset.bookmarkAliases?.split(' ').includes(targetId)
            ) ?? null;
        if (target) {
          target.scrollIntoView({ behavior: 'smooth', block: 'start' });
        }
        return;
      }

      // External links: only open when Ctrl/Meta is held
      event.preventDefault();
      if ((event.ctrlKey || event.metaKey) && href) {
        window.open(href, '_blank', 'noopener,noreferrer');
      }
    };

    document.addEventListener('selectionchange', onSelectionChange);
    document.addEventListener('keydown', onDocumentKeyDown, true);
    renderedDocument.addEventListener('contextmenu', onContextMenu);
    renderedDocument.addEventListener('mousedown', onMouseDown);
    renderedDocument.addEventListener('mousemove', onMouseMove);
    renderedDocument.addEventListener('mouseup', onMouseUp);
    renderedDocument.addEventListener('keyup', onKeyUp);
    renderedDocument.addEventListener('keydown', onKeyDown, true);
    renderedDocument.addEventListener('beforeinput', onBeforeInput as EventListener, true);
    renderedDocument.addEventListener('blur', onBlur as EventListener, true);
    renderedDocument.addEventListener('dragstart', onDragStart as EventListener);
    renderedDocument.addEventListener('dragover', onDragOver as EventListener);
    renderedDocument.addEventListener('drop', onDrop as EventListener);
    renderedDocument.addEventListener('dragend', onDragEnd);
    renderedDocument.addEventListener('click', onLinkClick);

    return () => {
      document.removeEventListener('selectionchange', onSelectionChange);
      document.removeEventListener('keydown', onDocumentKeyDown, true);
      renderedDocument.removeEventListener('contextmenu', onContextMenu);
      renderedDocument.removeEventListener('mousedown', onMouseDown);
      renderedDocument.removeEventListener('mousemove', onMouseMove);
      renderedDocument.removeEventListener('mouseup', onMouseUp);
      renderedDocument.removeEventListener('keyup', onKeyUp);
      renderedDocument.removeEventListener('keydown', onKeyDown, true);
      renderedDocument.removeEventListener('beforeinput', onBeforeInput as EventListener, true);
      renderedDocument.removeEventListener('blur', onBlur as EventListener, true);
      renderedDocument.removeEventListener('dragstart', onDragStart as EventListener);
      renderedDocument.removeEventListener('dragover', onDragOver as EventListener);
      renderedDocument.removeEventListener('drop', onDrop as EventListener);
      renderedDocument.removeEventListener('dragend', onDragEnd);
      renderedDocument.removeEventListener('click', onLinkClick);
    };
  }
}
