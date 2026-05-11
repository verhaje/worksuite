import { ElementType, IDocumentEditSession } from '../interfaces';
import { ParagraphElement } from '../models';
import { parseWordPath } from '../app/WordPathUtils';

export interface WordSelectionControllerHost {
  getRootElement(): HTMLElement;
  getActiveSession(): IDocumentEditSession | null;
  setSelectedPath(path: number[] | null): void;
  setSelectedType(type: string | null): void;
  setSelectedParagraphIndexes(indexes: number[]): void;
  setLastParagraphRangeSelection(indexes: number[]): void;
  setLastSelectedRunPaths(paths: number[][]): void;
  clearTableSelections(): void;
}

export class WordSelectionController {
  constructor(private readonly host: WordSelectionControllerHost) {}

  hasExpandedSelectionInDocument(): boolean {
    const renderedDocument = this.host.getRootElement().querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) {
      return false;
    }

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || selection.isCollapsed) {
      return false;
    }

    const anchorElement = selection.anchorNode instanceof HTMLElement
      ? selection.anchorNode
      : selection.anchorNode?.parentElement ?? null;
    const focusElement = selection.focusNode instanceof HTMLElement
      ? selection.focusNode
      : selection.focusNode?.parentElement ?? null;

    return Boolean(
      (anchorElement && renderedDocument.contains(anchorElement))
      || (focusElement && renderedDocument.contains(focusElement)),
    );
  }

  getParagraphIndexesFromLiveSelection(): number[] {
    const activeSession = this.host.getActiveSession();
    if (!activeSession) {
      return [];
    }

    const renderedDocument = this.host.getRootElement().querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) {
      return [];
    }

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) {
      return [];
    }

    const rangeIndexes = this.resolveParagraphIndexesFromSelectionRange(selection, renderedDocument);
    if (rangeIndexes.length > 0) {
      return rangeIndexes;
    }

    const anchorIndex = this.resolveParagraphIndexFromNode(selection.anchorNode, renderedDocument);
    const focusIndex = this.resolveParagraphIndexFromNode(selection.focusNode, renderedDocument);
    if (anchorIndex === null && focusIndex === null) {
      return [];
    }

    const start = Math.min(anchorIndex ?? focusIndex ?? -1, focusIndex ?? anchorIndex ?? -1);
    const end = Math.max(anchorIndex ?? focusIndex ?? -1, focusIndex ?? anchorIndex ?? -1);
    const indexes: number[] = [];
    for (let index = start; index <= end; index++) {
      const bodyElement = activeSession.getModel().body[index];
      if (bodyElement?.type === ElementType.Paragraph) {
        indexes.push(index);
      }
    }

    return indexes;
  }

  getParagraphIndexesFromHighlight(): number[] {
    const activeSession = this.host.getActiveSession();
    if (!activeSession) {
      return [];
    }

    const renderedDocument = this.host.getRootElement().querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) {
      return [];
    }

    const highlighted = renderedDocument.querySelectorAll<HTMLElement>('.docx-selected-node[data-doc-type="paragraph"]');
    const indexes: number[] = [];
    highlighted.forEach((node) => {
      const path = parseWordPath(node.dataset.docPath);
      if (!path || path.length !== 1) {
        return;
      }

      const bodyElement = activeSession.getModel().body[path[0]];
      if (bodyElement?.type === ElementType.Paragraph) {
        indexes.push(path[0]);
      }
    });

    return Array.from(new Set(indexes)).sort((a, b) => a - b);
  }

  captureSelectionState(renderedDocument: HTMLElement, target?: HTMLElement): void {
    const editableElement = target ? this.resolveSelectionTarget(renderedDocument, target) : this.resolveSelectionTarget(renderedDocument, null);
    const nextParagraphIndexes = this.resolveSelectedParagraphIndexes(renderedDocument, target ?? editableElement ?? undefined);
    const selection = window.getSelection();

    const highlightIndexes = this.getParagraphIndexesFromHighlight();
    if (nextParagraphIndexes.length > 0) {
      this.host.setSelectedParagraphIndexes(nextParagraphIndexes);
    } else if (highlightIndexes.length > 0) {
      this.host.setSelectedParagraphIndexes(highlightIndexes);
    } else {
      this.host.setSelectedParagraphIndexes([]);
    }

    const selectedParagraphIndexes = nextParagraphIndexes.length > 0
      ? nextParagraphIndexes
      : (highlightIndexes.length > 0 ? highlightIndexes : []);

    if (selectedParagraphIndexes.length > 1) {
      this.host.setLastParagraphRangeSelection([...selectedParagraphIndexes]);
    } else if (selectedParagraphIndexes.length === 1 && this.hasExpandedSelectionInDocument()) {
      this.host.setLastParagraphRangeSelection([...selectedParagraphIndexes]);
    } else if (selectedParagraphIndexes.length === 1) {
      this.host.setLastParagraphRangeSelection([...selectedParagraphIndexes]);
    }

    if (!editableElement) {
      if (selectedParagraphIndexes.length === 0) {
        this.host.setSelectedPath(null);
        this.host.setSelectedType(null);
        this.host.setSelectedParagraphIndexes([]);
        this.host.setLastSelectedRunPaths([]);
      }
      return;
    }

    if (!selection || selection.rangeCount === 0 || selection.isCollapsed) {
      this.host.setLastSelectedRunPaths([]);
    }

    const hyperlinkTarget = target?.closest<HTMLElement>('[data-doc-type="hyperlink"]');
    if (hyperlinkTarget?.dataset.docPath && hyperlinkTarget === editableElement) {
      this.host.setSelectedPath(parseWordPath(hyperlinkTarget.dataset.docPath));
      this.host.setSelectedType(hyperlinkTarget.dataset.docType ?? null);
      this.host.clearTableSelections();
      return;
    }

    this.host.setSelectedPath(parseWordPath(editableElement.dataset.docPath));
    const selectedType = editableElement.dataset.docType ?? null;
    this.host.setSelectedType(selectedType);
    if (
      selectedType !== ElementType.Table
      && selectedType !== ElementType.TableRow
      && selectedType !== ElementType.TableCell
    ) {
      this.host.clearTableSelections();
    }
  }

  resolveSelectionTarget(renderedDocument: HTMLElement, target: HTMLElement | null): HTMLElement | null {
    if (target) {
      const targetedElement = target.closest<HTMLElement>('[data-doc-path]');
      if (targetedElement && renderedDocument.contains(targetedElement)) {
        return targetedElement;
      }
    }

    const selection = window.getSelection();
    const anchorNode = selection?.anchorNode ?? null;
    const anchorElement = anchorNode instanceof HTMLElement ? anchorNode : anchorNode?.parentElement ?? null;
    const anchoredTarget = anchorElement?.closest<HTMLElement>('[data-doc-path]') ?? null;
    if (anchoredTarget && renderedDocument.contains(anchoredTarget)) {
      return anchoredTarget;
    }

    return null;
  }

  resolveSelectedParagraphIndexes(renderedDocument: HTMLElement, target?: HTMLElement): number[] {
    const activeSession = this.host.getActiveSession();
    if (!activeSession) {
      return [];
    }

    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) {
      return this.resolveParagraphIndexFromTarget(renderedDocument, target);
    }

    const rangeIndexes = this.resolveParagraphIndexesFromSelectionRange(selection, renderedDocument);
    if (rangeIndexes.length > 0) {
      return rangeIndexes;
    }

    const anchorIndex = this.resolveParagraphIndexFromNode(selection.anchorNode, renderedDocument);
    const focusIndex = this.resolveParagraphIndexFromNode(selection.focusNode, renderedDocument);
    if (anchorIndex === null && focusIndex === null) {
      return this.resolveParagraphIndexFromTarget(renderedDocument, target);
    }

    const start = Math.min(anchorIndex ?? focusIndex ?? -1, focusIndex ?? anchorIndex ?? -1);
    const end = Math.max(anchorIndex ?? focusIndex ?? -1, focusIndex ?? anchorIndex ?? -1);
    const indexes: number[] = [];
    for (let index = start; index <= end; index++) {
      const bodyElement = activeSession.getModel().body[index];
      if (bodyElement?.type === ElementType.Paragraph) {
        indexes.push(index);
      }
    }

    return indexes;
  }

  resolveParagraphIndexesFromSelectionRange(selection: Selection, renderedDocument: HTMLElement): number[] {
    const activeSession = this.host.getActiveSession();
    if (!activeSession || selection.rangeCount === 0) {
      return [];
    }

    const range = selection.getRangeAt(0);
    const paragraphNodes = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="paragraph"]');
    const indexes: number[] = [];

    paragraphNodes.forEach((paragraphNode) => {
      const path = parseWordPath(paragraphNode.dataset.docPath);
      if (!path || path.length !== 1) {
        return;
      }

      const bodyElement = activeSession.getModel().body[path[0]];
      if (bodyElement?.type !== ElementType.Paragraph) {
        return;
      }

      if (range.intersectsNode(paragraphNode)) {
        indexes.push(path[0]);
      }
    });

    return Array.from(new Set(indexes)).sort((a, b) => a - b);
  }

  resolveParagraphIndexFromTarget(renderedDocument: HTMLElement, target?: HTMLElement): number[] {
    const activeSession = this.host.getActiveSession();
    if (!activeSession || !target) {
      return [];
    }

    const element = this.resolveSelectionTarget(renderedDocument, target);
    if (!element) {
      return [];
    }

    const path = parseWordPath(element.dataset.docPath);
    if (!path || path.length === 0) {
      return [];
    }

    const bodyElement = activeSession.getModel().body[path[0]];
    // Return the body-level index for any body element type (paragraph, table, etc.)
    // so that drag selection can start from any block-level element.
    return bodyElement ? [path[0]] : [];
  }

  resolveParagraphIndexFromNode(node: Node | null, renderedDocument: HTMLElement): number | null {
    const activeSession = this.host.getActiveSession();
    if (!activeSession || !node) {
      return null;
    }

    const element = node instanceof HTMLElement ? node : node.parentElement;
    const pathHost = element?.closest<HTMLElement>('[data-doc-path]') ?? null;
    if (!pathHost || !renderedDocument.contains(pathHost)) {
      return null;
    }

    const path = parseWordPath(pathHost.dataset.docPath);
    if (!path || path.length === 0) {
      return null;
    }

    const bodyElement = activeSession.getModel().body[path[0]];
    return bodyElement?.type === ElementType.Paragraph ? path[0] : null;
  }
}
