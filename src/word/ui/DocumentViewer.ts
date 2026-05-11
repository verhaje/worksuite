import { HeaderStyleLevel, ParagraphAlignment, ParagraphListType } from '../interfaces';
import type { INamedStyle } from '../interfaces/INamedStyle';
import { Toolbar } from '@/shared/ui/Toolbar';
import {
  buildWordRibbonTabs,
  DEFAULT_WORD_CONTEXT,
  type IWordToolbarActions,
  type WordToolbarContext,
} from './WordToolbarSections';
import { VirtualPageManager } from './VirtualPageManager';

export interface IDocumentViewerActions extends IWordToolbarActions {
  onNewFile: () => void;
  onSave: () => void;
  onToggleEditMode: () => void;
  onUndo: () => void;
  onRedo: () => void;
}

// Re-exported so WordApp can import from here without changing its import path.
export interface IToolbarSelectionState {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  subscript: boolean;
  superscript: boolean;
  hasShapeSelected?: boolean;
  shapeFillColor?: string;
  shapeStrokeColor?: string;
  shapeStrokeStyle?: 'none' | 'solid' | 'dash' | 'dot';
  fontFamily: string;
  fontSize: string;
  color: string;
  highlightColor: string;
  headerLevel: HeaderStyleLevel | '';
  alignment: ParagraphAlignment | '';
  listType: ParagraphListType | '';
  /** Named styles from the document, for the style picker. */
  namedStyles?: INamedStyle[];
  /** w:styleId of the currently selected paragraph's named style. */
  currentStyleId?: string;
  /** Column count of the current section. */
  columnCount?: number;
  /** Column gap in pixels for the current section. */
  columnGapPx?: number;
  /** Whether to show a vertical separator line between columns. */
  columnSeparator?: boolean;
  /** Total word count in the document. */
  wordCount?: number;
  /** Total character count in the document. */
  characterCount?: number;
}

/**
 * Single Responsibility: manages the document viewing area.
 * The rich-text formatting toolbar is provided by the shared Toolbar component.
 */
export class DocumentViewer {
  private readonly container: HTMLElement;
  private readonly sharedToolbar: Toolbar;
  private readonly content: HTMLElement;
  private readonly statusBar: HTMLElement;
  private readonly statusText: HTMLElement;
  private virtualPageManager: VirtualPageManager | null = null;

  constructor(parentElement: HTMLElement, private readonly actions: IDocumentViewerActions) {
    this.container = document.createElement('div');
    this.container.className = 'document-viewer';
    this.container.style.display = 'none';
    this.container.style.height = '100%';
    this.container.style.minHeight = '0';

    const toolbarContainer = document.createElement('div');

    this.sharedToolbar = new Toolbar(toolbarContainer, buildWordRibbonTabs(actions), {
      showUndoRedo: true,
      onUndo: () => actions.onUndo(),
      onRedo: () => actions.onRedo(),
    });

    this.content = document.createElement('div');
    this.content.className = 'viewer-content';
    this.content.style.minHeight = '0';

    // Status bar at the bottom showing word count, character count, etc.
    this.statusBar = document.createElement('div');
    this.statusBar.className = 'document-status-bar';
    this.statusBar.style.cssText = `
      display: flex;
      align-items: center;
      padding: 4px 16px;
      background: #f3f4f6;
      border-top: 1px solid #e5e7eb;
      font-size: 12px;
      color: #6b7280;
      flex-shrink: 0;
    `;

    this.statusText = document.createElement('span');
    this.statusText.textContent = '0 words | 0 characters';
    this.statusBar.appendChild(this.statusText);

    this.container.appendChild(toolbarContainer);
    this.container.appendChild(this.content);
    this.container.appendChild(this.statusBar);
    parentElement.appendChild(this.container);
  }

  show(fileName: string, renderedDocument: HTMLElement): void {
    this.virtualPageManager?.dispose();
    this.virtualPageManager = null;
    this.content.innerHTML = '';
    this.content.appendChild(renderedDocument);
    this.container.style.display = 'flex';

    const pagesContainer = renderedDocument.classList.contains('docx-pages')
      ? renderedDocument
      : renderedDocument.querySelector<HTMLElement>('.docx-pages') ?? renderedDocument;
    const pageCount = pagesContainer.querySelectorAll('.docx-document').length;
    if (pageCount > VirtualPageManager.INITIAL_VISIBLE) {
      this.virtualPageManager = new VirtualPageManager(pagesContainer, this.content);
    }
  }

  hide(): void {
    this.virtualPageManager?.dispose();
    this.virtualPageManager = null;
    this.container.style.display = 'none';
    this.content.innerHTML = '';
  }

  setEditMode(enabled: boolean): void {
    this.sharedToolbar.setEditMode(enabled);
  }

  setUndoRedoState(canUndo: boolean, canRedo: boolean): void {
    this.sharedToolbar.setUndoRedoState(canUndo, canRedo);
  }

  /** Returns the viewer content element. Used by WordPrintSource to read rendered pages. */
  getContentElement(): HTMLElement {
    return this.content;
  }

  /** Removes global event listeners. Call from WordApp.unmount(). */
  dispose(): void {
    this.virtualPageManager?.dispose();
    this.virtualPageManager = null;
    this.sharedToolbar.dispose();
  }

  /** @deprecated Visibility is now driven by isInsideTable in syncSelectionState context. */
  setTableActionsVisible(_visible: boolean): void {
    // no-op — handled via refresh() context
  }

  syncSelectionState(
    state: IToolbarSelectionState | null,
    isInsideTable = false,
    tableMultiCellSelected = false,
    tableAnchorIsMerged = false,
    themeColors: Record<string, string> | null = null,
    windowsMlSupported = false,
    windowsMlHardwareAvailable = true,
    tableBorderColor = '#111827',
    tableBorderStyle: 'solid' | 'dashed' | 'dotted' | 'none' = 'solid',
  ): void {
    const s = state ?? {
      bold: false,
      italic: false,
      underline: false,
      strikethrough: false,
      subscript: false,
      superscript: false,
      fontFamily: 'Calibri',
      fontSize: '11pt',
      color: '#000000',
      highlightColor: '',
      headerLevel: 'normal' as HeaderStyleLevel,
      alignment: 'left' as ParagraphAlignment,
      listType: 'none' as ParagraphListType,
    };

    const ctx: WordToolbarContext = {
      ...DEFAULT_WORD_CONTEXT,
      bold: s.bold,
      italic: s.italic,
      underline: s.underline,
      strikethrough: s.strikethrough,
      subscript: s.subscript,
      superscript: s.superscript,
      hasShapeSelected: Boolean(s.hasShapeSelected),
      shapeFillColor: s.shapeFillColor ?? DEFAULT_WORD_CONTEXT.shapeFillColor,
      shapeStrokeColor: s.shapeStrokeColor ?? DEFAULT_WORD_CONTEXT.shapeStrokeColor,
      shapeStrokeStyle: s.shapeStrokeStyle ?? DEFAULT_WORD_CONTEXT.shapeStrokeStyle,
      fontFamily: s.fontFamily,
      fontSize: s.fontSize,
      color: s.color,
      highlightColor: s.highlightColor,
      headerLevel: s.headerLevel,
      alignment: s.alignment,
      listType: s.listType,
      isInsideTable,
      tableMultiCellSelected,
      tableAnchorIsMerged,
      tableBorderColor,
      tableBorderStyle,
      themeColors,
      namedStyles: s.namedStyles,
      currentStyleId: s.currentStyleId,
      columnCount: s.columnCount ?? 1,
      columnGapPx: s.columnGapPx,
      columnSeparator: s.columnSeparator,
      windowsMlSupported,
      windowsMlHardwareAvailable,
      wordCount: s.wordCount ?? 0,
      characterCount: s.characterCount ?? 0,
    };

    this.sharedToolbar.refresh(ctx);
    this.updateStatusBar(s.wordCount ?? 0, s.characterCount ?? 0);
  }

  private updateStatusBar(wordCount: number, characterCount: number): void {
    const wordStr = wordCount.toLocaleString();
    const charStr = characterCount.toLocaleString();
    this.statusText.textContent = `${wordStr} word${wordCount === 1 ? '' : 's'} | ${charStr} character${characterCount === 1 ? '' : 's'}`;
  }
}

