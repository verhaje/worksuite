import { DocumentService } from './services';
import {
  ElementType,
  HeaderStyleLevel,
  IDocumentElement,
  IDocumentEditSession,
  IEditCommand,
  IDocumentSaveOptions,
  InlineStyleCommand,
  IRunSelectionRange,
  ParagraphAlignment,
  ParagraphListType,
} from './interfaces';
import {
  DocumentModel,
  HyperlinkElement,
  ImageElement,
  ParagraphElement,
  RunElement,
  ShapeElement,
  TableCellElement,
  TableElement,
  TableRowElement,
  ChartElement,
} from './models';
import { StaticChartConfigDialog } from '@/shared/chart/StaticChartConfigDialog';
import { createDefaultStaticChart } from '@/shared/chart/staticChartUtils';
import { DocumentViewer, IToolbarSelectionState } from './ui/DocumentViewer';
import { WordObjectSelector } from './ui/WordObjectSelector';
import { WordPrintSource } from './ui/WordPrintSource';
import { WordTableContextMenuController as WordTableContextMenu } from './ui/WordTableContextMenu';
import { WordTableResizer } from './ui/WordTableResizer';
import { WordInteractionController, type WordInteractionControllerHost } from './ui/WordInteractionController';
import { WordSelectionController, type WordSelectionControllerHost } from './ui/WordSelectionController';
import { ContentEditableController, type ContentEditableControllerHost } from './ui/ContentEditableController';
import { DocumentMutationSync } from './services/DocumentMutationSync';
import { DocumentReconciler } from './services/DocumentReconciler';
import { TableSelectionController, type TableSelectionControllerHost } from '@/shared/ui/TableSelectionController';
import type { StatusOverlay } from '@/shared/ui/StatusOverlay';
import type { AppShellHooks } from '@/shared/ui/AppShell';
import { ShapePicker } from '@/shared/shapes/ShapePicker';
import { CastManager } from '@/shared/cast/CastManager';
import { WordCastSession } from './cast/WordCastSession';
import { PrintDialog } from '@/shared/ui/PrintDialog';
import { WordMediaService } from './app/WordMediaService';
import { parseWordPath } from './app/WordPathUtils';
import { saveFileWithPrompt } from '@/shared/app/FileSaveService';
import { ClipboardManager } from '@/shared/ClipboardManager';
import { TableEditor } from '@/shared/ui/table-editor/TableEditor';
import { TableToolbar } from '@/shared/ui/table-editor/TableToolbar';
import type { TableEditorData } from '@/shared/ui/table-editor/types';
import {
  tableElementToEditorData,
  editorDataToCellTextCommands,
  editorDataToDimensionCommands,
} from './ui/WordTableEditorBridge';
import { WordFindReplaceDialog, type WordFindReplaceMode } from './ui/WordFindReplaceDialog';
import { WordTableStylePicker } from './ui/WordTableStylePicker';
import { WordSpellingLanguageDialog } from './ui/WordSpellingLanguageDialog';
import { StyleEditorDialog } from './ui/StyleEditorDialog';
import { WordShapeSettingsDialog } from './ui/WordShapeSettingsDialog';
import { openDocumentPropertiesDialog } from './ui/DocumentPropertiesDialog';
import { ImageSettingsDialog, type ImageSettingsValues } from '@/shared/ui/ImageSettingsDialog';
import { HyperlinkDialog } from './ui/HyperlinkDialog';
import { WindowsMlTextDialog } from '@/shared/ui/WindowsMlTextDialog';
import { getWindowsMlHardwareAvailable } from '@/shared/app/WindowsMlUtils';
import {
  getFirstRun,
  getParagraphListType,
  inferHeaderLevel,
  isBoldStyleActive,
  isItalicStyleActive,
  isStrikethroughStyleActive,
  isSubscriptStyleActive,
  isSuperscriptStyleActive,
  isUnderlineStyleActive,
  mergeToolbarSelectionState,
  normalizeColor,
  normalizeFontFamily,
  normalizeFontSize,
  resolveInlineStyleProperties,
  resolveParagraphAlignment,
} from './app/WordStyleUtils';
import { countDocumentWords } from './app/WordCountUtils';

/**
 * Composition root for the UI layer.
 * Single Responsibility: wires up all UI components and the service.
 */
export class WordApp {
  private readonly documentViewer: DocumentViewer;
  private readonly statusOverlay: StatusOverlay;
  private activeSession: IDocumentEditSession | null = null;
  private activeFileName: string | null = null;
  private selectedPath: number[] | null = null;
  private selectedType: string | null = null;
  private selectedParagraphIndexes: number[] = [];
  private lastParagraphRangeSelection: number[] = [];
  private lastSelectedRunPaths: number[][] = [];
  private selectedTableCellPaths: [number, number, number][] = [];
  private selectedTableRowPaths: [number, number][] = [];
  private selectedTableColumnSelection: { tableIndex: number; columnIndexes: number[] } | null = null;
  private paragraphDragSelectionStartIndex: number | null = null;
  private isParagraphDragSelecting: boolean = false;
  private readonly tableContextMenu: WordTableContextMenu;
  private draggedImagePath: [number, number] | null = null;
  private draggedChartPath: [number, number] | null = null;
  private pendingFocusPath: number[] | null = null;
  private detachSelectionListener: (() => void) | null = null;
  private readonly debugMode: boolean;
  private editMode: boolean = false;
  private shellHooks: AppShellHooks | null = null;
  private castSession: WordCastSession | null = null;
  private readonly shapePicker = new ShapePicker();
  private readonly wordObjectSelector = new WordObjectSelector();
  private readonly mediaService = new WordMediaService();
  private readonly selectionController: WordSelectionController;
  private readonly tableSelectionController: TableSelectionController;
  private detachTableResizers: (() => void) | null = null;
  private activeWordTableEditor: TableEditor | null = null;
  private activeWordTableEditorHost: HTMLElement | null = null;
  private activeWordTableEditorIndex: number | null = null;
  private activeWordTableEditorData: TableEditorData | null = null;
  private activeWordTableToolbar: TableToolbar | null = null;
  private activeWordTableEditorCleanup: (() => void) | null = null;
  private readonly contentEditableController: ContentEditableController;
  private readonly mutationSync: DocumentMutationSync;
  private readonly reconciler = new DocumentReconciler();
  private lastRenderedModel: import('./interfaces').IDocumentModel | null = null;
  private lastRenderedEditMode: boolean = false;
  private findReplaceDialog: WordFindReplaceDialog | null = null;
  private readonly spellingDialog = new WordSpellingLanguageDialog();
  private readonly styleEditorDialog = new StyleEditorDialog();
  private readonly shapeSettingsDialog = new WordShapeSettingsDialog();
  private readonly imageSettingsDialog = new ImageSettingsDialog();
  private documentSaveOptions: IDocumentSaveOptions = { includeBasicDocumentProperties: false };
  private windowsMlHardwareAvailable = true;

  constructor(
    private readonly rootElement: HTMLElement,
    private readonly documentService: DocumentService,
    statusOverlay: StatusOverlay,
  ) {
    const searchParams = new URLSearchParams(window.location.search);
    this.debugMode = searchParams.get('debug') === '1' || searchParams.get('debug') === 'true';
    document.body.classList.toggle('debug-mode', this.debugMode);

    this.statusOverlay = statusOverlay;

    // Resolve Windows ML hardware availability once so the toolbar reflects the
    // correct enabled/disabled state when the first document is opened.
    void getWindowsMlHardwareAvailable().then((available) => {
      this.windowsMlHardwareAvailable = available;
    });

    this.tableContextMenu = new WordTableContextMenu(this.rootElement);
    this.selectionController = new WordSelectionController(this.createSelectionControllerHost());
    this.tableSelectionController = new TableSelectionController(this.createTableSelectionControllerHost());
    this.contentEditableController = new ContentEditableController(this.createContentEditableControllerHost());
    this.mutationSync = new DocumentMutationSync(this.createMutationSyncHost());

    // Ctrl+P — suppress browser print and open app print dialog
    document.addEventListener('keydown', (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'p') {
        e.preventDefault();
        this.openPrintDialog();
      }

      if ((e.ctrlKey || e.metaKey) && e.key === 'f') {
        e.preventDefault();
        this.handleOpenFindReplace('find');
      }

      if ((e.ctrlKey || e.metaKey) && e.key === 'h') {
        e.preventDefault();
        this.handleOpenFindReplace('replace');
      }

      if ((e.ctrlKey || e.metaKey) && e.key === 'c') {
        this.copySelectedElements();
      }

      if ((e.ctrlKey || e.metaKey) && e.key === 'v') {
        if (this.pasteElements()) {
          e.preventDefault();
        }
      }
    });

    this.documentViewer = new DocumentViewer(this.rootElement, {
      onNewFile: () => {},
      onSave: () => this.saveDocument(),
      onToggleEditMode: () => this.toggleEditMode(),
      onUndo: () => this.undo(),
      onRedo: () => this.redo(),
      onToggleStyle: (style) => this.toggleStyle(style),
      onFontFamilyChange: (fontFamily) => this.setRunFontFamily(fontFamily),
      onFontFamilyPreview: (fontFamily) => this.previewRunFontFamily(fontFamily),
      onFontSizeChange: (fontSize) => this.setRunFontSize(fontSize),
      onFontSizePreview: (fontSize) => this.previewRunFontSize(fontSize),
      onFontColorChange: (color) => this.setRunColor(color),
      onFontColorPreview: (color) => this.previewRunColor(color),
      onHighlightColorChange: (color) => this.setRunHighlightColor(color),
      onHighlightColorPreview: (color) => this.previewRunHighlightColor(color),
      onHeaderLevelChange: (level) => this.setHeaderStyle(level),
      onParagraphAlignmentChange: (alignment) => this.setParagraphAlignment(alignment),
      onParagraphListChange: (listType) => this.setParagraphList(listType),
      onIndentListLevel: () => this.adjustSelectedListLevel(1),
      onOutdentListLevel: () => this.adjustSelectedListLevel(-1),
      onInsertImage: () => {
        void this.insertImageAfterSelection();
      },
      onInsertPageNumber: () => {
        void this.insertPageNumberAfterSelection();
      },
      onInsertTableOfContents: () => {
        if (this.isReadOnly) return;
        void this.insertTableOfContents();
      },
      onInsertComment: () => {
        if (this.isReadOnly) return;
        void this.insertCommentAfterSelection();
      },
      onInsertShape: () => this.openShapePicker(),
      onInsertChart: () => this.insertChartAfterSelection(),
      onAddHyperlink: () => this.openHyperlinkDialogFromSelection(),
      onInsertTableRow: () => this.insertTableRowAfterSelection(),
      onDeleteTableRow: () => this.deleteSelectedTableRow(),
      onInsertTableCell: () => this.insertTableCellAfterSelection(),
      onDeleteTableCell: () => this.deleteSelectedTableCell(),
      onInsertTableWithSize: (rows, cols) => this.insertTableWithSize(rows, cols),
      onInsertCoverPage: () => this.insertCoverPage(),
      onMergeTableCells: () => this.mergeSelectedTableCells(),
      onUnmergeTableCell: () => this.unmergeSelectedTableCell(),
      onTableDesign: () => this.openTableDesignPicker(),
      onTableBorderColorChange: (color) => {
        this.activeWordTableEditor?.setSelectionBorderColor(color);
      },
      onTableBorderStyleChange: (style) => {
        this.activeWordTableEditor?.setSelectionBorderStyle(style);
      },
      onDeleteTable: () => this.deleteSelectedTable(),
      onShapeFillColorChange: (color) => this.setSelectedShapeFillColor(color),
      onShapeFillColorPreview: (color) => this.previewShapeFillColor(color),
      onShapeStrokeColorChange: (color) => this.setSelectedShapeStrokeColor(color),
      onShapeStrokeColorPreview: (color) => this.previewShapeStrokeColor(color),
      onShapeStrokeStyleChange: (style) => this.setSelectedShapeStrokeStyle(style),
      onClearRunPreview: () => this.clearRunPreview(),
      onOpenSpellingLanguageDialog: () => {
        void this.openSpellingLanguageDialog();
      },
      onApplyNamedStyle: (styleId) => this.applyNamedStyle(styleId),
      onOpenStyleEditor: () => this.openStyleEditor(),
      onSetSectionColumns: (count, gapPx, separator) => this.setSectionColumns(count, gapPx, separator),
      onOpenColumnProperties: () => { void this.openColumnPropertiesDialog(); },
      onInsertLineBreak: () => this.insertLineBreakAfterSelection(),
      onSaveDocument: () => { void this.saveDocument(); },
      onEditDocumentProperties: () => { void this.openDocumentPropertiesEditor(); },
      onWindowsMlSummary: () => {
        void this.openWindowsMlSummaryDialog();
      },
    });
  }

  private async openSpellingLanguageDialog(): Promise<void> {
    const api = window.electronAPI;
    const fallbackAvailable = ['en-US', 'en-GB', 'nl-NL'];
    const fallbackCurrent = [navigator.language || 'en-US'];

    const info = api
      ? await api.getSpellcheckLanguages().catch(() => ({ available: fallbackAvailable, current: fallbackCurrent }))
      : { available: fallbackAvailable, current: fallbackCurrent };

    const selected = await this.spellingDialog.open(info.available, info.current[0] ?? null);
    if (!selected) return;

    if (api) {
      await api.setSpellcheckLanguages([selected]).catch((error) => {
        console.error('Failed to set spellcheck language:', error);
      });
    }
  }

  private applyNamedStyle(styleId: string): void {
    if (!this.activeSession) return;
    this.flushActiveRunToSession();
    const indexes = this.getSelectedParagraphIndexes();
    if (indexes.length === 0) return;
    this.executeCommand({ type: 'applyNamedStyle', indexes, styleId });
  }

  private openStyleEditor(): void {
    if (!this.activeSession) return;
    const model = this.activeSession.getModel();
    const styles = model.namedStyles ? Array.from(model.namedStyles.values()) : [];
    this.styleEditorDialog.open(styles, {
      onUpdateStyle: (styleId, name) => {
        this.executeCommand({ type: 'updateNamedStyle', styleId, name });
      },
      onCreateStyle: (id, name, basedOn) => {
        this.executeCommand({ type: 'createNamedStyle', id, name, basedOn });
      },
    });
  }

  private setSectionColumns(count: number, gapPx?: number, separator?: boolean): void {
    if (!this.activeSession) return;
    const paragraphIndex = this.getSelectedParagraphIndexes()[0] ?? 0;
    this.executeCommand({ type: 'setSectionColumns', paragraphIndex, columnCount: count, columnGapPx: gapPx, columnSeparator: separator });
  }

  private async openColumnPropertiesDialog(): Promise<void> {
    if (!this.activeSession) return;

    const model = this.activeSession.getModel();
    const paragraphIndex = this.getSelectedParagraphIndexes()[0] ?? 0;
    const section = model.sections?.find(
      (s) => paragraphIndex >= s.startBodyIndex && paragraphIndex <= s.endBodyIndex,
    );
    const currentLayout = section?.layout ?? model.layout;

    const { openColumnPropertiesDialog } = await import('./ui/ColumnPropertiesDialog');
    const result = await openColumnPropertiesDialog({
      initialColumnCount: currentLayout?.columnCount ?? 1,
      initialColumnGapPx: currentLayout?.columnGapPx ?? 36,
      initialColumnSeparator: currentLayout?.columnSeparator ?? false,
    });

    if (!result) return;
    this.setSectionColumns(result.columnCount, result.columnGapPx, result.columnSeparator);
  }

  private async openDocumentPropertiesEditor(): Promise<void> {
    if (!this.activeSession) {
      return;
    }

    const result = await openDocumentPropertiesDialog({
      initialLayout: this.activeSession.getModel().layout,
      initialSaveOptions: this.documentSaveOptions,
      fallbackTitle: this.activeFileName ?? 'Untitled.docx',
    });

    if (!result) {
      return;
    }

    this.documentSaveOptions = result.saveOptions;
    this.applyDocumentLayout(result.layout);
  }

  private applyDocumentLayout(layout: import('./interfaces').IDocumentLayout): void {
    if (!this.activeSession) {
      return;
    }

    const currentModel = this.activeSession.getModel();
    const nextSections = currentModel.sections?.map((section) => ({
      ...section,
      layout: this.mergeDocumentLayout(section.layout, layout),
    }));

    const nextModel = new DocumentModel(
      currentModel.body,
      currentModel.headers,
      currentModel.footers,
      currentModel.hasFirstPageHeaderFooter,
      currentModel.hasEvenOddHeaderFooter,
      this.mergeDocumentLayout(currentModel.layout, layout),
      nextSections,
      currentModel.comments,
      currentModel.footnotes,
      currentModel.endnotes,
      currentModel.themeColorMap,
      currentModel.themeFontMap,
      currentModel.coverPageRanges,
      currentModel.attachedTemplate,
      currentModel.themeFormatScheme,
      currentModel.namedStyles,
      currentModel.isProtected ?? false,
    );

    this.activeSession = this.documentService.createEditSessionFromModel(nextModel);
    this.lastRenderedModel = null;
    this.renderActiveDocument();
  }

  private mergeDocumentLayout(
    currentLayout: import('./interfaces').IDocumentLayout | undefined,
    updatedLayout: import('./interfaces').IDocumentLayout,
  ): import('./interfaces').IDocumentLayout {
    return {
      ...updatedLayout,
      ...(currentLayout?.columnCount !== undefined ? { columnCount: currentLayout.columnCount } : {}),
      ...(currentLayout?.columnGapPx !== undefined ? { columnGapPx: currentLayout.columnGapPx } : {}),
      ...(currentLayout?.columnSeparator !== undefined ? { columnSeparator: currentLayout.columnSeparator } : {}),
      ...(currentLayout?.sectionType !== undefined ? { sectionType: currentLayout.sectionType } : {}),
    };
  }

  async mount(file: File): Promise<void> {
    this.clearActiveDocument();
    this.documentSaveOptions = { includeBasicDocumentProperties: false };
    this.activeSession = await this.documentService.createEditSession(file);
    this.activeFileName = this.documentService.getEditableFileName(file.name);
    this.selectedPath = null;
    this.selectedType = null;
    this.selectedParagraphIndexes = [];
    this.lastParagraphRangeSelection = [];
    this.lastSelectedRunPaths = [];
    this.pendingFocusPath = null;
    this.editMode = false;
    this.renderActiveDocument();
  }

  async mountNewDocument(): Promise<void> {
    this.clearActiveDocument();
    this.documentSaveOptions = { includeBasicDocumentProperties: false };
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Type here')]),
    ]);
    this.activeSession = this.documentService.createEditSessionFromModel(model);
    this.activeFileName = 'Untitled.docx';
    this.selectedPath = [0, 0];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [0];
    this.lastParagraphRangeSelection = [0];
    this.lastSelectedRunPaths = [[0, 0]];
    this.pendingFocusPath = [0, 0];
    this.editMode = true;
    this.renderActiveDocument();
  }

  unmount(): void {
    this.shellHooks = null;
    this.stopCastSession();
    this.clearActiveDocument();
    this.contentEditableController.detach();
    this.mutationSync.disconnect();
    this.tableContextMenu.dispose();
    this.documentViewer.dispose();
    this.findReplaceDialog?.close();
    this.findReplaceDialog = null;
    this.rootElement.innerHTML = '';
  }

  private async handleFile(file: File): Promise<void> {
    this.clearActiveDocument();
    this.documentSaveOptions = { includeBasicDocumentProperties: false };
    this.statusOverlay.showLoading('Parsing document...');

    try {
      this.activeSession = await this.documentService.createEditSession(file);
      this.activeFileName = this.documentService.getEditableFileName(file.name);
      this.selectedPath = null;
      this.selectedType = null;
      this.selectedParagraphIndexes = [];
      this.lastParagraphRangeSelection = [];
      this.lastSelectedRunPaths = [];
      this.pendingFocusPath = null;
      this.editMode = false;
      this.renderActiveDocument();
      this.statusOverlay.hide();
    } catch (error) {
      this.statusOverlay.hide();
      const message = error instanceof Error ? error.message : 'An unknown error occurred.';
      this.statusOverlay.showError(`Failed to open document: ${message}`);
      this.clearActiveDocument();
    }
  }

  private showUploader(): void {
    this.clearActiveDocument();
  }

  private async saveDocument(): Promise<void> {
    if (!this.activeSession || !this.activeFileName) {
      return;
    }

    this.statusOverlay.showLoading('Saving document...');

    try {
      const saveOptions = this.documentSaveOptions.includeBasicDocumentProperties
        ? this.documentSaveOptions
        : undefined;
      const savedFile = await this.documentService.saveDocument(this.activeSession, this.activeFileName, saveOptions);
      const savedName = await saveFileWithPrompt(savedFile, {
        defaultFileName: savedFile.name,
        title: 'Save Word Document',
        filters: [{ name: 'Word Document', extensions: ['docx'] }],
      });
      if (savedName) {
        this.activeFileName = savedName;
      }
      this.statusOverlay.hide();
    } catch (error) {
      this.statusOverlay.hide();
      const message = error instanceof Error ? error.message : 'An unknown error occurred.';
      this.statusOverlay.showError(`Failed to save document: ${message}`);
    }
  }

  private openWordShapeSettingsDialog(path: [number, number]): void {
    if (!this.activeSession) {
      return;
    }

    const shape = this.getElementAtPath(path);
    if (!shape || shape.type !== ElementType.Shape) {
      return;
    }

    const shapeElement = shape as ShapeElement;
    const width = Number.parseFloat(shapeElement.style.width ?? '') || 140;
    const height = Number.parseFloat(shapeElement.style.height ?? '') || 70;
    const fillColor = normalizeColor(shapeElement.style.backgroundColor ?? '#60a5fa') || '#60a5fa';
    const strokeColor = normalizeColor(shapeElement.style.borderColor ?? '#1e40af') || '#1e40af';
    const strokeStyle = shapeElement.style.borderDash === 'dash'
      ? 'dash'
      : shapeElement.style.borderDash === 'dot'
        ? 'dot'
        : shapeElement.style.borderStyle === 'none'
          ? 'none'
          : 'solid';

    this.shapeSettingsDialog.open({
      values: {
        width,
        height,
        rotation: shapeElement.rotation ?? 0,
        fillColor,
        strokeColor,
        strokeStyle,
      },
      onApply: (values) => {
        const commands: IEditCommand[] = [];
        if (Math.round(values.width) !== Math.round(width) || Math.round(values.height) !== Math.round(height)) {
          commands.push({
            type: 'resizeShape',
            path,
            widthPx: Math.max(8, Math.round(values.width)),
            heightPx: Math.max(8, Math.round(values.height)),
          });
        }
        if (Math.round(values.rotation) !== Math.round(shapeElement.rotation ?? 0)) {
          commands.push({
            type: 'rotateShape',
            path,
            degrees: values.rotation,
          });
        }

        commands.push({ type: 'setShapeFillColor', path, color: values.fillColor });
        commands.push({ type: 'setShapeStrokeColor', path, color: values.strokeColor });
        commands.push({ type: 'setShapeStrokeStyle', path, style: values.strokeStyle });

        this.executeCommands(commands);
      },
    });
  }

  private insertCoverPage(): void {
    if (!this.activeSession) {
      return;
    }

    const layoutInput = window.prompt('Cover layout? classic / minimal / sidebar', 'classic') ?? 'classic';
    const normalizedLayout = layoutInput.toLowerCase();
    const layout: 'classic' | 'minimal' | 'sidebar' =
      normalizedLayout === 'minimal' || normalizedLayout === 'sidebar'
        ? normalizedLayout
        : 'classic';

    const title = window.prompt('Cover title', 'Document Title') ?? 'Document Title';
    const subtitle = window.prompt('Cover subtitle', 'Subtitle') ?? 'Subtitle';
    const author = window.prompt('Cover author (optional)', '') ?? '';
    const dateText = window.prompt('Cover date (optional)', '') ?? '';

    this.activeSession.execute({
      type: 'insertCoverPage',
      index: 0,
      layout,
      title,
      subtitle,
      author,
      dateText,
    });

    this.selectedPath = [0, 0];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [0];
    this.lastParagraphRangeSelection = [0];
    this.lastSelectedRunPaths = [[0, 0]];
    this.pendingFocusPath = [0, 0];
    this.renderActiveDocument();
  }

  private toggleEditMode(): void {
    if (!this.activeSession) {
      return;
    }

    this.editMode = !this.editMode;
    this.shellHooks?.syncEditMode(this.editMode);
    this.renderActiveDocument();
  }

  private openPrintDialog(): void {
    if (!this.activeSession) return;
    const contentEl = this.documentViewer.getContentElement();
    const source = new WordPrintSource(contentEl);
    const dialog = new PrintDialog(source);
    dialog.open();
  }

  private handleOpenFindReplace(mode: WordFindReplaceMode): void {
    if (!this.activeSession) return;

    if (!this.findReplaceDialog) {
      this.findReplaceDialog = new WordFindReplaceDialog();
    }

    const self = this;

    this.findReplaceDialog.open(mode, {
      iterateRuns(cb) {
        const model = self.activeSession!.getModel();
        iterateBodyRuns(model.body, [], cb);
      },
      getRunText(path) {
        const el = self.getElementAtPath(path);
        return el?.type === ElementType.Run ? (el as RunElement).text : '';
      },
      onReplace(path, newText) {
        self.activeSession!.execute({ type: 'updateRunText', path, text: newText });
        self.renderActiveDocument();
        self.findReplaceDialog?.refreshHighlights();
      },
      onNavigate(path) {
        const container = self.rootElement.querySelector<HTMLElement>('.docx-pages');
        if (!container) return;
        const el = container.querySelector<HTMLElement>(`[data-doc-path="${path.join('.')}"]`);
        el?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      },
      isEditMode: () => self.editMode,
    }, self.rootElement.querySelector<HTMLElement>('.docx-pages') ?? self.rootElement);
  }

  private startPresent(): void {
    if (!this.activeSession) return;

    const contentEl = this.documentViewer.getContentElement();
    const pagesContainer =
      contentEl.querySelector<HTMLElement>('.docx-pages') ??
      (contentEl.firstElementChild as HTMLElement | null) ??
      contentEl;
    const pages = Array.from(pagesContainer.querySelectorAll<HTMLElement>('.docx-document'));
    if (pages.length === 0) return;

    const presentWindow = window.open('', '_blank', 'noopener,noreferrer');
    if (!presentWindow) return;

    const pageHtml = pages.map((p) => `<section class="present-page">${p.outerHTML}</section>`).join('');
    presentWindow.document.open();
    presentWindow.document.write(`<!doctype html>
<html>
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Present</title>
    <style>
      :root { color-scheme: light dark; }
      html, body { margin: 0; padding: 0; background: #0b1020; color: #e6edf7; font-family: Segoe UI, sans-serif; }
      .present-root { min-height: 100vh; display: flex; flex-direction: column; }
      .present-toolbar {
        position: sticky; top: 0; z-index: 3;
        display: flex; align-items: center; justify-content: space-between;
        padding: 10px 14px; background: rgba(11, 16, 32, 0.88); backdrop-filter: blur(4px);
        border-bottom: 1px solid rgba(255,255,255,0.12);
      }
      .present-toolbar button {
        border: 1px solid rgba(255,255,255,0.22);
        background: rgba(255,255,255,0.08);
        color: inherit;
        border-radius: 8px;
        padding: 6px 10px;
        cursor: pointer;
      }
      .present-pages { flex: 1; display: flex; align-items: flex-start; justify-content: center; padding: 24px; }
      .present-page { display: none; width: min(92vw, 1280px); }
      .present-page.active { display: block; }
      .present-page .docx-document { margin: 0 auto; }
    </style>
  </head>
  <body>
    <div class="present-root">
      <div class="present-toolbar">
        <button id="prev" type="button">Prev</button>
        <span id="counter">Page 1 / ${pages.length}</span>
        <button id="next" type="button">Next</button>
      </div>
      <div class="present-pages">${pageHtml}</div>
    </div>
    <script>
      (() => {
        const pages = Array.from(document.querySelectorAll('.present-page'));
        const prevBtn = document.getElementById('prev');
        const nextBtn = document.getElementById('next');
        const counter = document.getElementById('counter');
        let index = 0;
        const sync = () => {
          pages.forEach((p, i) => p.classList.toggle('active', i === index));
          if (counter) counter.textContent = 'Page ' + (index + 1) + ' / ' + pages.length;
          if (prevBtn) prevBtn.disabled = index === 0;
          if (nextBtn) nextBtn.disabled = index === pages.length - 1;
        };
        const move = (delta) => {
          index = Math.max(0, Math.min(pages.length - 1, index + delta));
          sync();
        };
        prevBtn?.addEventListener('click', () => move(-1));
        nextBtn?.addEventListener('click', () => move(1));
        document.addEventListener('keydown', (e) => {
          if (e.key === 'ArrowLeft' || e.key === 'PageUp') move(-1);
          if (e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') move(1);
        });
        sync();
      })();
    </script>
  </body>
</html>`);
    presentWindow.document.close();
  }

  private async startCast(): Promise<void> {
    if (!this.activeSession) return;

    const contentEl = this.documentViewer.getContentElement();
    const pagesContainer =
      contentEl.querySelector<HTMLElement>('.docx-pages') ??
      (contentEl.firstElementChild as HTMLElement | null) ??
      contentEl;
    const pages = Array.from(pagesContainer.querySelectorAll<HTMLElement>('.docx-document'));
    if (pages.length === 0) return;

    const manager = CastManager.getInstance();
    manager.initialize();

    if (!manager.isConnected) {
      try {
        await manager.requestSession();
      } catch (err) {
        console.warn('Cast session request failed or was cancelled:', err);
        return;
      }
    }

    this.stopCastSession();
    this.castSession = new WordCastSession(pages, this.rootElement);

    manager.onStateChange = (connected) => {
      if (!connected) this.stopCastSession();
    };

    this.castSession.start(manager.deviceName);
  }

  private stopCastSession(): void {
    this.castSession?.stop();
    this.castSession = null;
  }

  attachShell(hooks: AppShellHooks): void {
    this.shellHooks = hooks;
    hooks.register({
      hasEdit: true,
      hasSave: true,
      hasPrint: true,
      onEditToggle: () => this.toggleEditMode(),
      onSave: () => this.saveDocument(),
      onUndo: () => this.undo(),
      onRedo: () => this.redo(),
      onPrint: () => this.openPrintDialog(),
    });
    hooks.syncEditMode(this.editMode);
  }

  private undo(): void {
    if (!this.activeSession || !this.activeSession.canUndo()) {
      return;
    }

    this.activeSession.undo();
    this.renderActiveDocument();
  }

  private redo(): void {
    if (!this.activeSession || !this.activeSession.canRedo()) {
      return;
    }

    this.activeSession.redo();
    this.renderActiveDocument();
  }

  /**
   * Saves any typed-but-not-yet-committed text from the focused contenteditable run
   * directly into the session model WITHOUT triggering a re-render.
   * Must be called before style commands so the typed text is not lost.
   */
  private flushActiveRunToSession(): void {
    // Phase 2: Flush via the MutationObserver-based sync first
    this.mutationSync.flushPendingUpdates();

    if (!this.activeSession) return;

    // Fallback: also check the currently focused element directly
    const activeEl = document.activeElement;
    if (!(activeEl instanceof HTMLElement)) return;

    // In the new single-host model, the focused element is the page body,
    // so we need to find the run at the current caret position instead.
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0) return;

    const anchorEl = selection.anchorNode instanceof HTMLElement
      ? selection.anchorNode
      : selection.anchorNode?.parentElement ?? null;
    if (!anchorEl) return;

    const runEl = anchorEl.closest<HTMLElement>('[data-doc-type="run"]');
    if (!runEl) return;

    const path = parseWordPath(runEl.dataset.docPath);
    if (!path || path.length < 2) return;

    const text = runEl.textContent ?? '';
    const model = this.activeSession.getModel();
    const run = this.resolveRunAtPath(model, path);
    if (!run) return;
    if (run.text === text) return;

    // Apply silently into the session so the subsequent style command re-renders with correct text.
    this.activeSession.execute({ type: 'updateRunText', path, text });
  }

  private toggleStyle(style: InlineStyleCommand): void {
    if (!this.activeSession) {
      return;
    }

    this.flushActiveRunToSession();

    const ranges = this.getSelectedRunRangesFromTextSelection();
    if (ranges.length > 0) {
      const enabled = this.shouldEnableInlineStyle(style, ranges.map((r) => r.path));
      const commands = this.buildRangeAwareInlineStyleCommands(ranges, style, enabled);
      this.executeCommands(commands);
      return;
    }

    const selectedTableCellRuns = this.getPrimaryRunPathsForSelectedTableCells();
    if (selectedTableCellRuns.length > 1) {
      const enabled = this.shouldEnableInlineStyle(style, selectedTableCellRuns);
      this.executeCommands(selectedTableCellRuns.map((path) => ({
        type: 'toggleInlineStyle' as const,
        path,
        style,
        enabled,
      })));
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'toggleInlineStyle',
      path: runPath,
      style,
    });
  }

  private setRunFontFamily(fontFamily: string): void {
    if (!this.activeSession) {
      return;
    }

    this.flushActiveRunToSession();
    const ranges = this.getSelectedRunRangesFromTextSelection();
    if (ranges.length > 0) {
      const commands = this.buildRangeAwareStyleCommands(ranges, { fontFamily });
      this.executeCommands(commands);
      return;
    }

    const selectedTableCellRuns = this.getPrimaryRunPathsForSelectedTableCells();
    if (selectedTableCellRuns.length > 1) {
      this.executeCommands(selectedTableCellRuns.map((path) => ({
        type: 'setRunFontFamily' as const,
        path,
        fontFamily,
      })));
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'setRunFontFamily',
      path: runPath,
      fontFamily,
    });
  }

  private setRunFontSize(fontSize: string): void {
    if (!this.activeSession) {
      return;
    }

    this.flushActiveRunToSession();
    const ranges = this.getSelectedRunRangesFromTextSelection();
    if (ranges.length > 0) {
      const commands = this.buildRangeAwareStyleCommands(ranges, { fontSize });
      this.executeCommands(commands);
      return;
    }

    const selectedTableCellRuns = this.getPrimaryRunPathsForSelectedTableCells();
    if (selectedTableCellRuns.length > 1) {
      this.executeCommands(selectedTableCellRuns.map((path) => ({
        type: 'setRunFontSize' as const,
        path,
        fontSize,
      })));
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'setRunFontSize',
      path: runPath,
      fontSize,
    });
  }

  private previewRunFontFamily(fontFamily: string): void {
    this.previewRunStyle({ fontFamily });
  }

  private previewRunFontSize(fontSize: string): void {
    this.previewRunStyle({ fontSize });
  }

  private previewRunColor(color: string): void {
    this.previewRunStyle({ color });
  }

  private previewRunHighlightColor(color: string): void {
    this.previewRunStyle({ backgroundColor: color });
  }

  /** Tracks original inline-style values so hover-preview can be undone on close. */
  private readonly _runPreviewState = new Map<HTMLElement, Record<string, string>>();

  /**
   * Applies a temporary inline style to the DOM run elements that are part of the
   * current text selection, without mutating the model. Original values are saved so
   * the preview can be reverted when the picker is closed without confirming.
   */
  private previewRunStyle(style: Record<string, string>): void {
    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) return;

    const ranges = this.getSelectedRunRangesFromTextSelection();
    const runPaths = ranges.length > 0
      ? ranges.map((r) => r.path)
      : (this.getSelectedRunPath() ? [this.getSelectedRunPath()!] : []);

    for (const path of runPaths) {
      const el = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${path.join('.')}"]`);
      if (!el) continue;
      if (!this._runPreviewState.has(el)) {
        const original: Record<string, string> = {};
        for (const prop of Object.keys(style)) {
          original[prop] = (el.style as unknown as Record<string, string>)[prop] ?? '';
        }
        this._runPreviewState.set(el, original);
      }
      for (const [prop, value] of Object.entries(style)) {
        (el.style as unknown as Record<string, string>)[prop] = value;
      }
    }
  }

  /**
   * Applies a temporary inline style to the DOM run elements that are part of the
   * current text selection, without mutating the model. The preview is reverted on
   * the next full re-render (when the user commits by picking a value).
   * @deprecated Use previewRunStyle which tracks originals for proper reset.
   */
  private applyPreviewStyleToSelectedRuns(style: Partial<CSSStyleDeclaration>): void {
    this.previewRunStyle(style as Record<string, string>);
  }

  /** Restores all run elements that were modified by hover-preview back to their original styles. */
  private clearRunPreview(): void {
    for (const [el, original] of this._runPreviewState) {
      for (const [prop, value] of Object.entries(original)) {
        (el.style as unknown as Record<string, string>)[prop] = value;
      }
    }
    this._runPreviewState.clear();
  }

  /** Temporarily updates the selected shape's SVG fill for hover-preview. */
  private previewShapeFillColor(color: string): void {
    const shapePath = this.getSelectedShapePath();
    if (!shapePath) return;
    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) return;
    const el = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${shapePath.join('.')}"]`);
    if (!el) return;
    const svgNode = el.querySelector<SVGElement>('path, polygon, rect[fill], ellipse, circle');
    if (svgNode) {
      svgNode.setAttribute('fill', color);
    } else {
      el.style.backgroundColor = color;
    }
  }

  /** Temporarily updates the selected shape's SVG stroke for hover-preview. */
  private previewShapeStrokeColor(color: string): void {
    const shapePath = this.getSelectedShapePath();
    if (!shapePath) return;
    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) return;
    const el = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${shapePath.join('.')}"]`);
    if (!el) return;
    const svgNode = el.querySelector<SVGElement>('path, polygon, rect[stroke], ellipse, circle');
    if (svgNode) {
      svgNode.setAttribute('stroke', color);
    }
  }

  private setRunColor(color: string): void {
    if (!this.activeSession) {
      return;
    }

    this.flushActiveRunToSession();
    const ranges = this.getSelectedRunRangesFromTextSelection();
    if (ranges.length > 0) {
      const commands = this.buildRangeAwareStyleCommands(ranges, { color });
      this.executeCommands(commands);
      return;
    }

    const selectedTableCellRuns = this.getPrimaryRunPathsForSelectedTableCells();
    if (selectedTableCellRuns.length > 1) {
      this.executeCommands(selectedTableCellRuns.map((path) => ({
        type: 'setRunColor' as const,
        path,
        color,
      })));
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'setRunColor',
      path: runPath,
      color,
    });
  }

  private setRunHighlightColor(color: string): void {
    if (!this.activeSession) {
      return;
    }

    this.flushActiveRunToSession();
    const ranges = this.getSelectedRunRangesFromTextSelection();
    if (ranges.length > 0) {
      const commands = this.buildRangeAwareStyleCommands(ranges, { backgroundColor: color });
      this.executeCommands(commands);
      return;
    }

    const selectedTableCellRuns = this.getPrimaryRunPathsForSelectedTableCells();
    if (selectedTableCellRuns.length > 1) {
      this.executeCommands(selectedTableCellRuns.map((path) => ({
        type: 'setRunHighlightColor' as const,
        path,
        color,
      })));
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'setRunHighlightColor',
      path: runPath,
      color,
    });
  }

  private setHeaderStyle(level: HeaderStyleLevel): void {
    if (!this.activeSession) {
      return;
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return;
    }

    this.executeCommand({
      type: 'setParagraphHeaderStyleRange',
      indexes: paragraphIndexes,
      level,
    });
  }

  private setParagraphAlignment(alignment: ParagraphAlignment): void {
    if (!this.activeSession) {
      return;
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return;
    }

    this.executeCommand({
      type: 'setParagraphAlignmentRange',
      indexes: paragraphIndexes,
      alignment,
    });
  }

  private setParagraphList(listType: ParagraphListType): void {
    if (!this.activeSession) {
      return;
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return;
    }

    this.executeCommand({
      type: 'setParagraphListRange',
      indexes: paragraphIndexes,
      listType,
      level: 0,
    });
  }

  private adjustSelectedListLevel(delta: number): void {
    if (!this.activeSession) {
      return;
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return;
    }

    const paragraph = this.activeSession.getModel().body[paragraphIndexes[0]] as ParagraphElement;
    const listType = getParagraphListType(paragraph);
    if (listType === 'none') {
      return;
    }

    const currentLevel = paragraph.numberingLevel ?? 0;
    const nextLevel = Math.max(0, currentLevel + delta);
    if (nextLevel === currentLevel) {
      return;
    }

    this.executeCommand({
      type: 'setParagraphListRange',
      indexes: paragraphIndexes,
      listType,
      level: nextLevel,
    });
  }

  private insertParagraphAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const indexes = this.getSelectedParagraphIndexes();
    const maxSelectedIndex = indexes.length > 0 ? Math.max(...indexes) : -1;
    const insertIndex = maxSelectedIndex >= 0 ? maxSelectedIndex + 1 : this.activeSession.getModel().body.length;
    this.pendingFocusPath = [insertIndex, 0];
    this.selectedPath = [insertIndex, 0];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [insertIndex];
    this.executeCommand({
      type: 'insertParagraph',
      index: insertIndex,
      text: '',
    });
  }

  private splitParagraphAtCaret(paragraphIndex: number, runIndex: number, charOffset: number): void {
    if (!this.activeSession) {
      return;
    }

    const newParagraphIndex = paragraphIndex + 1;
    this.pendingFocusPath = [newParagraphIndex, 0];
    this.selectedPath = [newParagraphIndex, 0];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [newParagraphIndex];
    this.lastParagraphRangeSelection = [newParagraphIndex];
    this.executeCommand({
      type: 'splitParagraph',
      paragraphIndex,
      runIndex,
      charOffset,
    });
  }

  private deleteSelectedParagraph(): void {
    if (!this.activeSession) {
      return;
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return;
    }

    const model = this.activeSession.getModel();
    const deletableIndexes = Array.from(new Set(paragraphIndexes))
      .filter((index) => model.body[index]?.type === ElementType.Paragraph)
      .sort((a, b) => b - a);
    if (deletableIndexes.length === 0) {
      return;
    }

    const lowestDeletedIndex = Math.min(...deletableIndexes);

    this.executeCommands(deletableIndexes.map((index) => ({
      type: 'deleteParagraph' as const,
      index,
    })));

    if (!this.activeSession) {
      return;
    }

    const remainingBody = this.activeSession.getModel().body;
    const nextFocusParagraphIndex = Math.min(Math.max(0, lowestDeletedIndex - 1), remainingBody.length - 1);
    if (nextFocusParagraphIndex >= 0 && remainingBody[nextFocusParagraphIndex]?.type === ElementType.Paragraph) {
      this.pendingFocusPath = [nextFocusParagraphIndex, 0];
      this.selectedPath = [nextFocusParagraphIndex, 0];
      this.selectedType = ElementType.Run;
      this.selectedParagraphIndexes = [nextFocusParagraphIndex];
      this.lastParagraphRangeSelection = [nextFocusParagraphIndex];
    } else {
      this.pendingFocusPath = null;
      this.selectedPath = null;
      this.selectedType = null;
      this.selectedParagraphIndexes = [];
      this.lastParagraphRangeSelection = [];
    }
  }

  private deleteSelectedBodyElements(): void {
    if (!this.activeSession) {
      return;
    }

    const indexes = this.getSelectedParagraphIndexes();
    if (indexes.length === 0) {
      return;
    }

    // Sort descending so splice indexes remain valid during sequential deletes.
    const sortedIndexes = Array.from(new Set(indexes)).sort((a, b) => b - a);
    const lowestIndex = sortedIndexes[sortedIndexes.length - 1];

    this.executeCommands(sortedIndexes.map((index) => ({
      type: 'deleteBodyElement' as const,
      index,
    })));

    if (!this.activeSession) {
      return;
    }

    const remainingBody = this.activeSession.getModel().body;
    const nextIndex = Math.min(Math.max(0, lowestIndex - 1), remainingBody.length - 1);
    if (nextIndex >= 0 && remainingBody[nextIndex]?.type === ElementType.Paragraph) {
      this.pendingFocusPath = [nextIndex, 0];
      this.selectedPath = [nextIndex, 0];
      this.selectedType = ElementType.Run;
      this.selectedParagraphIndexes = [nextIndex];
      this.lastParagraphRangeSelection = [nextIndex];
    } else {
      this.pendingFocusPath = null;
      this.selectedPath = null;
      this.selectedType = null;
      this.selectedParagraphIndexes = [];
      this.lastParagraphRangeSelection = [];
    }
  }

  private deleteTextRange(
    startParagraphIndex: number,
    startRunIndex: number,
    startCharOffset: number,
    endParagraphIndex: number,
    endRunIndex: number,
    endCharOffset: number,
  ): void {
    if (!this.activeSession) {
      return;
    }

    // Set pending focus BEFORE executeCommand so restorePendingFocus picks it up during re-render.
    this.pendingFocusPath = [startParagraphIndex, startRunIndex];
    this.selectedPath = [startParagraphIndex, startRunIndex];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [startParagraphIndex];
    this.lastParagraphRangeSelection = [startParagraphIndex];

    this.executeCommand({
      type: 'deleteRange',
      startParagraphIndex,
      startRunIndex,
      startCharOffset,
      endParagraphIndex,
      endRunIndex,
      endCharOffset,
    });
  }

  private insertLineBreakAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'insertLineBreak',
      path: runPath,
    });
  }

  private insertTabAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    this.executeCommand({
      type: 'insertTab',
      path: runPath,
    });
  }

  private openShapePicker(): void {
    const anchor = this.rootElement.querySelector<HTMLElement>('[data-item-id="word-insert-shape"]');
    if (!anchor) return;
    this.shapePicker.toggle(anchor, (geometry) => this.insertShapeAfterSelection(geometry));
  }

  private insertShapeAfterSelection(geometry: string): void {
    if (!this.activeSession) return;
    const runPath = this.getInsertionRunPath();
    if (!runPath) {
      this.statusOverlay.showError('No paragraph found to insert the shape into.');
      return;
    }
    const isInCell = runPath.length === 5;
    const shapePath: number[] = isInCell
      ? [runPath[0], runPath[1], runPath[2], runPath[3], runPath[4] + 1]
      : [runPath[0], runPath[1] + 1];
    this.selectedPath = shapePath;
    this.selectedType = ElementType.Shape;
    this.selectedParagraphIndexes = [shapePath[0]];
    this.executeCommand({ type: 'insertShape', path: runPath, geometry });
  }

  private insertChartAfterSelection(): void {
    if (!this.activeSession) return;
    const runPath = this.getInsertionRunPath();
    if (!runPath) {
      this.statusOverlay.showError('No paragraph found to insert the chart into.');
      return;
    }
    const isInCell = runPath.length === 5;
    const chartPath: number[] = isInCell
      ? [runPath[0], runPath[1], runPath[2], runPath[3], runPath[4] + 1]
      : [runPath[0], runPath[1] + 1];
    this.selectedPath = chartPath;
    this.selectedType = ElementType.Chart;
    this.selectedParagraphIndexes = [chartPath[0]];
    const userChart = createDefaultStaticChart();
    this.executeCommand({
      type: 'insertChart',
      path: runPath,
      userChart,
      widthPx: 500,
      heightPx: 300,
    });
  }

  private openWordImageSettingsDialog(path: [number, number], host: HTMLElement): void {
    if (!this.activeSession) return;
    const imageEl = this.getElementAtPath(path) as ImageElement | null;
    if (!imageEl || imageEl.type !== ElementType.Image) return;

    const rect = host.getBoundingClientRect();
    const s = imageEl.style;
    const current: ImageSettingsValues = {
      left: 0,
      top: 0,
      width: Math.round(rect.width),
      height: Math.round(rect.height),
      hyperlink: s.hyperlinkHref ?? '',
      cropLeft: s.cropLeft ?? 0,
      cropTop: s.cropTop ?? 0,
      cropRight: s.cropRight ?? 0,
      cropBottom: s.cropBottom ?? 0,
      shadow: !!s.shadowColor,
      transparency: s.opacity ? Math.round((1 - parseFloat(s.opacity)) * 100) : 0,
    };

    this.imageSettingsDialog.open({
      app: 'word',
      title: 'Image settings',
      features: {
        position: false,
        hyperlink: true,
        crop: true,
        shadow: true,
        transparency: true,
      },
      values: current,
      onApply: (next) => {
        this.executeCommand({
          type: 'updateImageSettings',
          path,
          widthPx: Math.max(1, next.width),
          heightPx: Math.max(1, next.height),
          cropLeft: next.cropLeft,
          cropTop: next.cropTop,
          cropRight: next.cropRight,
          cropBottom: next.cropBottom,
          shadow: next.shadow,
          transparency: next.transparency,
          hyperlink: next.hyperlink,
        });
      },
    });
  }

  private openWordChartConfigDialog(path: number[]): void {
    if (!this.activeSession) return;
    const chartEl = this.getElementAtPath(path) as ChartElement | null;
    if (!chartEl?.userChart) return;
    const dialog = new StaticChartConfigDialog(
      chartEl.userChart,
      (updated) => {
        this.executeCommand({ type: 'updateChart', path, userChart: updated });
        dialog.destroy();
      },
      () => dialog.destroy(),
    );
  }

  private async insertImageAfterSelection(): Promise<void> {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getInsertionRunPath();
    if (!runPath) {
      this.statusOverlay.showError('No paragraph found to insert the image into.');
      return;
    }

    const file = await this.mediaService.pickImageFile();
    if (!file) {
      return;
    }

    try {
      const dataUrl = await this.mediaService.readFileAsDataUrl(file);
      const dimensions = await this.mediaService.readImageDimensions(dataUrl);

      // Determine available content width from the document layout so the inserted
      // image never exceeds the page content area.  Fall back to the renderer default.
      const layout = this.activeSession.getModel().layout;
      const pageWidth = layout?.pageWidthPx ?? 816;
      const paddingLeft = layout?.paddingLeftPx ?? layout?.marginLeftPx ?? 96;
      const paddingRight = layout?.paddingRightPx ?? layout?.marginRightPx ?? 96;
      const maxContentWidth = Math.max(100, pageWidth - paddingLeft - paddingRight);

      let imgWidth = dimensions?.width ?? 400;
      let imgHeight = dimensions?.height ?? 300;

      // Scale down proportionally if the image is wider than the content area.
      if (imgWidth > maxContentWidth) {
        imgHeight = Math.round((imgHeight * maxContentWidth) / imgWidth);
        imgWidth = maxContentWidth;
      }

      this.executeCommand({
        type: 'insertImage',
        path: runPath,
        dataUrl,
        alt: file.name,
        widthPx: imgWidth,
        heightPx: imgHeight,
      });
    } catch {
      this.statusOverlay.showError('Failed to read image file.');
    }
  }

  private async insertPageNumberAfterSelection(): Promise<void> {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getInsertionRunPath();
    if (!runPath) {
      this.statusOverlay.showError('No paragraph found to insert the page number into.');
      return;
    }

    // Show a simple dialog to choose the page number type
    const choice = window.prompt('Choose page number type:\n1. Current page number\n2. Total pages\n\nEnter 1 or 2:', '1');
    
    if (choice === null) {
      // User canceled
      return;
    }

    const numberType: 'current' | 'total' = choice === '2' ? 'total' : 'current';

    this.executeCommand({
      type: 'insertPageNumber',
      path: runPath,
      numberType,
    });
  }

  private async insertTableOfContents(): Promise<void> {
    if (!this.activeSession) {
      return;
    }

    // Insert TOC at the beginning of the document (or after cursor position)
    const insertIndex = this.selectedParagraphIndexes.length > 0
      ? Math.min(...this.selectedParagraphIndexes)
      : 0;

    this.executeCommand({
      type: 'insertTableOfContents',
      atIndex: insertIndex,
    });

    this.statusOverlay.showSuccess('Table of Contents inserted.');
  }

  private async insertCommentAfterSelection(): Promise<void> {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getInsertionRunPath();
    if (!runPath) {
      this.statusOverlay.showError('No paragraph found to insert the comment into.');
      return;
    }

    // Prompt for comment text
    const commentText = window.prompt('Enter your comment:');
    
    if (!commentText || commentText.trim() === '') {
      // User canceled or entered empty text
      return;
    }

    this.executeCommand({
      type: 'insertComment',
      path: runPath,
      commentText: commentText.trim(),
      author: 'User', // Could be extended to get actual user name
    });

    this.statusOverlay.showSuccess('Comment inserted.');
  }

  /**
   * Returns the best run path for inline insertion.
   * Priority: (1) current selection, (2) DOM cursor position, (3) last paragraph's first run.
   * Supports both body-level 2-element paths and table cell 5-element paths.
   */
  private getInsertionRunPath(): number[] | null {
    // 1. Try the currently tracked selection (body-level or table-cell)
    const fromSelection = this.getSelectedRunPath();
    if (fromSelection && (fromSelection.length === 2 || fromSelection.length === 5)) return fromSelection;

    if (!this.activeSession) return null;

    // 2. Try to resolve from the native browser cursor position
    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (renderedDocument) {
      const selection = window.getSelection();
      if (selection && selection.rangeCount > 0) {
        let node: Node | null = selection.anchorNode;
        while (node && node !== renderedDocument) {
          if (node instanceof HTMLElement) {
            if (node.dataset.docType === ElementType.Run && node.dataset.docPath) {
              const path = parseWordPath(node.dataset.docPath);
              if (path && (path.length === 2 || path.length === 5)) return [...path];
            }
            if (node.dataset.docType === ElementType.Paragraph && node.dataset.docPath) {
              const path = parseWordPath(node.dataset.docPath);
              if (path && path.length >= 1) {
                // Body-level paragraph
                if (path.length === 1) {
                  const paragraph = this.activeSession.getModel().body[path[0]];
                  if (paragraph && paragraph.type === ElementType.Paragraph) {
                    const runIndex = paragraph.children.findIndex((c) => c.type === ElementType.Run);
                    if (runIndex >= 0) return [path[0], runIndex];
                  }
                }
                // Table cell paragraph: path is [tableIdx, rowIdx, cellIdx, paraIdx]
                if (path.length === 4) {
                  const model = this.activeSession.getModel();
                  const table = model.body[path[0]];
                  if (table && table.type === ElementType.Table) {
                    const row = table.children[path[1]];
                    if (row && row.type === ElementType.TableRow) {
                      const cell = row.children[path[2]];
                      if (cell && cell.type === ElementType.TableCell) {
                        const para = cell.children[path[3]];
                        if (para && para.type === ElementType.Paragraph) {
                          const runIndex = para.children.findIndex((c) => c.type === ElementType.Run);
                          if (runIndex >= 0) return [path[0], path[1], path[2], path[3], runIndex];
                        }
                      }
                    }
                  }
                }
              }
            }
          }
          node = node.parentNode;
        }
      }
    }

    // 3. Fall back to the last paragraph in the document that has a run
    const model = this.activeSession.getModel();
    for (let i = model.body.length - 1; i >= 0; i--) {
      const bodyEl = model.body[i];
      if (bodyEl.type === ElementType.Paragraph) {
        const paragraph = bodyEl as ParagraphElement;
        const runIndex = paragraph.children.findIndex((c) => c.type === ElementType.Run);
        if (runIndex >= 0) return [i, runIndex];
      }
    }

    return null;
  }

  private insertTableRowAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const rowPath = this.getSelectedTableRowPath();
    if (!rowPath) {
      return;
    }

    this.executeCommand({
      type: 'insertTableRow',
      path: rowPath,
    });
  }

  private insertTableRowBeforeSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const rowPath = this.getSelectedTableRowPath();
    if (!rowPath) {
      return;
    }

    const [tableIndex, rowIndex] = rowPath;
    this.executeCommand({
      type: 'insertTableRow',
      path: [tableIndex, rowIndex - 1],
    });
  }

  private deleteSelectedTableRow(): void {
    if (!this.activeSession) {
      return;
    }

    const rowPath = this.getSelectedTableRowPath();
    if (!rowPath) {
      return;
    }

    this.executeCommand({
      type: 'deleteTableRow',
      path: rowPath,
    });
  }

  private addHyperlinkFromSelection(href: string, text: string): void {
    if (!this.activeSession) {
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) {
      return;
    }

    const selectedRun = this.getElementAtPath(runPath);
    if (!selectedRun || selectedRun.type !== ElementType.Run) {
      return;
    }

    this.executeCommand({
      type: 'addHyperlink',
      path: runPath,
      href: href.trim(),
      text,
    });
  }

  private updateHyperlinkFromSelection(hyperlinkPath: [number, number], href: string, text: string): void {
    if (!this.activeSession) {
      return;
    }

    this.executeCommand({
      type: 'updateHyperlink',
      path: hyperlinkPath,
      href: href.trim(),
      text,
    });
  }

  private removeHyperlinkFromSelection(hyperlinkPath: [number, number]): void {
    if (!this.activeSession) {
      return;
    }

    this.executeCommand({
      type: 'removeHyperlink',
      path: hyperlinkPath,
    });
  }

  private openHyperlinkDialogFromSelection(): void {
    if (!this.activeSession) return;

    const hyperlinkPath = this.getSelectedHyperlinkPath();
    if (hyperlinkPath) {
      const element = this.getElementAtPath(hyperlinkPath);
      if (!element || element.type !== ElementType.Hyperlink) return;
      const hyperlink = element as HyperlinkElement;
      HyperlinkDialog.open({
        initialHref: hyperlink.href,
        initialText: this.getHyperlinkText(hyperlink),
        canDelete: true,
        onAdd: () => {},
        onUpdate: (href, text) => this.updateHyperlinkFromSelection(hyperlinkPath, href, text),
        onDelete: () => this.removeHyperlinkFromSelection(hyperlinkPath),
      });
      return;
    }

    const runPath = this.getSelectedRunPath();
    if (!runPath) return;
    const selectedRun = this.getElementAtPath(runPath);
    if (!selectedRun || selectedRun.type !== ElementType.Run) return;

    HyperlinkDialog.open({
      initialHref: 'https://',
      initialText: (selectedRun as RunElement).text,
      canDelete: false,
      onAdd: (href, text) => this.addHyperlinkFromSelection(href, text),
      onUpdate: () => {},
      onDelete: () => {},
    });
  }

  private getSelectedTextForWindowsMl(): string {
    return window.getSelection()?.toString().trim() ?? '';
  }

  private summarizeLocally(input: string): string {
    const lines = input
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter((line) => line.length > 0);
    if (lines.length <= 2) return lines.join(' ');
    return `${lines.slice(0, 2).join(' ')}...`;
  }

  private async openWindowsMlSummaryDialog(): Promise<void> {
    WindowsMlTextDialog.open({
      title: 'Windows ML Summary',
      sourceText: this.getSelectedTextForWindowsMl(),
      sourceReadOnly: false,
      generateLabel: 'Summary',
      loadingLabel: 'Summarizing...',
      onGenerate: async (text) => {
        const input = text.trim();
        if (!input) throw new Error('Select text to summarize.');
        const api = window.electronAPI;
        if (api?.summarizeWithWindowsMl) {
          try {
            return await api.summarizeWithWindowsMl(input);
          } catch {
            return this.summarizeLocally(input);
          }
        }
        return this.summarizeLocally(input);
      },
    });
  }

  private insertTableCellAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const cellPath = this.getSelectedTableCellPath();
    if (!cellPath) {
      return;
    }

    this.executeCommand({
      type: 'insertTableCell',
      path: cellPath,
    });
  }

  private deleteSelectedTableCell(): void {
    if (!this.activeSession) {
      return;
    }

    const cellPath = this.getSelectedTableCellPath();
    if (!cellPath) {
      return;
    }

    this.executeCommand({
      type: 'deleteTableCell',
      path: cellPath,
    });
  }

  private insertTableWithSize(rows: number, cols: number): void {
    if (!this.activeSession) {
      return;
    }

    const currentBodyLength = this.activeSession.getModel().body.length;
    const anchorIndex = this.selectedPath?.[0] ?? (currentBodyLength - 1);
    const insertIndex = Math.min(currentBodyLength, Math.max(0, anchorIndex + 1));
    this.selectedPath = [insertIndex, 0, 0];
    this.selectedType = ElementType.TableCell;
    this.selectedTableCellPaths = [[insertIndex, 0, 0]];
    this.selectedTableRowPaths = [[insertIndex, 0]];
    this.selectedTableColumnSelection = { tableIndex: insertIndex, columnIndexes: [0] };
    this.executeCommand({
      type: 'insertTable',
      index: insertIndex,
      rows,
      columns: cols,
    });
  }

  private mergeSelectedTableCells(): void {
    if (!this.activeSession || this.selectedTableCellPaths.length < 2) {
      return;
    }

    const tableIndexes = Array.from(new Set(this.selectedTableCellPaths.map((path) => path[0])));
    if (tableIndexes.length !== 1) {
      this.statusOverlay.showError('Select cells from a single table to merge.');
      return;
    }

    const tableIndex = tableIndexes[0];
    const cellPaths = this.selectedTableCellPaths.map(([, rowIndex, cellIndex]) => [rowIndex, cellIndex] as const);
    this.executeCommand({ type: 'mergeTableCells', tableIndex, cellPaths });
  }

  private unmergeSelectedTableCell(): void {
    if (!this.activeSession) return;
    const cellPath = this.getSelectedTableCellPath();
    if (!cellPath) return;
    const [tableIndex, rowIndex, cellIndex] = cellPath;
    this.executeCommand({ type: 'unmergeTableCell', tableIndex, rowIndex, cellIndex });
  }

  private openTableDesignPicker(): void {
    const tableIndex = this.getSelectedTableIndex();
    if (tableIndex === null || !this.activeSession) return;

    const model = this.activeSession.getModel();
    const table = model.body[tableIndex];
    const activeThemeClass = (table?.type === ElementType.Table ? (table as TableElement).cssThemeClass : undefined) ?? '';

    const anchorEl = this.rootElement.querySelector<HTMLElement>('[data-item-id="word-table-design"]');
    if (!anchorEl) return;

    const picker = new WordTableStylePicker({
      anchorEl,
      activeThemeClass,
      onSelect: (themeClass) => {
        this.executeCommand({ type: 'setTableTheme', tableIndex, themeClass });
      },
    });
    picker.open();
  }

  /** Returns true when the first selected table cell has a colSpan or rowSpan > 1. */
  private isSelectedTableCellMerged(): boolean {
    if (!this.activeSession || this.selectedTableCellPaths.length === 0) return false;
    const [tableIndex, rowIndex, cellIndex] = this.selectedTableCellPaths[0];
    const model = this.activeSession.getModel();
    const table = model.body[tableIndex];
    if (!table || table.type !== ElementType.Table) return false;
    const row = table.children[rowIndex];
    if (!row || row.type !== ElementType.TableRow) return false;
    const cell = row.children[cellIndex];
    if (!cell || cell.type !== ElementType.TableCell) return false;
    const tc = cell as import('./models').TableCellElement;
    return (tc.colSpan ?? 1) > 1 || (tc.rowSpan ?? 1) > 1;
  }

  private mergeSelectedTableRows(): void {
    if (!this.activeSession || this.selectedTableRowPaths.length < 2) {
      return;
    }

    const tableIndexes = Array.from(new Set(this.selectedTableRowPaths.map((path) => path[0])));
    if (tableIndexes.length !== 1) {
      this.statusOverlay.showError('Select rows from a single table to merge.');
      return;
    }

    const tableIndex = tableIndexes[0];
    const rowIndexes = this.selectedTableRowPaths.map(([, rowIndex]) => rowIndex);
    this.executeCommand({ type: 'mergeTableRows', tableIndex, rowIndexes });
  }

  private mergeSelectedTableColumns(): void {
    if (!this.activeSession || !this.selectedTableColumnSelection || this.selectedTableColumnSelection.columnIndexes.length < 2) {
      return;
    }

    this.executeCommand({
      type: 'mergeTableColumns',
      tableIndex: this.selectedTableColumnSelection.tableIndex,
      columnIndexes: this.selectedTableColumnSelection.columnIndexes,
    });
  }

  private insertTableColumnAfterSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const tableIndex = this.getSelectedTableIndex();
    const columnIndex = this.getSelectedTableColumnIndex();
    if (tableIndex === null || columnIndex === null) {
      return;
    }

    this.executeCommand({ type: 'insertTableColumn', tableIndex, columnIndex });
  }

  private insertTableColumnBeforeSelection(): void {
    if (!this.activeSession) {
      return;
    }

    const tableIndex = this.getSelectedTableIndex();
    const columnIndex = this.getSelectedTableColumnIndex();
    if (tableIndex === null || columnIndex === null) {
      return;
    }

    this.executeCommand({ type: 'insertTableColumn', tableIndex, columnIndex: columnIndex - 1 });
  }

  private deleteSelectedTableColumn(): void {
    if (!this.activeSession) {
      return;
    }

    const tableIndex = this.getSelectedTableIndex();
    const columnIndex = this.getSelectedTableColumnIndex();
    if (tableIndex === null || columnIndex === null) {
      return;
    }

    this.executeCommand({ type: 'deleteTableColumn', tableIndex, columnIndex });
  }

  private getSelectedParagraphIndexes(): number[] {
    if (!this.activeSession) {
      return [];
    }

    const liveSelectionIndexes = this.selectionController.getParagraphIndexesFromLiveSelection();
    if (liveSelectionIndexes.length > 0) {
      // If there is an active multi-paragraph block selection and the live text cursor
      // moved to a single paragraph within that selection (e.g. due to focus restoration),
      // preserve the block selection instead of collapsing it to a single paragraph.
      if (
        liveSelectionIndexes.length === 1
        && this.selectedParagraphIndexes.length > 1
        && this.selectedParagraphIndexes.includes(liveSelectionIndexes[0])
      ) {
        return [...this.selectedParagraphIndexes];
      }

      this.selectedParagraphIndexes = liveSelectionIndexes;
      if (liveSelectionIndexes.length > 1) {
        this.lastParagraphRangeSelection = [...liveSelectionIndexes];
      }
      return liveSelectionIndexes;
    }

    if (this.selectedParagraphIndexes.length > 0) {
      const normalizedSelection = Array.from(new Set(this.selectedParagraphIndexes)).sort((a, b) => a - b);
      if (
        normalizedSelection.length === 1
        && this.lastParagraphRangeSelection.length > 1
        && !this.selectionController.hasExpandedSelectionInDocument()
      ) {
        return [...this.lastParagraphRangeSelection];
      }

      return normalizedSelection;
    }

    const highlightedIndexes = this.selectionController.getParagraphIndexesFromHighlight();
    if (highlightedIndexes.length > 0) {
      this.selectedParagraphIndexes = highlightedIndexes;
      if (highlightedIndexes.length > 1) {
        this.lastParagraphRangeSelection = [...highlightedIndexes];
      }
      return highlightedIndexes;
    }

    if (this.lastParagraphRangeSelection.length > 0) {
      return [...this.lastParagraphRangeSelection];
    }

    if (!this.selectedPath || this.selectedPath.length === 0) {
      return [];
    }

    const bodyIndex = this.selectedPath[0];
    const bodyElement = this.activeSession.getModel().body[bodyIndex];
    if (bodyElement?.type !== ElementType.Paragraph) {
      return [];
    }

    return [bodyIndex];
  }

  private getSelectedTableRowPath(): [number, number] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return null;
    }

    const [tableIndex, rowIndex] = this.selectedPath;
    const tableCandidate = this.activeSession.getModel().body[tableIndex];
    if (!tableCandidate || tableCandidate.type !== ElementType.Table) {
      return null;
    }

    const tableRow = tableCandidate.children[rowIndex];
    if (!tableRow || tableRow.type !== ElementType.TableRow) {
      return null;
    }

    return [tableIndex, rowIndex];
  }

  private getSelectedRunPath(): number[] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      if (!this.activeSession || !this.selectedPath || this.selectedPath.length !== 1) {
        return null;
      }

      const paragraphIndex = this.selectedPath[0];
      const paragraph = this.activeSession.getModel().body[paragraphIndex];
      if (!paragraph || paragraph.type !== ElementType.Paragraph) {
        return null;
      }

      const runIndex = paragraph.children.findIndex((child) => child.type === ElementType.Run);
      return runIndex >= 0 ? [paragraphIndex, runIndex] : null;
    }

    // 3-element path: [tableIndex, rowIndex, cellIndex] — tableCell selected, find first run
    if (this.selectedPath.length === 3) {
      const [tableIndex, rowIndex, cellIndex] = this.selectedPath;
      const model = this.activeSession.getModel();
      const table = model.body[tableIndex];
      if (!table || table.type !== ElementType.Table) return null;
      const row = table.children[rowIndex];
      if (!row || row.type !== ElementType.TableRow) return null;
      const cell = row.children[cellIndex];
      if (!cell || cell.type !== ElementType.TableCell) return null;
      for (let p = 0; p < cell.children.length; p++) {
        const para = cell.children[p];
        if (para.type !== ElementType.Paragraph) continue;
        const runIndex = para.children.findIndex((c) => c.type === ElementType.Run);
        if (runIndex >= 0) return [tableIndex, rowIndex, cellIndex, p, runIndex];
      }
      return null;
    }

    // 5-element path: [tableIndex, rowIndex, cellIndex, paragraphIndex, runIndex]
    if (this.selectedPath.length === 5) {
      const [tableIndex, rowIndex, cellIndex, paraIndex, runIndex] = this.selectedPath;
      const model = this.activeSession.getModel();
      const table = model.body[tableIndex];
      if (!table || table.type !== ElementType.Table) return null;
      const row = table.children[rowIndex];
      if (!row || row.type !== ElementType.TableRow) return null;
      const cell = row.children[cellIndex];
      if (!cell || cell.type !== ElementType.TableCell) return null;
      const para = cell.children[paraIndex];
      if (!para || para.type !== ElementType.Paragraph) return null;
      const run = para.children[runIndex];
      if (!run || run.type !== ElementType.Run) return null;
      return [tableIndex, rowIndex, cellIndex, paraIndex, runIndex];
    }

    const [paragraphIndex, childIndex] = this.selectedPath;
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return null;
    }

    const child = paragraph.children[childIndex];
    if (!child || child.type !== ElementType.Run) {
      return null;
    }

    return [paragraphIndex, childIndex];
  }

  private getPrimaryRunPathsForSelectedTableCells(): number[][] {
    if (!this.activeSession || this.selectedTableCellPaths.length === 0) {
      return [];
    }

    const model = this.activeSession.getModel();
    const result: number[][] = [];

    for (const [tableIndex, rowIndex, cellIndex] of this.selectedTableCellPaths) {
      const table = model.body[tableIndex];
      if (!table || table.type !== ElementType.Table) continue;
      const row = table.children[rowIndex];
      if (!row || row.type !== ElementType.TableRow) continue;
      const cell = row.children[cellIndex];
      if (!cell || cell.type !== ElementType.TableCell) continue;
      for (let paragraphIndex = 0; paragraphIndex < cell.children.length; paragraphIndex++) {
        const paragraph = cell.children[paragraphIndex];
        if (paragraph.type !== ElementType.Paragraph) continue;
        const runIndex = paragraph.children.findIndex((child) => child.type === ElementType.Run);
        if (runIndex >= 0) {
          result.push([tableIndex, rowIndex, cellIndex, paragraphIndex, runIndex]);
          break;
        }
      }
    }

    return result;
  }

  private getSelectedHyperlinkPath(): [number, number] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return null;
    }

    const [paragraphIndex, childIndex] = this.selectedPath;
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return null;
    }

    const child = paragraph.children[childIndex];
    if (!child || child.type !== ElementType.Hyperlink) {
      return null;
    }

    return [paragraphIndex, childIndex];
  }

  private getSelectedImagePath(): [number, number] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return null;
    }

    const [paragraphIndex, childIndex] = this.selectedPath;
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return null;
    }

    const child = paragraph.children[childIndex];
    if (!child || child.type !== ElementType.Image) {
      return null;
    }

    return [paragraphIndex, childIndex];
  }

  private getSelectedShapePath(): [number, number] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return null;
    }

    const [paragraphIndex, childIndex] = this.selectedPath;
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return null;
    }

    const child = paragraph.children[childIndex];
    if (!child || child.type !== ElementType.Shape) {
      return null;
    }

    return [paragraphIndex, childIndex];
  }

  private getSelectedChartPath(): number[] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return null;
    }
    const chartEl = this.getElementAtPath(this.selectedPath) as ChartElement | null;
    if (!chartEl || chartEl.type !== ElementType.Chart) return null;
    return chartEl.userChart ? [...this.selectedPath] : null;
  }

  /**
   * Copies the currently selected elements to the shared clipboard.
   *
   * Priority:
   * 1. A selected image or shape (inline element inside a paragraph).
   * 2. A range of selected paragraphs (body-level elements).
   */
  private copySelectedElements(): void {
    if (!this.activeSession || !this.editMode) return;

    const clipboard = ClipboardManager.getInstance();

    // Single inline element (image / shape)
    const imagePath = this.getSelectedImagePath();
    const shapePath = !imagePath ? this.getSelectedShapePath() : null;
    const chartPath = !imagePath && !shapePath ? this.getSelectedChartPath() : null;
    const inlinePath = imagePath ?? shapePath ?? chartPath;
    if (inlinePath) {
      const model = this.activeSession.getModel();
      const paragraph = model.body[inlinePath[0]] as ParagraphElement;
      const element = paragraph?.children[inlinePath[1]];
      if (element) {
        clipboard.copyWordElements([element]);
      }
      return;
    }

    // Body-level paragraphs (text-areas / paragraphs)
    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) return;

    const model = this.activeSession.getModel();
    const elements = paragraphIndexes.map((i) => model.body[i]).filter(Boolean);
    if (elements.length > 0) {
      clipboard.copyWordElements(elements);
    }
  }

  /**
   * Pastes word elements from the shared clipboard into the document.
   * Returns true when a paste was performed (so the caller can preventDefault).
   */
  private pasteElements(): boolean {
    if (!this.activeSession || !this.editMode) return false;

    const clipboard = ClipboardManager.getInstance();
    const clip = clipboard.paste();
    if (!clip || clip.kind !== 'word-elements') return false;

    const { elements } = clip;
    if (elements.length === 0) return false;

    const model = this.activeSession.getModel();

    // Determine whether the copied elements are inline (image/shape inside a paragraph)
    // or body-level (paragraphs, tables).
    const firstEl = elements[0];
    const isInline =
      firstEl.type === ElementType.Image ||
      firstEl.type === ElementType.Shape ||
      firstEl.type === ElementType.TextBox;

    if (isInline) {
      // Paste inline elements into the currently selected paragraph
      const paragraphIndexes = this.getSelectedParagraphIndexes();
      const targetParagraphIndex =
        paragraphIndexes.length > 0
          ? Math.max(...paragraphIndexes)
          : model.body.length - 1;

      const paragraph = model.body[targetParagraphIndex];
      if (!paragraph || paragraph.type !== ElementType.Paragraph) return false;

      const afterChildIndex = (paragraph as ParagraphElement).children.length - 1;
      for (const el of elements) {
        this.executeCommand({
          type: 'insertElement',
          paragraphIndex: targetParagraphIndex,
          afterChildIndex,
          element: el,
        });
      }

      this.selectedPath = [targetParagraphIndex];
      this.selectedType = ElementType.Paragraph;
      this.selectedParagraphIndexes = [targetParagraphIndex];
      this.lastParagraphRangeSelection = [targetParagraphIndex];
    } else {
      // Paste body-level elements after the last selected paragraph index
      const paragraphIndexes = this.getSelectedParagraphIndexes();
      const insertAfterIndex =
        paragraphIndexes.length > 0
          ? Math.max(...paragraphIndexes)
          : model.body.length - 1;

      this.executeCommand({
        type: 'insertBodyElements',
        index: insertAfterIndex + 1,
        elements,
      });

      // Update selection to the newly pasted elements
      const newIndexes = elements.map((_, i) => insertAfterIndex + 1 + i);
      this.selectedParagraphIndexes = newIndexes;
      this.lastParagraphRangeSelection = newIndexes;

      const firstInsertedIndex = newIndexes[0];
      const insertedElement = this.activeSession.getModel().body[firstInsertedIndex];
      if (insertedElement?.type === ElementType.Paragraph) {
        this.selectedPath = [firstInsertedIndex, 0];
      } else {
        this.selectedPath = [firstInsertedIndex];
      }
      this.selectedType = insertedElement?.type ?? null;
    }

    // The browser selection can remain anchored in the old location after paste,
    // which would cause subsequent style commands to target the wrong paragraph(s).
    window.getSelection()?.removeAllRanges();

    return true;
  }

  private deleteSelectedImage(): void {
    if (!this.activeSession) {
      return;
    }

    const imagePath = this.getSelectedImagePath();
    if (!imagePath) {
      return;
    }

    const paragraph = this.activeSession.getModel().body[imagePath[0]] as ParagraphElement;
    const nextChildIndex = Math.max(0, imagePath[1] - 1);
    const nextChild = paragraph.children[nextChildIndex] ?? null;
    this.selectedPath = nextChild ? [imagePath[0], nextChildIndex] : [imagePath[0]];
    this.selectedType = nextChild?.type ?? ElementType.Paragraph;
    this.executeCommand({
      type: 'deleteImage',
      path: imagePath,
    });
  }

  private deleteSelectedShape(): void {
    if (!this.activeSession) {
      return;
    }

    const shapePath = this.getSelectedShapePath();
    if (!shapePath) {
      return;
    }

    const paragraph = this.activeSession.getModel().body[shapePath[0]] as ParagraphElement;
    const nextChildIndex = Math.max(0, shapePath[1] - 1);
    const nextChild = paragraph.children[nextChildIndex] ?? null;
    this.selectedPath = nextChild ? [shapePath[0], nextChildIndex] : [shapePath[0]];
    this.selectedType = nextChild?.type ?? ElementType.Paragraph;
    this.executeCommand({ type: 'deleteShape', path: shapePath });
  }

  private deleteSelectedChart(): void {
    if (!this.activeSession) {
      return;
    }

    const chartPath = this.getSelectedChartPath();
    if (!chartPath || chartPath.length < 2) {
      return;
    }

    const paragraphIndex = chartPath[0];
    const childIndex = chartPath[1];
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return;
    }

    const para = paragraph as ParagraphElement;
    const nextChildIndex = Math.max(0, childIndex - 1);
    const nextChild = para.children[nextChildIndex] ?? null;
    this.selectedPath = nextChild ? [paragraphIndex, nextChildIndex] : [paragraphIndex];
    this.selectedType = nextChild?.type ?? ElementType.Paragraph;
    this.executeCommand({ type: 'deleteChart', path: chartPath });
  }

  private deleteSelectedTable(): void {
    if (!this.activeSession) {
      return;
    }

    const tableIndex = this.getSelectedTableIndex();
    if (tableIndex === null) {
      return;
    }

    const nextIndex = Math.max(0, tableIndex - 1);
    this.selectedPath = [nextIndex];
    this.selectedType = ElementType.Paragraph;
    this.selectedParagraphIndexes = [nextIndex];
    this.lastParagraphRangeSelection = [nextIndex];
    this.selectedTableCellPaths = [];
    this.selectedTableRowPaths = [];
    this.selectedTableColumnSelection = null;
    this.executeCommand({ type: 'deleteBodyElement', index: tableIndex });
  }

  private setSelectedShapeFillColor(color: string): void {
    if (!this.activeSession) return;
    const shapePath = this.getSelectedShapePath();
    if (!shapePath) return;
    this.executeCommand({ type: 'setShapeFillColor', path: shapePath, color });
  }

  private setSelectedShapeStrokeColor(color: string): void {
    if (!this.activeSession) return;
    const shapePath = this.getSelectedShapePath();
    if (!shapePath) return;
    this.executeCommand({ type: 'setShapeStrokeColor', path: shapePath, color });
  }

  private setSelectedShapeStrokeStyle(style: string): void {
    if (!this.activeSession) return;
    const shapePath = this.getSelectedShapePath();
    if (!shapePath) return;
    const normalized = style === 'none' || style === 'solid' || style === 'dash' || style === 'dot'
      ? style
      : 'solid';
    this.executeCommand({ type: 'setShapeStrokeStyle', path: shapePath, style: normalized });
  }

  private getSelectedTableCellPath(): [number, number, number] | null {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 3) {
      return null;
    }

    const [tableIndex, rowIndex, cellIndex] = this.selectedPath;
    const tableCandidate = this.activeSession.getModel().body[tableIndex];
    if (!tableCandidate || tableCandidate.type !== ElementType.Table) {
      return null;
    }

    const rowCandidate = tableCandidate.children[rowIndex];
    if (!rowCandidate || rowCandidate.type !== ElementType.TableRow) {
      return null;
    }

    const cellCandidate = rowCandidate.children[cellIndex];
    if (!cellCandidate || cellCandidate.type !== ElementType.TableCell) {
      return null;
    }

    return [tableIndex, rowIndex, cellIndex];
  }

  private getSelectedTableIndex(): number | null {
    if (this.selectedTableCellPaths.length > 0) {
      return this.selectedTableCellPaths[0][0];
    }

    if (this.selectedTableRowPaths.length > 0) {
      return this.selectedTableRowPaths[0][0];
    }

    if (this.selectedTableColumnSelection) {
      return this.selectedTableColumnSelection.tableIndex;
    }

    if (this.selectedPath && this.selectedPath.length > 0) {
      const tableCandidate = this.activeSession?.getModel().body[this.selectedPath[0]];
      if (tableCandidate?.type === ElementType.Table) {
        return this.selectedPath[0];
      }
    }

    return null;
  }

  private getSelectedTableColumnIndex(): number | null {
    if (this.selectedTableColumnSelection && this.selectedTableColumnSelection.columnIndexes.length > 0) {
      return Math.max(...this.selectedTableColumnSelection.columnIndexes);
    }

    if (this.selectedTableCellPaths.length > 0) {
      return Math.max(...this.selectedTableCellPaths.map((path) => path[2]));
    }

    const cellPath = this.getSelectedTableCellPath();
    return cellPath ? cellPath[2] : null;
  }

  private getElementAtPath(path: readonly number[]): IDocumentElement | null {
    if (!this.activeSession || path.length === 0) {
      return null;
    }

    let cursor = this.activeSession.getModel().body[path[0]];
    if (!cursor) {
      return null;
    }

    for (let i = 1; i < path.length; i++) {
      const childIndex = path[i];
      if (childIndex < 0 || childIndex >= cursor.children.length) {
        return null;
      }
      cursor = cursor.children[childIndex];
    }

    return cursor;
  }

  /**
   * Resolves a RunElement from an arbitrary-depth path (supports both 2-element
   * paragraph paths [paraIdx, runIdx] and 5-element table paths
   * [tableIdx, rowIdx, cellIdx, paraIdx, runIdx]).
   */
  private resolveRunAtPath(model: import('./interfaces').IDocumentModel, path: readonly number[]): RunElement | null {
    if (path.length < 2) return null;

    let cursor: IDocumentElement | undefined = model.body[path[0]];
    for (let i = 1; i < path.length; i++) {
      if (!cursor) return null;
      cursor = cursor.children[path[i]];
    }

    if (!cursor || cursor.type !== ElementType.Run) return null;
    return cursor as RunElement;
  }

  private getHyperlinkText(hyperlink: HyperlinkElement): string {
    return hyperlink.children
      .filter((child) => child.type === ElementType.Run)
      .map((child) => (child as RunElement).text)
      .join('');
  }

  private executeCommand(command: IEditCommand): void {
    if (!this.activeSession) {
      return;
    }

    // Flush any in-flight typed text before applying a model command
    this.mutationSync.flushPendingUpdates();

    try {
      this.activeSession.execute(command);
      this.renderActiveDocument();
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Command execution failed.';
      this.statusOverlay.showError(`Edit failed: ${message}`);
    }
  }

  private executeCommands(commands: readonly IEditCommand[]): void {
    if (!this.activeSession || commands.length === 0) {
      return;
    }

    // Flush any in-flight typed text before applying model commands
    this.mutationSync.flushPendingUpdates();

    try {
      this.activeSession.executeBatch(commands);
      this.renderActiveDocument();
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Command execution failed.';
      this.statusOverlay.showError(`Edit failed: ${message}`);
    }
  }

  private editHeaderFooterText(target: 'header' | 'footer'): void {
    if (!this.activeSession) {
      return;
    }

    const model = this.activeSession.getModel();
    const variantRaw = window.prompt(
      `${target === 'header' ? 'Header' : 'Footer'} variant (default, first, even):`,
      'default',
    );
    if (variantRaw === null) {
      return;
    }

    const normalizedVariant = variantRaw.trim().toLowerCase();
    if (normalizedVariant !== 'default' && normalizedVariant !== 'first' && normalizedVariant !== 'even') {
      this.statusOverlay.showError('Invalid variant. Use default, first, or even.');
      return;
    }

    const sectionIndex = this.resolveActiveSectionIndex();
    const set = this.resolveHeaderFooterSetForEdit(model, target, sectionIndex);
    const existingText = this.extractHeaderFooterText(set, normalizedVariant as 'default' | 'first' | 'even');
    const nextText = window.prompt(
      `Enter ${target} text (${normalizedVariant}):`,
      existingText,
    );

    if (nextText === null) {
      return;
    }

    this.executeCommand({
      type: 'setHeaderFooterText',
      target,
      variant: normalizedVariant as 'default' | 'first' | 'even',
      text: nextText,
      ...(sectionIndex !== undefined ? { sectionIndex } : {}),
    });
  }

  private resolveActiveSectionIndex(): number | undefined {
    if (!this.activeSession) {
      return undefined;
    }

    const sections = this.activeSession.getModel().sections;
    if (!sections || sections.length === 0) {
      return undefined;
    }

    const bodyIndexFromPath = this.selectedPath?.[0];
    const bodyIndexFromParagraph = this.selectedParagraphIndexes.length > 0 ? this.selectedParagraphIndexes[0] : undefined;
    const bodyIndex = bodyIndexFromPath ?? bodyIndexFromParagraph;
    if (typeof bodyIndex !== 'number') {
      return 0;
    }

    const sectionIndex = sections.findIndex((section) => {
      return bodyIndex >= section.startBodyIndex && bodyIndex <= section.endBodyIndex;
    });

    return sectionIndex >= 0 ? sectionIndex : 0;
  }

  private resolveHeaderFooterSetForEdit(
    model: import('./interfaces').IDocumentModel,
    target: 'header' | 'footer',
    sectionIndex: number | undefined,
  ): { default: IDocumentElement[]; first?: IDocumentElement[]; even?: IDocumentElement[] } {
    if (typeof sectionIndex === 'number' && model.sections && model.sections[sectionIndex]) {
      const section = model.sections[sectionIndex];
      return target === 'header' ? section.headers : section.footers;
    }

    return target === 'header' ? model.headers : model.footers;
  }

  private extractHeaderFooterText(
    set: { default: IDocumentElement[]; first?: IDocumentElement[]; even?: IDocumentElement[] },
    variant: 'default' | 'first' | 'even',
  ): string {
    const elements = variant === 'default'
      ? set.default
      : variant === 'first'
        ? (set.first ?? set.default)
        : (set.even ?? set.default);

    const textParts: string[] = [];
    elements.forEach((element) => {
      if (element.type !== ElementType.Paragraph) {
        return;
      }

      const paragraph = element as ParagraphElement;
      const paragraphText = paragraph.children
        .filter((child) => child.type === ElementType.Run)
        .map((child) => (child as RunElement).text)
        .join('')
        .trim();
      if (paragraphText.length > 0) {
        textParts.push(paragraphText);
      }
    });

    return textParts.join('\n');
  }

  private getSelectedRunPathsFromTextSelection(): number[][] {
    if (!this.activeSession) {
      return [];
    }

    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) {
      return [];
    }

    const selection = window.getSelection();
    const liveRunPaths = selection ? this.resolveSelectedRunPathsFromSelection(renderedDocument, selection) : [];
    if (liveRunPaths.length > 0) {
      this.lastSelectedRunPaths = liveRunPaths;
      return liveRunPaths;
    }

    if (selection && selection.rangeCount > 0 && !selection.isCollapsed) {
      const selectedParagraphIndexes = this.selectionController.resolveParagraphIndexesFromSelectionRange(selection, renderedDocument);
      const rangeRunPaths = this.getRunPathsForParagraphIndexes(selectedParagraphIndexes);
      if (rangeRunPaths.length > 0) {
        this.lastSelectedRunPaths = rangeRunPaths;
        return rangeRunPaths;
      }
    }

    const selectedParagraphIndexes = this.getSelectedParagraphIndexes();
    if (selectedParagraphIndexes.length > 1) {
      const paragraphRunPaths = this.getRunPathsForParagraphIndexes(selectedParagraphIndexes);
      if (paragraphRunPaths.length > 0) {
        this.lastSelectedRunPaths = paragraphRunPaths;
        return paragraphRunPaths;
      }
    }

    return [...this.lastSelectedRunPaths];
  }

  private getSelectedRunRangesFromTextSelection(): IRunSelectionRange[] {
    if (!this.activeSession) {
      return [];
    }

    const renderedDocument = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (!renderedDocument) {
      return [];
    }

    const selection = window.getSelection();
    if (selection && selection.rangeCount > 0 && !selection.isCollapsed) {
      const liveRanges = this.resolveSelectedRunRangesFromSelection(renderedDocument, selection);
      if (liveRanges.length > 0) {
        return liveRanges;
      }
    }

    const fallbackPaths = this.getSelectedRunPathsFromTextSelection();
    return fallbackPaths.map((path) => {
      const model = this.activeSession?.getModel();
      const run = model ? this.resolveRunAtPath(model, path) : null;
      const fullLength = run?.text.length ?? 0;
      return { path, startOffset: 0, endOffset: fullLength, fullLength };
    });
  }

  private resolveSelectedRunRangesFromSelection(renderedDocument: HTMLElement, selection: Selection): IRunSelectionRange[] {
    if (!this.activeSession || selection.rangeCount === 0 || selection.isCollapsed) {
      return [];
    }

    const range = selection.getRangeAt(0);
    const runNodes = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
    const results: IRunSelectionRange[] = [];
    const model = this.activeSession.getModel();

    runNodes.forEach((runNode) => {
      const path = parseWordPath(runNode.dataset.docPath);
      if (!path || path.length < 2) {
        return;
      }

      if (!range.intersectsNode(runNode)) {
        return;
      }

      const runCandidate = this.resolveRunAtPath(model, path);
      if (!runCandidate) {
        return;
      }

      const run = runCandidate;
      const fullLength = run.text.length;
      const textNode = this.findTextNode(runNode);

      let startOffset = 0;
      let endOffset = fullLength;

      if (textNode) {
        if (range.startContainer === textNode || range.startContainer === runNode) {
          startOffset = Math.min(range.startOffset, fullLength);
        }

        if (range.endContainer === textNode || range.endContainer === runNode) {
          endOffset = Math.min(range.endOffset, fullLength);
        }
      }

      results.push({
        path,
        startOffset,
        endOffset,
        fullLength,
      });
    });

    results.sort((a, b) => (a.path[0] - b.path[0]) || (a.path[1] - b.path[1]));
    return results;
  }

  private findTextNode(element: HTMLElement): Text | null {
    for (let i = 0; i < element.childNodes.length; i++) {
      const child = element.childNodes[i];
      if (child.nodeType === Node.TEXT_NODE) {
        return child as Text;
      }
    }

    return null;
  }

  private resolveSelectedRunPathsFromSelection(renderedDocument: HTMLElement, selection: Selection): number[][] {
    if (!this.activeSession || selection.rangeCount === 0 || selection.isCollapsed) {
      return [];
    }

    const range = selection.getRangeAt(0);
    const runNodes = renderedDocument.querySelectorAll<HTMLElement>('[data-doc-type="run"]');
    const runPathKeys = new Set<string>();
    const model = this.activeSession.getModel();

    runNodes.forEach((runNode) => {
      const path = parseWordPath(runNode.dataset.docPath);
      if (!path || path.length < 2) {
        return;
      }

      if (!range.intersectsNode(runNode)) {
        return;
      }

      const runCandidate = this.resolveRunAtPath(model, path);
      if (!runCandidate) {
        return;
      }

      runPathKeys.add(path.join('.'));
    });

    return Array.from(runPathKeys)
      .map((key) => parseWordPath(key))
      .filter((path): path is number[] => Array.isArray(path) && path.length >= 2)
      .sort((a, b) => {
        for (let i = 0; i < Math.min(a.length, b.length); i++) {
          if (a[i] !== b[i]) return a[i] - b[i];
        }
        return a.length - b.length;
      });
  }

  private shouldEnableInlineStyle(style: InlineStyleCommand, runPaths: readonly (readonly number[])[]): boolean {
    if (!this.activeSession || runPaths.length === 0) {
      return true;
    }

    const model = this.activeSession.getModel();
    const allEnabled = runPaths.every((path) => {
      const run = this.resolveRunAtPath(model, path);
      if (!run) {
        return false;
      }

      const runStyle = run.style;
      if (style === 'bold') {
        return runStyle.fontWeight === '700' || runStyle.fontWeight === 'bold';
      }

      if (style === 'italic') {
        return runStyle.fontStyle === 'italic';
      }

      if (style === 'underline') {
        return runStyle.textDecoration?.includes('underline') ?? false;
      }

      if (style === 'strikethrough') {
        return runStyle.textDecoration?.includes('line-through') ?? false;
      }

      if (style === 'subscript') {
        return runStyle.verticalAlign === 'sub';
      }

      if (style === 'superscript') {
        return runStyle.verticalAlign === 'super';
      }

      return false;
    });

    return !allEnabled;
  }

  private buildRangeAwareStyleCommands(
    ranges: readonly IRunSelectionRange[],
    style: Partial<import('./interfaces').IStyleProperties>,
  ): IEditCommand[] {
    const sorted = [...ranges].sort(
      (a, b) => (b.path[0] - a.path[0]) || (b.path[1] - a.path[1]),
    );

    return sorted.map((range) => {
      const isPartial = range.startOffset > 0 || range.endOffset < range.fullLength;
      if (isPartial) {
        return {
          type: 'styleRunRange' as const,
          path: range.path,
          startOffset: range.startOffset,
          endOffset: range.endOffset,
          style,
        };
      }

      return {
        type: 'styleRunRange' as const,
        path: range.path,
        startOffset: 0,
        endOffset: range.fullLength,
        style,
      };
    });
  }

  private buildRangeAwareInlineStyleCommands(
    ranges: readonly IRunSelectionRange[],
    style: InlineStyleCommand,
    enabled: boolean,
  ): IEditCommand[] {
    const styleProps = resolveInlineStyleProperties(style, enabled);

    return this.buildRangeAwareStyleCommands(ranges, styleProps);
  }

  private getRunPathsForParagraphIndexes(paragraphIndexes: readonly number[]): [number, number][] {
    if (!this.activeSession) {
      return [];
    }

    const runPaths: [number, number][] = [];
    for (const paragraphIndex of paragraphIndexes) {
      const paragraph = this.activeSession.getModel().body[paragraphIndex];
      if (!paragraph || paragraph.type !== ElementType.Paragraph) {
        continue;
      }

      paragraph.children.forEach((child, childIndex) => {
        if (child.type === ElementType.Run) {
          runPaths.push([paragraphIndex, childIndex]);
        }
      });
    }

    return runPaths;
  }

  private createParagraphRangeSelection(startIndex: number, endIndex: number): number[] {
    if (!this.activeSession) {
      return [];
    }

    const rangeStart = Math.min(startIndex, endIndex);
    const rangeEnd = Math.max(startIndex, endIndex);
    const indexes: number[] = [];

    for (let index = rangeStart; index <= rangeEnd; index++) {
      const bodyElement = this.activeSession.getModel().body[index];
      // Include all body element types (paragraphs, tables, etc.) in the range.
      if (bodyElement) {
        indexes.push(index);
      }
    }

    return indexes;
  }

  private isParagraphContentEmpty(paragraph: ParagraphElement): boolean {
    if (paragraph.children.length === 0) {
      return true;
    }

    return paragraph.children.every((child) => {
      if (child.type === ElementType.Run) {
        return (child as RunElement).text.trim().length === 0;
      }

      if (child.type === ElementType.Hyperlink) {
        const hyperlink = child as HyperlinkElement;
        return hyperlink.children.every((hyperlinkChild) => (
          hyperlinkChild.type === ElementType.Run
          && (hyperlinkChild as RunElement).text.trim().length === 0
        ));
      }

      return false;
    });
  }

  private renderActiveDocument(): void {
    if (!this.activeSession || !this.activeFileName) {
      return;
    }

    if (this.activeSession.getModel().body.length === 0) {
      this.activeSession.execute({ type: 'insertParagraph', index: 0, text: '' });
      this.selectedPath = [0, 0];
      this.selectedType = ElementType.Run;
      this.selectedParagraphIndexes = [0];
      this.lastParagraphRangeSelection = [0];
      this.pendingFocusPath = [0, 0];
    }

    // Phase 2: Pause mutation observer during model-driven DOM updates
    this.mutationSync.pause();

    const newModel = this.activeSession.getModel();

    // Phase 3: Try targeted DOM patch if only content changed (no structural changes).
    // Skip the fast path when edit mode has changed — that requires full applyEditorMode
    // and toolbar update which the reconciler path doesn't perform.
    const existingRendered = this.rootElement.querySelector<HTMLElement>('.docx-pages');
    if (
      existingRendered
      && this.lastRenderedModel
      && !this.pendingFocusPath
      && this.editMode === this.lastRenderedEditMode
      && this.reconciler.canPatch(this.lastRenderedModel, newModel)
    ) {
      this.reconciler.patch(existingRendered, this.lastRenderedModel, newModel);
      this.contentEditableController.refreshRunStyles(existingRendered, this.editMode);
      this.lastRenderedModel = newModel;
      this.documentViewer.setUndoRedoState(this.activeSession.canUndo(), this.activeSession.canRedo());
      this.refreshSelectionUi(existingRendered);
      this.mutationSync.resume();
      return;
    }

    // Full re-render fallback
    const rendered = this.documentService.renderDocument(newModel);
    this.applyEditorMode(rendered);
    this.bindDocumentInteractions(rendered);

    this.wordObjectSelector.hide();
    this.documentViewer.show(this.activeFileName, rendered);
    this.documentViewer.setEditMode(this.editMode);
    this.documentViewer.setUndoRedoState(this.activeSession.canUndo(), this.activeSession.canRedo());
    this.restorePendingFocus(rendered);
    this.refreshSelectionUi(rendered);
    this.lastRenderedModel = newModel;
    this.lastRenderedEditMode = this.editMode;
    this.mutationSync.resume();
  }

  private restorePendingFocus(renderedDocument: HTMLElement): void {
    if (!this.editMode || !this.pendingFocusPath) {
      return;
    }

    const selector = `[data-doc-path="${this.pendingFocusPath.join('.')}"]`;
    const focusTarget = renderedDocument.querySelector<HTMLElement>(selector);
    // In the single-host model, individual runs aren't contenteditable —
    // check if the element is inside a contenteditable host instead.
    const isEditable = focusTarget?.isContentEditable
      ?? focusTarget?.closest<HTMLElement>('[contenteditable="true"]') !== null;
    if (!focusTarget || !isEditable) {
      this.pendingFocusPath = null;
      return;
    }

    const placeCaretAtEnd = (): void => {
      const selection = window.getSelection();
      if (!selection) {
        return;
      }

      selection.removeAllRanges();
      const range = document.createRange();
      range.selectNodeContents(focusTarget);
      range.collapse(false);
      selection.addRange(range);
    };

    focusTarget.focus();
    placeCaretAtEnd();

    queueMicrotask(() => {
      if (document.activeElement !== focusTarget) {
        focusTarget.focus();
      }
      placeCaretAtEnd();
    });

    window.setTimeout(() => {
      if (document.activeElement !== focusTarget) {
        focusTarget.focus();
      }
      placeCaretAtEnd();
    }, 0);

    this.selectedPath = [...this.pendingFocusPath];
    this.selectedType = ElementType.Run;
    this.selectedParagraphIndexes = [this.pendingFocusPath[0]];
    this.lastParagraphRangeSelection = [this.pendingFocusPath[0]];
    this.pendingFocusPath = null;
  }

  private bindDocumentInteractions(renderedDocument: HTMLElement): void {
    if (this.detachSelectionListener) {
      this.detachSelectionListener();
      this.detachSelectionListener = null;
    }

    const onDblClick = (event: MouseEvent): void => {
      if (!this.editMode) return;
      const target = event.target as HTMLElement;
      // Handle chart double-click
      const chartHost = target.closest<HTMLElement>('[data-user-chart="true"]');
      if (chartHost) {
        const docPath = chartHost.dataset.docPath;
        if (docPath) {
          const path = parseWordPath(docPath);
          if (path && path.length >= 2) {
            this.openWordChartConfigDialog(path);
            event.preventDefault();
            event.stopPropagation();
            return;
          }
        }
      }
      // Handle image double-click
      const imageHost = target.closest<HTMLElement>('[data-doc-type="image"]');
      if (imageHost) {
        const docPath = imageHost.dataset.docPath;
        if (docPath) {
          const path = parseWordPath(docPath);
          if (path && path.length >= 2) {
            this.openWordImageSettingsDialog(path as [number, number], imageHost);
            event.preventDefault();
            event.stopPropagation();
            return;
          }
        }
      }

      // Handle shape double-click
      const shapeHost = target.closest<HTMLElement>('[data-doc-type="shape"]');
      if (shapeHost?.dataset.docPath) {
        const path = parseWordPath(shapeHost.dataset.docPath);
        if (path && path.length >= 2) {
          this.openWordShapeSettingsDialog([path[0], path[1]]);
          event.preventDefault();
          event.stopPropagation();
          return;
        }
      }
    };
    renderedDocument.addEventListener('dblclick', onDblClick, true);

    const controller = new WordInteractionController(this.createInteractionControllerHost());
    const detachController = controller.bind(renderedDocument);

    this.detachSelectionListener = () => {
      renderedDocument.removeEventListener('dblclick', onDblClick, true);
      detachController();
    };
  }

  private createInteractionControllerHost(): WordInteractionControllerHost {
    return {
      getEditMode: () => this.editMode,
      getActiveSession: () => this.activeSession,
      getDraggedImagePath: () => this.draggedImagePath,
      setDraggedImagePath: (path) => {
        this.draggedImagePath = path;
      },
      getDraggedChartPath: () => this.draggedChartPath,
      setDraggedChartPath: (path) => {
        this.draggedChartPath = path;
      },
      getParagraphDragSelectionStartIndex: () => this.paragraphDragSelectionStartIndex,
      setParagraphDragSelectionStartIndex: (index) => {
        this.paragraphDragSelectionStartIndex = index;
      },
      getIsParagraphDragSelecting: () => this.isParagraphDragSelecting,
      setIsParagraphDragSelecting: (value) => {
        this.isParagraphDragSelecting = value;
      },
      getSelectedTableCellPaths: () => this.selectedTableCellPaths,
      getSelectedParagraphIndexes: () => this.getSelectedParagraphIndexes(),
      setSelectedPath: (path) => {
        this.selectedPath = path;
      },
      setSelectedType: (type) => {
        this.selectedType = type;
      },
      setSelectedParagraphIndexes: (indexes) => {
        this.selectedParagraphIndexes = indexes;
      },
      setLastParagraphRangeSelection: (indexes) => {
        this.lastParagraphRangeSelection = indexes;
      },
      setLastSelectedRunPaths: (paths) => {
        this.lastSelectedRunPaths = paths;
      },
      clearTableSelections: () => {
        this.selectedTableCellPaths = [];
        this.selectedTableRowPaths = [];
        this.selectedTableColumnSelection = null;
      },
      resolveSelectedParagraphIndexes: (doc, target) => this.selectionController.resolveSelectedParagraphIndexes(doc, target),
      resolveSelectedRunPathsFromSelection: (doc, selection) => this.resolveSelectedRunPathsFromSelection(doc, selection),
      resolveParagraphIndexFromTarget: (doc, target) => this.selectionController.resolveParagraphIndexFromTarget(doc, target),
      resolveSelectionTarget: (doc, target) => this.selectionController.resolveSelectionTarget(doc, target),
      createParagraphRangeSelection: (start, end) => this.createParagraphRangeSelection(start, end),
      captureSelectionState: (doc, target) => this.selectionController.captureSelectionState(doc, target),
      refreshSelectionUi: (doc) => this.refreshSelectionUi(doc),
      hideTableContextMenu: () => this.hideTableContextMenu(),
      showTableContextMenu: (clientX, clientY) => this.showTableContextMenu(clientX, clientY),
      captureTableSelectionFromPointer: (target, multiSelect, selectColumn, selectRow) => this.tableSelectionController.captureTableSelectionFromPointer(target, multiSelect, selectColumn, selectRow),
      selectTableCellRange: (anchorPath, targetPath, additive) => this.tableSelectionController.selectTableCellRange(anchorPath, targetPath, additive),
      getSelectedImagePath: () => this.getSelectedImagePath(),
      getSelectedShapePath: () => this.getSelectedShapePath(),
      getSelectedChartPath: () => this.getSelectedChartPath(),
      getSelectedTableIndex: () => this.getSelectedTableIndex(),
      hasExpandedSelectionInDocument: () => this.selectionController.hasExpandedSelectionInDocument(),
      deleteSelectedImage: () => this.deleteSelectedImage(),
      deleteSelectedShape: () => this.deleteSelectedShape(),
      deleteSelectedChart: () => this.deleteSelectedChart(),
      deleteSelectedTable: () => this.deleteSelectedTable(),
      isParagraphContentEmpty: (paragraph) => this.isParagraphContentEmpty(paragraph),
      deleteSelectedParagraph: () => this.deleteSelectedParagraph(),
      deleteSelectedBodyElements: () => this.deleteSelectedBodyElements(),
      deleteTextRange: (sp, sr, sc, ep, er, ec) => this.deleteTextRange(sp, sr, sc, ep, er, ec),
      insertLineBreakAfterSelection: () => this.insertLineBreakAfterSelection(),
      insertParagraphAfterSelection: () => this.insertParagraphAfterSelection(),
      executeCommand: (command) => this.executeCommand(command),
    };
  }

  private createContentEditableControllerHost(): ContentEditableControllerHost {
    return {
      getEditMode: () => this.editMode,
      getActiveSession: () => this.activeSession,
      getRenderedDocument: () => this.rootElement.querySelector<HTMLElement>('.docx-pages'),
      executeCommand: (command) => this.executeCommand(command),
      insertParagraphAfterSelection: () => this.insertParagraphAfterSelection(),
      splitParagraphAtCaret: (pi, ri, co) => this.splitParagraphAtCaret(pi, ri, co),
      insertLineBreakAfterSelection: () => this.insertLineBreakAfterSelection(),
      deleteTextRange: (sp, sr, sc, ep, er, ec) => this.deleteTextRange(sp, sr, sc, ep, er, ec),
      deleteSelectedParagraph: () => this.deleteSelectedParagraph(),
      deleteSelectedBodyElements: () => this.deleteSelectedBodyElements(),
      deleteSelectedImage: () => this.deleteSelectedImage(),
      getSelectedImagePath: () => this.getSelectedImagePath(),
      hasExpandedSelectionInDocument: () => this.selectionController.hasExpandedSelectionInDocument(),
      isParagraphContentEmpty: (paragraph) => this.isParagraphContentEmpty(paragraph),
      setSelectedParagraphIndexes: (indexes) => {
        this.selectedParagraphIndexes = indexes;
      },
      getSelectedParagraphIndexes: () => this.getSelectedParagraphIndexes(),
      setSelectedPath: (path) => {
        this.selectedPath = path;
      },
      setSelectedType: (type) => {
        this.selectedType = type;
      },
      refreshSelectionUi: (doc) => this.refreshSelectionUi(doc),
      captureSelectionState: (doc, target) => this.selectionController.captureSelectionState(doc, target),
    };
  }

  private createMutationSyncHost(): { getActiveSession: () => IDocumentEditSession | null; getEditMode: () => boolean; executeCommand: (command: IEditCommand) => void } {
    return {
      getActiveSession: () => this.activeSession,
      getEditMode: () => this.editMode,
      executeCommand: (command) => {
        if (!this.activeSession) return;
        try {
          this.activeSession.execute(command);
          // No re-render — mutation sync only pushes text changes into the model
        } catch {
          // Silently ignore mutation sync failures
        }
      },
    };
  }

  private createSelectionControllerHost(): WordSelectionControllerHost {
    return {
      getRootElement: () => this.rootElement,
      getActiveSession: () => this.activeSession,
      setSelectedPath: (path) => {
        this.selectedPath = path;
      },
      setSelectedType: (type) => {
        this.selectedType = type;
      },
      setSelectedParagraphIndexes: (indexes) => {
        this.selectedParagraphIndexes = indexes;
      },
      setLastParagraphRangeSelection: (indexes) => {
        this.lastParagraphRangeSelection = indexes;
      },
      setLastSelectedRunPaths: (paths) => {
        this.lastSelectedRunPaths = paths;
      },
      clearTableSelections: () => {
        this.selectedTableCellPaths = [];
        this.selectedTableRowPaths = [];
        this.selectedTableColumnSelection = null;
      },
    };
  }

  private createTableSelectionControllerHost(): TableSelectionControllerHost {
    return {
      parsePath: (rawPath) => parseWordPath(rawPath),
      getRootElement: () => this.rootElement,
      getTableCellType: () => ElementType.TableCell,
      getTableRowType: () => ElementType.TableRow,
      getSelectedTableCellPaths: () => this.selectedTableCellPaths,
      setSelectedTableCellPaths: (paths) => {
        this.selectedTableCellPaths = paths;
      },
      getSelectedTableRowPaths: () => this.selectedTableRowPaths,
      setSelectedTableRowPaths: (paths) => {
        this.selectedTableRowPaths = paths;
      },
      getSelectedTableColumnSelection: () => this.selectedTableColumnSelection,
      setSelectedTableColumnSelection: (selection) => {
        this.selectedTableColumnSelection = selection;
      },
      getSelectedTableCellPath: () => this.getSelectedTableCellPath(),
      setSelectedPath: (path) => {
        this.selectedPath = path;
      },
      setSelectedType: (type) => {
        this.selectedType = type;
      },
      setSelectedParagraphIndexes: (indexes) => {
        this.selectedParagraphIndexes = indexes;
      },
      setLastParagraphRangeSelection: (indexes) => {
        this.lastParagraphRangeSelection = indexes;
      },
      refreshSelectionUi: (renderedDocument) => this.refreshSelectionUi(renderedDocument),
    };
  }
  private activateWordTableEditor(tableIndex: number, renderedDocument: HTMLElement): void {
    if (!this.activeSession) return;
    const model = this.activeSession.getModel();
    const table = model.body[tableIndex];
    if (!table || table.type !== ElementType.Table) return;

    if (this.activeWordTableEditor) {
      this.deactivateWordTableEditor();
      return;
    }

    const tableWrapperEl = renderedDocument.querySelector<HTMLElement>(
      `[data-doc-path="${tableIndex}"][data-doc-type="table"]`,
    );
    if (!tableWrapperEl) return;

    const { width: tableWidthPx } = tableWrapperEl.getBoundingClientRect();
    const data = tableElementToEditorData(table as TableElement, tableWidthPx);

    this.activeWordTableEditorIndex = tableIndex;
    this.activeWordTableEditorData = data;
    this.activeWordTableEditorHost = tableWrapperEl;
    this.setTableEditorHostScrollbars(tableWrapperEl, true);
    tableWrapperEl.innerHTML = '';

    const toolbarHost = document.createElement('div');
    toolbarHost.className = 'word-table-editor-toolbar-host';
    const editorHost = document.createElement('div');
    editorHost.className = 'word-table-editor-host';
    tableWrapperEl.append(toolbarHost, editorHost);

    const parseCssLength = (value: string | undefined): number => {
      if (!value) return 0;
      const normalized = value.trim().toLowerCase();
      if (normalized.endsWith('px')) {
        const px = Number.parseFloat(normalized.slice(0, -2));
        return Number.isFinite(px) ? px : 0;
      }
      if (normalized.endsWith('pt')) {
        const pt = Number.parseFloat(normalized.slice(0, -2));
        return Number.isFinite(pt) ? (pt * 96) / 72 : 0;
      }
      const numeric = Number.parseFloat(normalized);
      return Number.isFinite(numeric) ? numeric : 0;
    };

    this.activeWordTableEditor = new TableEditor(editorHost, {
      data,
      editable: true,
      resizable: true,
      showMiniToolbar: false,
      moveHandlePlacement: 'first-row-last-cell-top',
      onMoveTable: (deltaXPx, deltaYPx) => {
        if (!this.activeSession || this.activeWordTableEditorIndex === null) return;
        const currentTable = this.activeSession.getModel().body[this.activeWordTableEditorIndex];
        if (!currentTable || currentTable.type !== ElementType.Table) return;

        const currentLeft = parseCssLength(currentTable.style.marginLeft);
        const currentTop = parseCssLength(currentTable.style.marginTop);
        const nextLeft = Math.round(currentLeft + deltaXPx);
        const nextTop = Math.round(currentTop + deltaYPx);

        this.executeCommand({
          type: 'setTableMargin',
          tableIndex: this.activeWordTableEditorIndex,
          marginLeft: `${nextLeft}px`,
          marginTop: `${nextTop}px`,
        });
      },
      onChange: (e) => {
        this.activeWordTableEditorData = e.data;
      },
      onSelectionChange: () => {
        const rendered = this.rootElement.querySelector<HTMLElement>('.docx-pages');
        if (rendered) {
          this.refreshSelectionUi(rendered);
        }
      },
    });

    this.activeWordTableToolbar = new TableToolbar({
      table: this.activeWordTableEditor,
      container: toolbarHost,
      onSelectionChange: () => undefined,
    });
    this.activeWordTableToolbar.render();

    const onDocMouseDown = (e: MouseEvent): void => {
      if (tableWrapperEl.contains(e.target as Node)) return;
      this.deactivateWordTableEditor();
    };
    const onDocKeyDown = (e: KeyboardEvent): void => {
      const target = e.target;
      const targetInsideTable = target instanceof Node && tableWrapperEl.contains(target);
      if (e.key === 'Escape' && !targetInsideTable) {
        e.preventDefault();
        this.deactivateWordTableEditor();
      }
    };
    document.addEventListener('mousedown', onDocMouseDown, true);
    document.addEventListener('keydown', onDocKeyDown, true);
    this.activeWordTableEditorCleanup = () => {
      document.removeEventListener('mousedown', onDocMouseDown, true);
      document.removeEventListener('keydown', onDocKeyDown, true);
    };
  }

  private deactivateWordTableEditor(): void {
    if (!this.activeWordTableEditor || this.activeWordTableEditorIndex === null) return;

    if (this.activeWordTableEditorHost) {
      this.setTableEditorHostScrollbars(this.activeWordTableEditorHost, false);
    }

    if (this.activeWordTableEditorCleanup) {
      this.activeWordTableEditorCleanup();
      this.activeWordTableEditorCleanup = null;
    }

    const latestData = this.activeWordTableEditorData;
    const tableIndex = this.activeWordTableEditorIndex;

    this.activeWordTableToolbar?.destroy();
    this.activeWordTableToolbar = null;
    this.activeWordTableEditor.destroy();
    this.activeWordTableEditor = null;
    this.activeWordTableEditorHost = null;
    this.activeWordTableEditorIndex = null;
    this.activeWordTableEditorData = null;

    if (!this.activeSession || !latestData) {
      this.renderActiveDocument();
      return;
    }

    const table = this.activeSession.getModel().body[tableIndex];
    if (table?.type !== ElementType.Table) {
      this.renderActiveDocument();
      return;
    }

    const textCommands = editorDataToCellTextCommands(latestData, table as TableElement, tableIndex);
    const dimensionCommands = editorDataToDimensionCommands(latestData, table as TableElement, tableIndex);
    const commands = [...dimensionCommands, ...textCommands];
    if (commands.length > 0) {
      this.executeCommands(commands);
    } else {
      this.renderActiveDocument();
    }
  }

  private setTableEditorHostScrollbars(host: HTMLElement, editing: boolean): void {
    if (editing) {
      host.dataset.prevOverflow = host.style.overflow;
      host.dataset.prevOverflowX = host.style.overflowX;
      host.dataset.prevOverflowY = host.style.overflowY;
      host.style.overflow = 'hidden';
      host.style.overflowX = 'hidden';
      host.style.overflowY = 'hidden';
      return;
    }

    host.style.overflow = host.dataset.prevOverflow ?? '';
    host.style.overflowX = host.dataset.prevOverflowX ?? '';
    host.style.overflowY = host.dataset.prevOverflowY ?? '';
    delete host.dataset.prevOverflow;
    delete host.dataset.prevOverflowX;
    delete host.dataset.prevOverflowY;
  }

  private applyEditorMode(renderedDocument: HTMLElement): void {
    if (this.detachTableResizers) {
      this.detachTableResizers();
      this.detachTableResizers = null;
    }

    // Phase 1: Delegate to ContentEditableController which sets contenteditable
    // on page-body level instead of individual runs
    this.contentEditableController.applyEditableHost(renderedDocument, this.editMode);

    // Phase 2: Start observing DOM mutations for text sync
    this.mutationSync.disconnect();
    if (this.editMode) {
      this.mutationSync.observe(renderedDocument);
    }

    this.detachTableResizers = WordTableResizer.attach(renderedDocument, this.editMode, {
      onColumnResize: (tableIndex, columnIndex, widthPx) => {
        this.executeCommand({
          type: 'setTableColumnWidth',
          tableIndex,
          columnIndex,
          width: `${Math.max(24, widthPx)}px`,
        });
      },
      onRowResize: (tableIndex, rowIndex, heightPx) => {
        this.executeCommand({
          type: 'setTableRowHeight',
          tableIndex,
          rowIndex,
          height: `${Math.max(20, heightPx)}px`,
          heightRule: 'exact',
        });
      },
    });
  }

  private applySelectionHighlight(renderedDocument: HTMLElement): void {
    renderedDocument.querySelectorAll('.docx-selected-node').forEach((element) => {
      element.classList.remove('docx-selected-node');
    });

    // In non-edit mode always highlight selected body elements.
    // In edit mode highlight when more than one element is selected (multi-element block selection).
    if (!this.editMode || this.selectedParagraphIndexes.length > 1) {
      for (const paragraphIndex of this.selectedParagraphIndexes) {
        const paragraphSelector = `[data-doc-path="${paragraphIndex}"]`;
        const paragraphElement = renderedDocument.querySelector<HTMLElement>(paragraphSelector);
        paragraphElement?.classList.add('docx-selected-node');
      }
    }

    if (this.selectedPath) {
      const selector = '[data-doc-path="' + this.selectedPath.join('.') + '"]';
      const selectedElement = renderedDocument.querySelector<HTMLElement>(selector);
      // In edit mode, never highlight a paragraph or table cell element — the user should not
      // perceive selection boundaries while typing. Only non-paragraph, non-cell elements
      // (images, shapes, runs) get the highlight.
      const suppressInEditMode =
        this.editMode &&
        (selectedElement?.dataset.docType === ElementType.Paragraph ||
          selectedElement?.dataset.docType === ElementType.TableCell);
      if (!suppressInEditMode) {
        selectedElement?.classList.add('docx-selected-node');
      }
    }

    // In edit mode with a single cell selected, suppress the cell highlight so the user
    // does not perceive an intrusive selection box while typing inside the cell.
    // Multi-cell selections always get highlighted so the selection range remains visible.
    if (!this.editMode || this.selectedTableCellPaths.length > 1) {
      this.selectedTableCellPaths.forEach((path) => {
        const selector = `[data-doc-path="${path.join('.')}"]`;
        renderedDocument.querySelector<HTMLElement>(selector)?.classList.add('docx-selected-node');
      });
    }

    if (!this.editMode || this.selectedTableRowPaths.length > 1) {
      this.selectedTableRowPaths.forEach((path) => {
        const selector = `[data-doc-path="${path.join('.')}"]`;
        renderedDocument.querySelector<HTMLElement>(selector)?.classList.add('docx-selected-node');
      });
    }

    // In edit mode with a single cell selected, the column selection is an implicit anchor
    // (set automatically when clicking any cell) — not an explicit user column selection.
    // Suppress the column highlight to avoid highlighting all cells in the column unexpectedly.
    const suppressColumnHighlight = this.editMode && this.selectedTableCellPaths.length <= 1;
    if (this.selectedTableColumnSelection && !suppressColumnHighlight) {
      const { tableIndex, columnIndexes } = this.selectedTableColumnSelection;
      columnIndexes.forEach((columnIndex) => {
        const selector = `[data-doc-path^="${tableIndex}."][data-doc-path$=".${columnIndex}"]`;
        renderedDocument.querySelectorAll<HTMLElement>(selector).forEach((element) => {
          if (element.dataset.docType === ElementType.TableCell) {
            element.classList.add('docx-selected-node');
          }
        });
      });
    }
  }

  private refreshSelectionUi(renderedDocument: HTMLElement): void {
    this.applySelectionHighlight(renderedDocument);
    this.showObjectSelectorForSelected(renderedDocument);
    const windowsMlSupported = Boolean(window.electronAPI?.summarizeWithWindowsMl);
    this.documentViewer.syncSelectionState(
      this.buildToolbarSelectionState(renderedDocument),
      this.isSelectionInsideTable(),
      this.selectedTableCellPaths.length > 1,
      this.isSelectedTableCellMerged(),
      this.getToolbarThemeColors(),
      windowsMlSupported,
      this.windowsMlHardwareAvailable,
      this.activeWordTableEditor?.getAnchorBorderColor() ?? '#111827',
      this.activeWordTableEditor?.getAnchorBorderStyle() ?? 'solid',
    );
  }

  private getToolbarThemeColors(): Record<string, string> | null {
    const themeColorMap = this.activeSession?.getModel().themeColorMap;
    if (!themeColorMap || themeColorMap.size === 0) {
      return null;
    }

    return Object.fromEntries(themeColorMap.entries());
  }

  private showObjectSelectorForSelected(renderedDocument: HTMLElement): void {
    this.wordObjectSelector.hide();

    if (!this.editMode) return;

    const imagePath = this.getSelectedImagePath();
    const shapePath = !imagePath ? this.getSelectedShapePath() : null;
    const chartPath = (!imagePath && !shapePath) ? this.getSelectedChartPath() : null;
    const selectedPath = imagePath ?? shapePath ?? chartPath;
    if (!selectedPath || !this.activeSession) return;

    const host = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${selectedPath.join('.')}"]`);
    if (!host) return;

    host.style.position = host.style.position || 'relative';

    const child = this.getElementAtPath(selectedPath);
    const currentRotation =
      child?.type === ElementType.Image ? (child as ImageElement).rotation :
      child?.type === ElementType.Shape ? (child as any).rotation ?? 0 :
      child?.type === ElementType.Chart ? (child as ChartElement).rotation ?? 0 : 0;

    this.wordObjectSelector.show(host, currentRotation, {
      onResizeEnd: (w, h) => {
        if (imagePath) {
          this.executeCommand({ type: 'resizeImage', path: imagePath, widthPx: w, heightPx: h });
        } else if (shapePath) {
          this.executeCommand({ type: 'resizeShape', path: shapePath, widthPx: w, heightPx: h });
        } else if (chartPath) {
          this.executeCommand({ type: 'resizeChart', path: chartPath, widthPx: w, heightPx: h });
        }
      },
      onRotateEnd: (degrees) => {
        if (imagePath) {
          this.executeCommand({ type: 'rotateImage', path: imagePath, degrees });
        } else if (shapePath) {
          this.executeCommand({ type: 'rotateShape', path: shapePath, degrees });
        } else if (chartPath) {
          this.executeCommand({ type: 'rotateChart', path: chartPath, degrees });
        }
      },
    });
  }

  private showTableContextMenu(clientX: number, clientY: number): void {
    const menuItems = this.buildTableContextMenuItems();
    this.tableContextMenu.show(menuItems, clientX, clientY);
  }

  private hideTableContextMenu(): void {
    this.tableContextMenu.hide();
  }

  private buildTableContextMenuItems(): Array<{ label: string; enabled: boolean; action: () => void }> {
    const imagePath = this.getSelectedImagePath();
    if (imagePath) {
      return [
        { label: 'Delete Image', enabled: true, action: () => this.deleteSelectedImage() },
      ];
    }

    const shapePath = this.getSelectedShapePath();
    if (shapePath) {
      return [];
    }

    const tableIndex = this.getSelectedTableIndex();
    if (tableIndex === null) {
      return [];
    }

    const cellMultiSelected = this.selectedTableCellPaths.length > 1;

    const requiredItems: Array<{ label: string; enabled: boolean; action: () => void }> = [
      { label: 'Insert Row Before', enabled: true, action: () => this.insertTableRowBeforeSelection() },
      { label: 'Insert Row After', enabled: true, action: () => this.insertTableRowAfterSelection() },
      { label: 'Insert Column Before', enabled: true, action: () => this.insertTableColumnBeforeSelection() },
      { label: 'Insert Column After', enabled: true, action: () => this.insertTableColumnAfterSelection() },
      { label: 'Delete Column', enabled: true, action: () => this.deleteSelectedTableColumn() },
      { label: 'Delete Row', enabled: true, action: () => this.deleteSelectedTableRow() },
      { label: 'Delete Table', enabled: true, action: () => this.deleteSelectedTable() },
    ];

    if (cellMultiSelected) {
      return [
        { label: 'Merge Cells', enabled: true, action: () => this.mergeSelectedTableCells() },
        ...requiredItems,
      ];
    }

    return requiredItems;
  }

  private isSelectionInsideTable(): boolean {
    if (!this.activeSession || !this.selectedPath || this.selectedPath.length < 2) {
      return false;
    }

    const tableCandidate = this.activeSession.getModel().body[this.selectedPath[0]];
    return tableCandidate?.type === ElementType.Table;
  }

  private buildToolbarSelectionState(renderedDocument: HTMLElement): IToolbarSelectionState | null {
    if (!this.activeSession) {
      return null;
    }

    const selectedShape = this.getSelectedShapeElement();
    if (selectedShape) {
      const [paragraphIndex] = selectedShape;
      const paragraphState = this.buildParagraphToolbarState(paragraphIndex, renderedDocument);
      return {
        ...(paragraphState ?? {
          bold: false,
          italic: false,
          underline: false,
          hasShapeSelected: true,
          shapeFillColor: '#3b82f6',
          shapeStrokeColor: '#1e40af',
          shapeStrokeStyle: 'solid' as const,
          fontFamily: 'Calibri',
          fontSize: '11pt',
          color: '#000000',
          highlightColor: '',
          headerLevel: 'normal' as HeaderStyleLevel,
          alignment: 'left' as ParagraphAlignment,
          listType: 'none' as ParagraphListType,
        }),
        ...this.buildShapeToolbarState(selectedShape),
      };
    }

    const paragraphIndexes = this.getSelectedParagraphIndexes();
    if (paragraphIndexes.length === 0) {
      return null;
    }

    const paragraphStates = paragraphIndexes
      .map((index) => this.buildParagraphToolbarState(index, renderedDocument))
      .filter((state): state is IToolbarSelectionState => state !== null);

    if (paragraphStates.length === 0) {
      return null;
    }

    const [first, ...rest] = paragraphStates;
    return rest.reduce((merged, current) => mergeToolbarSelectionState(merged, current), first);
  }

  private buildParagraphToolbarState(paragraphIndex: number, renderedDocument: HTMLElement): IToolbarSelectionState | null {
    if (!this.activeSession) {
      return null;
    }

    const paragraphCandidate = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraphCandidate || paragraphCandidate.type !== ElementType.Paragraph) {
      return null;
    }

    const paragraph = paragraphCandidate as ParagraphElement;
    const firstRun = getFirstRun(paragraph);
    const selectedNode = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${paragraphIndex}"]`);
    const runNode = renderedDocument.querySelector<HTMLElement>(`[data-doc-path="${paragraphIndex}.0"]`);
    const computedStyle = runNode ? window.getComputedStyle(runNode) : (selectedNode ? window.getComputedStyle(selectedNode) : null);
    const runStyle = firstRun?.style ?? {};
    const rawFontFamily = runStyle.fontFamily ?? computedStyle?.fontFamily ?? 'Calibri';
    const rawFontSize = runStyle.fontSize ?? computedStyle?.fontSize ?? '11pt';
    const rawColor = runStyle.color ?? computedStyle?.color ?? '#000000';
    const rawHighlightColor = runStyle.backgroundColor ?? computedStyle?.backgroundColor ?? '';

    const model = this.activeSession.getModel();
    const namedStyles = model.namedStyles ? Array.from(model.namedStyles.values()) : undefined;

    const activeSection = model.sections?.find(
      (s) => paragraphIndex >= s.startBodyIndex && paragraphIndex <= s.endBodyIndex,
    );
    const currentLayout = activeSection?.layout ?? model.layout;

    // Compute word and character counts
    const wordCountStats = countDocumentWords(model);

    return {
      bold: isBoldStyleActive(runStyle.fontWeight, computedStyle?.fontWeight),
      italic: isItalicStyleActive(runStyle.fontStyle, computedStyle?.fontStyle),
      underline: isUnderlineStyleActive(runStyle.textDecoration, computedStyle?.textDecorationLine),
      strikethrough: isStrikethroughStyleActive(runStyle.textDecoration, computedStyle?.textDecorationLine),
      subscript: isSubscriptStyleActive(runStyle.verticalAlign, computedStyle?.verticalAlign),
      superscript: isSuperscriptStyleActive(runStyle.verticalAlign, computedStyle?.verticalAlign),
      hasShapeSelected: false,
      shapeFillColor: '#3b82f6',
      shapeStrokeColor: '#1e40af',
      shapeStrokeStyle: 'solid',
      fontFamily: normalizeFontFamily(rawFontFamily),
      fontSize: normalizeFontSize(rawFontSize),
      color: normalizeColor(rawColor),
      highlightColor: rawHighlightColor && rawHighlightColor !== 'rgba(0, 0, 0, 0)' && rawHighlightColor !== 'transparent' ? normalizeColor(rawHighlightColor) : '',
      headerLevel: inferHeaderLevel(paragraph),
      alignment: resolveParagraphAlignment(paragraph),
      listType: getParagraphListType(paragraph),
      namedStyles,
      currentStyleId: paragraph.styleId,
      columnCount: currentLayout?.columnCount ?? 1,
      columnGapPx: currentLayout?.columnGapPx,
      columnSeparator: currentLayout?.columnSeparator,
      wordCount: wordCountStats.words,
      characterCount: wordCountStats.characters,
    };
  }

  private getSelectedShapeElement(): [number, ShapeElement] | null {
    if (!this.activeSession) {
      return null;
    }

    const shapePath = this.getSelectedShapePath();
    if (!shapePath) {
      return null;
    }

    const [paragraphIndex, childIndex] = shapePath;
    const paragraph = this.activeSession.getModel().body[paragraphIndex];
    if (!paragraph || paragraph.type !== ElementType.Paragraph) {
      return null;
    }

    const child = paragraph.children[childIndex];
    if (!child || child.type !== ElementType.Shape) {
      return null;
    }

    return [paragraphIndex, child as ShapeElement];
  }

  private buildShapeToolbarState(selected: [number, ShapeElement]): Pick<IToolbarSelectionState, 'hasShapeSelected' | 'shapeFillColor' | 'shapeStrokeColor' | 'shapeStrokeStyle'> {
    const [, shape] = selected;
    return {
      hasShapeSelected: true,
      shapeFillColor: shape.style.backgroundColor ?? '#3b82f6',
      shapeStrokeColor: this.resolveShapeStrokeColor(shape.style) ?? '#1e40af',
      shapeStrokeStyle: this.resolveShapeStrokeStyle(shape.style),
    };
  }

  private resolveShapeStrokeColor(style: import('./interfaces').IStyleProperties): string | null {
    if (style.borderColor && style.borderColor.trim().length > 0) {
      return style.borderColor;
    }
    const top = style.borderTop;
    if (!top) return null;
    const parts = top.trim().split(/\s+/);
    return parts.length >= 3 ? (parts[parts.length - 1] ?? null) : null;
  }

  private resolveShapeStrokeStyle(style: import('./interfaces').IStyleProperties): 'none' | 'solid' | 'dash' | 'dot' {
    if (style.borderDash === 'none') return 'none';
    if (style.borderDash === 'dot' || style.borderStyle === 'dotted') return 'dot';
    if (style.borderDash === 'dash' || style.borderStyle === 'dashed') return 'dash';

    const borderTop = (style.borderTop ?? '').toLowerCase();
    if (borderTop.includes(' 0px ') || borderTop.startsWith('0px')) return 'none';
    if (borderTop.includes(' dotted ')) return 'dot';
    if (borderTop.includes(' dashed ')) return 'dash';

    return 'solid';
  }

  private clearActiveDocument(): void {
    if (this.detachSelectionListener) {
      this.detachSelectionListener();
      this.detachSelectionListener = null;
    }

    if (this.detachTableResizers) {
      this.detachTableResizers();
      this.detachTableResizers = null;
    }

    this.contentEditableController.detach();
    this.mutationSync.disconnect();
    this.lastRenderedModel = null;

    this.activeSession = null;
    this.activeFileName = null;
    this.selectedPath = null;
    this.selectedType = null;
    this.selectedParagraphIndexes = [];
    this.lastParagraphRangeSelection = [];
    this.lastSelectedRunPaths = [];
    this.selectedTableCellPaths = [];
    this.selectedTableRowPaths = [];
    this.selectedTableColumnSelection = null;
    this.paragraphDragSelectionStartIndex = null;
    this.isParagraphDragSelecting = false;
    this.hideTableContextMenu();
    this.pendingFocusPath = null;
    this.editMode = false;
    this.documentViewer.syncSelectionState(
      null, false, false, false, null,
      Boolean(window.electronAPI?.summarizeWithWindowsMl),
      this.windowsMlHardwareAvailable,
    );
    this.documentViewer.hide();
  }
}




// ─── Module-level helpers ─────────────────────────────────────────────────

function iterateBodyRuns(
  elements: readonly IDocumentElement[],
  pathPrefix: number[],
  cb: (path: readonly number[], text: string) => void,
): void {
  for (let i = 0; i < elements.length; i++) {
    const el = elements[i];
    const path = [...pathPrefix, i];
    if (el.type === ElementType.Run) {
      const text = (el as RunElement).text;
      if (text) cb(path, text);
    } else if (el.type === ElementType.Paragraph || el.type === ElementType.Hyperlink) {
      iterateBodyRuns(el.children, path, cb);
    } else if (el.type === ElementType.Table) {
      for (let r = 0; r < el.children.length; r++) {
        const row = el.children[r];
        if (row.type !== ElementType.TableRow) continue;
        for (let c = 0; c < row.children.length; c++) {
          const cell = row.children[c];
          if (cell.type !== ElementType.TableCell) continue;
          iterateBodyRuns(cell.children, [...path, r, c], cb);
        }
      }
    }
  }
}

