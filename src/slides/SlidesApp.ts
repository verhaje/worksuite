import { SlidesFindReplaceDialog, type SlidesFindReplaceMode } from './ui/SlidesFindReplaceDialog';
import { PPTXParser } from './parsers/pptx-parser';
import { SlideRenderer } from './renderers/slide-renderer';
import type { ViewerModule, AppShellHooks } from '@/shared/ui/AppShell';
import type { StatusOverlay } from '@/shared/ui/StatusOverlay';
import { Toolbar } from '@/shared/ui/Toolbar';
import { PresentationMode } from './ui/PresentationMode';
import { PrintDialog } from '@/shared/ui/PrintDialog';
import { UndoRedoManager } from '@/shared/UndoRedoManager';
import {
  buildSlidesRibbonTabs,
  buildSlidesToolbarContext,
  DEFAULT_SLIDES_CONTEXT,
} from './ui/SlidesToolbarSections';
import { SlidesPrintSource } from './ui/SlidesPrintSource';
import { EditManager } from './edit/EditManager';
import {
  addSlide,
  duplicateSlide,
  removeSlide,
  removeSlides,
  moveSlide,
  addTextBox,
  addImage,
  addVideo,
  addTable,
  addShape,
  addDiagram,
  addChart,
  removeShape,
  updateShape,
  createBlankSlide,
} from './edit/SlideOperations';
import { PPTXSerializer } from './export/PPTXSerializer';
import type { ParsedSlide, ShapeBase, TextRun, TextContent, BulletInfo, DiagramType, DiagramShape, DiagramNode, TableShape, AnyShape, HeaderFooterSettings, ChartShape, PictureShape } from './types';
import { StaticChartConfigDialog } from '@/shared/chart/StaticChartConfigDialog';
import { ShapePicker } from '@/shared/shapes/ShapePicker';
import { ImageSettingsDialog, type ImageSettingsValues } from '@/shared/ui/ImageSettingsDialog';
import { SlideTemplatePicker } from './ui/SlideTemplatePicker';
import { CastManager } from '@/shared/cast/CastManager';
import { SlidesCastSession } from './cast/SlidesCastSession';
import { TableEditor } from '@/shared/ui/table-editor/TableEditor';
import { tableShapeToEditorData, editorDataToTableShapeParts } from './edit/tableEditorBridge';
import { SlidesTableContextMenu } from './ui/SlidesTableContextMenu';
import { VideoManager } from './edit/VideoManager';
import { ShapePositionPanel } from './edit/ShapePositionPanel';
import { DiagramEditDialog } from './edit/DiagramEditDialog';
import { AnimationEditDialog } from './edit/AnimationEditDialog';
import { SlidesPropertiesDialog } from './ui/SlidesPropertiesDialog';
import { saveFileWithPrompt } from '@/shared/app/FileSaveService';
import { ClipboardManager } from '@/shared/ClipboardManager';
import { WindowsMlTextDialog } from '@/shared/ui/WindowsMlTextDialog';
import { getWindowsMlHardwareAvailable } from '@/shared/app/WindowsMlUtils';
import { SelectionPane } from './edit/SelectionPane';
import { EyedropperTool } from './edit/EyedropperTool';
import { ThemeEditorDialog, type ThemeData } from './ui/ThemeEditorDialog';

export class SlidesApp implements ViewerModule {
  private slides: ParsedSlide[] = [];
  private currentTheme: ThemeData | null = null;
  private layoutTemplates: ParsedSlide[] = [];
  private sourcePptxBuffer: ArrayBuffer | null = null;
  private loadedSlideSnapshots: WeakMap<ParsedSlide, string> = new WeakMap();
  private currentSlideIndex = 0;
  private readonly parser = new PPTXParser();
  private readonly renderer = new SlideRenderer();
  private readonly editManager = new EditManager();
  private readonly serializer = new PPTXSerializer();
  private readonly undoManager = new UndoRedoManager();
  private readonly shapePicker = new ShapePicker();
  private readonly imageSettingsDialog = new ImageSettingsDialog();
  private readonly slideTemplatePicker = new SlideTemplatePicker();
  /** Shape state captured at the start of a drag, used to build the undo command on drag-end. */
  private shapeDragBefore: Partial<ShapeBase> | null = null;
  private zoomScale = 1;
  private readonly zoomStep = 0.15;
  private readonly minZoom = 0.5;
  private readonly maxZoom = 3;

  private container: HTMLElement | null = null;
  private windowsMlHardwareAvailable = true;
  private toolbar: Toolbar | null = null;
  private presentationMode: PresentationMode | null = null;
  private toolbarContainer!: HTMLElement;
  private shellHooks: AppShellHooks | null = null;
  private editMode = false;
  private selectedShapeIdx: number | null = null;
  private selectedShapeIndices: Set<number> = new Set();
  private selectionChangeHandler: (() => void) | null = null;
  private imageFileInput: HTMLInputElement | null = null;
  private replaceImageFileInput: HTMLInputElement | null = null;
  private replaceImageShapeIdx: number | null = null;
  private videoFileInput: HTMLInputElement | null = null;
  private sidebarEl!: HTMLElement;
  private sidebarToggleBtn!: HTMLButtonElement;
  private thumbnailList!: HTMLElement;
  private slideContent!: HTMLElement;
  private slideCounter!: HTMLElement;
  private slideNumberInput!: HTMLInputElement;
  private prevBtn!: HTMLButtonElement;
  private nextBtn!: HTMLButtonElement;
  private firstBtn!: HTMLButtonElement;
  private lastBtn!: HTMLButtonElement;
  private zoomOutBtn!: HTMLButtonElement;
  private zoomInBtn!: HTMLButtonElement;
  private zoomLevelLabel!: HTMLElement;
  private notesPanel!: HTMLElement;
  private notesTextarea!: HTMLTextAreaElement;
  private keyboardHandler: ((e: KeyboardEvent) => void) | null = null;
  private findReplaceDialog: SlidesFindReplaceDialog | null = null;

  // ── Multi-select & clipboard ──────────────────────────────────────────────
  /** Set of slide indices currently selected in the sidebar (always includes currentSlideIndex). */
  private selectedSlideIndices: Set<number> = new Set([0]);
  /** A deep clone of the last copied/cut slide(s), for paste. */
  private copiedSlides: ParsedSlide[] | null = null;

  // ── Sidebar d&d / resize state ────────────────────────────────────────────
  private dragSrcIndex: number | null = null;
  private sidebarResizing = false;

  // ── Active table editor ───────────────────────────────────────────────────
  private activeTableEditor: {
    editor: TableEditor;
    shapeEl: HTMLElement;
    shapeIdx: number;
    before: TableShape;
    onDeactivate: () => void;
  } | null = null;
  private readonly tableRowHeightCache = new Map<string, number[]>();
  private readonly tableContextMenu = new SlidesTableContextMenu();
  private sidebarResizeStartX = 0;
  private sidebarResizeStartWidth = 0;

  // ── Position panel ──────────────────────────────────────────────────────
  private readonly positionPanel = new ShapePositionPanel();
  private readonly diagramEditDialog = new DiagramEditDialog();
  private readonly animationEditDialog = new AnimationEditDialog();
  private readonly slidesPropertiesDialog = new SlidesPropertiesDialog();
  private readonly selectionPane = new SelectionPane();
  private readonly eyedropperTool = new EyedropperTool();
  private readonly themeEditorDialog = new ThemeEditorDialog();
  /** Shape state captured at the start of a panel-input focus for undo. */
  private panelDragBefore: Partial<ShapeBase> | null = null;
  /** Multi-shape state captured at the start of a group drag. */
  private shapeDragBeforeMany: Array<{ shapeIdx: number; beforeShape: Partial<ShapeBase> }> | null = null;

  // ── Cast ──────────────────────────────────────────────────────────────────
  private castSession: SlidesCastSession | null = null;

  constructor(private readonly statusOverlay: StatusOverlay) {
    this.undoManager.onChange = () => this.syncUndoRedoState();
  }

  async mount(container: HTMLElement, file: File): Promise<void> {
    this.container = container;
    this.buildDOM(container);
    this.bindEvents();
    this.undoManager.clear();

    void getWindowsMlHardwareAvailable().then((available) => {
      this.windowsMlHardwareAvailable = available;
    });

    // Auto-collapse sidebar on small screens
    if (window.innerWidth <= 767) {
      this.sidebarEl.closest('.slides-viewer')?.classList.add('sidebar-collapsed');
      this.sidebarToggleBtn.setAttribute('aria-expanded', 'false');
    }

    this.statusOverlay.showLoading('Loading presentation…');
    try {
      const arrayBuffer = await file.arrayBuffer();
      const parsedData = await this.parser.parse(arrayBuffer as any);
      this.slides = parsedData.slides || [];
      
      // Extract theme data
      const themeColors = this.parser.getThemeColors();
      const themeFonts = this.parser.getThemeFonts();
      this.currentTheme = {
        colors: themeColors || {},
        fonts: themeFonts || { majorFont: 'Calibri Light', minorFont: 'Calibri' },
      };
      this.layoutTemplates = await this.parser.getLayoutTemplates();
      this.sourcePptxBuffer = arrayBuffer;
      this.loadedSlideSnapshots = new WeakMap();
      for (const slide of this.slides) {
        this.loadedSlideSnapshots.set(slide, JSON.stringify(slide));
      }
      this.setZoom(1);
      this.renderThumbnails();
      if (this.slides.length > 0) {
        this.displaySlide(0);
      }
    } catch (error) {
      console.error('Error loading PPTX:', error);
      this.statusOverlay.showError('Error loading the presentation. Please check the file.');
    } finally {
      this.statusOverlay.hide();
    }
  }

  unmount(): void {
    if (this.keyboardHandler) {
      document.removeEventListener('keydown', this.keyboardHandler);
      this.keyboardHandler = null;
    }
    if (this.selectionChangeHandler) {
      document.removeEventListener('selectionchange', this.selectionChangeHandler);
      this.selectionChangeHandler = null;
    }
    this.editManager.deactivate();
    if (this.activeTableEditor) {
      this.activeTableEditor.editor.destroy();
      this.activeTableEditor.shapeEl.style.overflow = '';
      this.activeTableEditor = null;
    }
    this.shapePicker.hide();
    this.slideTemplatePicker.hide();
    this.positionPanel.dispose();
    this.diagramEditDialog.dispose();
    this.animationEditDialog.dispose();
    this.slidesPropertiesDialog.dispose();
    this.themeEditorDialog.dispose();
    this.imageFileInput?.remove();
    this.imageFileInput = null;
    this.replaceImageFileInput?.remove();
    this.replaceImageFileInput = null;
    this.videoFileInput?.remove();
    this.videoFileInput = null;
    this.toolbar?.dispose();
    this.toolbar = null;
    this.shellHooks = null;
    this.stopCastSession();
    this.findReplaceDialog?.close();
    this.findReplaceDialog = null;
    this.tableContextMenu.dispose();
    if (this.container) {
      this.container.innerHTML = '';
    }
    this.slides = [];
    this.layoutTemplates = [];
    this.sourcePptxBuffer = null;
    this.loadedSlideSnapshots = new WeakMap();
    this.editMode = false;
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.container = null;
  }

  attachShell(hooks: AppShellHooks): void {
    this.shellHooks = hooks;
    hooks.register({
      hasEdit: true,
      hasSave: true,
      hasPrint: true,
      hasPresent: true,
      onEditToggle: () => {
        this.editMode = !this.editMode;
        this.toolbar?.setEditMode(this.editMode);
        this.applyEditMode(this.editMode);
        this.shellHooks?.syncEditMode(this.editMode);
      },
      onSave: () => this.savePPTX(),
      onUndo: () => this.performUndo(),
      onRedo: () => this.performRedo(),
      onPrint: () => this.openPrintDialog(),
      onPresent: () => this.openPresentation(this.currentSlideIndex),
    });
  }

  async mountNewDocument(container: HTMLElement): Promise<void> {
    this.container = container;
    this.buildDOM(container);
    this.bindEvents();

    const blank = createBlankSlide();
    addTextBox(blank, 'Click to add text');
    this.slides = [blank];
    this.sourcePptxBuffer = null;
    this.loadedSlideSnapshots = new WeakMap();
    this.setZoom(1);
    this.renderThumbnails();
    this.displaySlide(0);

    // Auto-enter edit mode for new documents
    this.editMode = true;
    this.toolbar?.setEditMode(true);
    this.applyEditMode(true);
    this.shellHooks?.syncEditMode(true);
  }

  private buildDOM(container: HTMLElement): void {
    // Toolbar host
    this.toolbarContainer = document.createElement('div');
    this.toolbarContainer.className = 'slides-toolbar-host';
    container.appendChild(this.toolbarContainer);

    // Hidden image file input for inserting images
    this.imageFileInput = document.createElement('input');
    this.imageFileInput.type = 'file';
    this.imageFileInput.accept = 'image/*';
    this.imageFileInput.style.display = 'none';
    this.imageFileInput.addEventListener('change', () => this.onImageFileSelected());
    container.appendChild(this.imageFileInput);

    // Hidden image file input for replacing an existing picture shape
    this.replaceImageFileInput = document.createElement('input');
    this.replaceImageFileInput.type = 'file';
    this.replaceImageFileInput.accept = 'image/*';
    this.replaceImageFileInput.style.display = 'none';
    this.replaceImageFileInput.addEventListener('change', () => this.onReplaceImageFileSelected());
    container.appendChild(this.replaceImageFileInput);

    // Hidden video/audio file input for inserting video
    this.videoFileInput = document.createElement('input');
    this.videoFileInput.type = 'file';
    this.videoFileInput.accept = 'video/*,audio/*';
    this.videoFileInput.style.display = 'none';
    this.videoFileInput.addEventListener('change', () => this.onVideoFileSelected());
    container.appendChild(this.videoFileInput);

    // Mount the position/size panel bar (hidden by default, shown when a shape is selected)
    this.positionPanel.mount(container);
    this.diagramEditDialog.mount(container);
    this.animationEditDialog.mount(container);
    this.slidesPropertiesDialog.mount(container);
    this.selectionPane.mount(container);
    this.themeEditorDialog.mount(container);

    this.toolbar = new Toolbar(this.toolbarContainer, buildSlidesRibbonTabs({
      onToggleBold: () => this.handleToggleBold(),
      onToggleItalic: () => {
        if (this.activeTableEditor) {
          this.activeTableEditor.editor.toggleItalic();
          this.syncToolbarSelection();
          return;
        }
        this.applyFormattingCommand(() => document.execCommand('italic'));
      },
      onToggleUnderline: () => {
        if (this.activeTableEditor) {
          this.activeTableEditor.editor.toggleUnderline();
          this.syncToolbarSelection();
          return;
        }
        this.applyFormattingCommand(() => document.execCommand('underline'));
      },
      onFontFamilyChange: (v) => {
        if (this.activeTableEditor) {
          this.activeTableEditor.editor.setFontFamily(v);
          this.syncToolbarSelection();
          return;
        }
        this.applyFormattingCommand(() => document.execCommand('fontName', false, v));
      },
      onFontFamilyPreview: (v) => this.applyPreviewCommand(() => document.execCommand('fontName', false, v)),
      onFontFamilyPreviewReset: () => { /* restored automatically by FontPickerDropdown */ },
      onFontSizeChange: (v) => {
        if (this.activeTableEditor) {
          this.activeTableEditor.editor.setFontSize(v.endsWith('pt') ? v : `${v}pt`);
          this.syncToolbarSelection();
          return;
        }
        this.applyFormattingCommand(() => {
          // execCommand fontSize uses 1-7; use CSS instead
          document.execCommand('fontSize', false, '7');
          const sels = this.slideContent.querySelectorAll<HTMLElement>('font[size="7"]');
          sels.forEach((el) => {
            el.removeAttribute('size');
            el.style.fontSize = v.endsWith('pt') ? v : `${v}pt`;
          });
        });
      },
      onFontSizePreview: (v) => this.applyPreviewCommand(() => {
        document.execCommand('fontSize', false, '7');
        const sels = this.slideContent.querySelectorAll<HTMLElement>('font[size="7"]');
        sels.forEach((el) => {
          el.removeAttribute('size');
          el.style.fontSize = v.endsWith('pt') ? v : `${v}pt`;
        });
      }),
      onFontSizePreviewReset: () => { /* restored automatically by FontPickerDropdown */ },
      onColorChange: (v) => this.handleColorChange(v),
      onColorPreview: (v) => this.applyPreviewCommand(() => document.execCommand('foreColor', false, v)),
      onHighlightColorChange: (v) => this.handleHighlightChange(v),
      onHighlightColorPreview: (v) => this.applyPreviewCommand(() => document.execCommand('backColor', false, v)),
      onAlignmentChange: (v) => this.handleAlignmentChange(v),
      onListChange: (v) => this.applyListChange(v),
      onIndentList: () => this.applyFormattingCommand(() => document.execCommand('indent')),
      onOutdentList: () => this.applyFormattingCommand(() => document.execCommand('outdent')),
      onWindowsMlSummary: () => {
        void this.openWindowsMlSummaryDialog();
      },
    }, {
      onAddTextBox: () => this.addTextBox(),
      onAddImage: () => this.imageFileInput?.click(),
      onAddVideo: () => this.videoFileInput?.click(),
      onAddTableWithSize: (rows, cols) => this.addTableShape(rows, cols),
      onAddShape: () => this.openShapePicker(),
      onAddDiagram: () => this.openDiagramPicker(),
      onAddChart: () => this.insertChart(),
      onAddAnimation: () => this.openAnimationEditDialog(),
      onDeleteShape: () => this.deleteSelectedShape(),
      onShapeFillColorChange: (value) => this.applyShapeFillColor(value),
      onShapeStrokeColorChange: (value) => this.applyShapeStrokeColor(value),
      onShapeStrokeStyleChange: (value) => this.applyShapeStrokeStyle(value),
      onAlignShapes: (mode) => this.alignSelectedShapes(mode),
      onDistributeHorizontally: () => this.distributeObjectsHorizontally(),
      onDistributeVertically: () => this.distributeObjectsVertically(),
      onOrderBefore: () => this.moveSelectedShapeOrder('before'),
      onOrderAfter: () => this.moveSelectedShapeOrder('after'),
      onEyedropperFill: () => this.activateEyedropper('fill'),
      onEyedropperStroke: () => this.activateEyedropper('stroke'),
      onSelectionPane: () => this.openSelectionPane(),
      onThemeEditor: () => this.openThemeEditor(),
      onAddSlide: () => this.addNewSlide(),
      onMergeTableCells: () => this.mergeTableCells(),
      onUnmergeTableCells: () => this.unmergeTableCells(),
      onInsertTableRow: () => this.activeTableEditor?.editor.addRowAfterSelection(),
      onDeleteTableRow: () => this.activeTableEditor?.editor.deleteSelectedRow(),
      onInsertTableColumn: () => this.activeTableEditor?.editor.addColumnAfterSelection(),
      onDeleteTableColumn: () => this.activeTableEditor?.editor.deleteSelectedColumn(),
      onTableDesign: () => this.activeTableEditor?.editor.openDesignPicker(),
      onTableBorderColorChange: (value) => this.activeTableEditor?.editor.setSelectionBorderColor(value),
      onTableBorderStyleChange: (value) => this.activeTableEditor?.editor.setSelectionBorderStyle(value),
      onMergeTableRows: () => this.activeTableEditor?.editor.mergeSelectedRows(),
      onMergeTableColumns: () => this.activeTableEditor?.editor.mergeSelectedColumns(),
      onSelectTableRow: () => this.activeTableEditor?.editor.selectCurrentRow(),
      onSelectTableColumn: () => this.activeTableEditor?.editor.selectCurrentColumn(),
      onSlideProperties: () => this.openSlidePropertiesDialog(),
    }), {
      showUndoRedo: true,
      onUndo: () => this.performUndo(),
      onRedo: () => this.performRedo(),
    });

    const viewerDiv = document.createElement('div');
    viewerDiv.innerHTML = `
      <div class="slides-viewer">
        <aside class="slides-sidebar">
          <div class="slides-thumbnail-list"></div>
          <div class="slides-sidebar-resizer" aria-hidden="true"></div>
        </aside>
        <div class="slides-main">
          <button class="btn-icon sidebar-toggle-btn" aria-label="Toggle sidebar" aria-expanded="true">☰</button>
          <div class="slides-content"></div>
          <div class="slides-notes-panel" aria-label="Speaker notes">
            <div class="slides-notes-header">
              <span class="slides-notes-label">Notes</span>
              <button class="slides-notes-toggle btn-icon" title="Toggle notes panel" aria-expanded="false">▸</button>
            </div>
            <textarea class="slides-notes-textarea" placeholder="Click to add speaker notes..." aria-label="Speaker notes" rows="4" spellcheck="true"></textarea>
          </div>
          <footer class="slides-footer">
            <div class="slides-footer-left">
              <span class="slides-counter">Slide 0 of 0</span>
              <span class="slides-layout-name"></span>
            </div>
            <div class="slides-footer-center">
              <button class="btn-icon slides-nav-btn" data-action="first" title="First slide">⏮</button>
              <button class="btn-icon slides-nav-btn" data-action="prev" title="Previous slide">◀</button>
              <input type="number" class="slides-number-input" min="1" max="1" value="1">
              <button class="btn-icon slides-nav-btn" data-action="next" title="Next slide">▶</button>
              <button class="btn-icon slides-nav-btn" data-action="last" title="Last slide">⏭</button>
            </div>
            <div class="slides-footer-right">
              <button class="btn-icon" data-action="zoom-out" title="Zoom out">−</button>
              <span class="slides-zoom-level">Fit</span>
              <button class="btn-icon" data-action="zoom-in" title="Zoom in">+</button>
            </div>
          </footer>
        </div>
      </div>
    `;
    container.appendChild(viewerDiv.firstElementChild as HTMLElement);

    this.thumbnailList = container.querySelector('.slides-thumbnail-list') as HTMLElement;
    this.sidebarEl = container.querySelector('.slides-sidebar') as HTMLElement;
    this.sidebarToggleBtn = container.querySelector('.sidebar-toggle-btn') as HTMLButtonElement;
    this.slideContent = container.querySelector('.slides-content') as HTMLElement;
    this.slideCounter = container.querySelector('.slides-counter') as HTMLElement;
    this.slideNumberInput = container.querySelector('.slides-number-input') as HTMLInputElement;
    this.prevBtn = container.querySelector('[data-action="prev"]') as HTMLButtonElement;
    this.nextBtn = container.querySelector('[data-action="next"]') as HTMLButtonElement;
    this.firstBtn = container.querySelector('[data-action="first"]') as HTMLButtonElement;
    this.lastBtn = container.querySelector('[data-action="last"]') as HTMLButtonElement;
    this.zoomOutBtn = container.querySelector('[data-action="zoom-out"]') as HTMLButtonElement;
    this.zoomInBtn = container.querySelector('[data-action="zoom-in"]') as HTMLButtonElement;
    this.zoomLevelLabel = container.querySelector('.slides-zoom-level') as HTMLElement;
    this.notesPanel = container.querySelector('.slides-notes-panel') as HTMLElement;
    this.notesTextarea = container.querySelector('.slides-notes-textarea') as HTMLTextAreaElement;

    this.selectionChangeHandler = () => this.syncToolbarSelection();
    document.addEventListener('selectionchange', this.selectionChangeHandler);
  }

  private handleToggleBold(): void {
    if (this.activeTableEditor) {
      const anchorRun = this.getActiveTableAnchorRun();
      const nextWeight: 'normal' | 'bold' = anchorRun?.bold ? 'normal' : 'bold';
      this.activeTableEditor.editor.applyStyleToSelection({ fontWeight: nextWeight });
      this.syncToolbarSelection();
      return;
    }

    this.applyFormattingCommand(() => document.execCommand('bold'));
  }

  private handleColorChange(value: string): void {
    if (this.activeTableEditor) {
      this.activeTableEditor.editor.applyStyleToSelection({ textColor: value });
      this.syncToolbarSelection();
      return;
    }

    this.applyFormattingCommand(() => document.execCommand('foreColor', false, value));
  }

  private handleHighlightChange(value: string): void {
    if (this.activeTableEditor) {
      this.activeTableEditor.editor.applyStyleToSelection({ backgroundColor: value });
      this.syncToolbarSelection();
      return;
    }

    this.applyFormattingCommand(() => document.execCommand('backColor', false, value));
  }

  private handleAlignmentChange(value: string): void {
    if (this.activeTableEditor) {
      const nextAlign = value === 'center' || value === 'right' ? value : 'left';
      this.activeTableEditor.editor.applyStyleToSelection({ textAlign: nextAlign });
      this.syncToolbarSelection();
      return;
    }

    this.applyFormattingCommand(() => {
      const cmds: Record<string, string> = { left: 'justifyLeft', center: 'justifyCenter', right: 'justifyRight' };
      if (cmds[value]) document.execCommand(cmds[value]);
    });
  }

  private bindEvents(): void {
    this.sidebarToggleBtn.addEventListener('click', () => {
      const viewer = this.sidebarEl.closest('.slides-viewer')!;
      const collapsed = viewer.classList.toggle('sidebar-collapsed');
      this.sidebarToggleBtn.setAttribute('aria-expanded', String(!collapsed));
    });

    // Notes panel toggle
    const notesToggleBtn = this.notesPanel.querySelector('.slides-notes-toggle') as HTMLButtonElement;
    const notesHeader = this.notesPanel.querySelector('.slides-notes-header') as HTMLElement;
    const toggleNotes = () => {
      const expanded = this.notesPanel.classList.toggle('expanded');
      notesToggleBtn.textContent = expanded ? '▾' : '▸';
      notesToggleBtn.setAttribute('aria-expanded', String(expanded));
    };
    notesHeader.addEventListener('click', toggleNotes);

    // Notes textarea — save changes back to the slide model
    this.notesTextarea.addEventListener('input', () => {
      const slide = this.slides[this.currentSlideIndex];
      if (!slide) return;
      const text = this.notesTextarea.value.trim();
      slide.speakerNotes = text || null;
    });

    this.zoomOutBtn.addEventListener('click', () => this.changeZoom(-this.zoomStep));
    this.zoomInBtn.addEventListener('click', () => this.changeZoom(this.zoomStep));

    this.prevBtn.addEventListener('click', () => this.navigateSlide(-1));
    this.nextBtn.addEventListener('click', () => this.navigateSlide(1));
    this.firstBtn.addEventListener('click', () => this.displaySlide(0));
    this.lastBtn.addEventListener('click', () => this.displaySlide(this.slides.length - 1));

    this.slideNumberInput.addEventListener('change', () => {
      const num = parseInt(this.slideNumberInput.value);
      if (num >= 1 && num <= this.slides.length) {
        this.displaySlide(num - 1);
      } else {
        this.slideNumberInput.value = String(this.currentSlideIndex + 1);
      }
    });

    this.slideNumberInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        (e.target as HTMLElement).blur();
      }
    });

    this.slideContent.addEventListener('click', (e) => {
      const me = e as MouseEvent;
      // URL links: only open in new tab when Ctrl is held
      const urlLink = (e.target as HTMLElement)?.closest?.('a[data-pptx-href]');
      if (urlLink) {
        e.preventDefault();
        e.stopPropagation();
        if (me.ctrlKey || me.metaKey) {
          const href = (urlLink as HTMLElement).dataset.pptxHref ?? '';
          if (href) window.open(href, '_blank', 'noopener,noreferrer');
        }
        return;
      }
      // Slide links: only navigate when Ctrl is held
      const slideLink = (e.target as HTMLElement)?.closest?.('a[data-pptx-slide]');
      if (!slideLink) return;
      const idx = parseInt(slideLink.getAttribute('data-pptx-slide') || '', 10);
      if (!Number.isNaN(idx)) {
        e.preventDefault();
        e.stopPropagation();
        if (me.ctrlKey || me.metaKey) {
          this.displaySlide(idx);
        }
      }
    });

    this.bindSidebarResizer();

    this.keyboardHandler = (e: KeyboardEvent) => this.handleKeyboard(e);
    document.addEventListener('keydown', this.keyboardHandler);
  }

  // ── Sidebar resizer ────────────────────────────────────────────────────────

  private bindSidebarResizer(): void {
    const resizer = this.sidebarEl.querySelector('.slides-sidebar-resizer') as HTMLElement | null;
    if (!resizer) return;

    resizer.addEventListener('mousedown', (e: MouseEvent) => {
      this.sidebarResizing = true;
      this.sidebarResizeStartX = e.clientX;
      this.sidebarResizeStartWidth = this.sidebarEl.offsetWidth;
      document.body.classList.add('slides-resizing');
      e.preventDefault();
    });

    document.addEventListener('mousemove', (e: MouseEvent) => {
      if (!this.sidebarResizing) return;
      const delta = e.clientX - this.sidebarResizeStartX;
      const newWidth = Math.min(400, Math.max(120, this.sidebarResizeStartWidth + delta));
      this.sidebarEl.style.width = `${newWidth}px`;
    });

    document.addEventListener('mouseup', () => {
      if (!this.sidebarResizing) return;
      this.sidebarResizing = false;
      document.body.classList.remove('slides-resizing');
    });
  }

  private handleKeyboard(e: KeyboardEvent): void {
    // Ctrl+P — open print dialog (always, before other guards)
    if ((e.ctrlKey || e.metaKey) && e.key === 'p') {
      e.preventDefault();
      if (this.slides.length > 0) this.openPrintDialog();
      return;
    }

    // Ctrl+F — find
    if ((e.ctrlKey || e.metaKey) && e.key === 'f') {
      e.preventDefault();
      this.handleOpenFindReplace('find');
      return;
    }

    // Ctrl+H — replace
    if ((e.ctrlKey || e.metaKey) && e.key === 'h') {
      e.preventDefault();
      this.handleOpenFindReplace('replace');
      return;
    }

    // Ctrl+D — duplicate shape
    if ((e.ctrlKey || e.metaKey) && e.key === 'd') {
      e.preventDefault();
      if (this.editMode && this.selectedShapeIdx !== null) {
        this.duplicateSelectedShape();
      }
      return;
    }

    // F5 — start presentation from beginning (PowerPoint shortcut)
    if (e.key === 'F5' && !e.shiftKey) {
      e.preventDefault();
      this.openPresentation(0);
      return;
    }

    // Shift+F5 — start presentation from current slide (PowerPoint shortcut)
    if (e.key === 'F5' && e.shiftKey) {
      e.preventDefault();
      this.openPresentation(this.currentSlideIndex);
      return;
    }

    if (e.defaultPrevented) {
      return;
    }

    // Escape — deactivate table editor if active (and not currently editing cell text)
    if (e.key === 'Escape' && this.activeTableEditor) {
      const target = e.target as HTMLElement;
      if (!target.isContentEditable) {
        e.preventDefault();
        this.deactivateTableEditor();
        return;
      }
    }

    if (this.slides.length === 0) return;
    const tag = (e.target as HTMLElement).tagName;
    if (tag === 'INPUT') return;
    // When in edit mode, let keyboard events reach contentEditable elements
    if (this.editMode && (e.target as HTMLElement).isContentEditable) return;

    // ── Slide-panel shortcuts (edit mode) ─────────────────────────────────
    if (this.editMode) {
      const ctrl = e.ctrlKey || e.metaKey;

      if (ctrl && e.key === 'c') {
        if (this.getEffectiveSelectedShapeIndices().length > 0) {
          this.copySelectedShapes();
        } else {
          this.copySelectedSlides();
        }
        e.preventDefault();
        return;
      }
      if (ctrl && e.key === 'v') {
        e.preventDefault();
        if (!this.pasteShapes()) {
          this.pasteSlides();
        }
        return;
      }

      if (e.key === 'Delete' || e.key === 'Backspace') {
        if (this.activeTableEditor) {
          const targetIdx = this.activeTableEditor.shapeIdx;
          e.preventDefault();
          this.deactivateTableEditor();
          this.deleteShapeByIndex(targetIdx);
          return;
        }

        // Only delete slides when no shape is selected & focus is not inside a contentEditable
        if (this.selectedShapeIdx === null) {
          e.preventDefault();
          this.deleteSelectedSlides();
          return;
        }
      }
    }

    if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', ' '].includes(e.key)) {
      e.preventDefault();
    }

    switch (e.key) {
      case 'ArrowLeft':
      case 'ArrowUp':
        this.navigateSlide(-1);
        break;
      case 'ArrowRight':
      case 'ArrowDown':
      case ' ':
        this.navigateSlide(1);
        break;
      case 'Home':
        this.displaySlide(0);
        break;
      case 'End':
        this.displaySlide(this.slides.length - 1);
        break;
    }
  }

  private openPrintDialog(): void {
    const source = new SlidesPrintSource(this.slides, this.renderer);
    const dialog = new PrintDialog(source);
    dialog.open();
  }

  private handleOpenFindReplace(mode: SlidesFindReplaceMode): void {
    if (!this.findReplaceDialog) {
      this.findReplaceDialog = new SlidesFindReplaceDialog();
    }

    const self = this;

    this.findReplaceDialog.open(mode, {
      getSlideCount: () => self.slides.length,

      iterateSlideRuns(slideIdx, cb) {
        const shapes = self.slides[slideIdx]?.shapes ?? [];
        for (let shapeIdx = 0; shapeIdx < shapes.length; shapeIdx++) {
          const shape = shapes[shapeIdx];
          iterateShapeRuns(shape, shapeIdx, cb);
        }
      },

      getRunText(slideIdx, shapeIdx, paraIdx, runIdx) {
        const shape = self.slides[slideIdx]?.shapes[shapeIdx];
        if (!shape) return '';
        return getShapeRunText(shape, paraIdx, runIdx);
      },

      onReplace(slideIdx, shapeIdx, paraIdx, runIdx, newText) {
        const slide = self.slides[slideIdx];
        if (!slide) return;
        const shape = slide.shapes[shapeIdx];
        if (!shape) return;
        const oldText = getShapeRunText(shape, paraIdx, runIdx);
        setShapeRunText(shape, paraIdx, runIdx, newText);
        const isCurrentSlide = slideIdx === self.currentSlideIndex;
        if (isCurrentSlide) self.rerenderCurrentSlide();
        self.renderThumbnails();
        self.undoManager.push({
          undo: () => {
            setShapeRunText(shape, paraIdx, runIdx, oldText);
            if (slideIdx === self.currentSlideIndex) self.rerenderCurrentSlide();
            self.renderThumbnails();
          },
          redo: () => {
            setShapeRunText(shape, paraIdx, runIdx, newText);
            if (slideIdx === self.currentSlideIndex) self.rerenderCurrentSlide();
            self.renderThumbnails();
          },
        });
      },

      onNavigate(slideIdx) {
        self.displaySlide(slideIdx);
      },

      isEditMode: () => self.editMode,
    });
  }

  private openPresentation(startIndex: number): void {
    if (this.slides.length === 0) return;
    this.presentationMode = new PresentationMode(this.slides, this.renderer, startIndex);
    this.presentationMode.open();
  }

  private async startCast(): Promise<void> {
    if (this.slides.length === 0) return;

    const manager = CastManager.getInstance();
    manager.initialize();

    // If already connected, start a new session directly; otherwise open the picker.
    if (!manager.isConnected) {
      try {
        await manager.requestSession();
      } catch (err) {
        console.warn('Cast session request failed or was cancelled:', err);
        return;
      }
    }

    this.stopCastSession();
    this.castSession = new SlidesCastSession(
      this.slides,
      this.renderer,
      this.currentSlideIndex,
      this.container!,
    );

    manager.onStateChange = (connected) => {
      if (!connected) this.stopCastSession();
    };

    this.castSession.start(manager.deviceName);
  }

  private stopCastSession(): void {
    this.castSession?.stop();
    this.castSession = null;
  }

  private applyEditMode(enabled: boolean): void {
    this.slideContent.classList.toggle('edit-mode', enabled);
    if (enabled) {
      this.deactivateTableEditor();
      this.editManager.deactivate();
      this.selectedShapeIdx = null;
      this.selectedShapeIndices.clear();
      this.slideContent.innerHTML = this.renderer.createSlideHTML(this.slides[this.currentSlideIndex], true);
      this.applyZoomToSlide();
      this.activateEditOnSlide();
    } else {
      this.deactivateTableEditor();
      this.editManager.deactivate();
      this.selectedShapeIdx = null;
      this.selectedShapeIndices.clear();
      // Re-render without edit attributes
      this.slideContent.innerHTML = this.renderer.createSlideHTML(this.slides[this.currentSlideIndex], false);
      this.applyZoomToSlide();
      this.positionPanel.hide();
    }
  }

  private activateEditOnSlide(): void {
    const slideEl = this.slideContent.querySelector('.slide') as HTMLElement | null;
    if (!slideEl || !this.slides[this.currentSlideIndex]) return;

    this.editManager.activate(
      slideEl,
      this.slides[this.currentSlideIndex].shapes,
      this.zoomScale,
      {
        onShapeChanging: (_idx, beforeShape) => {
          this.shapeDragBefore = beforeShape;
        },
        onShapesChanging: (beforeShapes) => {
          this.shapeDragBeforeMany = beforeShapes.map((s) => ({
            shapeIdx: s.shapeIdx,
            beforeShape: { ...s.beforeShape },
          }));
        },
        onShapeChanged: (idx, fields) => {
          const slideIdx = this.currentSlideIndex;
          const before = this.shapeDragBefore ? { ...this.shapeDragBefore } : null;
          const after = { ...fields };
          this.shapeDragBefore = null;
          this.shapeDragBeforeMany = null;
          updateShape(this.slides[slideIdx], idx, fields);
          // Sync position panel with the new shape values (drag finished)
          const currentShape = this.slides[slideIdx].shapes[idx] as ShapeBase;
          if (currentShape) this.positionPanel.update(currentShape);
          this.renderThumbnails();
          this.syncToolbarSelection();
          if (before) {
            this.undoManager.push({
              undo: () => {
                updateShape(this.slides[slideIdx], idx, before);
                this.rerenderCurrentSlide();
              },
              redo: () => {
                updateShape(this.slides[slideIdx], idx, after);
                this.rerenderCurrentSlide();
              },
            });
          }
        },
        onShapesChanged: (updates) => {
          const slideIdx = this.currentSlideIndex;
          const beforeMany = this.shapeDragBeforeMany
            ? this.shapeDragBeforeMany.map((s) => ({ shapeIdx: s.shapeIdx, beforeShape: { ...s.beforeShape } }))
            : null;
          this.shapeDragBeforeMany = null;

          for (const update of updates) {
            updateShape(this.slides[slideIdx], update.shapeIdx, update.updatedFields);
          }
          this.renderThumbnails();
          this.syncToolbarSelection();

          if (beforeMany && beforeMany.length > 0) {
            const afterMany = updates.map((u) => ({ shapeIdx: u.shapeIdx, updatedFields: { ...u.updatedFields } }));
            this.undoManager.push({
              undo: () => {
                for (const b of beforeMany) {
                  updateShape(this.slides[slideIdx], b.shapeIdx, b.beforeShape);
                }
                this.rerenderCurrentSlide();
                const indices = beforeMany.map((b) => b.shapeIdx);
                this.restoreShapeSelection(indices);
              },
              redo: () => {
                for (const a of afterMany) {
                  updateShape(this.slides[slideIdx], a.shapeIdx, a.updatedFields);
                }
                this.rerenderCurrentSlide();
                const indices = afterMany.map((a) => a.shapeIdx);
                this.restoreShapeSelection(indices);
              },
            });
          }
        },
        onShapeDeleted: (idx) => {
          const slideIdx = this.currentSlideIndex;
          const snapshot = JSON.parse(JSON.stringify(this.slides[slideIdx].shapes[idx]));
          removeShape(this.slides[slideIdx], idx);
          this.selectedShapeIdx = null;
          this.selectedShapeIndices.clear();
          this.rerenderCurrentSlide();
          this.undoManager.push({
            undo: () => {
              this.slides[slideIdx].shapes.splice(idx, 0, snapshot);
              this.rerenderCurrentSlide();
            },
            redo: () => {
              removeShape(this.slides[slideIdx], idx);
              this.rerenderCurrentSlide();
            },
          });
        },
        onShapesDeleted: (indices) => {
          this.deleteSelectedShapes(indices);
        },
        onAddText: (_idx) => {
          // Shape has no text yet — add a default text
        },
        onSelectionChanged: (idx, selectedIndices) => {
          this.selectedShapeIdx = idx;
          this.selectedShapeIndices = new Set(selectedIndices);

          const selectedShape = idx !== null
            ? this.slides[this.currentSlideIndex]?.shapes[idx]
            : null;
          if (selectedShape?.type === 'table') {
            this.activateTableEditor(idx!);
          } else {
            this.deactivateTableEditor();
          }

          this.syncToolbarSelection();
          this.positionPanel.hide();
        },
      },
    );

    // Double-click: in edit mode, activate text editing or open dedicated dialogs.
    slideEl.addEventListener('dblclick', (e) => {
      if (!this.editMode) return;
      const shapeEl = (e.target as HTMLElement).closest('[data-shape-idx]') as HTMLElement | null;
      const shapeIdxFromDom = shapeEl ? parseInt(shapeEl.dataset.shapeIdx ?? '', 10) : Number.NaN;
      const slideShapes = this.slides[this.currentSlideIndex]?.shapes ?? [];
      const fallbackIdx = this.selectedShapeIdx ?? (slideShapes.length === 1 ? 0 : null);
      const idx = Number.isNaN(shapeIdxFromDom) ? fallbackIdx : shapeIdxFromDom;
      if (idx !== null && idx !== undefined && idx >= 0) {
        const shape = this.slides[this.currentSlideIndex]?.shapes[idx];
        if (shape?.type === 'chart' && (shape as ChartShape).userChart) {
          this.openChartConfigDialog(idx);
        } else if (shape?.type === 'table') {
          this.activateTableEditor(idx);
        } else if (shape?.type === 'diagram') {
          this.openDiagramEditDialog(idx);
        } else if (shape?.type === 'picture') {
          this.openImageReplaceDialog(idx);
        } else if (shape?.text) {
          // Shapes with text: activate inline text editing on double-click
          this.editManager.activateTextEditing(idx);
        } else {
          this.openShapePositionDialog(idx);
        }
      }
    });

    // Click on blank slide area deactivates the table editor
    slideEl.addEventListener('pointerdown', (e) => {
      if (!this.activeTableEditor) return;
      const shapeEl = (e.target as HTMLElement).closest('[data-shape-idx]') as HTMLElement | null;
      const activeIdx = this.activeTableEditor.shapeIdx;
      if (!shapeEl || parseInt(shapeEl.dataset.shapeIdx ?? '', 10) !== activeIdx) {
        this.deactivateTableEditor();
      }
    }, { capture: true });

    // Right-click inside an active table shows the context menu
    slideEl.addEventListener('contextmenu', (e) => {
      if (!this.activeTableEditor) return;
      const shapeEl = (e.target as HTMLElement).closest('[data-shape-idx]') as HTMLElement | null;
      const activeIdx = this.activeTableEditor.shapeIdx;
      if (!shapeEl || parseInt(shapeEl.dataset.shapeIdx ?? '', 10) !== activeIdx) return;
      e.preventDefault();
      this.showTableContextMenu(e.clientX, e.clientY);
    });
  }

  private syncToolbarSelection(): void {
    if (!this.editMode) return;

    if (this.activeTableEditor) {
      this.syncToolbarForTable(this.activeTableEditor.shapeIdx);
      return;
    }

    const sel = window.getSelection();
    const hasShapeSelected = this.selectedShapeIdx !== null;
    const selectedShapeCount = this.selectedShapeIndices.size;
    const selectedShape = this.getPrimarySelectedShape();
    const shapeTextRun = this.getSelectedShapeFirstTextRun();
    const windowsMlSupported = Boolean(window.electronAPI?.summarizeWithWindowsMl);
    if (sel && sel.rangeCount > 0) {
      const anchor = sel.anchorNode;
      if (anchor && this.slideContent.contains(anchor)) {
        this.toolbar?.refresh(buildSlidesToolbarContext(sel, hasShapeSelected, shapeTextRun, selectedShape, selectedShapeCount, undefined, undefined, windowsMlSupported, this.windowsMlHardwareAvailable));
        return;
      }
    }
    this.toolbar?.refresh(buildSlidesToolbarContext(null, hasShapeSelected, shapeTextRun, selectedShape, selectedShapeCount, undefined, undefined, windowsMlSupported, this.windowsMlHardwareAvailable));
  }

  private getPrimarySelectedShape(): ShapeBase | null {
    if (this.selectedShapeIdx === null) return null;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return null;
    return (slide.shapes[this.selectedShapeIdx] as ShapeBase | undefined) ?? null;
  }

  /**
   * Opens the shape position dialog for one selected shape.
   */
  private openShapePositionDialog(idx: number): void {
    const slide = this.slides[this.currentSlideIndex];
    const shape = slide?.shapes[idx] as ShapeBase | undefined;
    const slideSize = slide?.slideSize;
    if (!shape || !slideSize) return;

    this.positionPanel.show(shape, slideSize, {
      onChanging: () => {
        const current = this.slides[this.currentSlideIndex]?.shapes[idx] as ShapeBase;
        if (!current) return;
        this.panelDragBefore = {
          x: current.x,
          y: current.y,
          width: current.width,
          height: current.height,
          rotation: current.rotation,
          fill: current.fill,
          stroke: current.stroke,
          strokeWidth: current.strokeWidth,
        };
      },
      onChanged: (fields) => {
        this.onPositionPanelChanged(idx, fields);
      },
    });
  }

  /**
   * Handles position/size changes committed via the ShapePositionPanel inputs.
   * Applies the change to the model, refreshes the slide DOM element (no full
   * re-render needed), and pushes an undo entry.
   */
  private onPositionPanelChanged(idx: number, fields: Partial<ShapeBase>): void {
    const slideIdx = this.currentSlideIndex;
    const before = this.panelDragBefore ? { ...this.panelDragBefore } : null;

    const after = { ...fields };
    this.panelDragBefore = null;

    updateShape(this.slides[slideIdx], idx, fields);

    // Fill/stroke changes require a full shape re-render; position/size changes
    // can be applied directly via the EditManager.
    const needsFullRerender = 'fill' in fields || 'stroke' in fields || 'strokeWidth' in fields;
    if (needsFullRerender) {
      this.rerenderCurrentSlide();
      this.editManager.selectShape(idx);
    } else {
      this.editManager.refreshSelectedShape();
      this.editManager.updateShapes(this.slides[slideIdx].shapes);
    }
    this.renderThumbnails();

    if (before) {
      this.undoManager.push({
        undo: () => {
          updateShape(this.slides[slideIdx], idx, before);
          this.rerenderCurrentSlide();
          this.editManager.selectShape(idx);
        },
        redo: () => {
          updateShape(this.slides[slideIdx], idx, after);
          this.rerenderCurrentSlide();
          this.editManager.selectShape(idx);
        },
      });
    }
  }

  private openDiagramEditDialog(idx: number): void {
    const slideIdx = this.currentSlideIndex;
    const slide = this.slides[slideIdx];
    if (!slide) return;
    const shape = slide.shapes[idx] as DiagramShape | undefined;
    if (!shape || shape.type !== 'diagram') return;

    let beforeNodes: DiagramNode[] | null = null;
    let beforeDiagramType: DiagramType | null = null;
    let beforeAccentColor: string | null = null;

    this.diagramEditDialog.show(shape, {
      onChanging: () => {
        beforeNodes = shape.nodes.map(n => ({ ...n }));
        beforeDiagramType = shape.diagramType;
        beforeAccentColor = shape.accentColor ?? '#3b82f6';
      },
      onChanged: (nodes, diagramType, accentColor) => {
        const before = {
          nodes: beforeNodes ?? shape.nodes.map(n => ({ ...n })),
          diagramType: beforeDiagramType ?? shape.diagramType,
          accentColor: beforeAccentColor ?? shape.accentColor ?? '#3b82f6',
        };
        const after = { nodes, diagramType, accentColor };

        const applyUpdate = (fields: typeof after) => {
          (slide.shapes[idx] as DiagramShape).nodes = fields.nodes.map(n => ({ ...n }));
          (slide.shapes[idx] as DiagramShape).diagramType = fields.diagramType;
          (slide.shapes[idx] as DiagramShape).accentColor = fields.accentColor;
          this.rerenderCurrentSlide();
          this.editManager.selectShape(idx);
        };

        applyUpdate(after);

        this.undoManager.push({
          undo: () => applyUpdate(before),
          redo: () => applyUpdate(after),
        });
      },
    });
  }

  private openAnimationEditDialog(): void {
    const slideIndex = this.currentSlideIndex;
    const slide = this.slides[slideIndex];
    if (!slide) return;

    const selectedShape = this.selectedShapeIdx !== null
      ? slide.shapes[this.selectedShapeIdx] as ShapeBase | undefined
      : undefined;
    const selectedShapeId = typeof selectedShape?.shapeId === 'number'
      ? selectedShape.shapeId
      : undefined;

    this.animationEditDialog.show(slide, {
      onSave: (nextAnimations) => {
        const target = this.slides[slideIndex];
        if (!target) return;

        const before = (target.animations ?? []).map((anim) => ({ ...anim }));
        const after = nextAnimations.map((anim) => ({ ...anim }));

        target.animations = after.length > 0 ? after : undefined;
        this.rerenderCurrentSlide();
        this.renderThumbnails();

        this.undoManager.push({
          undo: () => {
            const s = this.slides[slideIndex];
            if (!s) return;
            s.animations = before.length > 0 ? before.map((anim) => ({ ...anim })) : undefined;
            this.rerenderCurrentSlide();
            this.renderThumbnails();
          },
          redo: () => {
            const s = this.slides[slideIndex];
            if (!s) return;
            s.animations = after.length > 0 ? after.map((anim) => ({ ...anim })) : undefined;
            this.rerenderCurrentSlide();
            this.renderThumbnails();
          },
        });
      },
    }, selectedShapeId);
  }

  /**
   * Returns the first TextRun of the currently selected shape, or null if the
   * selected shape has no text.
   */
  private getSelectedShapeFirstTextRun(): TextRun | null {
    if (this.selectedShapeIndices.size > 1) return null;
    if (this.selectedShapeIdx === null) return null;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return null;
    const shape = slide.shapes[this.selectedShapeIdx] as ShapeBase | undefined;
    return shape?.text?.paragraphs?.[0]?.[0] ?? null;
  }

  /**
   * Returns true if there is a live (non-collapsed) text selection inside the slide content.
   */
  private hasLiveTextSelection(): boolean {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return false;
    const anchor = sel.anchorNode;
    return anchor != null && this.slideContent.contains(anchor);
  }

  /**
   * Ensures text editing is active for the currently selected shape.
   * If text editing is already active, returns true immediately.
   * If no shape with text is selected, returns false.
   */
  private ensureTextEditing(): boolean {
    if (this.selectedShapeIndices.size > 1) return false;
    if (this.editManager.isEditingText) return true;
    if (this.selectedShapeIdx === null) return false;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return false;
    const shape = slide.shapes[this.selectedShapeIdx] as ShapeBase | undefined;
    if (!shape?.text) return false;
    this.editManager.activateTextEditing(this.selectedShapeIdx);
    return true;
  }

  /**
   * Applies a formatting command to the selected text box.
   * When no text is selected, activates text editing for the shape (if applicable)
   * and selects all text before applying the command so the style applies to the
   * entire textarea.
   */
  private applyFormattingCommand(command: () => void): void {
    if (this.activeTableEditor) {
      command();
      this.syncToolbarSelection();
      return;
    }

    if (!this.hasLiveTextSelection()) {
      if (!this.ensureTextEditing()) return;
      document.execCommand('selectAll');
    }
    command();
    this.syncToolbarSelection();
  }

  /**
   * Like `applyFormattingCommand` but without pushing to the undo stack.
   * Used for live preview (font hover, color hover) where the change should not
   * create a history entry by itself.
   */
  private applyPreviewCommand(command: () => void): void {
    if (this.activeTableEditor) {
      command();
      return;
    }

    if (!this.hasLiveTextSelection()) {
      if (!this.ensureTextEditing()) return;
      document.execCommand('selectAll');
    }
    command();
  }

  /**
   * Toggle bullet or numbered list on the selected shape's text by directly
   * updating the model's BulletInfo (works reliably with the pptx-paragraph
   * structure, unlike browser execCommand).
   */
  private applyListChange(listType: string): void {
    if (this.selectedShapeIdx === null) return;
    const slideIdx = this.currentSlideIndex;
    const shapeIdx = this.selectedShapeIdx;

    // Commit any in-progress text editing so we have an up-to-date model
    this.editManager.deactivate();

    const shape = this.slides[slideIdx]?.shapes[shapeIdx] as ShapeBase | undefined;
    if (!shape?.text) return;

    const before = structuredClone(shape.text) as TextContent;
    const after = structuredClone(shape.text) as TextContent;

    for (const para of after.paragraphs) {
      if (para.length === 0) para.push({ text: '' });
      const run = para[0];
      if (listType === 'bullet') {
        run.bullet = { type: 'char', char: '•' } as BulletInfo;
      } else if (listType === 'decimal') {
        run.bullet = { type: 'auto', numType: 'arabicPeriod', startAt: 1 } as BulletInfo;
      } else {
        run.bullet = { type: 'none' } as BulletInfo;
      }
    }

    shape.text = after;
    this.rerenderCurrentSlide();
    this.editManager.selectShape(shapeIdx);
    this.syncToolbarSelection();

    this.undoManager.push({
      undo: () => {
        const s = this.slides[slideIdx]?.shapes[shapeIdx] as ShapeBase | undefined;
        if (s) s.text = before;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(shapeIdx);
      },
      redo: () => {
        const s = this.slides[slideIdx]?.shapes[shapeIdx] as ShapeBase | undefined;
        if (s) s.text = after;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(shapeIdx);
      },
    });
  }

  // ─── Undo/Redo ───────────────────────────────────────────────────────────

  private performUndo(): void {
    this.undoManager.undo();
  }

  private performRedo(): void {
    this.undoManager.redo();
  }

  private syncUndoRedoState(): void {
    this.toolbar?.setUndoRedoState(this.undoManager.canUndo(), this.undoManager.canRedo());
  }

  // ─── Slide operations ────────────────────────────────────────────────────

  private addNewSlide(): void {
    if (this.layoutTemplates.length > 0) {
      const anchor = this.toolbarContainer.querySelector<HTMLElement>('[data-item-id="slides-add-slide"]');
      if (anchor) {
        this.slideTemplatePicker.toggle(anchor, this.layoutTemplates, this.renderer, (template) => {
          this.insertNewSlide(template);
        });
        return;
      }
    }
    this.insertNewSlide(null);
  }

  private openSlidePropertiesDialog(): void {
    const slideIndex = this.currentSlideIndex;
    const slide = this.slides[slideIndex];
    if (!slide) return;

    this.slidesPropertiesDialog.show(slide, {
      onApply: (values) => {
        const target = this.slides[slideIndex];
        if (!target) return;

        const before = {
          background: target.background ? structuredClone(target.background) : null,
          transition: target.transition ? { ...target.transition } : null,
          headerFooter: target.headerFooter ? { ...target.headerFooter } : null,
        };

        const after = {
          background: values.backgroundColor
            ? {
              type: 'solid' as const,
              color: values.backgroundColor,
              gradient: null,
              image: null,
            }
            : null,
          transition: { ...values.transition },
          headerFooter: { ...values.headerFooter },
        };

        target.background = after.background;
        target.transition = after.transition;
        target.headerFooter = after.headerFooter;
        this.rerenderCurrentSlide();
        this.renderThumbnails();

        this.undoManager.push({
          undo: () => {
            const undoSlide = this.slides[slideIndex];
            if (!undoSlide) return;
            undoSlide.background = before.background ? structuredClone(before.background) : null;
            undoSlide.transition = before.transition ? { ...before.transition } : null;
            undoSlide.headerFooter = before.headerFooter ? { ...before.headerFooter } : null;
            this.rerenderCurrentSlide();
            this.renderThumbnails();
          },
          redo: () => {
            const redoSlide = this.slides[slideIndex];
            if (!redoSlide) return;
            redoSlide.background = after.background ? structuredClone(after.background) : null;
            redoSlide.transition = { ...after.transition };
            redoSlide.headerFooter = { ...after.headerFooter };
            this.rerenderCurrentSlide();
            this.renderThumbnails();
          },
        });
      },
    });
  }

  private insertNewSlide(template: ParsedSlide | null): void {
    const insertedAt = this.currentSlideIndex + 1;
    let newIdx: number;
    if (template) {
      const clone = structuredClone(template) as ParsedSlide;
      clone.sourceSlidePath = null;
      clone.sourceSlideRelsPath = null;
      this.slides.splice(insertedAt, 0, clone);
      newIdx = insertedAt;
    } else {
      newIdx = addSlide(this.slides, this.currentSlideIndex);
      addTextBox(this.slides[newIdx], 'Click to add text');
    }
    this.renderThumbnails();
    this.displaySlide(newIdx);
    this.undoManager.push({
      undo: () => {
        removeSlide(this.slides, insertedAt);
        this.renderThumbnails();
        this.displaySlide(Math.min(this.currentSlideIndex, this.slides.length - 1));
      },
      redo: () => {
        if (template) {
          const redoClone = structuredClone(template) as ParsedSlide;
          redoClone.sourceSlidePath = null;
          redoClone.sourceSlideRelsPath = null;
          this.slides.splice(insertedAt, 0, redoClone);
          this.renderThumbnails();
          this.displaySlide(insertedAt);
        } else {
          const redoIdx = addSlide(this.slides, insertedAt - 1);
          addTextBox(this.slides[redoIdx], 'Click to add text');
          this.renderThumbnails();
          this.displaySlide(insertedAt);
        }
      },
    });
  }

  private duplicateCurrentSlide(): void {
    const insertedAt = this.currentSlideIndex + 1;
    const newIdx = duplicateSlide(this.slides, this.currentSlideIndex);
    this.renderThumbnails();
    this.displaySlide(newIdx);
    this.undoManager.push({
      undo: () => {
        removeSlide(this.slides, insertedAt);
        this.renderThumbnails();
        this.displaySlide(Math.min(this.currentSlideIndex, this.slides.length - 1));
      },
      redo: () => {
        duplicateSlide(this.slides, insertedAt - 1);
        this.renderThumbnails();
        this.displaySlide(insertedAt);
      },
    });
  }

  private deleteCurrentSlide(): void {
    // If multiple slides selected, delete all of them; otherwise delete just the current one
    if (this.selectedSlideIndices.size > 1) {
      this.deleteSelectedSlides();
      return;
    }
    if (this.slides.length <= 1) return;
    const deletedIdx = this.currentSlideIndex;
    const snapshot = JSON.parse(JSON.stringify(this.slides[deletedIdx])) as ParsedSlide;
    const newIdx = removeSlide(this.slides, deletedIdx);
    this.selectedSlideIndices = new Set([newIdx]);
    this.renderThumbnails();
    this.displaySlide(newIdx);
    this.undoManager.push({
      undo: () => {
        this.slides.splice(deletedIdx, 0, snapshot);
        this.selectedSlideIndices = new Set([deletedIdx]);
        this.renderThumbnails();
        this.displaySlide(deletedIdx);
      },
      redo: () => {
        removeSlide(this.slides, deletedIdx);
        this.selectedSlideIndices = new Set([Math.min(deletedIdx, this.slides.length - 1)]);
        this.renderThumbnails();
        this.displaySlide(Math.min(deletedIdx, this.slides.length - 1));
      },
    });
  }

  // ─── Shape operations ────────────────────────────────────────────────────

  // ── Table editor ─────────────────────────────────────────────────────────

  private activateTableEditor(shapeIdx: number): void {
    if (this.activeTableEditor?.shapeIdx === shapeIdx) {
      return;
    }

    this.deactivateTableEditor();
    const slide = this.slides[this.currentSlideIndex];
    const shape = slide?.shapes[shapeIdx] as TableShape | undefined;
    if (!shape || shape.type !== 'table') return;

    const shapeEl = this.slideContent.querySelector<HTMLElement>(`[data-shape-idx="${shapeIdx}"]`);
    if (!shapeEl) return;

    const slideIdx = this.currentSlideIndex;
    const slideEl = shapeEl.closest<HTMLElement>('.slide');
    const slideRect = slideEl?.getBoundingClientRect();
    const shapeWidthPx = shapeEl.offsetWidth || (slideRect ? Math.round(slideRect.width * ((shape.width ?? 0) / 100)) : 0);
    const shapeHeightPx = shapeEl.offsetHeight || (slideRect ? Math.round(slideRect.height * ((shape.height ?? 0) / 100)) : 0);
    const editorData = tableShapeToEditorData(shape, shapeWidthPx, shapeHeightPx);
    const cachedRowHeightsPx = this.tableRowHeightCache.get(`${slideIdx}:${shapeIdx}`);
    if (cachedRowHeightsPx?.length === editorData.rows.length) {
      editorData.rows.forEach((row, rowIdx) => {
        row.height = `${Math.round(cachedRowHeightsPx[rowIdx])}px`;
      });
    }

    // Replace static rendering with the interactive TableEditor
    shapeEl.innerHTML = '';
    shapeEl.style.overflow = 'visible';

    const before = structuredClone(shape) as TableShape;

    shapeEl.classList.add('te-editing');
    shapeEl.style.overflow = 'visible';

    const editor = new TableEditor(shapeEl, {
      data: editorData,
      editable: true,
      showMiniToolbar: false,
      onMoveTable: (deltaXPx, deltaYPx) => {
        const slideEl = this.slideContent.querySelector<HTMLElement>('.slide');
        if (!slideEl) return;

        const slideRect = slideEl.getBoundingClientRect();
        if (slideRect.width <= 0 || slideRect.height <= 0) return;

        const deltaXPct = (deltaXPx / slideRect.width) * 100;
        const deltaYPct = (deltaYPx / slideRect.height) * 100;
        const nextX = Math.max(0, Math.min(100 - shape.width, shape.x + deltaXPct));
        const nextY = Math.max(0, Math.min(100 - shape.height, shape.y + deltaYPct));

        shape.x = nextX;
        shape.y = nextY;
        shapeEl.style.left = `${nextX}%`;
        shapeEl.style.top = `${nextY}%`;
        this.renderThumbnails();
      },
      onChange: (evt) => {
        const parts = editorDataToTableShapeParts(evt.data, shape, shapeEl.offsetWidth, shapeEl.offsetHeight);
        Object.assign(shape, parts);
        this.renderThumbnails();
        this.syncToolbarForTable(shapeIdx);
      },
      onSelectionChange: () => this.syncToolbarForTable(shapeIdx),
      onDeleteTable: () => {
        const targetIdx = shapeIdx;
        this.deactivateTableEditor();
        this.deleteShapeByIndex(targetIdx);
      },
    });

      // Push undo entry when the editor is deactivated
      const onDeactivate = () => {
        const after = structuredClone(slide.shapes[shapeIdx]) as TableShape;
        if (JSON.stringify(before) === JSON.stringify(after)) {
          return;
        }
        this.undoManager.push({
          undo: () => {
            const s = this.slides[slideIdx]?.shapes[shapeIdx] as TableShape | undefined;
            if (s) Object.assign(s, {
              x: before.x,
              y: before.y,
              rows: before.rows,
              columnWidths: before.columnWidths,
              rowHeights: before.rowHeights,
              hasHeaderRow: before.hasHeaderRow,
              hasFooterRow: before.hasFooterRow,
              showBandedRows: before.showBandedRows,
              showBandedColumns: before.showBandedColumns,
              hasFirstColumn: before.hasFirstColumn,
              hasLastColumn: before.hasLastColumn,
              tablePresetId: before.tablePresetId,
            });
            this.rerenderCurrentSlide();
          },
          redo: () => {
            const s = this.slides[slideIdx]?.shapes[shapeIdx] as TableShape | undefined;
            if (s) Object.assign(s, {
              x: after.x,
              y: after.y,
              rows: after.rows,
              columnWidths: after.columnWidths,
              rowHeights: after.rowHeights,
              hasHeaderRow: after.hasHeaderRow,
              hasFooterRow: after.hasFooterRow,
              showBandedRows: after.showBandedRows,
              showBandedColumns: after.showBandedColumns,
              hasFirstColumn: after.hasFirstColumn,
              hasLastColumn: after.hasLastColumn,
              tablePresetId: after.tablePresetId,
            });
            this.rerenderCurrentSlide();
          },
        });
      };

      this.activeTableEditor = { editor, shapeEl, shapeIdx, before, onDeactivate };
      this.selectedShapeIdx = shapeIdx;
      this.syncToolbarForTable(shapeIdx);
  }

  private deactivateTableEditor(): void {
    if (!this.activeTableEditor) return;
    const { editor, shapeEl, onDeactivate } = this.activeTableEditor;
    this.activeTableEditor = null;
    editor.destroy();
    onDeactivate();
    shapeEl.classList.remove('te-editing');
    shapeEl.style.overflow = '';
    this.rerenderCurrentSlide();
  }

  private syncToolbarForTable(shapeIdx: number): void {
    if (!this.activeTableEditor) return;
    const tableEditor = this.activeTableEditor.editor;
    const selection = tableEditor.getSelection();
    const selRange = tableEditor.getSelectionRange();
    const liveSelection = tableEditor.getLiveSelectionWithinEditor();
    const anchorRun = this.getActiveTableAnchorRun();
    const tableTextStyle = tableEditor.getSelectionTextStyle();
    const styleRun: TextRun | null = tableTextStyle
      ? {
        text: '',
        bold: tableTextStyle.bold,
        italic: tableTextStyle.italic,
        underline: tableTextStyle.underline,
        color: tableTextStyle.color,
        fontFamily: tableTextStyle.fontFamily || anchorRun?.fontFamily || null,
        fontSize: tableTextStyle.fontSizePt != null
          ? Math.round(tableTextStyle.fontSizePt * (4 / 3))
          : (anchorRun?.fontSize ?? null),
        align: tableTextStyle.textAlign === 'center' ? 'ctr' : tableTextStyle.textAlign === 'right' ? 'r' : 'l',
      }
      : anchorRun;
    const selectedShape = this.slides[this.currentSlideIndex]?.shapes[shapeIdx] as ShapeBase | undefined;
    const tableState: import('./ui/SlidesToolbarSections').SlidesTableState = {
      isTableSelected: true,
      tableMultiCellSelected: selection?.isMultiCell ?? false,
      tableAnchorIsMerged: selection?.anchorIsMerged ?? false,
      tableMultiRowSelected: selRange !== null && selRange.start.row !== selRange.end.row,
      tableMultiColSelected: selRange !== null && selRange.start.col !== selRange.end.col,
      tableBorderColor: tableEditor.getAnchorBorderColor(),
      tableBorderStyle: tableEditor.getAnchorBorderStyle(),
    };
    const windowsMlSupported = Boolean(window.electronAPI?.summarizeWithWindowsMl);
    this.toolbar?.refresh(buildSlidesToolbarContext(liveSelection, true, styleRun, selectedShape ?? null, 1, null, tableState, windowsMlSupported, this.windowsMlHardwareAvailable));
  }

  private getActiveTableAnchorRun(): TextRun | null {
    if (!this.activeTableEditor) return null;
    const shapeIdx = this.activeTableEditor.shapeIdx;
    const tableShape = this.slides[this.currentSlideIndex]?.shapes[shapeIdx] as TableShape | undefined;
    if (!tableShape || tableShape.type !== 'table') return null;

    const range = this.activeTableEditor.editor.getSelectionRange();
    const rowIndex = range?.start.row ?? 0;
    const cellIndex = range?.start.col ?? 0;
    return tableShape.rows[rowIndex]?.cells[cellIndex]?.text?.paragraphs?.[0]?.[0] ?? null;
  }

  private mergeTableCells(): void {
    this.activeTableEditor?.editor.mergeSelectedCells();
  }

  private unmergeTableCells(): void {
    this.activeTableEditor?.editor.unmergeSelectedCell();
  }

  private showTableContextMenu(clientX: number, clientY: number): void {
    const items = this.buildTableContextMenuItems();
    this.tableContextMenu.show(items, clientX, clientY);
  }

  private buildTableContextMenuItems(): Array<{ label: string; enabled: boolean; action: () => void }> {
    const editor = this.activeTableEditor?.editor;
    if (!editor) return [];

    const sel = editor.getSelection();
    const isMultiCell = sel?.isMultiCell ?? false;

    const requiredItems: Array<{ label: string; enabled: boolean; action: () => void }> = [
      { label: 'Insert Row Before', enabled: true, action: () => editor.addRowBeforeSelection() },
      { label: 'Insert Row After', enabled: true, action: () => editor.addRowAfterSelection() },
      { label: 'Insert Column Before', enabled: true, action: () => editor.addColumnBeforeSelection() },
      { label: 'Insert Column After', enabled: true, action: () => editor.addColumnAfterSelection() },
      { label: 'Delete Column', enabled: true, action: () => editor.deleteSelectedColumn() },
      { label: 'Delete Row', enabled: true, action: () => editor.deleteSelectedRow() },
      { label: 'Delete Table', enabled: true, action: () => {
        const targetIdx = this.activeTableEditor?.shapeIdx;
        this.deactivateTableEditor();
        if (targetIdx !== undefined) this.deleteShapeByIndex(targetIdx);
      } },
    ];

    if (isMultiCell) {
      return [
        { label: 'Merge Cells', enabled: true, action: () => editor.mergeSelectedCells() },
        ...requiredItems,
      ];
    }

    return requiredItems;
  }

  // ── Shape picker ──────────────────────────────────────────────────────────

  private openShapePicker(): void {
    const anchor = this.toolbarContainer.querySelector<HTMLElement>('[data-item-id="slides-add-shape"]');
    if (!anchor) return;
    this.shapePicker.toggle(anchor, (type) => this.addShapeFromPicker(type));
  }

  private addShapeFromPicker(shapeType: string): void {
    const slideIdx = this.currentSlideIndex;
    const idx = addShape(this.slides[slideIdx], shapeType);
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => {
        removeShape(this.slides[slideIdx], idx);
        this.rerenderCurrentSlide();
      },
      redo: () => {
        addShape(this.slides[slideIdx], shapeType);
        this.rerenderCurrentSlide();
      },
    });
    setTimeout(() => this.editManager.selectShape(idx), 50);
  }

  private addTextBox(): void {
    const slideIdx = this.currentSlideIndex;
    const idx = addTextBox(this.slides[slideIdx]);
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => {
        removeShape(this.slides[slideIdx], idx);
        this.rerenderCurrentSlide();
      },
      redo: () => {
        addTextBox(this.slides[slideIdx]);
        this.rerenderCurrentSlide();
      },
    });
    // Select and immediately activate text editing
    setTimeout(() => {
      this.editManager.selectShape(idx);
      this.editManager.activateTextEditing(idx);
    }, 50);
  }

  private addTableShape(rows = 3, cols = 3): void {
    const slideIdx = this.currentSlideIndex;
    const idx = addTable(this.slides[slideIdx], rows, cols);
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => {
        removeShape(this.slides[slideIdx], idx);
        this.rerenderCurrentSlide();
      },
      redo: () => {
        addTable(this.slides[slideIdx], rows, cols);
        this.rerenderCurrentSlide();
      },
    });
    setTimeout(() => {
      this.editManager.selectShape(idx);
      this.activateTableEditor(idx);
      this.syncToolbarSelection();
    }, 50);
  }

  /**
   * Open a small inline picker to let the user choose the diagram layout type,
   * then insert the chosen diagram type into the current slide.
   */
  private openDiagramPicker(): void {
    const existing = document.getElementById('slides-diagram-picker-popup');
    if (existing) { existing.remove(); return; }

    const TYPES: DiagramType[] = ['list', 'process', 'hierarchy', 'cycle'];
    const LABELS: Record<DiagramType, string> = {
      list: 'List', process: 'Process', hierarchy: 'Hierarchy', cycle: 'Cycle',
    };

    const popup = document.createElement('div');
    popup.id = 'slides-diagram-picker-popup';
    popup.className = 'diagram-picker-popup';
    popup.innerHTML = `
      <div class="diagram-picker-title">Insert Diagram</div>
      <div class="diagram-picker-grid">
        ${TYPES.map(t => `<button class="diagram-picker-item" data-type="${t}">${LABELS[t]}</button>`).join('')}
      </div>`;

    popup.addEventListener('click', (e) => {
      const btn = (e.target as HTMLElement).closest<HTMLElement>('[data-type]');
      if (!btn) return;
      popup.remove();
      this.addDiagramShape(btn.dataset.type as DiagramType);
    });

    // Dismiss on outside click — deferred so the opening click is not caught
    setTimeout(() => {
      const dismiss = (e: MouseEvent) => {
        if (!popup.contains(e.target as Node)) {
          popup.remove();
          document.removeEventListener('click', dismiss, true);
        }
      };
      document.addEventListener('click', dismiss, true);
    }, 0);

    // Position below the diagram toolbar button
    const btn = this.toolbarContainer.querySelector<HTMLElement>('[data-item-id="slides-add-diagram"]')
      ?? this.toolbarContainer;
    const rect = btn.getBoundingClientRect();
    popup.style.top = `${rect.bottom + 4}px`;
    popup.style.left = `${rect.left}px`;
    document.body.appendChild(popup);
  }

  private createDefaultHeaderFooter(): HeaderFooterSettings {
    const dateText = new Intl.DateTimeFormat(undefined, {
      year: 'numeric', month: 'short', day: 'numeric',
    }).format(new Date());
    return {
      showSlideNumber: false,
      showFooter: false,
      showDate: false,
      footerText: '',
      dateText,
    };
  }

  private getCurrentSlideHeaderFooter(): HeaderFooterSettings {
    const slide = this.slides[this.currentSlideIndex];
    return slide?.headerFooter
      ? { ...slide.headerFooter }
      : this.createDefaultHeaderFooter();
  }

  private makePlainTextContent(text: string): TextContent {
    return {
      paragraphs: [[{ text, fontSize: 12, color: '#111827' }]],
    };
  }

  private applyHeaderFooterToSlide(slide: ParsedSlide, slideNumber: number, settings: HeaderFooterSettings): void {
    for (const shape of slide.shapes) {
      const s = shape as ShapeBase;
      if (!s?.isPlaceholder) continue;
      const pType = (s.placeholderType ?? '').toLowerCase();

      if (pType === 'sldnum') {
        s.text = settings.showSlideNumber ? this.makePlainTextContent(String(slideNumber)) : null;
      } else if (pType === 'ftr') {
        const text = (settings.footerText ?? '').trim();
        s.text = settings.showFooter && text ? this.makePlainTextContent(text) : null;
      } else if (pType === 'dt') {
        const text = (settings.dateText ?? '').trim();
        s.text = settings.showDate && text ? this.makePlainTextContent(text) : null;
      }
    }
    slide.headerFooter = { ...settings };
  }

  private openHeaderFooterDialog(): void {
    const existing = document.getElementById('slides-header-footer-popup');
    if (existing) {
      existing.remove();
      return;
    }

    const settings = this.getCurrentSlideHeaderFooter();
    const popup = document.createElement('div');
    popup.id = 'slides-header-footer-popup';
    popup.className = 'header-footer-popup';
    popup.innerHTML = `
      <div class="header-footer-title">Header and Footer</div>
      <label class="header-footer-row">
        <input type="checkbox" data-hf="slideNumber" ${settings.showSlideNumber ? 'checked' : ''} />
        <span>Slide number</span>
      </label>
      <label class="header-footer-row">
        <input type="checkbox" data-hf="date" ${settings.showDate ? 'checked' : ''} />
        <span>Date and time</span>
      </label>
      <label class="header-footer-row">
        <input type="checkbox" data-hf="footer" ${settings.showFooter ? 'checked' : ''} />
        <span>Footer</span>
      </label>
      <input class="header-footer-input" data-hf="footerText" type="text" placeholder="Footer text" value="${(settings.footerText ?? '').replace(/"/g, '&quot;')}" />
      <input class="header-footer-input" data-hf="dateText" type="text" placeholder="Date text" value="${(settings.dateText ?? '').replace(/"/g, '&quot;')}" />
      <div class="header-footer-actions">
        <button class="btn-icon" data-hf-action="apply">Apply</button>
        <button class="btn-icon" data-hf-action="apply-all">Apply All</button>
        <button class="btn-icon" data-hf-action="close">Close</button>
      </div>
    `;

    popup.addEventListener('click', (e) => {
      const btn = (e.target as HTMLElement).closest<HTMLElement>('[data-hf-action]');
      if (!btn) return;
      const action = btn.dataset.hfAction;
      if (action === 'close') {
        popup.remove();
        return;
      }

      const next: HeaderFooterSettings = {
        showSlideNumber: (popup.querySelector<HTMLInputElement>('input[data-hf="slideNumber"]')?.checked) ?? false,
        showDate: (popup.querySelector<HTMLInputElement>('input[data-hf="date"]')?.checked) ?? false,
        showFooter: (popup.querySelector<HTMLInputElement>('input[data-hf="footer"]')?.checked) ?? false,
        footerText: popup.querySelector<HTMLInputElement>('input[data-hf="footerText"]')?.value ?? '',
        dateText: popup.querySelector<HTMLInputElement>('input[data-hf="dateText"]')?.value ?? this.createDefaultHeaderFooter().dateText,
      };

      this.applyHeaderFooterSettings(next, action === 'apply-all');
      if (action === 'apply') popup.remove();
    });

    setTimeout(() => {
      const dismiss = (e: MouseEvent) => {
        if (!popup.contains(e.target as Node)) {
          popup.remove();
          document.removeEventListener('click', dismiss, true);
        }
      };
      document.addEventListener('click', dismiss, true);
    }, 0);

    const anchor = this.toolbarContainer.querySelector<HTMLElement>('[data-item-id="slides-header-footer"]')
      ?? this.toolbarContainer;
    const rect = anchor.getBoundingClientRect();
    popup.style.top = `${rect.bottom + 4}px`;
    popup.style.left = `${rect.left}px`;
    document.body.appendChild(popup);
  }

  private applyHeaderFooterSettings(settings: HeaderFooterSettings, applyAll: boolean): void {
    const targetIndices = applyAll
      ? this.slides.map((_, idx) => idx)
      : [this.currentSlideIndex];
    if (targetIndices.length === 0) return;

    const snapshots = targetIndices.map((idx) => {
      const slide = this.slides[idx];
      return {
        idx,
        shapes: structuredClone(slide.shapes),
        headerFooter: slide.headerFooter ? { ...slide.headerFooter } : null,
      };
    });

    for (const idx of targetIndices) {
      this.applyHeaderFooterToSlide(this.slides[idx], idx + 1, settings);
    }

    this.rerenderCurrentSlide();

    this.undoManager.push({
      undo: () => {
        for (const snap of snapshots) {
          this.slides[snap.idx].shapes = structuredClone(snap.shapes);
          this.slides[snap.idx].headerFooter = snap.headerFooter ? { ...snap.headerFooter } : null;
        }
        this.rerenderCurrentSlide();
      },
      redo: () => {
        for (const idx of targetIndices) {
          this.applyHeaderFooterToSlide(this.slides[idx], idx + 1, settings);
        }
        this.rerenderCurrentSlide();
      },
    });
  }

  private addDiagramShape(diagramType: DiagramType = 'list'): void {
    const slideIdx = this.currentSlideIndex;
    const idx = addDiagram(this.slides[slideIdx], diagramType);
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => { removeShape(this.slides[slideIdx], idx); this.rerenderCurrentSlide(); },
      redo: () => { addDiagram(this.slides[slideIdx], diagramType); this.rerenderCurrentSlide(); },
    });
    setTimeout(() => this.editManager.selectShape(idx), 50);
  }

  private insertChart(): void {
    const slideIdx = this.currentSlideIndex;
    const idx = addChart(this.slides[slideIdx]);
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => { removeShape(this.slides[slideIdx], idx); this.rerenderCurrentSlide(); },
      redo: () => { addChart(this.slides[slideIdx]); this.rerenderCurrentSlide(); },
    });
    setTimeout(() => this.editManager.selectShape(idx), 50);
  }

  private openChartConfigDialog(idx: number): void {
    const slide = this.slides[this.currentSlideIndex];
    const shape = slide.shapes[idx] as ChartShape;
    if (!shape?.userChart) return;
    const dialog = new StaticChartConfigDialog(
      shape.userChart,
      (updated) => {
        const slideIdx = this.currentSlideIndex;
        const prev = { ...shape.userChart! };
        updateShape(slide, idx, { userChart: updated } as Partial<ChartShape>);
        this.rerenderCurrentSlide();
        this.undoManager.push({
          undo: () => { updateShape(this.slides[slideIdx], idx, { userChart: prev } as Partial<ChartShape>); this.rerenderCurrentSlide(); },
          redo: () => { updateShape(this.slides[slideIdx], idx, { userChart: updated } as Partial<ChartShape>); this.rerenderCurrentSlide(); },
        });
        dialog.destroy();
      },
      () => dialog.destroy(),
    );
  }

  private getEffectiveSelectedShapeIndices(): number[] {
    if (this.selectedShapeIndices.size > 0) {
      return [...this.selectedShapeIndices].sort((a, b) => a - b);
    }
    return this.selectedShapeIdx !== null ? [this.selectedShapeIdx] : [];
  }

  private restoreShapeSelection(indices: number[]): void {
    const valid = indices.filter((idx) => idx >= 0 && idx < this.slides[this.currentSlideIndex].shapes.length);
    this.selectedShapeIndices = new Set(valid);
    this.selectedShapeIdx = valid.length > 0 ? valid[valid.length - 1] : null;
    this.editManager.selectShapes(valid, this.selectedShapeIdx);
  }

  private applyFieldsToSelectedShapes(fields: Partial<ShapeBase>): void {
    const indices = this.getEffectiveSelectedShapeIndices();
    if (indices.length === 0) return;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const before = indices.map((idx) => {
      const s = slide.shapes[idx] as ShapeBase;
      return {
        idx,
        fields: {
          fill: s.fill,
          stroke: s.stroke,
          strokeDash: s.strokeDash,
          strokeWidth: s.strokeWidth,
        } as Partial<ShapeBase>,
      };
    });

    for (const idx of indices) {
      updateShape(slide, idx, fields);
    }
    this.rerenderCurrentSlide();
    this.restoreShapeSelection(indices);

    const after = indices.map((idx) => ({ idx, fields: { ...fields } }));
    this.undoManager.push({
      undo: () => {
        for (const item of before) {
          updateShape(slide, item.idx, item.fields);
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
      redo: () => {
        for (const item of after) {
          updateShape(slide, item.idx, item.fields);
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
    });
  }

  private applyShapeFillColor(color: string): void {
    this.applyFieldsToSelectedShapes({ fill: color });
  }

  private applyShapeStrokeColor(color: string): void {
    this.applyFieldsToSelectedShapes({ stroke: color, strokeWidth: 1 });
  }

  private applyShapeStrokeStyle(style: string): void {
    if (style === 'none') {
      this.applyFieldsToSelectedShapes({ stroke: 'none' });
      return;
    }
    const strokeDash: ShapeBase['strokeDash'] = style === 'dot' ? 'dot' : style === 'dash' ? 'dash' : 'solid';
    const current = this.getPrimarySelectedShape();
    const stroke = current?.stroke && current.stroke !== 'none' ? current.stroke : '#111827';
    this.applyFieldsToSelectedShapes({ strokeDash, strokeWidth: 1, stroke });
  }

  private alignSelectedShapes(mode: 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom'): void {
    const indices = this.getEffectiveSelectedShapeIndices();
    if (indices.length === 0) return;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const shapes = indices
      .map((idx) => ({ idx, shape: slide.shapes[idx] as ShapeBase | undefined }))
      .filter((item): item is { idx: number; shape: ShapeBase } => Boolean(item.shape));
    if (shapes.length === 0) return;

    const before = shapes.map(({ idx, shape }) => ({
      idx,
      x: shape.x,
      y: shape.y,
    }));

    if (shapes.length === 1) {
      const only = shapes[0].shape;
      switch (mode) {
        case 'left': only.x = 0; break;
        case 'center': only.x = (100 - only.width) / 2; break;
        case 'right': only.x = 100 - only.width; break;
        case 'top': only.y = 0; break;
        case 'middle': only.y = (100 - only.height) / 2; break;
        case 'bottom': only.y = 100 - only.height; break;
      }
    } else {
      const minX = Math.min(...shapes.map((s) => s.shape.x));
      const minY = Math.min(...shapes.map((s) => s.shape.y));
      const maxRight = Math.max(...shapes.map((s) => s.shape.x + s.shape.width));
      const maxBottom = Math.max(...shapes.map((s) => s.shape.y + s.shape.height));
      const centerX = (minX + maxRight) / 2;
      const centerY = (minY + maxBottom) / 2;

      for (const { shape } of shapes) {
        switch (mode) {
          case 'left': shape.x = minX; break;
          case 'center': shape.x = centerX - shape.width / 2; break;
          case 'right': shape.x = maxRight - shape.width; break;
          case 'top': shape.y = minY; break;
          case 'middle': shape.y = centerY - shape.height / 2; break;
          case 'bottom': shape.y = maxBottom - shape.height; break;
        }
      }
    }

    this.rerenderCurrentSlide();
    this.restoreShapeSelection(indices);

    const after = shapes.map(({ idx, shape }) => ({ idx, x: shape.x, y: shape.y }));
    this.undoManager.push({
      undo: () => {
        for (const item of before) {
          updateShape(slide, item.idx, { x: item.x, y: item.y });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
      redo: () => {
        for (const item of after) {
          updateShape(slide, item.idx, { x: item.x, y: item.y });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
    });
  }

  private moveSelectedShapeOrder(direction: 'before' | 'after'): void {
    if (this.selectedShapeIdx === null) return;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const from = this.selectedShapeIdx;
    const to = direction === 'before' ? from - 1 : from + 1;
    if (to < 0 || to >= slide.shapes.length) return;

    const beforeSnapshot = structuredClone(slide.shapes);
    const [shape] = slide.shapes.splice(from, 1);
    slide.shapes.splice(to, 0, shape);
    this.normalizeShapeZOrder(slide);
    this.selectedShapeIdx = to;
    this.rerenderCurrentSlide();
    this.editManager.selectShape(to);

    const afterSnapshot = structuredClone(slide.shapes);
    this.undoManager.push({
      undo: () => {
        slide.shapes.splice(0, slide.shapes.length, ...structuredClone(beforeSnapshot));
        this.normalizeShapeZOrder(slide);
        this.selectedShapeIdx = from;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(from);
      },
      redo: () => {
        slide.shapes.splice(0, slide.shapes.length, ...structuredClone(afterSnapshot));
        this.normalizeShapeZOrder(slide);
        this.selectedShapeIdx = to;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(to);
      },
    });
  }

  private normalizeShapeZOrder(slide: ParsedSlide): void {
    slide.shapes.forEach((shape, i) => {
      (shape as ShapeBase).zIndex = (i + 1) * 10;
    });
  }

  // ── Design Tools ──────────────────────────────────────────────────────────

  private duplicateSelectedShape(): void {
    if (this.selectedShapeIdx === null) return;
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const originalIdx = this.selectedShapeIdx;
    const shape = slide.shapes[originalIdx];
    if (!shape) return;

    const clone = structuredClone(shape);
    // Offset the duplicate slightly
    const base = clone as ShapeBase;
    base.x = (base.x ?? 0) + 2;
    base.y = (base.y ?? 0) + 2;

    // Assign new shapeId
    const maxId = slide.shapes.reduce((m, s) => Math.max(m, (s as ShapeBase).shapeId ?? 0), 0);
    base.shapeId = maxId + 1;

    slide.shapes.push(clone);
    this.normalizeShapeZOrder(slide);
    const newIdx = slide.shapes.length - 1;
    this.selectedShapeIdx = newIdx;
    this.rerenderCurrentSlide();
    this.editManager.selectShape(newIdx);

    this.undoManager.push({
      undo: () => {
        slide.shapes.splice(newIdx, 1);
        this.normalizeShapeZOrder(slide);
        this.selectedShapeIdx = originalIdx;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(originalIdx);
      },
      redo: () => {
        slide.shapes.push(structuredClone(clone));
        this.normalizeShapeZOrder(slide);
        this.selectedShapeIdx = slide.shapes.length - 1;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(slide.shapes.length - 1);
      },
    });
  }

  private distributeObjectsHorizontally(): void {
    const indices = this.getEffectiveSelectedShapeIndices();
    if (indices.length < 3) return; // Need at least 3 shapes to distribute
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const shapes = indices
      .map((idx) => ({ idx, shape: slide.shapes[idx] as ShapeBase | undefined }))
      .filter((item): item is { idx: number; shape: ShapeBase } => Boolean(item.shape));
    if (shapes.length < 3) return;

    const before = shapes.map(({ idx, shape }) => ({ idx, x: shape.x }));

    // Sort by x position
    const sorted = [...shapes].sort((a, b) => a.shape.x - b.shape.x);
    const leftMost = sorted[0].shape.x;
    const rightMost = sorted[sorted.length - 1].shape.x + sorted[sorted.length - 1].shape.width;
    const totalGap = rightMost - leftMost - shapes.reduce((sum, s) => sum + s.shape.width, 0);
    const gapBetween = totalGap / (shapes.length - 1);

    let currentX = leftMost;
    for (const item of sorted) {
      item.shape.x = currentX;
      currentX += item.shape.width + gapBetween;
    }

    this.rerenderCurrentSlide();
    this.restoreShapeSelection(indices);

    const after = shapes.map(({ idx, shape }) => ({ idx, x: shape.x }));
    this.undoManager.push({
      undo: () => {
        for (const item of before) {
          updateShape(slide, item.idx, { x: item.x });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
      redo: () => {
        for (const item of after) {
          updateShape(slide, item.idx, { x: item.x });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
    });
  }

  private distributeObjectsVertically(): void {
    const indices = this.getEffectiveSelectedShapeIndices();
    if (indices.length < 3) return; // Need at least 3 shapes to distribute
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    const shapes = indices
      .map((idx) => ({ idx, shape: slide.shapes[idx] as ShapeBase | undefined }))
      .filter((item): item is { idx: number; shape: ShapeBase } => Boolean(item.shape));
    if (shapes.length < 3) return;

    const before = shapes.map(({ idx, shape }) => ({ idx, y: shape.y }));

    // Sort by y position
    const sorted = [...shapes].sort((a, b) => a.shape.y - b.shape.y);
    const topMost = sorted[0].shape.y;
    const bottomMost = sorted[sorted.length - 1].shape.y + sorted[sorted.length - 1].shape.height;
    const totalGap = bottomMost - topMost - shapes.reduce((sum, s) => sum + s.shape.height, 0);
    const gapBetween = totalGap / (shapes.length - 1);

    let currentY = topMost;
    for (const item of sorted) {
      item.shape.y = currentY;
      currentY += item.shape.height + gapBetween;
    }

    this.rerenderCurrentSlide();
    this.restoreShapeSelection(indices);

    const after = shapes.map(({ idx, shape }) => ({ idx, y: shape.y }));
    this.undoManager.push({
      undo: () => {
        for (const item of before) {
          updateShape(slide, item.idx, { y: item.y });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
      redo: () => {
        for (const item of after) {
          updateShape(slide, item.idx, { y: item.y });
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(indices);
      },
    });
  }

  private openSelectionPane(): void {
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;

    this.selectionPane.show(slide.shapes, this.selectedShapeIdx, {
      onShapeSelect: (shapeIdx) => {
        this.selectedShapeIdx = shapeIdx;
        this.selectedShapeIndices.clear();
        this.selectedShapeIndices.add(shapeIdx);
        this.editManager.selectShape(shapeIdx);
        this.syncToolbarSelection();
      },
      onShapeVisibilityToggle: (shapeIdx) => {
        const shape = slide.shapes[shapeIdx] as ShapeBase;
        if (!shape) return;

        const wasHidden = shape.hidden ?? false;
        shape.hidden = !wasHidden;
        this.rerenderCurrentSlide();

        // Refresh the selection pane
        this.selectionPane.show(slide.shapes, this.selectedShapeIdx, {
          onShapeSelect: this.openSelectionPane.bind(this),
          onShapeVisibilityToggle: this.openSelectionPane.bind(this),
          onShapeReorder: this.openSelectionPane.bind(this),
          onShapeRename: this.openSelectionPane.bind(this),
        } as any);

        this.undoManager.push({
          undo: () => {
            shape.hidden = wasHidden;
            this.rerenderCurrentSlide();
          },
          redo: () => {
            shape.hidden = !wasHidden;
            this.rerenderCurrentSlide();
          },
        });
      },
      onShapeReorder: (fromIdx, toIdx) => {
        if (fromIdx === toIdx) return;

        const beforeSnapshot = structuredClone(slide.shapes);
        const [shape] = slide.shapes.splice(fromIdx, 1);
        const insertAt = toIdx > fromIdx ? toIdx - 1 : toIdx;
        slide.shapes.splice(insertAt, 0, shape);
        this.normalizeShapeZOrder(slide);

        if (this.selectedShapeIdx === fromIdx) {
          this.selectedShapeIdx = insertAt;
        }

        this.rerenderCurrentSlide();
        this.selectionPane.show(slide.shapes, this.selectedShapeIdx, {
          onShapeSelect: this.openSelectionPane.bind(this),
          onShapeVisibilityToggle: this.openSelectionPane.bind(this),
          onShapeReorder: this.openSelectionPane.bind(this),
          onShapeRename: this.openSelectionPane.bind(this),
        } as any);

        const afterSnapshot = structuredClone(slide.shapes);
        this.undoManager.push({
          undo: () => {
            slide.shapes.splice(0, slide.shapes.length, ...structuredClone(beforeSnapshot));
            this.normalizeShapeZOrder(slide);
            this.rerenderCurrentSlide();
          },
          redo: () => {
            slide.shapes.splice(0, slide.shapes.length, ...structuredClone(afterSnapshot));
            this.normalizeShapeZOrder(slide);
            this.rerenderCurrentSlide();
          },
        });
      },
      onShapeRename: (shapeIdx, name) => {
        const shape = slide.shapes[shapeIdx] as ShapeBase;
        if (!shape) return;

        const oldName = shape.name;
        shape.name = name;

        this.undoManager.push({
          undo: () => {
            shape.name = oldName;
          },
          redo: () => {
            shape.name = name;
          },
        });
      },
    });
  }

  private activateEyedropper(targetProperty: 'fill' | 'stroke'): void {
    this.eyedropperTool.activate((color) => {
      if (targetProperty === 'fill') {
        this.applyShapeFillColor(color);
      } else {
        this.applyShapeStrokeColor(color);
      }
    });
  }

  private openThemeEditor(): void {
    if (!this.currentTheme) {
      this.currentTheme = {
        colors: {
          dk1: '#000000',
          lt1: '#FFFFFF',
          dk2: '#1F497D',
          lt2: '#EEECE1',
          accent1: '#5B9BD5',
          accent2: '#ED7D31',
          accent3: '#A5A5A5',
          accent4: '#FFC000',
          accent5: '#4472C4',
          accent6: '#70AD47',
          hlink: '#0563C1',
          folHlink: '#954F72',
        },
        fonts: { majorFont: 'Calibri Light', minorFont: 'Calibri' },
      };
    }

    this.themeEditorDialog.open(this.currentTheme, {
      onApply: (theme) => this.applyTheme(theme),
      onClose: () => { /* no-op */ },
    });
  }

  private applyTheme(theme: ThemeData): void {
    this.currentTheme = theme;
    
    // Update parser theme
    this.parser.setThemeColors(theme.colors);
    this.parser.setThemeFonts(theme.fonts);

    // Re-render current slide and thumbnails with new theme
    this.rerenderCurrentSlide();
    this.renderThumbnails();
    
    // Show success message
    this.statusOverlay.showSuccess('Theme applied successfully');
    setTimeout(() => this.statusOverlay.hide(), 2000);
  }

  private deleteSelectedShape(): void {
    const selected = this.getEffectiveSelectedShapeIndices();
    if (selected.length > 1) {
      this.deleteSelectedShapes(selected);
      return;
    }
    if (this.selectedShapeIdx === null) return;
    const slideIdx = this.currentSlideIndex;
    const idx = this.selectedShapeIdx;
    const snapshot = JSON.parse(JSON.stringify(this.slides[slideIdx].shapes[idx]));
    removeShape(this.slides[slideIdx], idx);
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.rerenderCurrentSlide();
    this.undoManager.push({
      undo: () => {
        this.slides[slideIdx].shapes.splice(idx, 0, snapshot);
        this.rerenderCurrentSlide();
      },
      redo: () => {
        removeShape(this.slides[slideIdx], idx);
        this.rerenderCurrentSlide();
      },
    });
  }

  private deleteShapeByIndex(idx: number): void {
    const slideIdx = this.currentSlideIndex;
    const slide = this.slides[slideIdx];
    if (!slide || idx < 0 || idx >= slide.shapes.length) return;

    const snapshot = JSON.parse(JSON.stringify(slide.shapes[idx]));
    removeShape(slide, idx);
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.rerenderCurrentSlide();

    this.undoManager.push({
      undo: () => {
        this.slides[slideIdx].shapes.splice(idx, 0, snapshot);
        this.rerenderCurrentSlide();
      },
      redo: () => {
        removeShape(this.slides[slideIdx], idx);
        this.rerenderCurrentSlide();
      },
    });
  }

  private deleteSelectedShapes(indices: number[]): void {
    if (indices.length === 0) return;
    const slideIdx = this.currentSlideIndex;
    const slide = this.slides[slideIdx];
    if (!slide) return;

    const sorted = [...new Set(indices)].sort((a, b) => b - a);
    const snapshots = sorted.map((idx) => ({ idx, shape: structuredClone(slide.shapes[idx]) as AnyShape }));

    for (const { idx } of snapshots) {
      removeShape(slide, idx);
    }
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.rerenderCurrentSlide();

    this.undoManager.push({
      undo: () => {
        const reinserts = [...snapshots].sort((a, b) => a.idx - b.idx);
        for (const { idx, shape } of reinserts) {
          slide.shapes.splice(idx, 0, shape);
        }
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(reinserts.map((s) => s.idx));
      },
      redo: () => {
        for (const { idx } of snapshots) {
          removeShape(slide, idx);
        }
        this.selectedShapeIdx = null;
        this.selectedShapeIndices.clear();
        this.rerenderCurrentSlide();
      },
    });
  }

  private onImageFileSelected(): void {
    const file = this.imageFileInput?.files?.[0];
    if (!file) return;

    const slideIdx = this.currentSlideIndex;
    const reader = new FileReader();
    reader.onload = (e) => {
      const src = e.target?.result as string;
      if (src) {
        const idx = addImage(this.slides[slideIdx], src);
        this.rerenderCurrentSlide();
        setTimeout(() => this.editManager.selectShape(idx), 50);
        this.undoManager.push({
          undo: () => {
            removeShape(this.slides[slideIdx], idx);
            this.rerenderCurrentSlide();
          },
          redo: () => {
            addImage(this.slides[slideIdx], src);
            this.rerenderCurrentSlide();
          },
        });
      }
    };
    reader.readAsDataURL(file);

    // Reset input so same file can be selected again
    if (this.imageFileInput) this.imageFileInput.value = '';
  }

  private openImageReplaceDialog(idx: number): void {
    const slide = this.slides[this.currentSlideIndex];
    const shape = slide?.shapes[idx] as PictureShape | undefined;
    if (!shape || shape.type !== 'picture') return;

    const current: ImageSettingsValues = {
      left: shape.x,
      top: shape.y,
      width: shape.width,
      height: shape.height,
      hyperlink: (shape as any).hyperlink ?? '',
      cropLeft: (shape as any).cropLeft ?? 0,
      cropTop: (shape as any).cropTop ?? 0,
      cropRight: (shape as any).cropRight ?? 0,
      cropBottom: (shape as any).cropBottom ?? 0,
      shadow: Boolean(shape.shadow),
      transparency: Math.round((1 - ((shape as any).opacity ?? 1)) * 100),
    };

    this.imageSettingsDialog.open({
      app: 'slides',
      title: 'Image settings',
      features: {
        position: true,
        hyperlink: true,
        crop: true,
        shadow: true,
        transparency: true,
      },
      values: current,
      onApply: (next) => {
        shape.x = next.left;
        shape.y = next.top;
        shape.width = Math.max(1, next.width);
        shape.height = Math.max(1, next.height);
        (shape as any).hyperlink = next.hyperlink;
        (shape as any).cropLeft = next.cropLeft;
        (shape as any).cropTop = next.cropTop;
        (shape as any).cropRight = next.cropRight;
        (shape as any).cropBottom = next.cropBottom;
        (shape as any).opacity = 1 - Math.max(0, Math.min(100, next.transparency)) / 100;
        shape.shadow = next.shadow
          ? (shape.shadow ?? { color: '#000000', opacity: 0.25, blur: 4, angle: 45, distance: 4 })
          : null;
        this.rerenderCurrentSlide();
        this.editManager.selectShape(idx);
      },
    });
  }

  private onReplaceImageFileSelected(): void {
    const file = this.replaceImageFileInput?.files?.[0];
    if (!file || this.replaceImageShapeIdx === null) return;

    const idx = this.replaceImageShapeIdx;
    const slideIdx = this.currentSlideIndex;
    const slide = this.slides[slideIdx];
    const shape = slide?.shapes[idx] as PictureShape | undefined;
    if (!shape || shape.type !== 'picture') return;

    const prevSrc = shape.src;
    const reader = new FileReader();
    reader.onload = (e) => {
      const newSrc = e.target?.result as string;
      if (!newSrc) return;
      shape.src = newSrc;
      this.rerenderCurrentSlide();
      this.editManager.selectShape(idx);
      this.undoManager.push({
        undo: () => {
          (this.slides[slideIdx].shapes[idx] as PictureShape).src = prevSrc;
          this.rerenderCurrentSlide();
        },
        redo: () => {
          (this.slides[slideIdx].shapes[idx] as PictureShape).src = newSrc;
          this.rerenderCurrentSlide();
        },
      });
    };
    reader.readAsDataURL(file);

    if (this.replaceImageFileInput) this.replaceImageFileInput.value = '';
    this.replaceImageShapeIdx = null;
  }

  private readonly videoManager = new VideoManager();

  private onVideoFileSelected(): void {
    const file = this.videoFileInput?.files?.[0];
    if (!file) return;

    const slideIdx = this.currentSlideIndex;
    this.videoManager.readVideoFile(file).then(({ src, mimeType, isAudio }) => {
      const idx = addVideo(this.slides[slideIdx], src, mimeType, isAudio);
      this.rerenderCurrentSlide();
      setTimeout(() => this.editManager.selectShape(idx), 50);
      this.undoManager.push({
        undo: () => {
          removeShape(this.slides[slideIdx], idx);
          this.rerenderCurrentSlide();
        },
        redo: () => {
          addVideo(this.slides[slideIdx], src, mimeType, isAudio);
          this.rerenderCurrentSlide();
        },
      });
    }).catch((err) => {
      console.error('Failed to insert video:', err);
    });

    // Reset so the same file can be selected again
    if (this.videoFileInput) this.videoFileInput.value = '';
  }

  private rerenderCurrentSlide(): void {
    // Discard active table editor without committing (model already up-to-date)
    if (this.activeTableEditor) {
      const { editor, shapeEl } = this.activeTableEditor;
      editor.destroy();
      this.activeTableEditor = null;
      shapeEl.style.overflow = '';
    }
    this.editManager.deactivate();
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.positionPanel.hide();
    this.slideContent.innerHTML = this.renderer.createSlideHTML(
      this.slides[this.currentSlideIndex], this.editMode,
    );
    this.applyZoomToSlide();
    this.renderThumbnails();
    if (this.editMode) this.activateEditOnSlide();
    this.editManager.updateShapes(this.slides[this.currentSlideIndex].shapes);
    if (!this.editMode) {
      const slideIdx = this.currentSlideIndex;
      setTimeout(() => this.cacheRenderedTableRowHeights(slideIdx), 50);
    }
  }

  private cacheRenderedTableRowHeights(slideIdx: number): void {
    if (this.editMode || this.currentSlideIndex !== slideIdx) return;

    const tableShapes = this.slideContent.querySelectorAll<HTMLElement>('.slide-shape.table-shape');
    tableShapes.forEach((shapeEl) => {
      const shapeIdx = Number(shapeEl.dataset.shapeIdx ?? shapeEl.dataset['shapeIdx']);
      if (!Number.isFinite(shapeIdx)) return;

      const rowHeightsPx: number[] = [];
      let lastRowTop: number | null = null;
      for (const cellEl of Array.from(shapeEl.querySelectorAll<HTMLElement>('.table-cell'))) {
        const rect = cellEl.getBoundingClientRect();
        if (rect.height <= 0) continue;
        if (lastRowTop === null || Math.abs(rect.top - lastRowTop) > 0.5) {
          rowHeightsPx.push(rect.height);
          lastRowTop = rect.top;
        }
      }

      if (rowHeightsPx.length > 0) {
        this.tableRowHeightCache.set(`${slideIdx}:${shapeIdx}`, rowHeightsPx);
      }
    });
  }

  // ─── Save / export ───────────────────────────────────────────────────────

  private async savePPTX(): Promise<void> {
    this.statusOverlay.showLoading('Saving presentation…');
    try {
      const unchangedSourceSlides = this.slides
        .map((slide, index) => {
          const sourcePath = slide.sourceSlidePath ?? null;
          const sourceRelsPath = slide.sourceSlideRelsPath ?? null;
          const original = this.loadedSlideSnapshots.get(slide);
          const isUnchanged = typeof original === 'string' && original === JSON.stringify(slide);
          if (!sourcePath || !sourceRelsPath || !isUnchanged) return null;
          return { index, sourcePath, sourceRelsPath };
        })
        .filter((item): item is { index: number; sourcePath: string; sourceRelsPath: string } => !!item);

      const blob = await this.serializer.serialize(this.slides, {
        basePptx: this.sourcePptxBuffer,
        unchangedSourceSlides,
      });
      await saveFileWithPrompt(blob, {
        defaultFileName: 'presentation.pptx',
        title: 'Save Presentation',
        filters: [{ name: 'PowerPoint Presentation', extensions: ['pptx'] }],
      });
      this.sourcePptxBuffer = await blob.arrayBuffer();
      this.loadedSlideSnapshots = new WeakMap();
      for (const slide of this.slides) {
        this.loadedSlideSnapshots.set(slide, JSON.stringify(slide));
      }
    } catch (err) {
      console.error('Save failed:', err);
      this.statusOverlay.showError('Failed to save the presentation.');
      return;
    }
    this.statusOverlay.hide();
  }

  private renderThumbnails(): void {
    this.thumbnailList.innerHTML = '';
    this.slides.forEach((slide, index) => {
      // Pass a no-op: selection is handled entirely by applyThumbnailDragEvents via mousedown
      const thumbnail = this.renderer.createThumbnail(slide, index, () => { /* handled by mousedown */ });
      this.applyThumbnailDragEvents(thumbnail, index);
      this.thumbnailList.appendChild(thumbnail);
    });
    this.refreshThumbnailSelection();
    this.slideNumberInput.max = String(this.slides.length);

    // Drop-zone on the list itself (after last item)
    this.thumbnailList.addEventListener('dragover', (e) => {
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
    }, { once: false });
  }

  // ── Thumbnail click selection (multi-select support) ───────────────────────

  private selectThumbnail(index: number, e?: MouseEvent): void {
    if (e && (e.ctrlKey || e.metaKey)) {
      // Toggle this item in/out of selection
      if (this.selectedSlideIndices.has(index)) {
        this.selectedSlideIndices.delete(index);
        // Keep at least the current slide selected
        if (this.selectedSlideIndices.size === 0) {
          this.selectedSlideIndices.add(this.currentSlideIndex);
        }
      } else {
        this.selectedSlideIndices.add(index);
      }
      // Primary slide is the one we clicked
      this.displaySlide(index);
    } else if (e && e.shiftKey && this.selectedSlideIndices.size > 0) {
      // Range select from last primary to clicked
      const from = this.currentSlideIndex;
      const to = index;
      const min = Math.min(from, to);
      const max = Math.max(from, to);
      this.selectedSlideIndices.clear();
      for (let i = min; i <= max; i++) this.selectedSlideIndices.add(i);
      this.displaySlide(index);
    } else {
      this.selectedSlideIndices = new Set([index]);
      this.displaySlide(index);
    }
    this.refreshThumbnailSelection();
  }

  private refreshThumbnailSelection(): void {
    const thumbnails = this.thumbnailList.querySelectorAll('.thumbnail');
    thumbnails.forEach((thumb, i) => {
      thumb.classList.toggle('active', i === this.currentSlideIndex);
      thumb.classList.toggle('selected', this.selectedSlideIndices.has(i));
    });
  }

  // ── Drag-and-drop reordering ───────────────────────────────────────────────

  private applyThumbnailDragEvents(thumbnail: HTMLElement, index: number): void {
    thumbnail.setAttribute('draggable', 'true');

    thumbnail.addEventListener('mousedown', (e: MouseEvent) => {
      // Override click handler to support multi-select modifiers
      if (e.button !== 0) return;
      this.selectThumbnail(index, e);
    });

    thumbnail.addEventListener('dragstart', (e: DragEvent) => {
      this.dragSrcIndex = index;
      thumbnail.classList.add('dragging');
      if (e.dataTransfer) {
        e.dataTransfer.effectAllowed = 'move';
        e.dataTransfer.setData('text/plain', String(index));
      }
    });

    thumbnail.addEventListener('dragend', () => {
      this.dragSrcIndex = null;
      thumbnail.classList.remove('dragging');
      this.thumbnailList.querySelectorAll('.drag-over').forEach(el => el.classList.remove('drag-over'));
    });

    thumbnail.addEventListener('dragover', (e: DragEvent) => {
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
      this.thumbnailList.querySelectorAll('.drag-over').forEach(el => el.classList.remove('drag-over'));
      thumbnail.classList.add('drag-over');
    });

    thumbnail.addEventListener('dragleave', () => {
      thumbnail.classList.remove('drag-over');
    });

    thumbnail.addEventListener('drop', (e: DragEvent) => {
      e.preventDefault();
      thumbnail.classList.remove('drag-over');
      if (this.dragSrcIndex === null || this.dragSrcIndex === index) return;
      this.reorderSlide(this.dragSrcIndex, index);
    });
  }

  private reorderSlide(fromIndex: number, toIndex: number): void {
    const snapshot = [...this.slides];
    const newIndex = moveSlide(this.slides, fromIndex, toIndex);
    // Update current slide index to follow the moved slide
    const prevCurrent = this.currentSlideIndex;
    this.currentSlideIndex = newIndex;
    this.selectedSlideIndices = new Set([newIndex]);
    this.renderThumbnails();
    this.displaySlide(newIndex);

    this.undoManager.push({
      undo: () => {
        this.slides.splice(0, this.slides.length, ...snapshot);
        this.currentSlideIndex = prevCurrent;
        this.selectedSlideIndices = new Set([prevCurrent]);
        this.renderThumbnails();
        this.displaySlide(prevCurrent);
      },
      redo: () => {
        moveSlide(this.slides, fromIndex, toIndex);
        this.currentSlideIndex = newIndex;
        this.selectedSlideIndices = new Set([newIndex]);
        this.renderThumbnails();
        this.displaySlide(newIndex);
      },
    });
  }

  // ── Copy / Paste slides ────────────────────────────────────────────────────

  private copySelectedSlides(): void {
    const sorted = [...this.selectedSlideIndices].sort((a, b) => a - b);
    this.copiedSlides = sorted.map(i => structuredClone(this.slides[i]) as ParsedSlide);
  }

  private copySelectedShapes(): void {
    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return;
    const indices = this.getEffectiveSelectedShapeIndices();
    if (indices.length === 0) return;
    const shapes = indices
      .map((idx) => slide.shapes[idx])
      .filter((shape): shape is AnyShape => Boolean(shape));
    if (shapes.length === 0) return;
    ClipboardManager.getInstance().copySlideShapes(shapes);
  }

  private pasteShapes(): boolean {
    const clip = ClipboardManager.getInstance().paste();
    if (!clip || clip.kind !== 'slide-shapes' || clip.shapes.length === 0) return false;

    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return false;

    const OFFSET = 20;
    const startIndex = slide.shapes.length;
    const pasted = clip.shapes.map((shape) => {
      const clone = structuredClone(shape) as AnyShape;
      clone.x += OFFSET;
      clone.y += OFFSET;
      return clone;
    });

    slide.shapes.push(...pasted);
    const selected = pasted.map((_, i) => startIndex + i);
    this.rerenderCurrentSlide();
    this.restoreShapeSelection(selected);

    this.undoManager.push({
      undo: () => {
        slide.shapes.splice(startIndex, pasted.length);
        this.rerenderCurrentSlide();
        this.selectedShapeIdx = null;
        this.selectedShapeIndices.clear();
      },
      redo: () => {
        const redoPasted = pasted.map((shape) => structuredClone(shape) as AnyShape);
        slide.shapes.splice(startIndex, 0, ...redoPasted);
        this.rerenderCurrentSlide();
        this.restoreShapeSelection(redoPasted.map((_, i) => startIndex + i));
      },
    });

    return true;
  }

  private getSelectedTextForWindowsMl(): string {
    const selectedText = window.getSelection()?.toString().trim();
    if (selectedText) return selectedText;

    const slide = this.slides[this.currentSlideIndex];
    if (!slide) return '';

    const shapeTexts: string[] = [];
    for (const idx of this.getEffectiveSelectedShapeIndices()) {
      const shape = slide.shapes[idx] as ShapeBase | undefined;
      if (!shape?.text?.paragraphs) continue;
      const text = shape.text.paragraphs
        .flat()
        .map((run) => run.text ?? '')
        .join(' ')
        .trim();
      if (text) shapeTexts.push(text);
    }
    return shapeTexts.join('\n');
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

  private pasteSlides(): void {
    if (!this.copiedSlides || this.copiedSlides.length === 0) return;
    const insertAfter = this.currentSlideIndex;
    const clones = this.copiedSlides.map(s => structuredClone(s) as ParsedSlide);
    this.slides.splice(insertAfter + 1, 0, ...clones);
    const firstInserted = insertAfter + 1;
    this.selectedSlideIndices = new Set(clones.map((_, i) => firstInserted + i));
    this.renderThumbnails();
    this.displaySlide(firstInserted);

    this.undoManager.push({
      undo: () => {
        this.slides.splice(firstInserted, clones.length);
        this.selectedSlideIndices = new Set([insertAfter]);
        this.renderThumbnails();
        this.displaySlide(Math.min(insertAfter, this.slides.length - 1));
      },
      redo: () => {
        const redoClones = (this.copiedSlides ?? []).map(s => structuredClone(s) as ParsedSlide);
        this.slides.splice(firstInserted, 0, ...redoClones);
        this.selectedSlideIndices = new Set(redoClones.map((_, i) => firstInserted + i));
        this.renderThumbnails();
        this.displaySlide(firstInserted);
      },
    });
  }

  // ── Multi-delete selected slides ───────────────────────────────────────────

  private deleteSelectedSlides(): void {
    const indices = [...this.selectedSlideIndices].sort((a, b) => a - b);
    if (this.slides.length - indices.length < 1) return; // keep at least one
    const snapshots = indices.map(i => ({ idx: i, slide: structuredClone(this.slides[i]) as ParsedSlide }));
    const newIdx = removeSlides(this.slides, indices);
    this.selectedSlideIndices = new Set([newIdx]);
    this.renderThumbnails();
    this.displaySlide(newIdx);

    this.undoManager.push({
      undo: () => {
        // Re-insert in ascending order
        for (const { idx, slide } of snapshots) {
          this.slides.splice(idx, 0, slide);
        }
        this.selectedSlideIndices = new Set(indices);
        this.renderThumbnails();
        this.displaySlide(indices[0]);
      },
      redo: () => {
        removeSlides(this.slides, indices.filter(i => i < this.slides.length));
        this.selectedSlideIndices = new Set([Math.min(newIdx, this.slides.length - 1)]);
        this.renderThumbnails();
        this.displaySlide(Math.min(newIdx, this.slides.length - 1));
      },
    });
  }

  displaySlide(index: number): void {
    if (index < 0 || index >= this.slides.length) return;
    this.currentSlideIndex = index;
    // When navigating via arrows/footer, collapse multi-selection to just this slide
    if (!this.selectedSlideIndices.has(index) || this.selectedSlideIndices.size === 0) {
      this.selectedSlideIndices = new Set([index]);
    }
    const slide = this.slides[index];

    const thumbnails = this.thumbnailList.querySelectorAll('.thumbnail');
    thumbnails.forEach((thumb, i) => {
      thumb.classList.toggle('active', i === index);
      thumb.classList.toggle('selected', this.selectedSlideIndices.has(i));
    });
    if (thumbnails[index]) {
      thumbnails[index].scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    // Deactivate edit manager before re-rendering
    this.editManager.deactivate();
    this.selectedShapeIdx = null;
    this.selectedShapeIndices.clear();
    this.positionPanel.hide();

    this.slideContent.innerHTML = this.renderer.createSlideHTML(slide, this.editMode);

    // Apply a subtle fade-in animation in view mode so slide changes feel polished
    if (!this.editMode) {
      const wrapper = this.slideContent.querySelector('.slide-wrapper') as HTMLElement | null;
      if (wrapper) {
        wrapper.classList.remove('slide-entering');
        // Force a reflow so the animation re-triggers every navigation
        void wrapper.offsetWidth;
        wrapper.classList.add('slide-entering');
      }
    }

    this.applyZoomToSlide();
    this.updateZoomUI();
    this.updateNavigation();
    this.updateNotesPanel(slide);

    if (this.editMode) {
      this.activateEditOnSlide();
      this.syncToolbarSelection();
      this.toolbar?.selectRibbonTab('slides-home-tab');
    }
  }

  private updateNotesPanel(slide: ParsedSlide): void {
    this.notesTextarea.value = slide.speakerNotes ?? '';
  }

  private updateNavigation(): void {
    const total = this.slides.length;
    const current = this.currentSlideIndex + 1;
    this.slideCounter.textContent = `Slide ${current} of ${total}`;
    this.slideNumberInput.value = String(current);
    this.prevBtn.disabled = this.currentSlideIndex === 0;
    this.nextBtn.disabled = this.currentSlideIndex === total - 1;
    this.firstBtn.disabled = this.currentSlideIndex === 0;
    this.lastBtn.disabled = this.currentSlideIndex === total - 1;
  }

  private navigateSlide(direction: number): void {
    const newIndex = this.currentSlideIndex + direction;
    if (newIndex >= 0 && newIndex < this.slides.length) {
      this.displaySlide(newIndex);
    }
  }

  private changeZoom(delta: number): void {
    this.setZoom(this.zoomScale + delta);
  }

  private setZoom(scale: number): void {
    this.zoomScale = Math.min(this.maxZoom, Math.max(this.minZoom, scale));
    this.editManager.setZoom(this.zoomScale);
    this.updateZoomUI();
    this.applyZoomToSlide();
  }

  private applyZoomToSlide(): void {
    if (!this.slideContent) return;
    const isZoomed = Math.abs(this.zoomScale - 1) > 0.01;
    this.slideContent.classList.toggle('zoomed', isZoomed);
    const wrapper = this.slideContent.querySelector('.slide-wrapper') as HTMLElement | null;
    if (wrapper) {
      wrapper.style.transform = `scale(${this.zoomScale})`;
      wrapper.style.transformOrigin = 'top center';
    }
  }

  private updateZoomUI(): void {
    if (this.zoomLevelLabel) {
      const isFit = Math.abs(this.zoomScale - 1) < 0.01;
      this.zoomLevelLabel.textContent = isFit ? 'Fit' : `${Math.round(this.zoomScale * 100)}%`;
    }
    if (this.zoomOutBtn) {
      this.zoomOutBtn.disabled = this.zoomScale <= this.minZoom + 0.001;
    }
    if (this.zoomInBtn) {
      this.zoomInBtn.disabled = this.zoomScale >= this.maxZoom - 0.001;
    }
  }
}

// ─── Find/Replace shape helpers ────────────────────────────────────────────

function iterateShapeRuns(
  shape: AnyShape,
  shapeIdx: number,
  cb: (shapeIdx: number, paraIdx: number, runIdx: number, text: string) => void,
): void {
  if (shape.type === 'table') {
    const table = shape as TableShape;
    for (const row of table.rows) {
      for (const cell of row.cells) {
        if (cell.text) iterateTextContent(cell.text, shapeIdx, cb);
      }
    }
    return;
  }
  const anyShape = shape as { text?: TextContent | null };
  if (anyShape.text) iterateTextContent(anyShape.text, shapeIdx, cb);
}

function iterateTextContent(
  content: TextContent,
  shapeIdx: number,
  cb: (shapeIdx: number, paraIdx: number, runIdx: number, text: string) => void,
): void {
  for (let p = 0; p < content.paragraphs.length; p++) {
    const para = content.paragraphs[p];
    for (let r = 0; r < para.length; r++) {
      const text = para[r].text;
      if (text) cb(shapeIdx, p, r, text);
    }
  }
}

function getShapeRunText(shape: AnyShape, paraIdx: number, runIdx: number): string {
  const anyShape = shape as { text?: TextContent | null };
  return anyShape.text?.paragraphs[paraIdx]?.[runIdx]?.text ?? '';
}

function setShapeRunText(shape: AnyShape, paraIdx: number, runIdx: number, newText: string): void {
  const anyShape = shape as { text?: TextContent | null };
  const run = anyShape.text?.paragraphs[paraIdx]?.[runIdx];
  if (run !== undefined) {
    run.text = newText;
  }
}
