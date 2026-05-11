import JSZip from 'jszip';
import { XmlParser } from './core/XmlParser';
import { WorkbookLoader } from './workbook/WorkbookLoader';
import { StyleParser } from './styles/StyleParser';
import { SheetRenderer } from './renderer/SheetRenderer';
import { VirtualRowRenderer } from './renderer/VirtualRowRenderer';
import { TabRenderer } from './renderer/TabRenderer';
import { CellReference } from './core/CellReference';
import { TableResizer } from './ui/TableResizer';
import { CellEditor } from './ui/CellEditor';
import { createFormulaEngine } from './formula/FormulaEngine';
import { WorkbookManager } from './data/WorkbookManager';
import { StyleApplicator } from './styles/StyleApplicator';
import { XlsxWriter } from './workbook/XlsxWriter';
import type { SheetInfo, IFormulaEngine, StyleResult } from './types';
import { isCfbFile, parseXls } from './xls/index';
import type { ViewerModule, AppShellHooks } from '@/shared/ui/AppShell';
import type { StatusOverlay } from '@/shared/ui/StatusOverlay';
import { Toolbar } from '@/shared/ui/Toolbar';
import { UndoRedoManager } from '@/shared/UndoRedoManager';
import {
  buildSpreadsheetRibbonTabs,
  buildSpreadsheetToolbarContext,
  applyStyleOverrides,
  setStyleOverride,
  type CellStyleOverrides,
} from './ui/SpreadsheetToolbarSections';
import { ChartManager, createDefaultChart } from './data/ChartManager';
import { ChartTypePicker } from './ui/ChartTypePicker';
import { ChartConfigDialog } from './ui/ChartConfigDialog';
import { InteractiveChartOverlay } from './renderer/InteractiveChartOverlay';
import { resolveChartData } from './renderer/ChartDataResolver';
import type { ChartType } from './types';
import { ClipboardManager } from '@/shared/ClipboardManager';
import { RowColContextMenu } from './ui/RowColContextMenu';
import { NameManagerDialog } from './ui/NameManagerDialog';
import { getWindowsMlHardwareAvailable } from '@/shared/app/WindowsMlUtils';
import { NamedRangeManager } from './data/NamedRangeManager';
import { FindReplaceDialog } from './ui/FindReplaceDialog';
import type { FindReplaceMode } from './ui/FindReplaceDialog';
import { SortDialog } from './ui/SortDialog';
import { SortEngine } from './data/SortEngine';
import { CellNotePopup } from './ui/CellNotePopup';
import type { CellData } from './data/CellStore';
import { FilterManager } from './data/FilterManager';
import { FilterDropdown } from './ui/FilterDropdown';
import { PivotTableManager, createDefaultPivot } from './data/PivotTableManager';
import { PivotTableRenderer } from './renderer/PivotTableRenderer';
import { PivotTableDialog } from './ui/PivotTableDialog';
import { PrintDialog } from '@/shared/ui/PrintDialog';
import { SpreadsheetPrintSource } from './ui/SpreadsheetPrintSource';
import { ShapePicker } from '@/shared/shapes/ShapePicker';
import { SHAPE_CLIP_PATHS, LINE_SHAPE_TYPES } from '@/shared/shapes/ShapeGeometry';
import { ImageSettingsDialog, type ImageSettingsValues } from '@/shared/ui/ImageSettingsDialog';
import { WindowsMlTextDialog } from '@/shared/ui/WindowsMlTextDialog';
import { saveFileWithPrompt } from '@/shared/app/FileSaveService';
import { CellPropertiesDialog } from './ui/CellPropertiesDialog';
import { SpreadsheetPerf } from './perf/SpreadsheetPerf';
import { VisibilityManager } from './data/VisibilityManager';
import { FreezePaneManager } from './data/FreezePaneManager';

import enLocale from './formula/locales/functions.en.json';

/** Convert a CSS rgb/rgba/hex color string to a #rrggbb hex string. */
function toHexColorFromCss(color: string): string {
  if (!color || color === 'transparent' || color === 'rgba(0, 0, 0, 0)') return '#000000';
  if (/^#[0-9a-f]{6}$/i.test(color)) return color;
  const m = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!m) return '#000000';
  const hex = (n: string) => Number(n).toString(16).padStart(2, '0');
  return `#${hex(m[1])}${hex(m[2])}${hex(m[3])}`;
}

interface SpreadsheetClipboardCell {
  rowOffset: number;
  colOffset: number;
  value: string;
  formula: string | null;
  styleCssText: string;
  numberFormat: string | null;
}

interface SpreadsheetClipboardSelection {
  cells: SpreadsheetClipboardCell[];
}

export class SpreadsheetApp implements ViewerModule {
  private container: HTMLElement | null = null;

  // DOM elements (created in buildDOM)
  private tabsEl!: HTMLElement;
  private tableContainer!: HTMLElement;
  private sheetNameEl!: HTMLElement;
  private formulaCellRef!: HTMLElement;
  private formulaInput!: HTMLInputElement;
  private formulaBar!: HTMLElement;
  private btnSave!: HTMLButtonElement;

  // Toolbar
  private toolbar: Toolbar | null = null;
  private toolbarContainer!: HTMLElement;
  /** Pending rAF id for deferring getComputedStyle toolbar refresh off the event handler. */
  private _toolbarRafId: number | null = null;
  private shellHooks: AppShellHooks | null = null;
  private readonly cellStyleOverrides: CellStyleOverrides = new Map();
  private selectedTd: HTMLTableCellElement | null = null;
    private windowsMlHardwareAvailable = true;
  private editMode = false;

  // Protection state
  private isWorkbookProtected = false;
  private protectionBannerEl: HTMLElement | null = null;

  // State
  private cellEditor: CellEditor | null = null;
  private workbookManager: WorkbookManager | null = null;
  private sheetList: SheetInfo[] = [];
  private activeSheetIndex = 0;
  private tabStartIndex = 0;
  private rerenderTabs: (() => void) | null = null;
  private tabResizeHandler: (() => void) | null = null;
  private resizeDisposer: (() => void) | null = null;
  private renderedSheetCache = new Map<string, { table: HTMLTableElement; scrollTop: number; scrollLeft: number }>();
  private activeVirtualRowRenderer: VirtualRowRenderer | null = null;
  private virtualRowRenderers = new Map<string, VirtualRowRenderer>();
  private currentFileName = 'workbook.xlsx';
  private isNewWorkbook = false;
  private readonly undoManager = new UndoRedoManager();
  private readonly chartManager = new ChartManager();
  private chartOverlay: InteractiveChartOverlay | null = null;
  private readonly pivotTableManager = new PivotTableManager();
  private pivotOverlay: PivotTableRenderer | null = null;
  private pivotTableDialog: PivotTableDialog | null = null;
  /** FilterManager instances per sheet. */
  private readonly filterManagers = new Map<string, FilterManager>();
  /** VisibilityManager instances per sheet (hide/unhide rows & columns). */
  private readonly visibilityManagers = new Map<string, import('./data/VisibilityManager').VisibilityManager>();
  /** FreezePaneManager instances per sheet. */
  private readonly freezePaneManagers = new Map<string, import('./data/FreezePaneManager').FreezePaneManager>();
  private activeFilterDropdown: FilterDropdown | null = null;
  private keydownHandler: ((e: KeyboardEvent) => void) | null = null;

  /** Hidden file input for inserting images */
  private imageFileInput: HTMLInputElement | null = null;
  /** Track user-inserted image overlays per sheet: sheetName → wrapper elements */
  private readonly userImages = new Map<string, HTMLElement[]>();
  /** Shape picker for spreadsheet shape insertion */
  private readonly shapePicker = new ShapePicker();
  private readonly imageSettingsDialog = new ImageSettingsDialog();
  /** Track user-inserted shape overlays per sheet: sheetName → shape elements */
  private readonly userShapes = new Map<string, HTMLElement[]>();

  private static readonly EXTRA_RENDER_ROWS = 20;
  private static readonly EXTRA_RENDER_COLS = 20;
  private static readonly VIRTUAL_ROWS_THRESHOLD = 1000;
  private static readonly VIRTUAL_CELLS_THRESHOLD = 120_000;
  private static readonly INITIAL_RENDER_ROWS_LIMIT = 300;
  private static readonly INITIAL_RENDER_ROWS_MIN = 40;
  private static readonly INITIAL_RENDER_COLS_LIMIT = 120;
  private static readonly INITIAL_RENDER_COLS_MIN = 12;
  private static readonly INITIAL_RENDER_CELL_BUDGET = 24_000;
  private static readonly MAX_RENDERED_SHEET_CACHE = 4;

  /** Cached render params so rerender-after-structural-edit can call selectSheet. */
  private _cachedRenderParams: { zip: JSZip; sharedStrings: string[]; sharedStringItems?: import('./types').SharedStringItem[]; styles: StyleResult } | null = null;
  /** Sheet names that have been structurally modified and must render from CellStore. */
  private readonly _storeOnlySheets = new Set<string>();
  /** Context menu for row/column header right-click. */
  private readonly contextMenu = new RowColContextMenu();
  /** Name Manager dialog (created lazily). */
  private nameManagerDialog: NameManagerDialog | null = null;
  /** Find & Replace panel (created lazily, non-modal). */
  private findReplaceDialog: FindReplaceDialog | null = null;
  /** Sort dialog (created lazily, modal). */
  private sortDialog: SortDialog | null = null;
  /** Cell note tooltip + editor (always created, shared across sheets). */
  private readonly notePopup = new CellNotePopup();
  /** Saved font-family values while a font preview is active (td → original value). */
  private _fontPreviewState: Map<HTMLTableCellElement, string> | null = null;
  /** Saved font-size values while a font-size preview is active. */
  private _fontSizePreviewState: Map<HTMLTableCellElement, string> | null = null;
  /** Saved color values while a font-color preview is active. */
  private _colorPreviewState: Map<HTMLTableCellElement, string> | null = null;
  /** Saved background-color values while a bg-color preview is active. */
  private _bgColorPreviewState: Map<HTMLTableCellElement, string> | null = null;
  /** In-memory clipboard for copied spreadsheet cells. */
  private cellClipboard: SpreadsheetClipboardSelection | null = null;
  /** Format painter: stored format from source cell. */
  private formatPainterFormat: { style: string; numberFormat: string | null } | null = null;
  /** Format painter: true when active (single-click mode). */
  private formatPainterActive = false;
  /** Format painter: true when in persistent mode (double-click). */
  private formatPainterPersistent = false;
  /** Currently selected user overlay (image/shape) in the active sheet. */
  private selectedOverlayEl: HTMLElement | null = null;
  private readonly rowColContextMenuBoundTables = new WeakSet<HTMLTableElement>();

  constructor(private readonly statusOverlay: StatusOverlay) {
    this.undoManager.onChange = () => this.syncUndoRedoState();
  }

  async mount(container: HTMLElement, file: File): Promise<void> {
    this.container = container;
    this.buildDOM(container);
    this.isNewWorkbook = false;
    this.currentFileName = file.name;
    this.undoManager.clear();
    void getWindowsMlHardwareAvailable().then((available) => {
      this.windowsMlHardwareAvailable = available;
    });
    this.statusOverlay.showLoading('Loading spreadsheet…');

    try {
      await this.loadFile(file);
    } catch (err) {
      console.error(err);
      this.statusOverlay.showError('Failed to load file. Make sure it is a valid Excel file.');
    } finally {
      this.statusOverlay.hide();
    }
  }

  async mountNewDocument(container: HTMLElement): Promise<void> {
    this.editMode = true;
    this.container = container;
    this.buildDOM(container);
    this.toolbar?.setEditMode(true);
    this.isNewWorkbook = true;
    this.currentFileName = 'New Workbook.xlsx';
    this.undoManager.clear();

    XmlParser.clearCache();
    StyleApplicator.clearStyleCache();
    this.clearView();
    if (this.cellEditor) { this.cellEditor.dispose(); this.cellEditor = null; }

    const formulaEngine = createFormulaEngine({ localeMap: enLocale });
    this.sheetList = [{ name: 'Sheet1', relId: 'rId1', target: null }];
    this.activeSheetIndex = 0;
    this.tabStartIndex = 0;

    const emptyZip = new JSZip();
    const wbManager = new WorkbookManager({
      zip: emptyZip,
      sheets: this.sheetList,
      sharedStrings: [],
      formulaEngine,
    });
    this.workbookManager = wbManager;

    wbManager.ensureSheetStore('Sheet1');
    wbManager.setActiveSheet('Sheet1');

    this.sheetNameEl.textContent = 'Sheet1';
    const table = this.createBlankSheetTable();
    if (this.resizeDisposer) { try { this.resizeDisposer(); } catch {} this.resizeDisposer = null; }
    this.resizeDisposer = TableResizer.attach(table);
    this._attachRowColContextMenu(table);

    this.cellEditor = new CellEditor({
      tableContainer: this.tableContainer,
      formulaInput: this.formulaInput,
      formulaCellRef: this.formulaCellRef,
      formulaBar: this.formulaBar,
      workbookManager: wbManager,
      onCellSelected: (td) => {
        this.selectedTd = td;
        // If format painter is active, paste format to the newly selected cell
        if (this.formatPainterActive && td) {
          this.pasteFormat(td);
        }
        if (this._toolbarRafId !== null) cancelAnimationFrame(this._toolbarRafId);
        this._toolbarRafId = requestAnimationFrame(() => {
          this._toolbarRafId = null;
          this.refreshToolbar();
        });
      },
      onCellCommitted: (sheet, row, col, prev, newValue) => {
        this.recordCellEditCommand(sheet, row, col, prev, newValue);
      },
      onCellCleared: (sheet, row, col, prev) => {
        this.recordCellClearCommand(sheet, row, col, prev);
      },
    });
    this.cellEditor.setEditEnabled(this.editMode);

    this.setupTabs(wbManager, [], {} as StyleResult);
    this._cachedRenderParams = { zip: emptyZip, sharedStrings: [], styles: {} as StyleResult };
    this.toolbar?.selectRibbonTab('ss-home');
    this.refreshToolbar();
  }

  unmount(): void {
    this.shellHooks = null;
    if (this.cellEditor) { this.cellEditor.dispose(); this.cellEditor = null; }
    if (this.resizeDisposer) { try { this.resizeDisposer(); } catch {} this.resizeDisposer = null; }
    this.detachActiveVirtualRowRenderer();
    this.virtualRowRenderers.clear();
    if (this.tabResizeHandler) { window.removeEventListener('resize', this.tabResizeHandler); this.tabResizeHandler = null; }
    if (this.keydownHandler) { document.removeEventListener('keydown', this.keydownHandler); this.keydownHandler = null; }
    this.findReplaceDialog?.close();
    this.findReplaceDialog = null;
    this.notePopup.dispose();
    this.toolbar?.dispose();
    this.toolbar = null;
    this.cellStyleOverrides.clear();
    this.selectedTd = null;
    this.renderedSheetCache.clear();
    this.workbookManager = null;
    this.sheetList = [];
    this.rerenderTabs = null;
    this.chartOverlay?.dispose();
    this.chartOverlay = null;
    this.pivotOverlay?.dispose();
    this.pivotOverlay = null;
    this.pivotTableDialog?.close();
    this.pivotTableDialog = null;
    if (this.container) { this.container.innerHTML = ''; }
    this.container = null;
  }

  attachShell(hooks: AppShellHooks): void {
    this.shellHooks = hooks;
    hooks.register({
      hasEdit: true,
      hasSave: true,
      hasPrint: true,
      onEditToggle: () => this.toggleEditMode(),
      onSave: () => this.handleSave().catch((e) => console.error(e)),
      onUndo: () => this.performUndo(),
      onRedo: () => this.performRedo(),
      onPrint: () => this.openPrintDialog(),
    });
    hooks.syncEditMode(this.editMode);
  }

  private openPrintDialog(): void {
    if (!this.tableContainer) return;
    const sheetNames = this.sheetList.map((s) => s.name);
    const cache = this.renderedSheetCache;
    const source = new SpreadsheetPrintSource(
      sheetNames.length > 0 ? sheetNames : [this.getActiveSheetName() || 'Sheet'],
      (name) => cache.get(name)?.table ?? null,
    );
    const dialog = new PrintDialog(source);
    dialog.open();
  }

  private toggleEditMode(): void {
    // Block enabling edit mode when the current sheet or workbook is protected.
    if (!this.editMode) {
      const activeSheet = this.sheetList[this.activeSheetIndex];
      const sheetModel = activeSheet ? this.workbookManager?.sheetModels.get(activeSheet.name) : null;
      if (this.isWorkbookProtected || sheetModel?.isProtected) {
        this.showProtectionBanner('This sheet is protected. Editing is not allowed.');
        return;
      }
    }
    this.editMode = !this.editMode;
    this.toolbar?.setEditMode(this.editMode);
    this.cellEditor?.setEditEnabled(this.editMode);
    this.formulaBar.hidden = !this.editMode;
    if (!this.editMode) {
      this.selectedTd = null;
      this.refreshToolbar();
    }
    this.shellHooks?.syncEditMode(this.editMode);
  }

  private showProtectionBanner(message: string): void {
    if (!this.container) return;
    if (!this.protectionBannerEl) {
      this.protectionBannerEl = document.createElement('div');
      this.protectionBannerEl.className = 'protection-banner';
      const toolbar = this.container.querySelector('.spreadsheet-toolbar-host');
      const insertAfter = toolbar ?? this.container.firstElementChild;
      if (insertAfter?.nextSibling) {
        this.container.insertBefore(this.protectionBannerEl, insertAfter.nextSibling);
      } else {
        this.container.appendChild(this.protectionBannerEl);
      }
    }
    this.protectionBannerEl.textContent = `\uD83D\uDD12 ${message}`;
    this.protectionBannerEl.style.display = '';
  }

  private hideProtectionBanner(): void {
    if (this.protectionBannerEl) {
      this.protectionBannerEl.style.display = 'none';
    }
  }

  private buildDOM(container: HTMLElement): void {
    // Toolbar container injected above the spreadsheet viewer
    this.toolbarContainer = document.createElement('div');
    this.toolbarContainer.className = 'spreadsheet-toolbar-host';
    container.appendChild(this.toolbarContainer);

    this.toolbar = new Toolbar(this.toolbarContainer, buildSpreadsheetRibbonTabs({
      onToggleBold: () => this.applyFormatToggle('fontWeight', 'bold', 'normal'),
      onToggleItalic: () => this.applyFormatToggle('fontStyle', 'italic', 'normal'),
      onToggleUnderline: () => this.applyFormatToggle('textDecoration', 'underline', 'none'),
      onFontFamilyChange: (v) => { this.resetFontPreview(); this.applyFormat('fontFamily', v); },
      onFontFamilyPreview: (v) => this.previewFontFamily(v),
      onFontFamilyPreviewReset: () => this.resetFontPreview(),
      onFontSizeChange: (v) => { this.resetFontSizePreview(); this.applyFormat('fontSize', v.endsWith('pt') ? v : v); },
      onFontSizePreview: (v) => this.previewFontSize(v),
      onFontSizePreviewReset: () => this.resetFontSizePreview(),
      onColorChange: (v) => { this.resetColorPreview(); this.applyFormat('color', v); },
      onColorPreview: (v) => this.previewColor(v),
      onBgColorChange: (v) => { this.resetBgColorPreview(); this.applyFormat('backgroundColor', v); },
      onBgColorPreview: (v) => this.previewBgColor(v),
      onBorderColorChange: (v) => this.applyBorderColor(v),
      onBorderStyleChange: (v) => this.applyBorderStyle(v),
      onAlignmentChange: (v) => this.applyFormat('textAlign', v),
      onNumberFormatChange: (v) => {
        const cells = this.getActiveSelectionCells();
        for (const td of cells) {
          td.dataset.numberFormat = v;
        }
        this.refreshToolbar();
      },
      onInsertChart: (anchorEl) => this.handleInsertChart(anchorEl),
      onOpenNameManager: () => this.handleOpenNameManager(),
      onOpenSortDialog: () => this.handleOpenSortDialog(),
      onToggleAutoFilter: () => this.handleToggleAutoFilter(),
      onInsertPivotTable: () => this.handleInsertPivotTable(),
      onInsertImage: () => this.handleInsertImage(),
      onInsertShape: (anchorEl) => this.handleInsertShape(anchorEl),
      onToggleFormatPainter: () => this.toggleFormatPainter(),
      onWindowsMlSummary: () => {
        void this.openWindowsMlSummaryDialog();
      },
    }), {
      showUndoRedo: true,
      onUndo: () => this.performUndo(),
      onRedo: () => this.performRedo(),
    });
    const viewer = document.createElement('div');
    viewer.innerHTML = `
      <div class="spreadsheet-viewer">
        <div class="formula-bar">
          <input type="text" class="formula-cell-ref" value="A1" title="Name Box: type a name and press Enter to define, or a reference to navigate">
          <input type="text" class="formula-input" placeholder="Enter formula or value">
        </div>
        <div class="table-container"></div>
        <div class="spreadsheet-footer">
          <div class="spreadsheet-tabs tabs"></div>
          <div class="spreadsheet-actions">
          </div>
        </div>
      </div>
    `;
    container.appendChild(viewer.firstElementChild as HTMLElement);

    this.formulaBar = container.querySelector('.formula-bar') as HTMLElement;
    // Formula bar follows the current edit-mode state.
    this.formulaBar.hidden = !this.editMode;
    this.formulaCellRef = container.querySelector('.formula-cell-ref') as HTMLInputElement;
    this.formulaInput = container.querySelector('.formula-input') as HTMLInputElement;
    // Detached element — sheet name display has been removed from the UI
    this.sheetNameEl = document.createElement('span');
    this.tableContainer = container.querySelector('.table-container') as HTMLElement;
    this.tableContainer.addEventListener('pointerdown', (event) => {
      const target = event.target as HTMLElement | null;
      if (!target?.closest('[data-ss-overlay-selectable="true"]')) {
        this.clearUserOverlaySelection();
      }
    });
    this.tabsEl = container.querySelector('.spreadsheet-tabs') as HTMLElement;
    // Save is now handled by the toolbar; keep a dummy button reference
    this.btnSave = document.createElement('button');

    // Delegate note tooltip on the persistent tableContainer
    this._attachNoteTooltipHandlers(this.tableContainer);

    // Name Box: Enter key navigates to a cell ref or defines a named range
    (this.formulaCellRef as HTMLInputElement).addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key !== 'Enter') return;
      e.preventDefault();
      this.handleNameBoxCommit((this.formulaCellRef as HTMLInputElement).value.trim());
      this.formulaInput.focus();
    });
    (this.formulaCellRef as HTMLInputElement).addEventListener('focus', () => {
      (this.formulaCellRef as HTMLInputElement).select();
    });

    // Keyboard shortcuts for chart clipboard
    this.keydownHandler = (e: KeyboardEvent) => this.onKeyDown(e);
    document.addEventListener('keydown', this.keydownHandler);

    // Hidden file input for inserting images
    this.imageFileInput = document.createElement('input');
    this.imageFileInput.type = 'file';
    this.imageFileInput.accept = 'image/*';
    this.imageFileInput.style.display = 'none';
    this.imageFileInput.addEventListener('change', () => this.onImageFileSelected());
    container.appendChild(this.imageFileInput);

    this.toolbar?.setEditMode(this.editMode);
  }

  private async loadFile(file: File): Promise<void> {
    await SpreadsheetPerf.measure('loadFile.total', async () => {
      const ext = file.name.split('.').pop()?.toLowerCase() || '';
      if (!['xlsx', 'xls', 'csv'].includes(ext)) {
        throw new Error('Invalid file format');
      }

      this.clearView();
      XmlParser.clearCache();
      StyleApplicator.clearStyleCache();

      const arrayBuffer = await SpreadsheetPerf.measure('loadFile.readArrayBuffer', async () => await file.arrayBuffer());
      const formulaEngine = createFormulaEngine({ localeMap: enLocale });
      const isXls = isCfbFile(arrayBuffer);

      let zip: any;
      let sheets: SheetInfo[];
      let sharedStrings: string[];
      let styles: StyleResult;
      let wbManager: WorkbookManager;
      let sharedStringItemsRef: import('./types').SharedStringItem[] | undefined;

      if (isXls) {
        const xlsResult = await SpreadsheetPerf.measure('loadFile.parseXls', async () => parseXls(arrayBuffer));
        if (xlsResult.sheets.length === 0) throw new Error('No sheets found in workbook.');
        zip = new JSZip();
        const loaded = await SpreadsheetPerf.measure('loadFile.buildWorkbookFromXls', async () => (
          WorkbookManager.loadFromXls(xlsResult, formulaEngine, zip)
        ));
        wbManager = loaded.manager;
        sheets = loaded.sheets;
        sharedStrings = xlsResult.sharedStrings;
        styles = loaded.styles;
      } else {
        zip = await SpreadsheetPerf.measure('loadFile.loadZip', async () => await JSZip.loadAsync(arrayBuffer));
        const loader = new WorkbookLoader(zip);
        const relMap = await SpreadsheetPerf.measure('loadFile.loadWorkbookRels', async () => await loader.loadRelationshipMap());
        const [sharedStringItems, plainStrings, wbProtected] = await SpreadsheetPerf.measure(
          'loadFile.loadWorkbookMetadata',
          async () => await Promise.all([
            loader.loadSharedStringItems(),
            loader.loadSharedStrings(),
            loader.loadWorkbookProtection(),
          ])
        );
        sharedStrings = plainStrings;
        sharedStringItemsRef = sharedStringItems;
        this.isWorkbookProtected = wbProtected;
        styles = await SpreadsheetPerf.measure('loadFile.parseStyles', async () => await StyleParser.parseStyles(zip));
        const workbookDoc = await SpreadsheetPerf.measure('loadFile.readWorkbookXml', async () => await XmlParser.readZipXml(zip, 'xl/workbook.xml'));
        sheets = Array.from(workbookDoc.getElementsByTagName('sheet'))
          .map((sheetEl) => {
            const name = sheetEl.getAttribute('name') || 'Sheet';
            const relId = sheetEl.getAttribute('r:id') || '';
            const target = relMap.get(relId);
            return { name, relId, target: target ? XmlParser.normalizeTargetPath(target) : null };
          })
          .filter((s) => s.target);
        if (sheets.length === 0) throw new Error('No sheets found in workbook.');
        wbManager = new WorkbookManager({ zip, sheets, sharedStrings, sharedStringItems, formulaEngine });
        await SpreadsheetPerf.measure(
          'loadFile.loadDefinedNames',
          async () => await loader.loadDefinedNames(wbManager.namedRanges, sheets.map((s) => s.name))
        );
      }

      this.workbookManager = wbManager;
      formulaEngine.setNamedRangeResolver((name) => wbManager.namedRanges.resolve(name));
      this.sheetList = sheets;
      this.activeSheetIndex = 0;
      this.tabStartIndex = 0;
      this.renderedSheetCache.clear();

      if (this.cellEditor) { this.cellEditor.dispose(); this.cellEditor = null; }

      if (isXls) {
        wbManager.setActiveSheet(sheets[0].name);
      } else {
        await SpreadsheetPerf.measure('loadFile.loadActiveSheet', async () => await wbManager.loadActiveSheet(sheets[0]));
      }
      await SpreadsheetPerf.measure('loadFile.selectInitialSheet', async () => await this.selectSheet(0, wbManager, zip, sharedStrings, styles));
      this._cachedRenderParams = { zip, sharedStrings, sharedStringItems: sharedStringItemsRef, styles };
      this.setupTabs(wbManager, sharedStrings, styles, zip);
    });
  }

  private async selectSheet(
    sheetIndex: number,
    wbManager: WorkbookManager,
    zip: any,
    sharedStrings: string[],
    styles: StyleResult,
  ): Promise<void> {
    await SpreadsheetPerf.measure('selectSheet.total', async () => {
      const sheet = this.sheetList[sheetIndex];
      if (!sheet) return;

      const prevSheet = this.sheetList[this.activeSheetIndex];
      if (prevSheet) {
        const prevCached = this.renderedSheetCache.get(prevSheet.name);
        if (prevCached) {
          prevCached.scrollTop = this.tableContainer.scrollTop;
          prevCached.scrollLeft = this.tableContainer.scrollLeft;
        }
      }

      this.activeSheetIndex = sheetIndex;
      this.detachActiveVirtualRowRenderer();
      if (this.resizeDisposer) { try { this.resizeDisposer(); } catch {} this.resizeDisposer = null; }
      wbManager.setActiveSheet(sheet.name);

      let tableEl: HTMLTableElement | void;

      const cached = this.renderedSheetCache.get(sheet.name);
      if (cached) {
        await SpreadsheetPerf.measure('selectSheet.restoreCachedTable', async () => {
          this.touchRenderedSheetCache(sheet.name);
          tableEl = cached.table;
          this.sheetNameEl.textContent = sheet.name;
          this.tableContainer.replaceChildren(tableEl);
          this.tableContainer.scrollTop = cached.scrollTop;
          this.tableContainer.scrollLeft = cached.scrollLeft;
        });
      } else if (!this._storeOnlySheets.has(sheet.name) && sheet.target) {
        if (!wbManager.isSheetLoaded(sheet.name)) {
          await SpreadsheetPerf.measure('selectSheet.loadSheetStore', async () => await wbManager.loadSheet(sheet, { evictDocCache: false }));
        }
        const store = wbManager.cellStores.get(sheet.name);
        const maxInitialRows = this.resolveMaxInitialRows(store);
        const maxInitialCols = this.resolveMaxInitialCols(store, maxInitialRows);
        const cachedModel = wbManager.sheetModels.get(sheet.name);
        const visibilityManager = this.getVisibilityManager(sheet.name);
        const freezePaneManager = this.getFreezePaneManager(sheet.name);
        tableEl = await SpreadsheetPerf.measure('selectSheet.renderSheetFromXlsx', async () => await SheetRenderer.renderSheet({
          zip, sheet, sharedStrings, styles,
          sharedStringItems: wbManager.sharedStringItems,
          tableContainer: this.tableContainer,
          sheetNameEl: this.sheetNameEl,
          formulaEngine: wbManager.formulaEngine,
          sheets: this.sheetList,
          sheetModel: cachedModel,
          maxInitialRows,
          maxInitialCols,
          visibilityManager,
          freezePaneManager,
        }));
        if (tableEl) {
          this.setRenderedSheetCache(sheet.name, { table: tableEl, scrollTop: 0, scrollLeft: 0 }, sheet.name);
        }
      } else {
        const xlsStore = wbManager.cellStores.get(sheet.name);
        const xlsModel = wbManager.sheetModels.get(sheet.name);
        if (xlsStore && xlsStore.maxRow > 0 && xlsModel) {
          const maxInitialRows = this.resolveMaxInitialRows(xlsStore);
          const maxInitialCols = this.resolveMaxInitialCols(xlsStore, maxInitialRows);
          const visibilityManager = this.getVisibilityManager(sheet.name);
          const freezePaneManager = this.getFreezePaneManager(sheet.name);
          tableEl = await SpreadsheetPerf.measure('selectSheet.renderSheetFromStore', async () => await SheetRenderer.renderSheetFromStore({
            sheetName: sheet.name,
            store: xlsStore,
            styles,
            sheetModel: xlsModel,
            tableContainer: this.tableContainer,
            sheetNameEl: this.sheetNameEl,
            formulaEngine: wbManager.formulaEngine,
            sharedStrings,
            sheets: this.sheetList,
            maxInitialRows,
            maxInitialCols,
            visibilityManager,
            freezePaneManager,
          }));
        } else {
          wbManager.ensureSheetStore(sheet.name);
          this.sheetNameEl.textContent = sheet.name;
          tableEl = this.createBlankSheetTable();
        }
        if (tableEl) {
          this.setRenderedSheetCache(sheet.name, { table: tableEl, scrollTop: 0, scrollLeft: 0 }, sheet.name);
        }
      }

      await SpreadsheetPerf.measure('selectSheet.postRenderAttach', async () => {
        if (tableEl) this.resizeDisposer = TableResizer.attach(tableEl);
        if (tableEl) this.attachVirtualRows(sheet.name, tableEl, wbManager);
        if (tableEl) this._attachRowColContextMenu(tableEl);
      });

      const sheetModel = wbManager.sheetModels.get(sheet.name);
      const sheetIsProtected = this.isWorkbookProtected || (sheetModel?.isProtected ?? false);
      if (sheetIsProtected) {
        this.showProtectionBanner('This sheet is protected. Editing is not allowed.');
        if (this.editMode) {
          this.editMode = false;
          this.toolbar?.setEditMode(false);
          this.cellEditor?.setEditEnabled(false);
          this.shellHooks?.syncEditMode(false);
        }
      } else {
        this.hideProtectionBanner();
      }

      await SpreadsheetPerf.measure('selectSheet.postRenderUi', async () => {
        this._applyNoteIndicators(sheet.name);
        applyStyleOverrides(this.tableContainer, this.cellStyleOverrides);
        this.renderChartOverlay();
        this.renderPivotOverlay();
        this.reapplyUserOverlays();
        this.attachFilterButtons(sheet.name);

        if (this.cellEditor) {
          this.cellEditor.refresh();
          this.cellEditor.applyDirtyCells();
          this.cellEditor.setEditEnabled(this.editMode);
        } else {
          this.cellEditor = new CellEditor({
            tableContainer: this.tableContainer,
            formulaInput: this.formulaInput,
            formulaCellRef: this.formulaCellRef,
            formulaBar: this.formulaBar,
            workbookManager: wbManager,
            onCellSelected: (td) => {
              this.selectedTd = td;
              // If format painter is active, paste format to the newly selected cell
              if (this.formatPainterActive && td) {
                this.pasteFormat(td);
              }
              if (this._toolbarRafId !== null) cancelAnimationFrame(this._toolbarRafId);
              this._toolbarRafId = requestAnimationFrame(() => {
                this._toolbarRafId = null;
                this.refreshToolbar();
              });
            },
            onCellCommitted: (sheet, row, col, prev, newValue) => {
              this.recordCellEditCommand(sheet, row, col, prev, newValue);
            },
            onCellCleared: (sheet, row, col, prev) => {
              this.recordCellClearCommand(sheet, row, col, prev);
            },
          });
          this.cellEditor.setEditEnabled(this.editMode);
        }
      });
    });
  }

  // ---- Row / Column structural operations ----

  /** Re-render the active sheet after a structural change. */
  private async rerenderActiveSheet(): Promise<void> {
    const wbm = this.workbookManager;
    const params = this._cachedRenderParams;
    if (!wbm || !params) return;
    const sheetName = this.getActiveSheetName();
    this._storeOnlySheets.add(sheetName);
    this.renderedSheetCache.delete(sheetName);
    this.virtualRowRenderers.delete(sheetName);
    await this.selectSheet(this.activeSheetIndex, wbm, params.zip, params.sharedStrings, params.styles);
  }

  private resolveMaxInitialRows(store?: import('./data/CellStore').CellStore): number | undefined {
    if (!store) return undefined;
    if (!this.shouldUseVirtualRows(store)) return undefined;

    const totalRows = store.maxRow + SpreadsheetApp.EXTRA_RENDER_ROWS;
    const totalCols = store.maxCol + SpreadsheetApp.EXTRA_RENDER_COLS;
    const cols = Math.max(1, totalCols);

    // Cap initial DOM cell count for wide sheets to keep first paint fast.
    const budgetRows = Math.floor(SpreadsheetApp.INITIAL_RENDER_CELL_BUDGET / cols);
    const cappedByBudget = Math.max(SpreadsheetApp.INITIAL_RENDER_ROWS_MIN, budgetRows);

    return Math.max(
      1,
      Math.min(totalRows, SpreadsheetApp.INITIAL_RENDER_ROWS_LIMIT, cappedByBudget),
    );
  }

  private resolveMaxInitialCols(
    store?: import('./data/CellStore').CellStore,
    maxInitialRows?: number,
  ): number | undefined {
    if (!store) return undefined;
    if (!this.shouldUseVirtualRows(store)) return undefined;

    const totalCols = store.maxCol + SpreadsheetApp.EXTRA_RENDER_COLS;
    const rowsForBudget = Math.max(1, maxInitialRows ?? this.resolveMaxInitialRows(store) ?? 1);

    // Keep synchronous first paint under a bounded cell budget.
    const budgetCols = Math.floor(SpreadsheetApp.INITIAL_RENDER_CELL_BUDGET / rowsForBudget);
    const cappedByBudget = Math.max(SpreadsheetApp.INITIAL_RENDER_COLS_MIN, budgetCols);

    return Math.max(
      1,
      Math.min(totalCols, SpreadsheetApp.INITIAL_RENDER_COLS_LIMIT, cappedByBudget),
    );
  }

  private shouldUseVirtualRows(store: import('./data/CellStore').CellStore): boolean {
    const totalRows = store.maxRow + SpreadsheetApp.EXTRA_RENDER_ROWS;
    if (totalRows >= SpreadsheetApp.VIRTUAL_ROWS_THRESHOLD) return true;

    const totalCols = store.maxCol + SpreadsheetApp.EXTRA_RENDER_COLS;
    const totalCells = totalRows * totalCols;
    return totalCells >= SpreadsheetApp.VIRTUAL_CELLS_THRESHOLD;
  }

  /** Marks a cached sheet as recently used by moving it to the end of insertion order. */
  private touchRenderedSheetCache(sheetName: string): void {
    const existing = this.renderedSheetCache.get(sheetName);
    if (!existing) return;
    this.renderedSheetCache.delete(sheetName);
    this.renderedSheetCache.set(sheetName, existing);
  }

  /** Inserts/updates a cached rendered table and enforces an LRU size cap. */
  private setRenderedSheetCache(
    sheetName: string,
    entry: { table: HTMLTableElement; scrollTop: number; scrollLeft: number },
    protectedSheetName?: string,
  ): void {
    if (this.renderedSheetCache.has(sheetName)) this.renderedSheetCache.delete(sheetName);
    this.renderedSheetCache.set(sheetName, entry);
    this.enforceRenderedSheetCacheLimit(protectedSheetName);
  }

  /** Evict least-recently-used cached sheets so the cache does not grow unbounded. */
  private enforceRenderedSheetCacheLimit(protectedSheetName?: string): void {
    while (this.renderedSheetCache.size > SpreadsheetApp.MAX_RENDERED_SHEET_CACHE) {
      let evicted = false;
      for (const key of this.renderedSheetCache.keys()) {
        if (key === protectedSheetName) continue;
        this.renderedSheetCache.delete(key);
        this.virtualRowRenderers.delete(key);
        evicted = true;
        break;
      }
      if (!evicted) break;
    }
  }

  private detachActiveVirtualRowRenderer(): void {
    if (!this.activeVirtualRowRenderer) return;
    this.activeVirtualRowRenderer.dispose();
    this.activeVirtualRowRenderer = null;
  }

  private attachVirtualRows(sheetName: string, table: HTMLTableElement, wbManager: WorkbookManager): void {
    const store = wbManager.cellStores.get(sheetName);
    const sheetModel = wbManager.sheetModels.get(sheetName);
    if (!store || !sheetModel) return;

    if (!this.shouldUseVirtualRows(store)) {
      this.virtualRowRenderers.delete(sheetName);
      return;
    }

    const totalRows = store.maxRow + SpreadsheetApp.EXTRA_RENDER_ROWS;

    const totalCols = store.maxCol + SpreadsheetApp.EXTRA_RENDER_COLS;
    const tbody = table.querySelector('tbody');
    if (!tbody) return;

    let renderedRows = 0;
    const bodyRows = Array.from(tbody.querySelectorAll('tr'));
    for (const tr of bodyRows) {
      if (!tr.classList.contains('vr-sentinel')) renderedRows += 1;
    }

    const headerRow = table.querySelector('thead tr');
    const renderedCols = Math.max(1, (headerRow?.querySelectorAll('th').length ?? 1) - 1);

    let renderer = this.virtualRowRenderers.get(sheetName);
    if (!renderer) {
      const visibilityManager = this.getVisibilityManager(sheetName);
      const freezePaneManager = this.getFreezePaneManager(sheetName);
      renderer = new VirtualRowRenderer({
        store,
        styles: this._cachedRenderParams?.styles ?? ({} as StyleResult),
        sheetModel,
        totalRows,
        totalCols,
        visibilityManager,
        freezePaneManager,
      }, renderedRows, renderedCols);
      this.virtualRowRenderers.set(sheetName, renderer);
    }

    renderer.attach(table, this.tableContainer);
    this.activeVirtualRowRenderer = renderer;
  }

  /** Attach a contextmenu listener to row/column header <th> elements and data <td> cells. */
  private _attachRowColContextMenu(table: HTMLTableElement): void {
    if (this.rowColContextMenuBoundTables.has(table)) return;
    this.rowColContextMenuBoundTables.add(table);

    table.addEventListener('contextmenu', (e: MouseEvent) => {
      if (!this.editMode) return;

      // ── Data cell right-click (note menu) ──────────────────────────────
      const td = (e.target as HTMLElement).closest('td') as HTMLTableCellElement | null;
      if (td && td.dataset.rowIndex && td.dataset.colIndex) {
        e.preventDefault();
        const row = parseInt(td.dataset.rowIndex, 10);
        const col = parseInt(td.dataset.colIndex, 10);

        // If the right-clicked cell is not part of the current selection,
        // then change selection to just this cell.
        const selectedCells = this.getActiveSelectionCells();
        if (!selectedCells.some(selectedTd => selectedTd === td)) {
          this.selectedTd = td;
        }

        this.refreshToolbar();
        const sheetName = this.getActiveSheetName();
        this.contextMenu.showCell(e.clientX, e.clientY, {
          onCut: () => {
            void this.cutSelectedCells(td);
          },
          onCopy: () => {
            void this.copySelectedCells();
          },
          onPaste: () => {
            void this.pasteSelectedCells('all', td);
          },
          onInsertRow: () => this.handleInsertRow(row),
          onInsertColumn: () => this.handleInsertCol(col),
          onClearContent: () => this.handleClearContent(),
          onClearStyle: () => this.handleClearStyle(),
          onCellFormatting: () => this.openCellPropertiesDialog(td),
        });
        return;
      }

      // ── Header right-click (row / col structural ops) ──────────────────
      const th = (e.target as HTMLElement).closest('th') as HTMLTableCellElement | null;
      if (!th) return;
      e.preventDefault();

      const rowIndex = th.dataset.rowIndex ? parseInt(th.dataset.rowIndex, 10) : null;
      const colIndex = th.dataset.colIndex ? parseInt(th.dataset.colIndex, 10) : null;

      if (rowIndex) {
        this.contextMenu.showRow(e.clientX, e.clientY, {
          onInsertAbove: () => this.handleInsertRow(rowIndex),
          onInsertBelow: () => this.handleInsertRow(rowIndex + 1),
          onDelete: () => this.handleDeleteRow(rowIndex),
        });
      } else if (colIndex) {
        this.contextMenu.showCol(e.clientX, e.clientY, {
          onInsertLeft: () => this.handleInsertCol(colIndex),
          onInsertRight: () => this.handleInsertCol(colIndex + 1),
          onDelete: () => this.handleDeleteCol(colIndex),
        });
      }
    });
  }

  /**
   * Attach hover tooltip handlers to the persistent tableContainer element.
   * Uses event delegation so it works across sheet switches without re-attachment.
   */
  private _attachNoteTooltipHandlers(container: HTMLElement): void {
    container.addEventListener('mouseover', (e: MouseEvent) => {
      const td = (e.target as HTMLElement).closest('td.has-note') as HTMLTableCellElement | null;
      if (!td || !td.dataset.rowIndex || !td.dataset.colIndex) return;

      const row = parseInt(td.dataset.rowIndex, 10);
      const col = parseInt(td.dataset.colIndex, 10);
      const sheetName = this.getActiveSheetName();
      const note = this.workbookManager?.getNoteStore(sheetName)?.get(row, col);
      if (note) this.notePopup.showTooltip(note, td.getBoundingClientRect());
    });

    container.addEventListener('mouseout', (e: MouseEvent) => {
      const from = e.target as HTMLElement;
      const to = e.relatedTarget as HTMLElement | null;
      // Hide tooltip only when leaving the has-note cell entirely
      if (from.closest('td.has-note') && !to?.closest('td.has-note')) {
        this.notePopup.hideTooltip();
      }
    });
  }

  /**
   * Apply (or refresh) the `has-note` CSS class on all <td> cells in the
   * currently visible table based on the sheet's NoteStore.
   */
  private _applyNoteIndicators(sheetName: string): void {
    if (!this.workbookManager) return;
    const noteStore = this.workbookManager.noteStores.get(sheetName);

    // First clear any stale indicators in the table
    this.tableContainer.querySelectorAll<HTMLTableCellElement>('td.has-note')
      .forEach((td) => td.classList.remove('has-note'));

    if (!noteStore || noteStore.size === 0) return;

    noteStore.forEach((row, col) => {
      const td = this.tableContainer.querySelector<HTMLTableCellElement>(
        `td[data-row-index="${row}"][data-col-index="${col}"]`,
      );
      td?.classList.add('has-note');
    });
  }

  // ─── Note edit / delete ──────────────────────────────────────────────────

  private handleEditNote(sheetName: string, row: number, col: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const noteStore = wbm.getNoteStore(sheetName);
    const current = noteStore.get(row, col) ?? '';
    const td = this.tableContainer.querySelector<HTMLTableCellElement>(
      `td[data-row-index="${row}"][data-col-index="${col}"]`,
    );
    const anchorRect = td?.getBoundingClientRect() ?? new DOMRect(100, 100, 80, 24);

    this.notePopup.openEditor({
      row,
      col,
      currentNote: current,
      anchorRect,
      onSave: (text) => {
        const prev = noteStore.set(row, col, text);
        this._applyNoteIndicators(sheetName);
        this.undoManager.push({
          undo: () => {
            if (prev === undefined) noteStore.delete(row, col);
            else noteStore.set(row, col, prev);
            this._applyNoteIndicators(sheetName);
          },
          redo: () => {
            noteStore.set(row, col, text);
            this._applyNoteIndicators(sheetName);
          },
        });
        this.syncUndoRedoState();
      },
      onDelete: () => this.handleDeleteNote(sheetName, row, col),
    });
  }

  private handleDeleteNote(sheetName: string, row: number, col: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const noteStore = wbm.getNoteStore(sheetName);
    const prev = noteStore.delete(row, col);
    if (prev === undefined) return; // nothing to delete
    this._applyNoteIndicators(sheetName);
    this.undoManager.push({
      undo: () => {
        noteStore.set(row, col, prev);
        this._applyNoteIndicators(sheetName);
      },
      redo: () => {
        noteStore.delete(row, col);
        this._applyNoteIndicators(sheetName);
      },
    });
    this.syncUndoRedoState();
  }

  private handleInsertRow(atRow: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const sheetName = this.getActiveSheetName();
    wbm.insertRow(sheetName, atRow);
    void this.rerenderActiveSheet();
    this.undoManager.push({
      undo: () => { wbm.deleteRow(sheetName, atRow); void this.rerenderActiveSheet(); },
      redo: () => { wbm.insertRow(sheetName, atRow); void this.rerenderActiveSheet(); },
    });
  }

  private handleDeleteRow(atRow: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const sheetName = this.getActiveSheetName();
    const snapshot: Map<number, CellData> = wbm.deleteRow(sheetName, atRow);
    void this.rerenderActiveSheet();
    this.undoManager.push({
      undo: () => {
        wbm.insertRow(sheetName, atRow);
        const store = wbm.cellStores.get(sheetName);
        if (store) store.restoreRow(atRow, snapshot);
        void this.rerenderActiveSheet();
      },
      redo: () => { wbm.deleteRow(sheetName, atRow); void this.rerenderActiveSheet(); },
    });
  }

  private handleInsertCol(atCol: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const sheetName = this.getActiveSheetName();
    wbm.insertCol(sheetName, atCol);
    void this.rerenderActiveSheet();
    this.undoManager.push({
      undo: () => { wbm.deleteCol(sheetName, atCol); void this.rerenderActiveSheet(); },
      redo: () => { wbm.insertCol(sheetName, atCol); void this.rerenderActiveSheet(); },
    });
  }

  private handleDeleteCol(atCol: number): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const sheetName = this.getActiveSheetName();
    const snapshot: Map<number, CellData> = wbm.deleteCol(sheetName, atCol);
    void this.rerenderActiveSheet();
    this.undoManager.push({
      undo: () => {
        wbm.insertCol(sheetName, atCol);
        const store = wbm.cellStores.get(sheetName);
        if (store) store.restoreCol(atCol, snapshot);
        void this.rerenderActiveSheet();
      },
      redo: () => { wbm.deleteCol(sheetName, atCol); void this.rerenderActiveSheet(); },
    });
  }

  private handleClearContent(): void {
    const wbm = this.workbookManager;
    if (!wbm) return;

    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    const sheetName = this.getActiveSheetName();
    
    // Store previous data for undo
    const previousData = cells.map((td) => {
      const row = parseInt(td.dataset.rowIndex!, 10);
      const col = parseInt(td.dataset.colIndex!, 10);
      const cellData = wbm.cellStores.get(sheetName)?.get(row, col);
      return { td, row, col, cellData };
    });

    // Clear content from all selected cells
    for (const { row, col } of previousData) {
      wbm.ensureGraphReady().then(() => {
        wbm.recalcEngine.setCellValue(sheetName, row, col, '').then(() => {
          this.updateCellDOMInSpreadsheet(sheetName, row, col);
        });
      });
    }

    this.undoManager.push({
      undo: () => {
        for (const { row, col, cellData } of previousData) {
          wbm.ensureGraphReady().then(() => {
            if (cellData?.formula) {
              wbm.recalcEngine.setCellFormula(sheetName, row, col, '=' + cellData.formula).then(() => {
                this.updateCellDOMInSpreadsheet(sheetName, row, col);
              });
            } else if (cellData?.value !== undefined && cellData.value !== null) {
              wbm.recalcEngine.setCellValue(sheetName, row, col, String(cellData.value)).then(() => {
                this.updateCellDOMInSpreadsheet(sheetName, row, col);
              });
            }
          });
        }
      },
      redo: () => {
        for (const { row, col } of previousData) {
          wbm.ensureGraphReady().then(() => {
            wbm.recalcEngine.setCellValue(sheetName, row, col, '').then(() => {
              this.updateCellDOMInSpreadsheet(sheetName, row, col);
            });
          });
        }
      },
    });
  }

  private handleClearStyle(): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    // Store previous styles for undo
    const previousStyles = cells.map((td) => {
      const row = td.dataset.rowIndex!;
      const col = td.dataset.colIndex!;
      const key = `${row}-${col}`;
      const styles = this.cellStyleOverrides.get(key);
      return { td, key, styles: styles ? { ...styles } : null };
    });

    // Clear all style overrides for selected cells
    for (const { key } of previousStyles) {
      this.cellStyleOverrides.delete(key);
    }

    // Reapply base styles by re-rendering
    void this.rerenderActiveSheet();

    this.undoManager.push({
      undo: () => {
        for (const { key, styles } of previousStyles) {
          if (styles) {
            this.cellStyleOverrides.set(key, styles);
          }
        }
        void this.rerenderActiveSheet();
      },
      redo: () => {
        for (const { key } of previousStyles) {
          this.cellStyleOverrides.delete(key);
        }
        void this.rerenderActiveSheet();
      },
    });
  }

  private applyFormat(property: string, value: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    const before = cells.map((td) => ({
      td,
      value: td.style.getPropertyValue(property),
    }));
    for (const td of cells) {
      setStyleOverride(this.cellStyleOverrides, td, property, value);
    }
    this.refreshToolbar();
    this.undoManager.push({
      undo: () => {
        for (const entry of before) {
          setStyleOverride(this.cellStyleOverrides, entry.td, property, entry.value);
        }
        this.refreshToolbar();
      },
      redo: () => {
        for (const td of cells) {
          setStyleOverride(this.cellStyleOverrides, td, property, value);
        }
        this.refreshToolbar();
      },
    });
  }

  /**
   * Compute per-cell border-side values for an "outer border only" application.
   * Returns which CSS border-side value (or '' to clear) each of the 4 sides should get.
   */
  private computeOuterBorderSides(
    td: HTMLTableCellElement,
    borderValue: string,
    minRow: number, maxRow: number,
    minCol: number, maxCol: number,
  ): { borderTop: string; borderRight: string; borderBottom: string; borderLeft: string } {
    if (borderValue === 'none') {
      return { borderTop: 'none', borderRight: 'none', borderBottom: 'none', borderLeft: 'none' };
    }
    if (borderValue === '') {
      return { borderTop: '', borderRight: '', borderBottom: '', borderLeft: '' };
    }
    const row = Number(td.dataset.rowIndex ?? 0);
    const col = Number(td.dataset.colIndex ?? 0);
    return {
      borderTop:    row === minRow ? borderValue : '',
      borderRight:  col === maxCol ? borderValue : '',
      borderBottom: row === maxRow ? borderValue : '',
      borderLeft:   col === minCol ? borderValue : '',
    };
  }

  /** Capture the current border-side override state of a cell for undo. */
  private saveBorderState(td: HTMLTableCellElement): {
    border: string; borderTop: string; borderRight: string; borderBottom: string; borderLeft: string;
  } {
    return {
      border:       td.style.border       || '',
      borderTop:    td.style.borderTop    || '',
      borderRight:  td.style.borderRight  || '',
      borderBottom: td.style.borderBottom || '',
      borderLeft:   td.style.borderLeft   || '',
    };
  }

  /** Restore a previously saved border-side override state. */
  private restoreBorderState(
    td: HTMLTableCellElement,
    state: ReturnType<SpreadsheetApp['saveBorderState']>,
  ): void {
    setStyleOverride(this.cellStyleOverrides, td, 'border',       state.border);
    setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    state.borderTop);
    setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  state.borderRight);
    setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', state.borderBottom);
    setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   state.borderLeft);
  }

  /** Apply outer-border-only to selected cells for a given CSS border value. */
  private applyOuterBorder(cells: HTMLTableCellElement[], borderValue: string): void {
    const rows = cells.map((td) => Number(td.dataset.rowIndex ?? 0));
    const cols = cells.map((td) => Number(td.dataset.colIndex ?? 0));
    const minRow = Math.min(...rows);
    const maxRow = Math.max(...rows);
    const minCol = Math.min(...cols);
    const maxCol = Math.max(...cols);

    for (const td of cells) {
      // Clear the border shorthand so individual sides take full effect
      setStyleOverride(this.cellStyleOverrides, td, 'border', '');
      const sides = this.computeOuterBorderSides(td, borderValue, minRow, maxRow, minCol, maxCol);
      setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    sides.borderTop);
      setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  sides.borderRight);
      setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', sides.borderBottom);
      setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   sides.borderLeft);
    }
  }

  /** Apply a border color to selected cells, preserving or defaulting the border style. */
  private applyBorderColor(color: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    const before = cells.map((td) => ({ td, state: this.saveBorderState(td) }));
    const rows = cells.map((td) => Number(td.dataset.rowIndex ?? 0));
    const cols = cells.map((td) => Number(td.dataset.colIndex ?? 0));
    const minRow = Math.min(...rows);
    const maxRow = Math.max(...rows);
    const minCol = Math.min(...cols);
    const maxCol = Math.max(...cols);

    for (const td of cells) {
      const cs = window.getComputedStyle(td);
      const borderStyle = cs.borderTopStyle === 'none' ? 'solid' : cs.borderTopStyle;
      const borderWidth = cs.borderTopStyle === 'none' ? '1px' : cs.borderTopWidth;
      const borderValue = `${borderWidth} ${borderStyle} ${color}`;
      setStyleOverride(this.cellStyleOverrides, td, 'border', '');
      const sides = this.computeOuterBorderSides(td, borderValue, minRow, maxRow, minCol, maxCol);
      setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    sides.borderTop);
      setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  sides.borderRight);
      setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', sides.borderBottom);
      setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   sides.borderLeft);
    }
    this.refreshToolbar();
    this.undoManager.push({
      undo: () => {
        for (const { td, state } of before) this.restoreBorderState(td, state);
        this.refreshToolbar();
      },
      redo: () => {
        for (const td of cells) {
          const cs = window.getComputedStyle(td);
          const borderStyle = cs.borderTopStyle === 'none' ? 'solid' : cs.borderTopStyle;
          const borderWidth = cs.borderTopStyle === 'none' ? '1px' : cs.borderTopWidth;
          const borderValue = `${borderWidth} ${borderStyle} ${color}`;
          setStyleOverride(this.cellStyleOverrides, td, 'border', '');
          const sides = this.computeOuterBorderSides(td, borderValue, minRow, maxRow, minCol, maxCol);
          setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    sides.borderTop);
          setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  sides.borderRight);
          setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', sides.borderBottom);
          setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   sides.borderLeft);
        }
        this.refreshToolbar();
      },
    });
  }

  /** Apply a border style to selected cells, preserving the current border color when possible. */
  private applyBorderStyle(value: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    const before = cells.map((td) => ({ td, state: this.saveBorderState(td) }));
    const rows = cells.map((td) => Number(td.dataset.rowIndex ?? 0));
    const cols = cells.map((td) => Number(td.dataset.colIndex ?? 0));
    const minRow = Math.min(...rows);
    const maxRow = Math.max(...rows);
    const minCol = Math.min(...cols);
    const maxCol = Math.max(...cols);

    for (const td of cells) {
      let borderValue: string;
      if (value === 'none') {
        borderValue = 'none';
      } else {
        const cs = window.getComputedStyle(td);
        const color = cs.borderTopStyle === 'none' ? '#000000' : (toHexColorFromCss(cs.borderTopColor) || '#000000');
        borderValue = `${value} ${color}`;
      }
      setStyleOverride(this.cellStyleOverrides, td, 'border', '');
      const sides = this.computeOuterBorderSides(td, borderValue, minRow, maxRow, minCol, maxCol);
      setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    sides.borderTop);
      setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  sides.borderRight);
      setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', sides.borderBottom);
      setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   sides.borderLeft);
    }
    this.refreshToolbar();
    this.undoManager.push({
      undo: () => {
        for (const { td, state } of before) this.restoreBorderState(td, state);
        this.refreshToolbar();
      },
      redo: () => {
        for (const td of cells) {
          let borderValue: string;
          if (value === 'none') {
            borderValue = 'none';
          } else {
            const cs = window.getComputedStyle(td);
            const color = toHexColorFromCss(cs.borderTopColor) || '#000000';
            borderValue = `${value} ${color}`;
          }
          setStyleOverride(this.cellStyleOverrides, td, 'border', '');
          const sides = this.computeOuterBorderSides(td, borderValue, minRow, maxRow, minCol, maxCol);
          setStyleOverride(this.cellStyleOverrides, td, 'borderTop',    sides.borderTop);
          setStyleOverride(this.cellStyleOverrides, td, 'borderRight',  sides.borderRight);
          setStyleOverride(this.cellStyleOverrides, td, 'borderBottom', sides.borderBottom);
          setStyleOverride(this.cellStyleOverrides, td, 'borderLeft',   sides.borderLeft);
        }
        this.refreshToolbar();
      },
    });
  }

  /** Temporarily preview a font family on selected cells without persisting to overrides. */
  private previewFontFamily(fontFamily: string): void {    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    if (!this._fontPreviewState) {
      // Save originals on first preview
      this._fontPreviewState = new Map();
      for (const td of cells) {
        this._fontPreviewState.set(td, td.style.fontFamily);
      }
    }

    for (const td of cells) {
      td.style.fontFamily = fontFamily;
    }
  }

  /** Restore font families saved by a previous previewFontFamily call. */
  private resetFontPreview(): void {
    if (!this._fontPreviewState) return;
    for (const [td, original] of this._fontPreviewState) {
      td.style.fontFamily = original;
    }
    this._fontPreviewState = null;
  }

  /** Temporarily preview a font size on selected cells without persisting to overrides. */
  private previewFontSize(fontSize: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    if (!this._fontSizePreviewState) {
      this._fontSizePreviewState = new Map();
      for (const td of cells) {
        this._fontSizePreviewState.set(td, td.style.fontSize);
      }
    }

    for (const td of cells) {
      td.style.fontSize = fontSize;
    }
  }

  /** Restore font sizes saved by a previous previewFontSize call. */
  private resetFontSizePreview(): void {
    if (!this._fontSizePreviewState) return;
    for (const [td, original] of this._fontSizePreviewState) {
      td.style.fontSize = original;
    }
    this._fontSizePreviewState = null;
  }

  /** Temporarily preview a font color on selected cells without persisting to overrides. */
  private previewColor(color: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    if (!this._colorPreviewState) {
      this._colorPreviewState = new Map();
      for (const td of cells) {
        this._colorPreviewState.set(td, td.style.color);
      }
    }

    for (const td of cells) {
      td.style.color = color;
    }
  }

  /** Restore font colors saved by a previous previewColor call. */
  private resetColorPreview(): void {
    if (!this._colorPreviewState) return;
    for (const [td, original] of this._colorPreviewState) {
      td.style.color = original;
    }
    this._colorPreviewState = null;
  }

  /** Temporarily preview a background color on selected cells without persisting to overrides. */
  private previewBgColor(color: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    if (!this._bgColorPreviewState) {
      this._bgColorPreviewState = new Map();
      for (const td of cells) {
        this._bgColorPreviewState.set(td, td.style.backgroundColor);
      }
    }

    for (const td of cells) {
      td.style.backgroundColor = color;
    }
  }

  /** Restore background colors saved by a previous previewBgColor call. */
  private resetBgColorPreview(): void {
    if (!this._bgColorPreviewState) return;
    for (const [td, original] of this._bgColorPreviewState) {
      td.style.backgroundColor = original;
    }
    this._bgColorPreviewState = null;
  }

  private applyFormatToggle(property: string, onValue: string, offValue: string): void {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return;

    const before = cells.map((td) => {
      // Use camelCase bracket access — getPropertyValue() requires kebab-case and returns '' for camelCase keys
      const previous = ((td.style) as any)[property] as string ?? '';
      const current = ((window.getComputedStyle(td)) as any)[property] as string ?? '';
      const isOn = property === 'fontWeight'
        ? parseInt(current, 10) >= 700
        : current === onValue || (property === 'textDecoration' && current.includes(onValue));
      return {
        td,
        previous,
        next: isOn ? offValue : onValue,
      };
    });

    for (const entry of before) {
      setStyleOverride(this.cellStyleOverrides, entry.td, property, entry.next);
    }
    this.refreshToolbar();
    this.undoManager.push({
      undo: () => {
        for (const entry of before) {
          setStyleOverride(this.cellStyleOverrides, entry.td, property, entry.previous);
        }
        this.refreshToolbar();
      },
      redo: () => {
        for (const entry of before) {
          setStyleOverride(this.cellStyleOverrides, entry.td, property, entry.next);
        }
        this.refreshToolbar();
      },
    });
  }

  private getActiveSelectionCells(): HTMLTableCellElement[] {
    const selected = this.cellEditor?.getSelectedCells() ?? [];
    if (selected.length > 0) return selected;
    return this.selectedTd ? [this.selectedTd] : [];
  }

  private getSelectionAnchorCell(cells: HTMLTableCellElement[]): HTMLTableCellElement | null {
    if (this.selectedTd && cells.includes(this.selectedTd)) return this.selectedTd;
    return cells[0] ?? this.selectedTd;
  }

  private getCellRawValue(sheetName: string, row: number, col: number): string {
    const storeCell = this.workbookManager?.cellStores.get(sheetName)?.get(row, col);
    if (storeCell) {
      if (storeCell.formula) return `=${storeCell.formula}`;
      if (storeCell.value === undefined || storeCell.value === null) return '';
      return String(storeCell.value);
    }
    const td = this.tableContainer.querySelector<HTMLTableCellElement>(
      `td[data-row-index="${row}"][data-col-index="${col}"]`,
    );
    if (!td) return '';
    if (td.dataset.formula) return `=${td.dataset.formula}`;
    return td.dataset.value ?? td.textContent ?? '';
  }

  private async copySelectedCells(): Promise<void> {
    const selected = this.getActiveSelectionCells();
    if (selected.length === 0) return;

    const rows = selected.map((td) => Number(td.dataset.rowIndex ?? '0')).filter((n) => n > 0);
    const cols = selected.map((td) => Number(td.dataset.colIndex ?? '0')).filter((n) => n > 0);
    if (rows.length === 0 || cols.length === 0) return;

    const minRow = Math.min(...rows);
    const minCol = Math.min(...cols);
    const sheetName = this.getActiveSheetName();

    this.cellClipboard = {
      cells: selected.map((td) => {
        const row = Number(td.dataset.rowIndex ?? '0');
        const col = Number(td.dataset.colIndex ?? '0');
        return {
          rowOffset: row - minRow,
          colOffset: col - minCol,
          value: this.getCellRawValue(sheetName, row, col),
          formula: td.dataset.formula ?? null,
          styleCssText: td.style.cssText,
          numberFormat: td.dataset.numberFormat ?? null,
        };
      }),
    };

    const plainTextRows = new Map<number, Map<number, string>>();
    for (const cell of this.cellClipboard.cells) {
      if (!plainTextRows.has(cell.rowOffset)) plainTextRows.set(cell.rowOffset, new Map());
      plainTextRows.get(cell.rowOffset)!.set(cell.colOffset, cell.value);
    }
    const plainText = [...plainTextRows.keys()]
      .sort((a, b) => a - b)
      .map((r) => {
        const colsInRow = plainTextRows.get(r)!;
        const maxCol = Math.max(...colsInRow.keys());
        const values: string[] = [];
        for (let c = 0; c <= maxCol; c += 1) values.push(colsInRow.get(c) ?? '');
        return values.join('\t');
      })
      .join('\n');

    await navigator.clipboard?.writeText?.(plainText).catch(() => undefined);
  }

  private async cutSelectedCells(anchorCell?: HTMLTableCellElement | null): Promise<void> {
    await this.copySelectedCells();
    const wbm = this.workbookManager;
    if (!wbm) return;

    const targets = this.getActiveSelectionCells();
    if (targets.length === 0 && anchorCell) targets.push(anchorCell);
    if (targets.length === 0) return;

    const sheetName = this.getActiveSheetName();
    await wbm.ensureGraphReady();
    for (const td of targets) {
      const row = Number(td.dataset.rowIndex ?? '0');
      const col = Number(td.dataset.colIndex ?? '0');
      if (row <= 0 || col <= 0) continue;
      await wbm.recalcEngine.setCellValue(sheetName, row, col, '');
      this.updateCellDOMInSpreadsheet(sheetName, row, col);
    }
  }

  private async pasteSelectedCells(
    mode: 'all' | 'text' | 'formula' | 'style',
    anchorCell?: HTMLTableCellElement | null,
  ): Promise<void> {
    if (!this.editMode || !this.cellClipboard || this.cellClipboard.cells.length === 0) return;

    const wbm = this.workbookManager;
    if (!wbm) return;

    const selected = this.getActiveSelectionCells();
    const anchor = anchorCell ?? this.getSelectionAnchorCell(selected);
    if (!anchor) return;

    const anchorRow = Number(anchor.dataset.rowIndex ?? '0');
    const anchorCol = Number(anchor.dataset.colIndex ?? '0');
    if (anchorRow <= 0 || anchorCol <= 0) return;

    const sheetName = this.getActiveSheetName();
    await wbm.ensureGraphReady();

    for (const src of this.cellClipboard.cells) {
      const targetRow = anchorRow + src.rowOffset;
      const targetCol = anchorCol + src.colOffset;
      if (targetRow <= 0 || targetCol <= 0) continue;

      const td = this.tableContainer.querySelector<HTMLTableCellElement>(
        `td[data-row-index="${targetRow}"][data-col-index="${targetCol}"]`,
      );

      if (mode === 'all' || mode === 'text' || mode === 'formula') {
        if ((mode === 'all' || mode === 'formula') && src.value.startsWith('=')) {
          await wbm.recalcEngine.setCellFormula(sheetName, targetRow, targetCol, src.value);
        } else if (mode === 'formula') {
          // Skip non-formula source cells for formula-only paste.
        } else {
          await wbm.recalcEngine.setCellValue(sheetName, targetRow, targetCol, src.value);
        }
        this.updateCellDOMInSpreadsheet(sheetName, targetRow, targetCol);
      }

      if ((mode === 'all' || mode === 'style') && td) {
        td.style.cssText = src.styleCssText;
        if (src.numberFormat) {
          td.dataset.numberFormat = src.numberFormat;
        } else {
          delete td.dataset.numberFormat;
        }
      }
    }

    this.refreshToolbar();
  }

  // ─── Format Painter ─────────────────────────────────────────────────────────

  /**
   * Toggle format painter mode. On first click, copy format from selected cell.
   * On second click (or when pasting is done), exit format painter mode.
   */
  private toggleFormatPainter(): void {
    if (!this.editMode) return;

    if (!this.formatPainterActive) {
      // Activate format painter - copy format from selected cell
      this.copyFormat();
    } else {
      // Deactivate format painter
      this.deactivateFormatPainter();
    }
  }

  /**
   * Copy format from the currently selected cell into the format painter clipboard.
   */
  private copyFormat(): void {
    const td = this.selectedTd;
    if (!td) return;

    // Extract computed styles from the cell
    const cs = window.getComputedStyle(td);
    const styleParts: string[] = [];

    // Font styles
    if (cs.fontWeight && parseInt(cs.fontWeight, 10) >= 700) {
      styleParts.push(`font-weight: ${cs.fontWeight}`);
    }
    if (cs.fontStyle && cs.fontStyle !== 'normal') {
      styleParts.push(`font-style: ${cs.fontStyle}`);
    }
    if (cs.textDecoration && cs.textDecoration !== 'none') {
      styleParts.push(`text-decoration: ${cs.textDecoration}`);
    }
    if (cs.fontFamily) {
      styleParts.push(`font-family: ${cs.fontFamily}`);
    }
    if (cs.fontSize) {
      styleParts.push(`font-size: ${cs.fontSize}`);
    }
    if (cs.color && cs.color !== 'rgb(0, 0, 0)') {
      styleParts.push(`color: ${cs.color}`);
    }

    // Background color
    if (cs.backgroundColor && cs.backgroundColor !== 'rgba(0, 0, 0, 0)' && cs.backgroundColor !== 'transparent') {
      styleParts.push(`background-color: ${cs.backgroundColor}`);
    }

    // Alignment
    if (cs.textAlign && cs.textAlign !== 'start' && cs.textAlign !== 'left') {
      styleParts.push(`text-align: ${cs.textAlign}`);
    }
    if (cs.verticalAlign && cs.verticalAlign !== 'baseline') {
      styleParts.push(`vertical-align: ${cs.verticalAlign}`);
    }

    // Borders
    if (cs.borderTopStyle && cs.borderTopStyle !== 'none') {
      styleParts.push(`border-top: ${cs.borderTopWidth} ${cs.borderTopStyle} ${cs.borderTopColor}`);
    }
    if (cs.borderRightStyle && cs.borderRightStyle !== 'none') {
      styleParts.push(`border-right: ${cs.borderRightWidth} ${cs.borderRightStyle} ${cs.borderRightColor}`);
    }
    if (cs.borderBottomStyle && cs.borderBottomStyle !== 'none') {
      styleParts.push(`border-bottom: ${cs.borderBottomWidth} ${cs.borderBottomStyle} ${cs.borderBottomColor}`);
    }
    if (cs.borderLeftStyle && cs.borderLeftStyle !== 'none') {
      styleParts.push(`border-left: ${cs.borderLeftWidth} ${cs.borderLeftStyle} ${cs.borderLeftColor}`);
    }

    // Number format
    const numberFormat = td.dataset.numberFormat ?? null;

    this.formatPainterFormat = {
      style: styleParts.join('; '),
      numberFormat,
    };

    this.formatPainterActive = true;
    this.refreshToolbar();
  }

  /**
   * Apply the copied format to the currently selected cell(s).
   */
  private pasteFormat(targetCell?: HTMLTableCellElement): void {
    if (!this.formatPainterFormat) return;

    const cells = targetCell ? [targetCell] : this.getActiveSelectionCells();
    if (cells.length === 0) return;

    for (const td of cells) {
      // Apply the copied style
      if (this.formatPainterFormat.style) {
        td.style.cssText = this.formatPainterFormat.style;
        
        // Track style override for this cell
        const rowIndex = Number(td.dataset.rowIndex ?? 0);
        const colIndex = Number(td.dataset.colIndex ?? 0);
        if (rowIndex > 0 && colIndex > 0) {
          const key = `${rowIndex},${colIndex}`;
          
          // Parse the style string into a style object
          const styleObj: Record<string, string> = {};
          this.formatPainterFormat.style.split(';').forEach(part => {
            const trimmed = part.trim();
            if (!trimmed) return;
            const [prop, ...valueParts] = trimmed.split(':');
            if (prop && valueParts.length > 0) {
              styleObj[prop.trim()] = valueParts.join(':').trim();
            }
          });
          
          this.cellStyleOverrides.set(key, styleObj);
        }
      }

      // Apply number format
      if (this.formatPainterFormat.numberFormat) {
        td.dataset.numberFormat = this.formatPainterFormat.numberFormat;
      } else {
        delete td.dataset.numberFormat;
      }
    }

    // In single-click mode, deactivate after pasting
    if (!this.formatPainterPersistent) {
      this.deactivateFormatPainter();
    }

    this.refreshToolbar();
  }

  /**
   * Deactivate format painter mode and clear the format clipboard.
   */
  private deactivateFormatPainter(): void {
    this.formatPainterActive = false;
    this.formatPainterPersistent = false;
    this.formatPainterFormat = null;
    this.refreshToolbar();
  }

  private openCellPropertiesDialog(targetCell: HTMLTableCellElement): void {
    CellPropertiesDialog.open({
      targetCell,
      onApply: (changes) => {
        const selected = this.getActiveSelectionCells();
        const targets = selected.length > 0 ? selected : [targetCell];
        if (targets.length === 0) return;

        if (changes.numberFormat !== undefined) {
          for (const td of targets) {
            td.dataset.numberFormat = changes.numberFormat;
          }
        }

        if (changes.fontFamily !== undefined) {
          for (const td of targets) {
            setStyleOverride(this.cellStyleOverrides, td, 'fontFamily', changes.fontFamily);
          }
        }

        if (changes.textColor !== undefined) {
          for (const td of targets) {
            setStyleOverride(this.cellStyleOverrides, td, 'color', changes.textColor);
          }
        }

        if (changes.textTransparency !== undefined) {
          const opacity = Math.max(0, Math.min(1, 1 - (changes.textTransparency / 100)));
          for (const td of targets) {
            setStyleOverride(this.cellStyleOverrides, td, 'opacity', String(opacity));
          }
        }

        if (changes.borderStyle !== undefined) {
          const borderStyleMap: Record<string, string> = {
            none: 'none',
            solid: '1px solid',
            dashed: '1px dashed',
            dotted: '1px dotted',
            double: '2px double',
          };
          const next = borderStyleMap[changes.borderStyle] ?? 'none';
          this.applyBorderStyle(next);
        }

        this.refreshToolbar();
      },
    });
  }

  private getSelectedTextForWindowsMl(): string {
    const rangeText = window.getSelection()?.toString().trim();
    if (rangeText) return rangeText;
    const cells = this.getActiveSelectionCells();
    return cells
      .map((td) => td.dataset.value ?? td.textContent ?? '')
      .map((text) => text.trim())
      .filter((text) => text.length > 0)
      .join('\n');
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

  private refreshToolbar(): void {
    const windowsMlSupported = Boolean(window.electronAPI?.summarizeWithWindowsMl);
    this.toolbar?.refresh(buildSpreadsheetToolbarContext(
      this.selectedTd,
      windowsMlSupported,
      this.windowsMlHardwareAvailable,
      this.formatPainterActive,
    ));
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

  private recordCellEditCommand(
    sheet: string,
    row: number,
    col: number,
    previousData: import('./data/CellStore').CellData | undefined,
    newValue: string,
  ): void {
    const applyValue = (value: string): void => {
      const wbm = this.workbookManager;
      if (!wbm) return;
      wbm.ensureGraphReady().then(() => {
        if (value.startsWith('=')) {
          wbm.recalcEngine.setCellFormula(sheet, row, col, value).then(() => {
            this.updateCellDOMInSpreadsheet(sheet, row, col);
          });
        } else {
          wbm.recalcEngine.setCellValue(sheet, row, col, value).then(() => {
            this.updateCellDOMInSpreadsheet(sheet, row, col);
          });
        }
      });
    };

    const prevValue = previousData?.formula
      ? '=' + previousData.formula
      : (previousData?.value !== undefined && previousData.value !== null
        ? String(previousData.value)
        : '');

    this.undoManager.push({
      undo: () => applyValue(prevValue),
      redo: () => applyValue(newValue),
    });
  }

  private recordCellClearCommand(
    sheet: string,
    row: number,
    col: number,
    previousData: import('./data/CellStore').CellData | undefined,
  ): void {
    const prevValue = previousData?.formula
      ? '=' + previousData.formula
      : (previousData?.value !== undefined && previousData.value !== null
        ? String(previousData.value)
        : '');

    this.undoManager.push({
      undo: () => {
        const wbm = this.workbookManager;
        if (!wbm) return;
        wbm.ensureGraphReady().then(() => {
          if (prevValue.startsWith('=')) {
            wbm.recalcEngine.setCellFormula(sheet, row, col, prevValue).then(() => {
              this.updateCellDOMInSpreadsheet(sheet, row, col);
            });
          } else {
            wbm.recalcEngine.setCellValue(sheet, row, col, prevValue).then(() => {
              this.updateCellDOMInSpreadsheet(sheet, row, col);
            });
          }
        });
      },
      redo: () => {
        const wbm = this.workbookManager;
        if (!wbm) return;
        wbm.ensureGraphReady().then(() => {
          wbm.recalcEngine.setCellValue(sheet, row, col, '').then(() => {
            this.updateCellDOMInSpreadsheet(sheet, row, col);
          });
        });
      },
    });
  }

  private updateCellDOMInSpreadsheet(sheet: string, row: number, col: number): void {
    const wbm = this.workbookManager;
    if (!wbm || sheet !== wbm.activeSheet) return;
    const store = wbm.cellStores.get(sheet);
    const cellData = store?.get(row, col);
    const td = this.tableContainer.querySelector<HTMLTableCellElement>(
      `td[data-row-index="${row}"][data-col-index="${col}"]`,
    );
    if (!td) return;
    const displayValue = cellData?.value !== undefined && cellData.value !== null
      ? String(cellData.value) : '';
    td.textContent = displayValue;
    td.dataset.value = displayValue;
    if (cellData?.formula) {
      td.dataset.formula = cellData.formula;
    } else {
      delete td.dataset.formula;
    }
  }

  private setupTabs(
    wbManager: WorkbookManager,
    sharedStrings: string[],
    styles: StyleResult,
    zip?: any,
  ): void {
    const renderTabs = (): void => {
      TabRenderer.renderTabs(this.tabsEl, {
        sheets: this.sheetList,
        activeIndex: this.activeSheetIndex,
        startIndex: this.tabStartIndex,
        onSelect: async (_sheet, index) => {
          try {
            await this.selectSheet(index, wbManager, zip, sharedStrings, styles);
          } catch (err) {
            console.error('Error selecting sheet:', err);
          }
          renderTabs();
        },
        onNext: () => { this.tabStartIndex += 1; renderTabs(); },
        onPrev: () => { this.tabStartIndex = Math.max(0, this.tabStartIndex - 1); renderTabs(); },
        onAdd: async () => {
          const name = this.generateSheetName();
          this.sheetList.push({
            name,
            relId: `local-${Date.now()}-${this.sheetList.length + 1}`,
            target: null,
          });
          wbManager.ensureSheetStore(name);
          this.activeSheetIndex = this.sheetList.length - 1;
          this.tabStartIndex = Math.max(0, this.activeSheetIndex);
          await this.selectSheet(this.activeSheetIndex, wbManager, zip, sharedStrings, styles);
          renderTabs();
        },
        onRename: async (sheet, index, newName) => {
          if (!newName) { alert('Worksheet name cannot be empty.'); return; }
          if (this.sheetList.some((s, i) => i !== index && s.name === newName)) {
            alert(`A worksheet named "${newName}" already exists.`);
            return;
          }
          if (newName === sheet.name) return;
          const wasActive = this.activeSheetIndex === index;
          const cachedTable = this.renderedSheetCache.get(sheet.name);
          if (cachedTable) {
            this.renderedSheetCache.delete(sheet.name);
            this.renderedSheetCache.set(newName, cachedTable);
          }
          const cachedVirtual = this.virtualRowRenderers.get(sheet.name);
          if (cachedVirtual) {
            this.virtualRowRenderers.delete(sheet.name);
            this.virtualRowRenderers.set(newName, cachedVirtual);
          }

          const imageOverlays = this.userImages.get(sheet.name);
          if (imageOverlays) {
            this.userImages.delete(sheet.name);
            this.userImages.set(newName, imageOverlays);
          }
          const shapeOverlays = this.userShapes.get(sheet.name);
          if (shapeOverlays) {
            this.userShapes.delete(sheet.name);
            this.userShapes.set(newName, shapeOverlays);
          }

          wbManager.renameSheet(sheet.name, newName);
          this.pivotTableManager.renameSheet(sheet.name, newName);
          if (wasActive) {
            wbManager.setActiveSheet(newName);
            this.sheetNameEl.textContent = newName;
          }
          renderTabs();
        },
        onRemove: async (sheet, index) => {
          if (this.sheetList.length <= 1) { alert('At least one worksheet is required.'); return; }
          this.renderedSheetCache.delete(sheet.name);
          this.virtualRowRenderers.delete(sheet.name);
          this.userImages.delete(sheet.name);
          this.userShapes.delete(sheet.name);
          wbManager.removeSheet(sheet.name);
          if (this.activeSheetIndex >= this.sheetList.length) {
            this.activeSheetIndex = Math.max(0, this.sheetList.length - 1);
          }
          if (index < this.activeSheetIndex) {
            this.activeSheetIndex = Math.max(0, this.activeSheetIndex - 1);
          }
          if (this.tabStartIndex > this.activeSheetIndex) {
            this.tabStartIndex = this.activeSheetIndex;
          }
          await this.selectSheet(this.activeSheetIndex, wbManager, zip, sharedStrings, styles);
          renderTabs();
        },
        onReorder: (fromIndex, toIndex) => {
          if (fromIndex === toIndex) return;
          const [moved] = this.sheetList.splice(fromIndex, 1);
          this.sheetList.splice(toIndex, 0, moved);
          // Adjust active index
          if (this.activeSheetIndex === fromIndex) {
            this.activeSheetIndex = toIndex;
          } else if (fromIndex < this.activeSheetIndex && toIndex >= this.activeSheetIndex) {
            this.activeSheetIndex -= 1;
          } else if (fromIndex > this.activeSheetIndex && toIndex <= this.activeSheetIndex) {
            this.activeSheetIndex += 1;
          }
          renderTabs();
        },
      });
    };

    this.rerenderTabs = renderTabs;
    if (this.tabResizeHandler) window.removeEventListener('resize', this.tabResizeHandler);
    this.tabResizeHandler = () => { this.rerenderTabs?.(); };
    window.addEventListener('resize', this.tabResizeHandler);
    renderTabs();
  }

  private async handleSave(): Promise<void> {
    if (!this.workbookManager) return;

    this.btnSave.classList.add('saving');
    this.btnSave.disabled = true;
    this.statusOverlay.showLoading('Saving…');

    try {
      let blob: Blob;
      const isXlsFile = this.currentFileName.endsWith('.xls') && !this.currentFileName.endsWith('.xlsx');
      const definedNamesXml = this.workbookManager.namedRanges.toXml(this.sheetList.map((s) => s.name));
      if (this.isNewWorkbook || isXlsFile) {
        blob = await XlsxWriter.createNew(this.sheetList, this.workbookManager.cellStores, definedNamesXml);
      } else {
        blob = await XlsxWriter.saveExisting(
          this.workbookManager.zip,
          this.sheetList,
          this.workbookManager.cellStores,
          definedNamesXml,
        );
      }
      const saveName = this.currentFileName.endsWith('.xlsx')
        ? this.currentFileName
        : this.currentFileName + '.xlsx';
      const savedName = await saveFileWithPrompt(blob, {
        defaultFileName: saveName,
        title: 'Save Spreadsheet',
        filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }],
      });
      if (savedName) {
        this.currentFileName = savedName;
      }
    } catch (err) {
      console.error('Save failed:', err);
      this.statusOverlay.showError('Save failed. See console for details.');
    } finally {
      this.btnSave.classList.remove('saving');
      this.btnSave.disabled = false;
      this.statusOverlay.hide();
    }
  }

  private clearView(): void {
    this.detachActiveVirtualRowRenderer();
    this.virtualRowRenderers.clear();
    this.tabsEl?.replaceChildren();
    this.tableContainer?.replaceChildren();
    if (this.sheetNameEl) this.sheetNameEl.textContent = '';
    this.isWorkbookProtected = false;
    this.hideProtectionBanner();
  }

  // ─── Named Ranges ──────────────────────────────────────────────────────────

  /**
   * Handle the Name Box commit (Enter key).
   * If `input` matches an existing named range, navigate to its first cell.
   * If `input` looks like a cell reference (e.g. "B5"), navigate there.
   * Otherwise, if a cell is selected and edit mode is active, offer to define a
   * named range for the current selection.
   */
  private handleNameBoxCommit(input: string): void {
    if (!input || !this.workbookManager) return;

    const wbm = this.workbookManager;
    const upper = input.toUpperCase();

    // 1. Try resolving as a named range
    const namedRef = wbm.namedRanges.resolve(input);
    if (namedRef) {
      this.navigateToReference(namedRef);
      return;
    }

    // 2. Try navigating to a cell reference like "B5" or "Sheet1!B5"
    const isCellRef = /^([A-Za-z0-9_]+!)?(\$?[A-Za-z]{1,3}\$?[0-9]+)$/.test(input);
    if (isCellRef) {
      this.navigateToReference(input);
      return;
    }

    // 3. In edit mode, define a named range for the current selection
    if (this.editMode) {
      const selRef = this.getSelectionRefString();
      if (!selRef) return;
      const err = NamedRangeManager.validateName(input);
      if (err) { alert(err); return; }
      wbm.namedRanges.set(input, selRef);
    }
  }

  /**
   * Navigate the table view to a cell/range reference string.
   * Supports "A1", "Sheet1!A1", "Sheet1!A1:B5" (scrolls to top-left).
   */
  private navigateToReference(ref: string): void {
    let a1 = ref;
    if (a1.includes('!')) {
      // Cross-sheet navigation: just use the cell part for now
      a1 = a1.split('!').pop() || a1;
    }
    // Strip absolute markers and take just the first cell of a range
    const rangePart = a1.split(':')[0].replace(/\$/g, '');
    const td = this.tableContainer.querySelector(
      `td[data-row-index][data-col-index]`,
    ) as HTMLTableCellElement | null;
    if (!td) return;

    // Find the target cell in the rendered table by A1 ref
    const parsed = CellReference.parse(rangePart);
    if (!parsed.row || !parsed.col) return;
    const target = this.tableContainer.querySelector(
      `td[data-row-index="${parsed.row}"][data-col-index="${parsed.col}"]`,
    ) as HTMLTableCellElement | null;
    if (target) {
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      target.click();
    }
  }

  /** Get a reference string for the current selection (e.g. "Sheet1!$A$1:$B$3"). */
  private getSelectionRefString(): string {
    const cells = this.getActiveSelectionCells();
    if (cells.length === 0) return '';
    const sheetName = this.getActiveSheetName();
    const rows = cells.map((td) => Number(td.dataset.rowIndex)).filter(Boolean);
    const cols = cells.map((td) => Number(td.dataset.colIndex)).filter(Boolean);
    if (!rows.length || !cols.length) return '';
    const minRow = Math.min(...rows); const maxRow = Math.max(...rows);
    const minCol = Math.min(...cols); const maxCol = Math.max(...cols);
    const startA1 = CellReference.toA1(minRow, minCol);
    const endA1 = CellReference.toA1(maxRow, maxCol);
    const rangeStr = minRow === maxRow && minCol === maxCol ? startA1 : `${startA1}:${endA1}`;
    return `${sheetName}!${rangeStr}`;
  }

  /** Open the Name Manager dialog. */
  private handleOpenNameManager(): void {
    if (!this.editMode || !this.workbookManager) return;
    const wbm = this.workbookManager;
    if (!this.nameManagerDialog) this.nameManagerDialog = new NameManagerDialog();
    const selRef = this.getSelectionRefString();
    this.nameManagerDialog.open(
      {
        getAll: () => wbm.namedRanges.getAll(),
        add: (name, refersTo) => {
          const err = NamedRangeManager.validateName(name);
          if (err) return err;
          if (wbm.namedRanges.has(name)) return `A named range "${name}" already exists.`;
          wbm.namedRanges.set(name, refersTo);
          return null;
        },
        remove: (name, scope) => wbm.namedRanges.remove(name, scope),
        update: (oldName, oldScope, newName, refersTo) => {
          const err = NamedRangeManager.validateName(newName);
          if (err) return err;
          if (newName.toUpperCase() !== oldName.toUpperCase() && wbm.namedRanges.has(newName)) {
            return `A named range "${newName}" already exists.`;
          }
          wbm.namedRanges.remove(oldName, oldScope);
          wbm.namedRanges.set(newName, refersTo, oldScope);
          return null;
        },
      },
      selRef,
    ).catch(() => {/* dialog closed */});
  }

  // ─── Sort ────────────────────────────────────────────────────────────────

  private handleOpenSortDialog(): void {
    if (!this.editMode || !this.workbookManager) return;
    if (!this.sortDialog) this.sortDialog = new SortDialog();
    const wbm = this.workbookManager;

    this.sortDialog.open({
      getStore: () => {
        const sheetName = this.getActiveSheetName();
        return wbm.cellStores.get(sheetName) ?? null;
      },
      getSheetName: () => this.getActiveSheetName(),
      getSelectionRange: () => {
        const cells = this.getActiveSelectionCells();
        if (cells.length < 2) return null;
        const rows = cells.map((td) => parseInt(td.dataset.rowIndex!, 10));
        const cols = cells.map((td) => parseInt(td.dataset.colIndex!, 10));
        return {
          startRow: Math.min(...rows),
          endRow: Math.max(...rows),
          startCol: Math.min(...cols),
          endCol: Math.max(...cols),
        };
      },
      onSorted: (sheetName, range, snapshot) => {
        void this.rerenderActiveSheet();
        this.undoManager.push({
          undo: () => {
            const store = wbm.cellStores.get(sheetName);
            if (store) SortEngine.restore(store, range, snapshot);
            void this.rerenderActiveSheet();
          },
          redo: () => {
            // Re-apply is not easily replayable without storing levels; just clear undo hint.
          },
        });
        this.syncUndoRedoState();
      },
    });
  }

  // ─── AutoFilter ──────────────────────────────────────────────────────────

  private handleToggleAutoFilter(): void {
    if (!this.editMode || !this.workbookManager) return;
    const sheetName = this.getActiveSheetName();
    const filterManager = this.getFilterManager(sheetName);

    if (filterManager.isAutoFilterEnabled()) {
      // Disable AutoFilter
      filterManager.disableAutoFilter();
      void this.rerenderActiveSheet();
    } else {
      // Enable AutoFilter on current selection or used range
      const range = this.determineAutoFilterRange();
      if (range) {
        filterManager.enableAutoFilter(range);
        void this.rerenderActiveSheet();
      }
    }
  }

  private getFilterManager(sheetName: string): FilterManager {
    let manager = this.filterManagers.get(sheetName);
    if (!manager) {
      manager = new FilterManager();
      this.filterManagers.set(sheetName, manager);
    }
    return manager;
  }

  private getVisibilityManager(sheetName: string): VisibilityManager {
    let manager = this.visibilityManagers.get(sheetName);
    if (!manager) {
      manager = new VisibilityManager();
      this.visibilityManagers.set(sheetName, manager);
    }
    return manager;
  }

  private getFreezePaneManager(sheetName: string): FreezePaneManager {
    let manager = this.freezePaneManagers.get(sheetName);
    if (!manager) {
      manager = new FreezePaneManager();
      this.freezePaneManagers.set(sheetName, manager);
    }
    return manager;
  }

  private determineAutoFilterRange(): { startRow: number; endRow: number; startCol: number; endCol: number } | null {
    const cells = this.getActiveSelectionCells();
    if (cells.length >= 2) {
      // Use selection
      const rows = cells.map((td) => parseInt(td.dataset.rowIndex!, 10));
      const cols = cells.map((td) => parseInt(td.dataset.colIndex!, 10));
      return {
        startRow: Math.min(...rows),
        endRow: Math.max(...rows),
        startCol: Math.min(...cols),
        endCol: Math.max(...cols),
      };
    }

    // Use entire data range (find max row/col from CellStore)
    const sheetName = this.getActiveSheetName();
    const store = this.workbookManager?.cellStores.get(sheetName);
    if (!store) return null;

    let maxRow = 1;
    let maxCol = 1;
    store.forEach((_key, _data, row, col) => {
      if (row > maxRow) maxRow = row;
      if (col > maxCol) maxCol = col;
    });

    if (maxRow === 1 && maxCol === 1) return null; // Empty sheet

    return {
      startRow: 1,
      endRow: maxRow,
      startCol: 1,
      endCol: maxCol,
    };
  }

  private handleFilterButtonClick(col: number, buttonEl: HTMLElement): void {
    if (!this.workbookManager) return;
    const sheetName = this.getActiveSheetName();
    const filterManager = this.getFilterManager(sheetName);
    const range = filterManager.getFilterRange();
    if (!range) return;

    // Close any existing dropdown
    this.activeFilterDropdown?.close();

    // Collect unique values in this column
    const store = this.workbookManager.cellStores.get(sheetName);
    if (!store) return;

    const values = new Set<string>();
    for (let row = range.startRow + 1; row <= range.endRow; row++) {
      const data = store.get(row, col);
      if (data && data.value !== null && data.value !== undefined && data.value !== '') {
        values.add(String(data.value));
      }
    }

    // Get current filter state
    const currentFilter = filterManager.getColumnFilter(col);
    const selectedValues = currentFilter ? new Set(currentFilter.selectedValues) : new Set(values);
    const showBlanks = currentFilter ? currentFilter.showBlanks : true;

    // Show dropdown
    const columnName = CellReference.columnIndexToName(col);
    this.activeFilterDropdown = new FilterDropdown({
      values: Array.from(values),
      selectedValues,
      showBlanks,
      columnName,
      columnIndex: col,
      onApply: (newSelectedValues, newShowBlanks) => {
        filterManager.setColumnFilter(col, newSelectedValues, values, newShowBlanks);
        this.applyFilters(sheetName, filterManager);
      },
      onApplyTextFilter: (condition, value, caseSensitive) => {
        filterManager.setTextFilter(col, condition, value, caseSensitive);
        this.applyFilters(sheetName, filterManager);
      },
      onApplyNumberFilter: (condition, value, value2) => {
        filterManager.setNumberFilter(col, condition, value, value2);
        this.applyFilters(sheetName, filterManager);
      },
      onSort: (ascending) => {
        this.handleSortColumn(col, ascending);
      },
      onCancel: () => {
        this.activeFilterDropdown = null;
      },
      onClearFilter: () => {
        filterManager.clearColumnFilter(col);
        this.applyFilters(sheetName, filterManager);
      },
    });
    this.activeFilterDropdown.show(buttonEl);
  }

  private handleSortColumn(col: number, ascending: boolean): void {
    const sheetName = this.getActiveSheetName();
    if (!sheetName) return;

    const filterManager = this.getFilterManager(sheetName);
    const range = filterManager.getFilterRange();
    if (!range || !this.workbookManager) return;

    // Build sort range (all data rows, all columns in filter range)
    const sortRange = {
      firstRow: range.startRow + 1, // Skip header
      lastRow: range.endRow,
      firstCol: range.startCol,
      lastCol: range.endCol,
    };

    // Sort the data
    const store = this.workbookManager.cellStores.get(sheetName);
    if (!store) return;

    try {
      SortEngine.sort(store, sortRange, [{ col, order: ascending ? 'asc' : 'desc' }]);

      // Re-render and reapply filters
      void this.rerenderActiveSheet().then(() => {
        this.applyFilters(sheetName, filterManager);
      });
    } catch (err) {
      console.error('Sort failed:', err);
    }
  }

  private applyFilters(sheetName: string, filterManager: FilterManager): void {
    const store = this.workbookManager?.cellStores.get(sheetName);
    if (!store) return;

    // Compute visible rows
    const getCellValue = (row: number, col: number): string => {
      const data = store.get(row, col);
      if (!data || data.value === null || data.value === undefined) return '';
      return String(data.value);
    };

    filterManager.computeVisibleRows(getCellValue);

    // Update DOM to hide filtered rows
    const range = filterManager.getFilterRange();
    if (!range) return;

    const table = this.tableContainer.querySelector('table');
    if (!table) return;

    const tbody = table.querySelector('tbody');
    if (!tbody) return;

    for (let row = range.startRow + 1; row <= range.endRow; row++) {
      const tr = tbody.querySelector(`tr:has(td[data-row-index="${row}"])`);
      if (tr) {
        if (filterManager.isRowVisible(row)) {
          tr.classList.remove('filtered-hidden');
        } else {
          tr.classList.add('filtered-hidden');
        }
      }
    }

    // Update filter button icons to show active state
    const thead = table.querySelector('thead');
    if (thead) {
      const activeFilterCols = filterManager.getActiveFilterColumns();
      for (let col = range.startCol; col <= range.endCol; col++) {
        const th = thead.querySelector(`th[data-col-index="${col}"]`);
        const btn = th?.querySelector('.filter-header-btn');
        if (btn) {
          if (activeFilterCols.includes(col)) {
            btn.classList.add('filter-active');
          } else {
            btn.classList.remove('filter-active');
          }
        }
      }
    }
  }

  private attachFilterButtons(sheetName: string): void {
    const filterManager = this.getFilterManager(sheetName);
    const range = filterManager.getFilterRange();
    if (!range) return;

    const table = this.tableContainer.querySelector('table');
    if (!table) return;

    const thead = table.querySelector('thead');
    if (!thead) return;

    // Add filter buttons to header cells in the filter range
    const activeFilterCols = filterManager.getActiveFilterColumns();
    for (let col = range.startCol; col <= range.endCol; col++) {
      const th = thead.querySelector(`th[data-col-index="${col}"]`);
      if (!th) continue;

      // Mark as filter-enabled
      th.classList.add('filter-enabled');

      // Add filter button if not already present
      if (!th.querySelector('.filter-header-btn')) {
        const btn = document.createElement('button');
        btn.className = 'filter-header-btn';
        if (activeFilterCols.includes(col)) {
          btn.classList.add('filter-active');
        }
        btn.innerHTML = `<svg class="filter-icon" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="22,3 2,3 10,13 10,19 14,21 14,13"/></svg>`;
        btn.onclick = (e) => {
          e.stopPropagation();
          this.handleFilterButtonClick(col, btn);
        };
        th.appendChild(btn);
      }
    }
  }

  // ─── Find & Replace ──────────────────────────────────────────────────────

  private handleOpenFindReplace(mode: FindReplaceMode): void {
    if (!this.workbookManager) return;
    if (!this.findReplaceDialog) {
      this.findReplaceDialog = new FindReplaceDialog();
    }
    const wbm = this.workbookManager;
    this.findReplaceDialog.open(
      mode,
      {
        getSheetNames: () => this.sheetList.map((s) => s.name),
        getActiveSheetName: () => this.getActiveSheetName(),
        isEditMode: () => this.editMode,
        iterateCells: (sheetName, cb) => {
          const store = wbm.cellStores.get(sheetName);
          if (!store) return;
          store.forEach((_key, data, row, col) => {
            const raw = data.formula ? '=' + data.formula : String(data.value ?? '');
            if (raw !== '') cb(row, col, raw);
          });
        },
        getCellRaw: (sheetName, row, col) => {
          const store = wbm.cellStores.get(sheetName);
          const data = store?.get(row, col);
          if (!data) return '';
          return data.formula ? '=' + data.formula : String(data.value ?? '');
        },
        onNavigate: async (sheetName, row, col) => {
          if (sheetName !== this.getActiveSheetName()) {
            await this.switchToSheetByName(sheetName);
          }
          const target = this.tableContainer.querySelector<HTMLTableCellElement>(
            `td[data-row-index="${row}"][data-col-index="${col}"]`,
          );
          if (target) {
            target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
            target.click();
          }
        },
        onReplace: (sheetName, row, col, newRaw) => {
          this.handleCellReplace(sheetName, row, col, newRaw);
        },
      },
      this.tableContainer,
    );
  }

  /** Switch the visible sheet without clearing the render cache. */
  private async switchToSheetByName(sheetName: string): Promise<void> {
    const idx = this.sheetList.findIndex((s) => s.name === sheetName);
    if (idx < 0 || idx === this.activeSheetIndex) return;
    const wbm = this.workbookManager;
    const params = this._cachedRenderParams;
    if (!wbm || !params) return;
    await this.selectSheet(idx, wbm, params.zip, params.sharedStrings, params.styles);
    // Re-paint highlights on the newly visible sheet's cells
    this.findReplaceDialog?.refreshHighlights();
  }

  /**
   * Apply a new raw value to a cell (for Find & Replace).
   * Updates the store, triggers recalculation, updates the DOM, and records undo.
   */
  private handleCellReplace(sheetName: string, row: number, col: number, newRaw: string): void {
    const wbm = this.workbookManager;
    if (!wbm) return;
    const store = wbm.cellStores.get(sheetName);
    const prev = store?.get(row, col);

    const applyValue = (value: string): void => {
      const wbm2 = this.workbookManager;
      if (!wbm2) return;
      wbm2.ensureGraphReady().then(() => {
        if (value.startsWith('=')) {
          wbm2.recalcEngine.setCellFormula(sheetName, row, col, value).then(() => {
            this.updateCellDOMInSpreadsheet(sheetName, row, col);
          });
        } else {
          wbm2.recalcEngine.setCellValue(sheetName, row, col, value).then(() => {
            this.updateCellDOMInSpreadsheet(sheetName, row, col);
          });
        }
      });
    };

    const prevRaw = prev?.formula
      ? '=' + prev.formula
      : (prev?.value !== undefined && prev.value !== null ? String(prev.value) : '');

    applyValue(newRaw);
    this.undoManager.push({
      undo: () => applyValue(prevRaw),
      redo: () => applyValue(newRaw),
    });
    this.syncUndoRedoState();
  }

  private generateSheetName(): string {
    const existing = new Set(this.sheetList.map((s) => s.name));
    let index = 1;
    while (existing.has(`Sheet${index}`)) index += 1;
    return `Sheet${index}`;
  }

  private createBlankSheetTable(maxRow = 200, maxCol = 200): HTMLTableElement {
    const table = document.createElement('table');
    table.className = 'sheet-table';

    const colgroup = document.createElement('colgroup');
    for (let c = 1; c <= maxCol; c += 1) {
      const colEl = document.createElement('col');
      colEl.dataset.colIndex = String(c);
      colEl.style.width = '80px';
      colgroup.appendChild(colEl);
    }
    table.appendChild(colgroup);

    const thead = document.createElement('thead');
    const headerRow = document.createElement('tr');
    const corner = document.createElement('th');
    corner.textContent = '';
    headerRow.appendChild(corner);
    for (let col = 1; col <= maxCol; col += 1) {
      const th = document.createElement('th');
      th.textContent = CellReference.columnIndexToName(col);
      th.dataset.colIndex = String(col);
      headerRow.appendChild(th);
    }
    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (let row = 1; row <= maxRow; row += 1) {
      const tr = document.createElement('tr');
      const rowHeader = document.createElement('th');
      rowHeader.textContent = String(row);
      rowHeader.dataset.rowIndex = String(row);
      tr.appendChild(rowHeader);
      for (let col = 1; col <= maxCol; col += 1) {
        const td = document.createElement('td');
        td.dataset.rowIndex = String(row);
        td.dataset.colIndex = String(col);
        td.dataset.value = '';
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);

    this.tableContainer.replaceChildren(table);
    return table;
  }

  // ─── Chart management ─────────────────────────────────────────────────────

  private getActiveSheetName(): string {
    return this.sheetList[this.activeSheetIndex]?.name ?? '';
  }

  private handleInsertChart(anchorEl: HTMLElement): void {
    if (!this.editMode) return;
    new ChartTypePicker(anchorEl, (type: ChartType) => {
      const sheetName = this.getActiveSheetName();
      const chart = createDefaultChart({ type });
      this.chartManager.addChart(sheetName, chart);
      this.renderChartOverlay();
      // Immediately open config dialog
      this.openChartConfig(chart.id);
    });
  }

  private renderChartOverlay(): void {
    const sheetName = this.getActiveSheetName();

    // Dispose existing overlay and rebuild (we rebuild per sheet switch)
    this.chartOverlay?.dispose();
    this.chartOverlay = null;

    const charts = this.chartManager.getCharts(sheetName);
    if (charts.length === 0) return;

    this.chartOverlay = new InteractiveChartOverlay(this.tableContainer, {
      onUpdate: (id, patch) => {
        this.chartManager.updateChart(sheetName, id, patch);
      },
      onEdit: (id) => this.openChartConfig(id),
      onDelete: (id) => {
        this.chartManager.removeChart(sheetName, id);
        this.renderChartOverlay();
      },
    });

    const wbm = this.workbookManager;
    this.chartOverlay.render(charts, (chart) =>
      resolveChartData(chart, wbm, sheetName),
    );
  }

  private openChartConfig(id: string): void {
    const sheetName = this.getActiveSheetName();
    const charts = this.chartManager.getCharts(sheetName);
    const chart = charts.find((c) => c.id === id);
    if (!chart) return;

    const wbm = this.workbookManager;
    new ChartConfigDialog(
      chart,
      (c) => resolveChartData(c, wbm, sheetName),
      (updated) => {
        this.chartManager.updateChart(sheetName, id, updated);
        this.renderChartOverlay();
      },
      () => {/* cancel – no-op */},
    );
  }

  // ── Pivot Table management ──────────────────────────────────────────────

  private handleInsertPivotTable(): void {
    if (!this.editMode || !this.workbookManager) return;
    const sheetName = this.getActiveSheetName();
    const pivot = createDefaultPivot({ targetSheet: sheetName });

    if (!this.pivotTableDialog) this.pivotTableDialog = new PivotTableDialog();
    this.pivotTableDialog
      .open(pivot, this.workbookManager.cellStores, this.sheetList.map((s) => s.name))
      .then((result) => {
        if (!result) return;
        result.targetSheet = result.targetSheet || sheetName;
        this.pivotTableManager.addPivotTable(result.targetSheet, result);
        if (result.targetSheet === sheetName) this.renderPivotOverlay();
      });
  }

  private openPivotConfig(id: string): void {
    const sheetName = this.getActiveSheetName();
    const pivots = this.pivotTableManager.getPivotTables(sheetName);
    const pivot = pivots.find((p) => p.id === id);
    if (!pivot || !this.workbookManager) return;

    if (!this.pivotTableDialog) this.pivotTableDialog = new PivotTableDialog();
    this.pivotTableDialog
      .open(pivot, this.workbookManager.cellStores, this.sheetList.map((s) => s.name))
      .then((result) => {
        if (!result) return;
        this.pivotTableManager.updatePivotTable(sheetName, id, result);
        this.renderPivotOverlay();
      });
  }

  private renderPivotOverlay(): void {
    this.pivotOverlay?.dispose();
    this.pivotOverlay = null;

    const sheetName = this.getActiveSheetName();
    const pivots = this.pivotTableManager.getPivotTables(sheetName);
    const wbm = this.workbookManager;
    if (!wbm) return;

    this.pivotOverlay = new PivotTableRenderer(this.tableContainer, {
      onUpdate: (id, patch) => {
        this.pivotTableManager.updatePivotTable(sheetName, id, patch);
      },
      onEdit: (id) => this.openPivotConfig(id),
      onDelete: (id) => {
        this.pivotTableManager.removePivotTable(sheetName, id);
        this.renderPivotOverlay();
      },
    });

    this.pivotOverlay.render(pivots, wbm.cellStores);
  }

  // ── Image insertion ──────────────────────────────────────────────────────

  // ── Image insertion ───────────────────────────────────────────────────────

  private handleInsertImage(): void {
    if (!this.editMode || !this.imageFileInput) return;
    this.imageFileInput.value = '';
    this.imageFileInput.click();
  }

  private onImageFileSelected(): void {
    const file = this.imageFileInput?.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const src = e.target?.result as string;
      if (!src) return;
      this.insertImageOverlay(src);
    };
    reader.readAsDataURL(file);
    if (this.imageFileInput) this.imageFileInput.value = '';
  }

  private insertImageOverlay(src: string): void {
    const containerRect = this.tableContainer.getBoundingClientRect();
    const anchorTd = this.selectedTd ?? this.tableContainer.querySelector('td[data-row-index="1"][data-col-index="1"]') as HTMLTableCellElement | null;

    let left = this.tableContainer.scrollLeft + 20;
    let top  = this.tableContainer.scrollTop  + 20;

    if (anchorTd) {
      const tdRect = anchorTd.getBoundingClientRect();
      left = tdRect.left - containerRect.left + this.tableContainer.scrollLeft;
      top  = tdRect.top  - containerRect.top  + this.tableContainer.scrollTop;
    }

    const wrapper = document.createElement('div');
    wrapper.className = 'ss-user-image-wrap';
    wrapper.dataset.ssOverlaySelectable = 'true';
    wrapper.tabIndex = 0;
    wrapper.style.cssText = `position:absolute;left:${left}px;top:${top}px;width:200px;height:150px;z-index:10;border:1px solid transparent;cursor:move;box-sizing:border-box;outline:none;`;

    const img = document.createElement('img');
    img.src = src;
    img.className = 'ss-user-image';
    img.draggable = false;

    const resizeHandle = document.createElement('div');
    resizeHandle.className = 'ss-user-image-resize-handle';
    resizeHandle.title = 'Resize image';

    wrapper.dataset.imageHyperlink = '';
    wrapper.dataset.imageCropLeft = '0';
    wrapper.dataset.imageCropTop = '0';
    wrapper.dataset.imageCropRight = '0';
    wrapper.dataset.imageCropBottom = '0';
    wrapper.dataset.imageShadow = 'false';
    wrapper.dataset.imageTransparency = '0';

    wrapper.appendChild(img);
    wrapper.appendChild(resizeHandle);

    let dragStartX = 0;
    let dragStartY = 0;
    let startLeft = 0;
    let startTop = 0;
    wrapper.addEventListener('pointerdown', (ev) => {
      if ((ev.target as HTMLElement).closest('.ss-user-image-resize-handle')) return;
      ev.preventDefault();
      ev.stopPropagation();
      this.selectUserOverlay(wrapper);
      wrapper.focus();
      wrapper.setPointerCapture(ev.pointerId);
      dragStartX = ev.clientX;
      dragStartY = ev.clientY;
      startLeft = parseFloat(wrapper.style.left) || 0;
      startTop = parseFloat(wrapper.style.top) || 0;
    });
    wrapper.addEventListener('pointermove', (ev) => {
      if (!wrapper.hasPointerCapture(ev.pointerId)) return;
      wrapper.style.left = `${startLeft + ev.clientX - dragStartX}px`;
      wrapper.style.top = `${startTop + ev.clientY - dragStartY}px`;
    });
    wrapper.addEventListener('pointerup', (ev) => {
      if (!wrapper.hasPointerCapture(ev.pointerId)) return;
      wrapper.releasePointerCapture(ev.pointerId);
      const wasDrag = Math.abs(ev.clientX - dragStartX) > 5 || Math.abs(ev.clientY - dragStartY) > 5;
      if (!wasDrag && wrapper.dataset.imageHyperlink) {
        window.open(wrapper.dataset.imageHyperlink, '_blank', 'noopener noreferrer');
      }
    });

    let resizeStartX = 0;
    let resizeStartY = 0;
    let startWidth = 0;
    let startHeight = 0;
    resizeHandle.addEventListener('pointerdown', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      resizeHandle.setPointerCapture(ev.pointerId);
      resizeStartX = ev.clientX;
      resizeStartY = ev.clientY;
      startWidth = parseFloat(wrapper.style.width) || wrapper.offsetWidth;
      startHeight = parseFloat(wrapper.style.height) || wrapper.offsetHeight;
    });
    resizeHandle.addEventListener('pointermove', (ev) => {
      if (!resizeHandle.hasPointerCapture(ev.pointerId)) return;
      const nextWidth = Math.max(40, startWidth + (ev.clientX - resizeStartX));
      const nextHeight = Math.max(40, startHeight + (ev.clientY - resizeStartY));
      wrapper.style.width = `${nextWidth}px`;
      wrapper.style.height = `${nextHeight}px`;
    });
    resizeHandle.addEventListener('pointerup', (ev) => {
      if (resizeHandle.hasPointerCapture(ev.pointerId)) resizeHandle.releasePointerCapture(ev.pointerId);
    });

    wrapper.addEventListener('dblclick', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();

      const current: ImageSettingsValues = {
        left: parseFloat(wrapper.style.left) || 0,
        top: parseFloat(wrapper.style.top) || 0,
        width: parseFloat(wrapper.style.width) || wrapper.offsetWidth,
        height: parseFloat(wrapper.style.height) || wrapper.offsetHeight,
        hyperlink: wrapper.dataset.imageHyperlink ?? '',
        cropLeft: parseFloat(wrapper.dataset.imageCropLeft ?? '0') || 0,
        cropTop: parseFloat(wrapper.dataset.imageCropTop ?? '0') || 0,
        cropRight: parseFloat(wrapper.dataset.imageCropRight ?? '0') || 0,
        cropBottom: parseFloat(wrapper.dataset.imageCropBottom ?? '0') || 0,
        shadow: (wrapper.dataset.imageShadow ?? 'false') === 'true',
        transparency: parseFloat(wrapper.dataset.imageTransparency ?? '0') || 0,
      };

      this.imageSettingsDialog.open({
        app: 'spreadsheet',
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
          wrapper.style.left = `${next.left}px`;
          wrapper.style.top = `${next.top}px`;
          wrapper.style.width = `${Math.max(1, next.width)}px`;
          wrapper.style.height = `${Math.max(1, next.height)}px`;
          wrapper.dataset.imageHyperlink = next.hyperlink;
          wrapper.dataset.imageCropLeft = String(next.cropLeft);
          wrapper.dataset.imageCropTop = String(next.cropTop);
          wrapper.dataset.imageCropRight = String(next.cropRight);
          wrapper.dataset.imageCropBottom = String(next.cropBottom);
          wrapper.dataset.imageShadow = String(next.shadow);
          wrapper.dataset.imageTransparency = String(next.transparency);
          img.style.opacity = String(1 - Math.max(0, Math.min(100, next.transparency)) / 100);
          const hasCrop = next.cropLeft || next.cropTop || next.cropRight || next.cropBottom;
          img.style.clipPath = hasCrop
            ? `inset(${next.cropTop}% ${next.cropRight}% ${next.cropBottom}% ${next.cropLeft}%)`
            : '';
          wrapper.style.boxShadow = next.shadow ? '2px 2px 8px rgba(0,0,0,0.4)' : '';
        },
      });
    });

    this.tableContainer.appendChild(wrapper);
    this.selectUserOverlay(wrapper);

    const sheetName = this.getActiveSheetName();
    if (!this.userImages.has(sheetName)) this.userImages.set(sheetName, []);
    this.userImages.get(sheetName)!.push(wrapper);

    this.undoManager.push({
      undo: () => {
        wrapper.remove();
        const overlays = this.userImages.get(sheetName);
        if (!overlays) return;
        const idx = overlays.indexOf(wrapper);
        if (idx >= 0) overlays.splice(idx, 1);
      },
      redo: () => {
        this.tableContainer.appendChild(wrapper);
        if (!this.userImages.has(sheetName)) this.userImages.set(sheetName, []);
        const overlays = this.userImages.get(sheetName)!;
        if (!overlays.includes(wrapper)) overlays.push(wrapper);
      },
    });
  }

  // ── Shape insertion ───────────────────────────────────────────────────────

  private handleInsertShape(anchorEl: HTMLElement): void {
    if (!this.editMode) return;
    this.shapePicker.toggle(anchorEl, (shapeType) => this.insertShapeOverlay(shapeType));
  }

  private insertShapeOverlay(shapeType: string): void {
    const containerRect = this.tableContainer.getBoundingClientRect();
    const anchorTd = this.selectedTd ?? this.tableContainer.querySelector('td[data-row-index="1"][data-col-index="1"]') as HTMLTableCellElement | null;

    let left = this.tableContainer.scrollLeft + 20;
    let top  = this.tableContainer.scrollTop + 20;

    if (anchorTd) {
      const tdRect = anchorTd.getBoundingClientRect();
      left = tdRect.left - containerRect.left + this.tableContainer.scrollLeft;
      top  = tdRect.top  - containerRect.top  + this.tableContainer.scrollTop;
    }

    const W = 120, H = 80;
    const fillColor = '#4472C4';
    const strokeColor = '#1e3a6e';

    let shapeEl: HTMLElement;

    if (LINE_SHAPE_TYPES.has(shapeType)) {
      const svgNs = 'http://www.w3.org/2000/svg';
      const svg = document.createElementNS(svgNs, 'svg') as unknown as HTMLElement;
      svg.setAttribute('xmlns', svgNs);
      svg.setAttribute('width', String(W));
      svg.setAttribute('height', String(H));
      svg.style.cssText = `position:absolute;left:${left}px;top:${top}px;overflow:visible;z-index:11;cursor:move;outline:none;`;
      svg.tabIndex = 0;
      const line = document.createElementNS(svgNs, 'line');
      line.setAttribute('x1', '0'); line.setAttribute('y1', '0');
      line.setAttribute('x2', String(W)); line.setAttribute('y2', String(H));
      line.setAttribute('stroke', strokeColor); line.setAttribute('stroke-width', '2');
      svg.appendChild(line);
      shapeEl = svg;
    } else {
      const div = document.createElement('div');
      div.style.cssText = `position:absolute;left:${left}px;top:${top}px;width:${W}px;height:${H}px;box-sizing:border-box;z-index:11;cursor:move;outline:none;`;
      div.tabIndex = 0;
      const clipStyle = SHAPE_CLIP_PATHS[shapeType];
      if (clipStyle?.startsWith('border-radius:')) {
        div.style.background = fillColor;
        div.style.border = `2px solid ${strokeColor}`;
        div.style.cssText += ` ${clipStyle};`;
      } else if (clipStyle) {
        div.style.background = fillColor;
        div.style.cssText += ` ${clipStyle};`;
        div.style.outline = `2px solid ${strokeColor}`;
      } else {
        div.style.background = fillColor;
        div.style.border = `2px solid ${strokeColor}`;
      }
      shapeEl = div;
    }
    shapeEl.dataset.ssUserShape = 'true';
    shapeEl.dataset.ssOverlaySelectable = 'true';
    shapeEl.classList.add('ss-user-shape');

    const isLineShape = LINE_SHAPE_TYPES.has(shapeType);
    let resizeHandle: HTMLDivElement | null = null;
    if (!isLineShape) {
      resizeHandle = document.createElement('div');
      resizeHandle.className = 'ss-user-shape-resize-handle';
      resizeHandle.title = 'Resize shape';
      shapeEl.appendChild(resizeHandle);
    }

    // Drag-to-move
    let dragStartX = 0, dragStartY = 0, elStartLeft = 0, elStartTop = 0;
    shapeEl.addEventListener('pointerdown', (ev) => {
      if ((ev.target as HTMLElement).closest('.ss-user-shape-resize-handle')) return;
      const e = ev as PointerEvent;
      e.preventDefault(); e.stopPropagation();
      this.selectUserOverlay(shapeEl);
      shapeEl.focus();
      shapeEl.setPointerCapture(e.pointerId);
      dragStartX = e.clientX; dragStartY = e.clientY;
      elStartLeft = parseFloat(shapeEl.style.left) || 0;
      elStartTop  = parseFloat(shapeEl.style.top)  || 0;
    });
    shapeEl.addEventListener('pointermove', (ev) => {
      const e = ev as PointerEvent;
      if (!shapeEl.hasPointerCapture(e.pointerId)) return;
      shapeEl.style.left = `${elStartLeft + e.clientX - dragStartX}px`;
      shapeEl.style.top  = `${elStartTop  + e.clientY - dragStartY}px`;
    });
    shapeEl.addEventListener('pointerup', (ev) => {
      const e = ev as PointerEvent;
      if (shapeEl.hasPointerCapture(e.pointerId)) shapeEl.releasePointerCapture(e.pointerId);
    });

    if (resizeHandle) {
      let resizeStartX = 0;
      let resizeStartY = 0;
      let startWidth = 0;
      let startHeight = 0;

      resizeHandle.addEventListener('pointerdown', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        resizeHandle?.setPointerCapture(ev.pointerId);
        resizeStartX = ev.clientX;
        resizeStartY = ev.clientY;
        startWidth = parseFloat(shapeEl.style.width) || shapeEl.offsetWidth || 120;
        startHeight = parseFloat(shapeEl.style.height) || shapeEl.offsetHeight || 80;
      });

      resizeHandle.addEventListener('pointermove', (ev) => {
        if (!resizeHandle?.hasPointerCapture(ev.pointerId)) return;
        const nextWidth = Math.max(24, startWidth + (ev.clientX - resizeStartX));
        const nextHeight = Math.max(24, startHeight + (ev.clientY - resizeStartY));
        shapeEl.style.width = `${nextWidth}px`;
        shapeEl.style.height = `${nextHeight}px`;
      });

      resizeHandle.addEventListener('pointerup', (ev) => {
        if (resizeHandle?.hasPointerCapture(ev.pointerId)) {
          resizeHandle.releasePointerCapture(ev.pointerId);
        }
      });
    }

    this.tableContainer.appendChild(shapeEl);
    this.selectUserOverlay(shapeEl);

    const sheetName = this.getActiveSheetName();
    if (!this.userShapes.has(sheetName)) this.userShapes.set(sheetName, []);
    this.userShapes.get(sheetName)!.push(shapeEl);

    this.undoManager.push({
      undo: () => { shapeEl.remove(); const arr = this.userShapes.get(sheetName); arr?.splice(arr.indexOf(shapeEl), 1); },
      redo: () => { this.tableContainer.appendChild(shapeEl); this.userShapes.get(sheetName)?.push(shapeEl); },
    });
  }

  /** Re-append user-inserted images and shapes after a sheet switch. */
  private reapplyUserOverlays(): void {
    this.clearUserOverlaySelection();
    const sheetName = this.getActiveSheetName();
    const images = this.userImages.get(sheetName) ?? [];
    for (const imageWrap of images) this.tableContainer.appendChild(imageWrap);
    const shapes = this.userShapes.get(sheetName) ?? [];
    for (const shape of shapes) this.tableContainer.appendChild(shape);
  }

  private clearUserOverlaySelection(): void {
    if (!this.selectedOverlayEl) return;
    this.selectedOverlayEl.classList.remove('ss-overlay-selected');
    this.selectedOverlayEl = null;
  }

  private selectUserOverlay(el: HTMLElement): void {
    if (this.selectedOverlayEl === el) return;
    this.clearUserOverlaySelection();
    this.selectedOverlayEl = el;
    this.selectedOverlayEl.classList.add('ss-overlay-selected');
  }

  // ── Chart clipboard ──────────────────────────────────────────────────────

  private onKeyDown(e: KeyboardEvent): void {
    // Find (Ctrl+F) and Replace (Ctrl+H) work in any mode
    if (e.ctrlKey || e.metaKey) {
      if (e.key === 'f') {
        e.preventDefault();
        this.handleOpenFindReplace('find');
        return;
      }
      if (e.key === 'h') {
        e.preventDefault();
        this.handleOpenFindReplace('replace');
        return;
      }
      if (e.key === 'S' && e.shiftKey) {
        e.preventDefault();
        this.handleOpenSortDialog();
        return;
      }
    }

    // Delete/Backspace — remove selected chart, image, or shape in edit mode
    if ((e.key === 'Delete' || e.key === 'Backspace') && !e.ctrlKey && !e.metaKey && this.editMode) {
      const activeEl = document.activeElement as HTMLElement | null;
      // Don't interfere with text input
      if (activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.isContentEditable)) return;

      // Selected chart
      const selectedChartId = this.chartOverlay?.getSelectedId();
      if (selectedChartId) {
        e.preventDefault();
        const sheetName = this.getActiveSheetName();
        const charts = this.chartManager.getCharts(sheetName);
        const chart = charts.find((c) => c.id === selectedChartId);
        this.chartManager.removeChart(sheetName, selectedChartId);
        this.renderChartOverlay();
        if (chart) {
          this.undoManager.push({
            undo: () => { this.chartManager.addChart(sheetName, structuredClone(chart) as import('./types').UserChart); this.renderChartOverlay(); },
            redo: () => { this.chartManager.removeChart(sheetName, selectedChartId); this.renderChartOverlay(); },
          });
          this.syncUndoRedoState();
        }
        return;
      }

      // Focused image wrapper
      if (activeEl?.classList.contains('ss-user-image-wrap') && this.tableContainer.contains(activeEl)) {
        e.preventDefault();
        const sheetName = this.getActiveSheetName();
        const overlays = this.userImages.get(sheetName);
        if (overlays) {
          const idx = overlays.indexOf(activeEl);
          if (idx >= 0) {
            overlays.splice(idx, 1);
            activeEl.remove();
            this.undoManager.push({
              undo: () => { this.tableContainer.appendChild(activeEl); if (!this.userImages.has(sheetName)) this.userImages.set(sheetName, []); this.userImages.get(sheetName)!.push(activeEl); },
              redo: () => { const arr = this.userImages.get(sheetName); arr?.splice(arr.indexOf(activeEl), 1); activeEl.remove(); },
            });
            this.syncUndoRedoState();
          }
        }
        return;
      }

      // Focused shape element
      if (activeEl?.dataset.ssUserShape === 'true' && this.tableContainer.contains(activeEl)) {
        e.preventDefault();
        const sheetName = this.getActiveSheetName();
        const overlays = this.userShapes.get(sheetName);
        if (overlays) {
          const idx = overlays.indexOf(activeEl);
          if (idx >= 0) {
            overlays.splice(idx, 1);
            activeEl.remove();
            this.undoManager.push({
              undo: () => { this.tableContainer.appendChild(activeEl); if (!this.userShapes.has(sheetName)) this.userShapes.set(sheetName, []); this.userShapes.get(sheetName)!.push(activeEl); },
              redo: () => { const arr = this.userShapes.get(sheetName); arr?.splice(arr.indexOf(activeEl), 1); activeEl.remove(); },
            });
            this.syncUndoRedoState();
          }
        }
        return;
      }
    }

    if (!(e.ctrlKey || e.metaKey)) return;

    // Chart clipboard actions require edit mode
    if (!this.editMode) return;

    if (e.key === 'c') {
      this.copySelectedChart();
    } else if (e.key === 'v') {
      if (this.pasteChart()) {
        e.preventDefault();
      }
    }
  }

  /** Copies the currently selected chart (if any) to the shared clipboard. */
  private copySelectedChart(): void {
    const selectedId = this.chartOverlay?.getSelectedId();
    if (!selectedId) return;

    const sheetName = this.getActiveSheetName();
    const charts = this.chartManager.getCharts(sheetName);
    const chart = charts.find((c) => c.id === selectedId);
    if (chart) {
      ClipboardManager.getInstance().copySpreadsheetCharts([chart]);
    }
  }

  /**
   * Pastes chart(s) from the shared clipboard into the active sheet.
   * Returns true when a paste was performed.
   */
  private pasteChart(): boolean {
    const clip = ClipboardManager.getInstance().paste();
    if (!clip || clip.kind !== 'spreadsheet-charts') return false;

    const { charts } = clip;
    if (charts.length === 0) return false;

    const sheetName = this.getActiveSheetName();
    const OFFSET = 20; // px offset so the paste isn't stacked directly on top

    const addedIds: string[] = [];
    const pastedCharts: import('./types').UserChart[] = charts.map((chart) => ({
      ...(structuredClone(chart) as import('./types').UserChart),
      id: `chart-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      left: (chart as import('./types').UserChart).left + OFFSET,
      top: (chart as import('./types').UserChart).top + OFFSET,
    }));

    for (const pasted of pastedCharts) {
      this.chartManager.addChart(sheetName, pasted);
      addedIds.push(pasted.id);
    }

    this.renderChartOverlay();

    this.undoManager.push({
      undo: () => {
        for (const id of addedIds) {
          this.chartManager.removeChart(sheetName, id);
        }
        this.renderChartOverlay();
      },
      redo: () => {
        for (const pasted of pastedCharts) {
          this.chartManager.addChart(sheetName, structuredClone(pasted) as import('./types').UserChart);
        }
        this.renderChartOverlay();
      },
    });

    return true;
  }
}
