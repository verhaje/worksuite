// WorkbookManager.ts - Central workbook state and background sheet loading
//
// Manages the in-memory state of an opened workbook:
// - CellStores per sheet
// - Shared DependencyGraph
// - RecalcEngine
// - Background loading of non-active sheets
//
// Designed to be created once per file open and passed to renderer/editor.

import type JSZip from 'jszip';
import { CellReference } from '../core/CellReference';
import { XmlParser } from '../core/XmlParser';
import { SheetParser } from '../workbook/SheetParser';
import { CellStore } from './CellStore';
import type { CellData } from './CellStore';
import { NamedRangeManager } from './NamedRangeManager';
import { NoteStore } from './NoteStore';
import { FormulaShifter } from '../renderer/FormulaShifter';
import { DependencyGraph } from './DependencyGraph';
import { RecalcEngine } from './RecalcEngine';
import { CellEvaluator } from '../renderer/CellEvaluator';
import type { SheetInfo, SheetModel, IFormulaEngine, SheetCacheEntry, StyleResult, SharedStringItem, RichTextRun } from '../types';
import type { XlsParseResult } from '../xls/XlsParser';

export interface WorkbookManagerOptions {
  zip: JSZip;
  sheets: SheetInfo[];
  sharedStrings: string[];
  /** Rich-text metadata for shared-string entries (index-aligned). */
  sharedStringItems?: SharedStringItem[];
  formulaEngine: IFormulaEngine;
}

/**
 * Sheet load status for tracking background loading.
 */
export type SheetLoadStatus = 'pending' | 'loading' | 'loaded' | 'error';

/**
 * WorkbookManager is the central coordinator for in-memory workbook state.
 */
export class WorkbookManager {
  readonly zip: JSZip;
  readonly sheets: SheetInfo[];
  readonly sharedStrings: string[];
  /** Rich-text metadata for each shared-string entry (index-aligned). */
  readonly sharedStringItems: SharedStringItem[];
  readonly formulaEngine: IFormulaEngine;

  /** CellStores per sheet, keyed by sheet name */
  readonly cellStores: Map<string, CellStore> = new Map();

  /** Sheet models (merge info, shared formulas) per sheet */
  readonly sheetModels: Map<string, SheetModel> = new Map();

  /** The shared dependency graph */
  readonly graph: DependencyGraph = new DependencyGraph();

  /** The recalculation engine */
  readonly recalcEngine: RecalcEngine;

  /** Named range manager for this workbook. */
  readonly namedRanges: NamedRangeManager = new NamedRangeManager();

  /** Cell notes (annotations) per sheet, keyed by sheet name. Created lazily. */
  readonly noteStores: Map<string, NoteStore> = new Map();

  /** Get (or create) the NoteStore for a given sheet. */
  getNoteStore(sheetName: string): NoteStore {
    let store = this.noteStores.get(sheetName);
    if (!store) {
      store = new NoteStore();
      this.noteStores.set(sheetName, store);
    }
    return store;
  }

  /** Sheet loading status */
  private loadStatus: Map<string, SheetLoadStatus> = new Map();

  /** Callbacks for when a sheet finishes loading */
  private loadCallbacks: Map<string, Array<(store: CellStore) => void>> = new Map();

  /** Active sheet name */
  private _activeSheet: string = '';

  /** sheetCache for CellEvaluator compatibility */
  readonly sheetCache: Map<string, any> = new Map();

  /** DOM update callback, set by the editor */
  onCellUpdated?: (sheetName: string, row: number, col: number, value: any) => void;

  /** Whether the dependency graph has been built for all loaded sheets */
  private _graphReady = false;
  /** Promise for deferred graph build (resolves when complete) */
  private _graphBuildPromise: Promise<void> | null = null;

  /** Guard: whether loadRemainingSheets is currently running */
  private _loadingRemaining = false;

  /** Promise that resolves when loadRemainingSheets finishes */
  private _loadRemainingPromise: Promise<void> | null = null;

  constructor(options: WorkbookManagerOptions) {
    this.zip = options.zip;
    this.sheets = options.sheets;
    this.sharedStrings = options.sharedStrings;
    this.sharedStringItems = options.sharedStringItems ?? options.sharedStrings.map((s) => ({ text: s }));
    this.formulaEngine = options.formulaEngine;

    this.recalcEngine = new RecalcEngine({
      cellStores: this.cellStores,
      graph: this.graph,
      formulaEngine: this.formulaEngine,
      sharedStrings: this.sharedStrings,
      onCellUpdated: (sheet, row, col, value) => {
        this.onCellUpdated?.(sheet, row, col, value);
      },
    });

    // Initialize load status
    for (const sheet of this.sheets) {
      this.loadStatus.set(sheet.name, 'pending');
    }
  }

  get activeSheet(): string { return this._activeSheet; }

  /**
   * Load a single sheet's data into the CellStore.
   * This is the core loading method — it reads the XML and populates the store.
   */
  async loadSheet(sheet: SheetInfo, options?: { evictDocCache?: boolean }): Promise<CellStore> {
    if (!sheet.target) throw new Error(`Sheet "${sheet.name}" has no target path`);
    const evictDocCache = options?.evictDocCache ?? true;

    // Return existing if already loaded
    const existing = this.cellStores.get(sheet.name);
    if (existing && this.loadStatus.get(sheet.name) === 'loaded') return existing;

    this.loadStatus.set(sheet.name, 'loading');

    try {
      const sheetDoc = await XmlParser.readZipXml(this.zip, sheet.target);
      const sheetModel = SheetParser.buildSheetModel(sheetDoc);
      const sheetData = sheetDoc.getElementsByTagName('sheetData')[0];

      this.sheetModels.set(sheet.name, sheetModel);

      const store = new CellStore(sheet.name);
      this.cellStores.set(sheet.name, store);

      if (sheetData) {
        const rows = sheetData.getElementsByTagName('row');
        let maxRow = 0;

        for (let ri = 0; ri < rows.length; ri++) {
          const row = rows[ri];
          const rowIndex = parseInt(row.getAttribute('r') || '0', 10);
          const actualRow = Number.isNaN(rowIndex) || rowIndex === 0 ? maxRow + 1 : rowIndex;
          maxRow = Math.max(maxRow, actualRow);

          const cells = row.getElementsByTagName('c');
          for (let ci = 0; ci < cells.length; ci++) {
            const cellEl = cells[ci];
            const ref = cellEl.getAttribute('r') || '';
            const parsed = CellReference.parse(ref);
            if (parsed.col === 0) continue;

            // Extract formula
            const cellRef = CellReference.toA1(actualRow, parsed.col);
            const formulaText = CellEvaluator.getCellFormula(cellEl, cellRef, sheetModel);

            // Extract value (plain text)
            const value = SheetParser.extractCellValue(cellEl, this.sharedStrings);

            // Get style index (convert to number to save ~20 bytes/cell vs string)
            const sAttr = cellEl.getAttribute('s');
            const styleIndex = sAttr != null ? parseInt(sAttr, 10) : undefined;

            // Determine type from cell element
            const cellType = cellEl.getAttribute('t');
            let dataType: 'string' | 'number' | 'boolean' | undefined;
            if (cellType === 's' || cellType === 'inlineStr') dataType = 'string';
            else if (cellType === 'b') dataType = 'boolean';

            // Extract rich text runs (if any)
            let richText: RichTextRun[] | undefined;
            if (cellType === 's') {
              // Shared string — look up run data from the preloaded items table
              const vEl = cellEl.getElementsByTagName('v')[0];
              const idx = vEl ? parseInt(vEl.textContent || '', 10) : -1;
              if (!Number.isNaN(idx) && idx >= 0) {
                const item = this.sharedStringItems[idx];
                if (item?.runs) richText = item.runs;
              }
            } else if (cellType === 'inlineStr') {
              // Inline string — extract runs from <is><r> children
              richText = WorkbookManager.extractInlineRuns(cellEl);
            }

            store.load(actualRow, parsed.col, value, formulaText, {
              styleIndex,
              type: dataType,
              richText,
            });
          }
        }

        // Store lightweight sheetCache entry (cellMap and sheetDoc are NOT retained
        // — the CellStore already has all extracted data, and SheetRenderer builds
        // its own local cache for CellEvaluator during rendering).
        this.sheetCache.set(sheet.name, {
          maxRow: store.maxRow,
          maxCol: store.maxCol,
          sheetModel,
        });
      }

      this.loadStatus.set(sheet.name, 'loaded');

      // Release the parsed XML Document now that all cell data is in CellStore.
      // The raw text remains in XmlParser.textCache for cheap re-parses if needed.
      // For immediate post-load rendering, callers can defer this eviction so
      // SheetRenderer reuses the same parsed Document instead of reparsing.
      if (evictDocCache) XmlParser.evictDocCache(sheet.target);

      // Compact numeric cells into typed arrays to reduce per-cell overhead
      // on dense sheets.  Must happen after all cells are loaded (including
      // number-format resolution) and after evictDocCache so XML memory is
      // already freed before the typed arrays are allocated.
      store.compact();

      // Dependency graph building is deferred — it will be built in
      // the background after the initial render for much faster startup.
      // See loadActiveSheet() → _buildGraphDeferred().

      // Notify any waiting callbacks
      const callbacks = this.loadCallbacks.get(sheet.name);
      if (callbacks) {
        callbacks.forEach((cb) => cb(store));
        this.loadCallbacks.delete(sheet.name);
      }

      return store;
    } catch (err) {
      this.loadStatus.set(sheet.name, 'error');
      throw err;
    }
  }

  /**
   * Load the active (first-displayed) sheet and start background loading of others.
   * Background loading and graph building are deferred until after the caller
   * has had a chance to render (the returned promise resolves immediately after
   * the active sheet is loaded — background work starts via setTimeout so it
   * does not compete with the initial render).
   */
  async loadActiveSheet(sheet: SheetInfo): Promise<CellStore> {
    this._activeSheet = sheet.name;
    const store = await this.loadSheet(sheet, { evictDocCache: false });

    // Schedule background loading AFTER the current microtask queue drains,
    // so the renderer can paint the active sheet first.
    // The dependency graph build is chained AFTER all sheets finish loading
    // to avoid partially-built graphs and wasted work.
    setTimeout(() => {
      this._loadRemainingPromise = this.loadRemainingSheets(sheet.name).then(() => {
        this._scheduleDeferredGraphBuild();
      });
    }, 50);

    return store;
  }

  /**
   * Set the active sheet (when user clicks a tab).
   */
  setActiveSheet(sheetName: string): void {
    this._activeSheet = sheetName;
  }

  /**
   * Ensure a sheet has an in-memory store and cache entry.
   * Used for locally-created sheets with no XML target.
   */
  ensureSheetStore(sheetName: string): CellStore {
    const existing = this.cellStores.get(sheetName);
    if (existing) return existing;

    const store = new CellStore(sheetName);
    this.cellStores.set(sheetName, store);
    this.sheetModels.set(sheetName, {
      mergedRanges: [],
      anchorMap: new Map(),
      coveredMap: new Map(),
      sharedFormulas: new Map(),
      sharedCells: new Map(),
    });
    this.sheetCache.set(sheetName, {
      maxRow: 0,
      maxCol: 0,
      sheetModel: this.sheetModels.get(sheetName),
    });
    this.loadStatus.set(sheetName, 'loaded');
    return store;
  }

  /**
   * Remove a sheet from in-memory workbook state.
   */
  removeSheet(sheetName: string): void {
    const index = this.sheets.findIndex((s) => s.name === sheetName);
    if (index >= 0) this.sheets.splice(index, 1);

    this.cellStores.delete(sheetName);
    this.sheetModels.delete(sheetName);
    this.sheetCache.delete(sheetName);
    this.loadStatus.delete(sheetName);
    this.loadCallbacks.delete(sheetName);

    if (this._activeSheet === sheetName) {
      this._activeSheet = this.sheets[0]?.name || '';
    }

    // Only rebuild the graph if it was previously ready.
    // If the initial background load is still running, the graph will be
    // built once it completes — scheduling another build here would cause
    // contention and redundant work.
    if (this._graphReady) {
      this._graphReady = false;
      this._graphBuildPromise = null;
      this._scheduleDeferredGraphBuild();
    }
  }

  /**
   * Rename a sheet in workbook metadata and in-memory stores.
   */
  renameSheet(oldName: string, newName: string): void {
    const trimmed = newName.trim();
    if (!trimmed || oldName === trimmed) return;
    if (this.sheets.some((s) => s.name === trimmed)) {
      throw new Error(`A sheet named "${trimmed}" already exists.`);
    }

    const sheet = this.sheets.find((s) => s.name === oldName);
    if (!sheet) return;
    sheet.name = trimmed;

    if (this.cellStores.has(oldName)) {
      const store = this.cellStores.get(oldName)!;
      this.cellStores.delete(oldName);
      this.cellStores.set(trimmed, store);
    }

    if (this.sheetModels.has(oldName)) {
      const model = this.sheetModels.get(oldName)!;
      this.sheetModels.delete(oldName);
      this.sheetModels.set(trimmed, model);
    }

    if (this.sheetCache.has(oldName)) {
      const cache = this.sheetCache.get(oldName);
      this.sheetCache.delete(oldName);
      this.sheetCache.set(trimmed, cache);
    }

    if (this.loadStatus.has(oldName)) {
      const status = this.loadStatus.get(oldName)!;
      this.loadStatus.delete(oldName);
      this.loadStatus.set(trimmed, status);
    }

    if (this.loadCallbacks.has(oldName)) {
      const callbacks = this.loadCallbacks.get(oldName)!;
      this.loadCallbacks.delete(oldName);
      this.loadCallbacks.set(trimmed, callbacks);
    }

    if (this._activeSheet === oldName) {
      this._activeSheet = trimmed;
    }

    // Only rebuild the graph if it was previously ready.
    if (this._graphReady) {
      this._graphReady = false;
      this._graphBuildPromise = null;
      this._scheduleDeferredGraphBuild();
    }
  }

  /**
   * Load remaining sheets in the background.
   * Guarded so only one invocation runs at a time — subsequent calls
   * return the existing promise if one is in flight.
   */
  private async loadRemainingSheets(excludeSheet: string): Promise<void> {
    if (this._loadingRemaining) {
      // Already running — wait for the existing run to finish
      if (this._loadRemainingPromise) return this._loadRemainingPromise;
      return;
    }
    this._loadingRemaining = true;

    try {
      for (const sheet of this.sheets) {
        if (sheet.name === excludeSheet) continue;
        if (this.loadStatus.get(sheet.name) !== 'pending') continue;

        try {
          await this.loadSheet(sheet);
        } catch (err) {
          console.warn(`Background loading of sheet "${sheet.name}" failed:`, err);
        }

        // Yield to event loop between sheets so the UI stays responsive.
        // Use a slightly longer delay (25ms) to give the renderer enough
        // breathing room instead of flooding the task queue with
        // back-to-back setTimeout(0) tasks.
        await new Promise<void>((resolve) => setTimeout(resolve, 25));
      }
    } finally {
      this._loadingRemaining = false;
    }
  }

  /**
   * Schedule the deferred dependency graph build.
   * Called after all sheets have finished loading so the graph is built once,
   * not incrementally while sheets are still being decompressed.
   */
  private _scheduleDeferredGraphBuild(): void {
    if (this._graphBuildPromise) return; // already scheduled
    this._graphBuildPromise = new Promise<void>((resolve) => {
      // Use requestIdleCallback when available so graph building only runs
      // when the browser is idle; fall back to setTimeout(…, 100) to give
      // the renderer plenty of time to finish.
      const schedule = typeof requestIdleCallback === 'function'
        ? (fn: () => void) => requestIdleCallback(fn, { timeout: 2000 })
        : (fn: () => void) => setTimeout(fn, 100);

      schedule(async () => {
        try {
          await this._buildGraphDeferred();
        } catch (err) {
          console.warn('Deferred graph build failed:', err);
        }
        resolve();
      });
    });
  }

  /**
   * Build the dependency graph for all loaded sheets, yielding between sheets
   * to avoid blocking the UI.
   */
  private async _buildGraphDeferred(): Promise<void> {
    this.graph.clear();
    for (const [sheetName] of this.cellStores) {
      await this.recalcEngine.buildSheetGraphDeferred(sheetName);
    }
    this._graphReady = true;
  }

  /**
   * Ensure the dependency graph is built (blocks until complete).
   * Called by operations that need the graph (e.g. cell edits).
   */
  async ensureGraphReady(): Promise<void> {
    if (this._graphReady) return;
    if (this._graphBuildPromise) {
      await this._graphBuildPromise;
      return;
    }
    // No build scheduled yet — build synchronously
    this.recalcEngine.buildFullGraph();
    this._graphReady = true;
  }

  // ---- Rich text helpers ----

  /**
   * Extract rich-text runs from an inline-string cell element (`<is><r>…`).
   * Returns `undefined` when there are no `<r>` children (plain string).
   */
  private static extractInlineRuns(cellEl: Element): RichTextRun[] | undefined {
    const isEl = cellEl.getElementsByTagName('is')[0];
    if (!isEl) return undefined;
    const rNodes = Array.from(isEl.getElementsByTagName('r'));
    if (rNodes.length === 0) return undefined;

    return rNodes.map((r): RichTextRun => {
      const textNode = r.getElementsByTagName('t')[0];
      const text = textNode?.textContent || '';
      const rPr = r.getElementsByTagName('rPr')[0];
      if (!rPr) return { text };

      const run: RichTextRun = { text };

      const bEl = rPr.getElementsByTagName('b')[0];
      if (bEl) run.bold = bEl.getAttribute('val') !== '0';

      const iEl = rPr.getElementsByTagName('i')[0];
      if (iEl) run.italic = iEl.getAttribute('val') !== '0';

      const uEl = rPr.getElementsByTagName('u')[0];
      if (uEl) run.underline = uEl.getAttribute('val') !== 'none';

      const strikeEl = rPr.getElementsByTagName('strike')[0];
      if (strikeEl) run.strike = strikeEl.getAttribute('val') !== '0';

      const szEl = rPr.getElementsByTagName('sz')[0];
      if (szEl) {
        const halfPts = parseFloat(szEl.getAttribute('val') || '0');
        if (halfPts > 0) run.fontSize = halfPts / 2;
      }

      const fontEl = rPr.getElementsByTagName('rFont')[0];
      if (fontEl) {
        const name = fontEl.getAttribute('val');
        if (name) run.fontName = name;
      }

      const colorEl = rPr.getElementsByTagName('color')[0];
      if (colorEl) {
        const rgb = colorEl.getAttribute('rgb');
        if (rgb) run.color = rgb;
      }

      return run;
    });
  }

  // ---- Structural operations: insert / delete rows & columns ----

  /**
   * Insert a blank row at `atRow` (1-based) in `sheetName`.
   * Cells at rows >= atRow shift down; formula refs are updated.
   */
  insertRow(sheetName: string, atRow: number): void {
    const store = this.cellStores.get(sheetName);
    if (!store) return;
    store.shiftRows(atRow, 1);
    store.rewriteFormulas((f) => FormulaShifter.shiftFormulaRowInsert(f, atRow));
    this._invalidateGraph();
  }

  /**
   * Delete the row at `atRow` (1-based) in `sheetName`.
   * Returns a snapshot of the deleted cells (needed for undo).
   */
  deleteRow(sheetName: string, atRow: number): Map<number, CellData> {
    const store = this.cellStores.get(sheetName);
    if (!store) return new Map();
    const snapshot = store.snapshotRow(atRow);
    store.shiftRows(atRow, -1);
    store.rewriteFormulas((f) => FormulaShifter.shiftFormulaRowDelete(f, atRow));
    this._invalidateGraph();
    return snapshot;
  }

  /**
   * Insert a blank column at `atCol` (1-based) in `sheetName`.
   */
  insertCol(sheetName: string, atCol: number): void {
    const store = this.cellStores.get(sheetName);
    if (!store) return;
    store.shiftCols(atCol, 1);
    store.rewriteFormulas((f) => FormulaShifter.shiftFormulaColInsert(f, atCol));
    this._invalidateGraph();
  }

  /**
   * Delete the column at `atCol` (1-based) in `sheetName`.
   * Returns a snapshot of the deleted cells (needed for undo).
   */
  deleteCol(sheetName: string, atCol: number): Map<number, CellData> {
    const store = this.cellStores.get(sheetName);
    if (!store) return new Map();
    const snapshot = store.snapshotCol(atCol);
    store.shiftCols(atCol, -1);
    store.rewriteFormulas((f) => FormulaShifter.shiftFormulaColDelete(f, atCol));
    this._invalidateGraph();
    return snapshot;
  }

  /** Invalidate the dependency graph so it is rebuilt on next use. */
  private _invalidateGraph(): void {
    this._graphReady = false;
    this._graphBuildPromise = null;
    this._scheduleDeferredGraphBuild();
  }

  /**
   * Check if a sheet is loaded.
   */
  isSheetLoaded(sheetName: string): boolean {
    return this.loadStatus.get(sheetName) === 'loaded';
  }

  /**
   * Get the load status of a sheet.
   */
  getSheetStatus(sheetName: string): SheetLoadStatus {
    return this.loadStatus.get(sheetName) || 'pending';
  }

  /**
   * Wait for a sheet to be loaded.
   */
  async waitForSheet(sheetName: string): Promise<CellStore> {
    const existing = this.cellStores.get(sheetName);
    if (existing && this.loadStatus.get(sheetName) === 'loaded') return existing;

    return new Promise<CellStore>((resolve) => {
      if (!this.loadCallbacks.has(sheetName)) this.loadCallbacks.set(sheetName, []);
      this.loadCallbacks.get(sheetName)!.push(resolve);
    });
  }

  /**
   * Get a CellStore, loading the sheet if necessary.
   */
  async getOrLoadStore(sheetName: string): Promise<CellStore | undefined> {
    const existing = this.cellStores.get(sheetName);
    if (existing) return existing;

    const sheet = this.sheets.find((s) => s.name === sheetName);
    if (!sheet) return undefined;

    return this.loadSheet(sheet);
  }

  /**
   * Resolve a cell reference to its value from the in-memory stores.
   * Used as a fast resolveCell callback for formula evaluation.
   */
  resolveCellValue(ref: string, defaultSheet?: string): any {
    let targetSheet = defaultSheet || this._activeSheet;
    let a1 = ref;

    if (ref.includes('!')) {
      const parts = ref.split('!');
      targetSheet = parts.slice(0, -1).join('!').replace(/^'+|'+$/g, '');
      a1 = parts[parts.length - 1];
    }

    const store = this.cellStores.get(targetSheet);
    if (!store) return '';

    const parsed = CellReference.parse(a1);
    if (!parsed.row || !parsed.col) return '';

    return store.getValue(parsed.row, parsed.col);
  }

  /**
   * Create a WorkbookManager pre-populated from parsed XLS data.
   *
   * This avoids the ZIP/XML loading path entirely — cell values, shared
   * strings, and style metadata are injected directly from the binary
   * parser into CellStores, making the rest of the application
   * format-agnostic after this point.
   */
  static loadFromXls(
    xlsResult: XlsParseResult,
    formulaEngine: IFormulaEngine,
    dummyZip: any,
  ): { manager: WorkbookManager; sheets: SheetInfo[]; styles: StyleResult } {
    const sheetInfos: SheetInfo[] = xlsResult.sheets.map((s, i) => ({
      name: s.name,
      relId: `xls-${i}`,
      target: null,  // no ZIP path
    }));

    const manager = new WorkbookManager({
      zip: dummyZip,
      sheets: sheetInfos,
      sharedStrings: xlsResult.sharedStrings,
      formulaEngine,
    });

    for (const xlsSheet of xlsResult.sheets) {
      const store = new CellStore(xlsSheet.name);

      for (const cell of xlsSheet.cells) {
        let dataType: 'string' | 'number' | 'boolean' | undefined;
        if (typeof cell.value === 'string') dataType = 'string';
        else if (typeof cell.value === 'boolean') dataType = 'boolean';
        else if (typeof cell.value === 'number') dataType = 'number';

        store.load(cell.row, cell.col, cell.value, cell.formula, {
          styleIndex: cell.xfIndex,
          type: dataType,
        });
      }

      manager.cellStores.set(xlsSheet.name, store);

      // Build SheetModel from XLS merged ranges
      const mergedRanges = xlsSheet.mergedRanges.map((mr) => ({
        start: { row: mr.startRow, col: mr.startCol },
        end: { row: mr.endRow, col: mr.endCol },
      }));

      const anchorMap = new Map<string, { rowSpan: number; colSpan: number }>();
      const coveredMap = new Map<string, string>();
      for (const mr of mergedRanges) {
        const anchorKey = `${mr.start.row}-${mr.start.col}`;
        anchorMap.set(anchorKey, {
          rowSpan: mr.end.row - mr.start.row + 1,
          colSpan: mr.end.col - mr.start.col + 1,
        });
        for (let r = mr.start.row; r <= mr.end.row; r++) {
          for (let c = mr.start.col; c <= mr.end.col; c++) {
            if (r === mr.start.row && c === mr.start.col) continue;
            coveredMap.set(`${r}-${c}`, anchorKey);
          }
        }
      }

      const sheetModel: SheetModel = {
        mergedRanges,
        anchorMap,
        coveredMap,
        sharedFormulas: new Map(),
        sharedCells: new Map(),
      };
      manager.sheetModels.set(xlsSheet.name, sheetModel);

      manager.sheetCache.set(xlsSheet.name, {
        maxRow: store.maxRow,
        maxCol: store.maxCol,
        sheetModel,
      });

      manager.loadStatus.set(xlsSheet.name, 'loaded');
    }

    return { manager, sheets: sheetInfos, styles: xlsResult.styles };
  }
}
