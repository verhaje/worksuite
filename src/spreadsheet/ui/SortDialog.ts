// SortDialog.ts — Modal Sort dialog for the spreadsheet.
// Allows users to configure up to 3 sort levels and apply them to the active sheet.

import { SortEngine, SortLevel, SortRange, SortSnapshot } from '../data/SortEngine';
import { CellReference } from '../core/CellReference';
import type { CellStore } from '../data/CellStore';

export interface SortCallbacks {
  /** Returns the CellStore for the active sheet. */
  getStore: () => CellStore | null;
  /** Returns the active sheet name (for the undo record). */
  getSheetName: () => string;
  /** Selected cell range, or null if nothing meaningful is selected (→ full sheet). */
  getSelectionRange: () => { startRow: number; endRow: number; startCol: number; endCol: number } | null;
  /** Called after the sort has been committed so the caller can re-render and record undo. */
  onSorted: (sheetName: string, range: SortRange, snapshot: SortSnapshot) => void;
}

// ─── Shared button styles ────────────────────────────────────────────────────
const BTN = 'padding:5px 12px;border:1px solid #d0d0d0;border-radius:4px;cursor:pointer;background:#fff;font-size:13px;color:#333;';
const BTN_PRIMARY = 'padding:5px 12px;border:1px solid #1a73e8;border-radius:4px;cursor:pointer;background:#1a73e8;font-size:13px;color:#fff;';
const BTN_SMALL = 'padding:2px 8px;border:1px solid #d0d0d0;border-radius:3px;cursor:pointer;background:#fff;font-size:12px;color:#555;';

const MAX_LEVELS = 3;

interface LevelRow {
  el: HTMLElement;
  colSelect: HTMLSelectElement;
  orderSelect: HTMLSelectElement;
}

/**
 * Modal Sort dialog.
 *
 * Usage:
 *   const dlg = new SortDialog();
 *   dlg.open(callbacks);
 */
export class SortDialog {
  private overlay: HTMLElement | null = null;
  private levelRows: LevelRow[] = [];
  private columnOptions: { value: string; label: string }[] = [];
  private callbacks: SortCallbacks | null = null;

  // ─── Public API ──────────────────────────────────────────────────────────

  open(callbacks: SortCallbacks): void {
    if (this.overlay) {
      (this.overlay.querySelector('.sd-dialog') as HTMLElement | null)?.focus();
      return;
    }
    this.callbacks = callbacks;
    this.levelRows = [];

    const store = callbacks.getStore();
    if (!store) return;

    // Build column list from store extent
    this.columnOptions = SortDialog.buildColumnOptions(store);

    this.overlay = this.buildDOM(store);
    document.body.appendChild(this.overlay);
    (this.overlay.querySelector('.sd-dialog') as HTMLElement | null)?.focus();
  }

  close(): void {
    this.overlay?.remove();
    this.overlay = null;
    this.levelRows = [];
    this.callbacks = null;
  }

  isOpen(): boolean { return this.overlay !== null; }

  // ─── Static helpers (also used by tests) ────────────────────────────────

  static buildColumnOptions(store: CellStore): { value: string; label: string }[] {
    const maxCol = store.maxCol;
    if (maxCol < 1) return [];
    const opts: { value: string; label: string }[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const header = store.get(1, c);
      const headerText = header && header.value !== null && header.value !== undefined && header.value !== ''
        ? String(header.value)
        : null;
      const colName = CellReference.columnIndexToName(c);
      opts.push({
        value: String(c),
        label: headerText ? `${colName} — ${headerText}` : colName,
      });
    }
    return opts;
  }

  /** Derive sort range from a selection (or full sheet fallback). */
  static deriveSortRange(
    store: CellStore,
    selection: { startRow: number; endRow: number; startCol: number; endCol: number } | null,
    hasHeader: boolean,
  ): SortRange {
    let startRow: number;
    let endRow: number;
    let startCol: number;
    let endCol: number;

    const isMultiCell = selection &&
      (selection.startRow !== selection.endRow || selection.startCol !== selection.endCol);

    if (isMultiCell) {
      startRow = selection.startRow;
      endRow = selection.endRow;
      startCol = selection.startCol;
      endCol = selection.endCol;
    } else {
      // Fall back to full sheet
      startRow = 1;
      endRow = store.maxRow;
      startCol = 1;
      endCol = store.maxCol;
    }

    return {
      firstRow: hasHeader ? startRow + 1 : startRow,
      lastRow: endRow,
      firstCol: startCol,
      lastCol: endCol,
    };
  }

  // ─── DOM builder ─────────────────────────────────────────────────────────

  private buildDOM(store: CellStore): HTMLElement {
    const overlay = document.createElement('div');
    overlay.style.cssText = `
      position:fixed;inset:0;background:rgba(0,0,0,.45);
      display:flex;align-items:center;justify-content:center;
      z-index:9999;font-family:system-ui,sans-serif;
    `;

    const dialog = document.createElement('div');
    dialog.className = 'sd-dialog';
    dialog.tabIndex = -1;
    dialog.style.cssText = `
      background:#fff;border-radius:8px;box-shadow:0 8px 32px rgba(0,0,0,.25);
      width:480px;max-width:95vw;max-height:90vh;
      display:flex;flex-direction:column;overflow:hidden;outline:none;
    `;

    // ── Header ──────────────────────────────────────────────────────────
    const header = document.createElement('div');
    header.style.cssText = `display:flex;align-items:center;justify-content:space-between;
      padding:14px 18px;border-bottom:1px solid #e0e0e0;flex-shrink:0`;
    header.innerHTML = `<strong style="font-size:15px">Sort</strong>`;

    const closeBtn = document.createElement('button');
    closeBtn.title = 'Close';
    closeBtn.style.cssText = 'background:none;border:none;font-size:20px;cursor:pointer;color:#555;padding:2px 6px;line-height:1';
    closeBtn.textContent = '×';
    closeBtn.addEventListener('click', () => this.close());
    header.appendChild(closeBtn);

    // ── Body ────────────────────────────────────────────────────────────
    const body = document.createElement('div');
    body.style.cssText = 'flex:1;overflow:auto;padding:16px 18px;display:flex;flex-direction:column;gap:12px;';

    // Header checkbox
    const headerRow = document.createElement('label');
    headerRow.style.cssText = 'display:flex;align-items:center;gap:8px;font-size:13px;cursor:pointer;user-select:none;';
    const headerCheck = document.createElement('input');
    headerCheck.type = 'checkbox';
    headerCheck.className = 'sd-has-header';
    headerCheck.checked = this.guessHasHeader(store);
    headerRow.appendChild(headerCheck);
    headerRow.appendChild(document.createTextNode('My data has headers'));
    body.appendChild(headerRow);

    // Level column header row
    const colHeader = document.createElement('div');
    colHeader.style.cssText = `display:grid;grid-template-columns:1fr 140px 28px;gap:6px;
      font-size:11px;font-weight:600;color:#888;text-transform:uppercase;letter-spacing:.5px;
      padding:0 2px;`;
    colHeader.innerHTML = `<span>Sort by column</span><span>Order</span><span></span>`;
    body.appendChild(colHeader);

    // Level container
    const levelsContainer = document.createElement('div');
    levelsContainer.className = 'sd-levels';
    levelsContainer.style.cssText = 'display:flex;flex-direction:column;gap:6px;';
    body.appendChild(levelsContainer);

    // Add the first level
    this.addLevel(levelsContainer);

    // "Add level" button
    const addBtn = document.createElement('button');
    addBtn.textContent = '+ Add Level';
    addBtn.style.cssText = BTN_SMALL + 'align-self:flex-start;margin-top:2px;';
    addBtn.addEventListener('click', () => {
      if (this.levelRows.length < MAX_LEVELS) {
        this.addLevel(levelsContainer);
        this.refreshAddBtn(addBtn);
      }
    });
    body.appendChild(addBtn);

    // ── Footer ──────────────────────────────────────────────────────────
    const footer = document.createElement('div');
    footer.style.cssText = `display:flex;justify-content:flex-end;gap:8px;
      padding:12px 18px;border-top:1px solid #e0e0e0;flex-shrink:0;`;

    const cancelBtn = document.createElement('button');
    cancelBtn.textContent = 'Cancel';
    cancelBtn.style.cssText = BTN;
    cancelBtn.addEventListener('click', () => this.close());

    const sortBtn = document.createElement('button');
    sortBtn.textContent = 'Sort';
    sortBtn.style.cssText = BTN_PRIMARY;
    sortBtn.addEventListener('click', () => this.applySort(headerCheck.checked));

    footer.appendChild(cancelBtn);
    footer.appendChild(sortBtn);

    dialog.appendChild(header);
    dialog.appendChild(body);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);

    // Close on overlay backdrop click
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) this.close();
    });

    // Close on Escape
    dialog.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); this.applySort(headerCheck.checked); }
    });

    return overlay;
  }

  private addLevel(container: HTMLElement): void {
    const row = document.createElement('div');
    row.style.cssText = `display:grid;grid-template-columns:1fr 140px 28px;gap:6px;align-items:center;`;

    // Column selector
    const colSelect = document.createElement('select');
    colSelect.style.cssText = `border:1px solid #d0d0d0;border-radius:4px;padding:4px 6px;font-size:13px;width:100%;`;
    for (const opt of this.columnOptions) {
      const o = document.createElement('option');
      o.value = opt.value;
      o.textContent = opt.label;
      colSelect.appendChild(o);
    }
    // Default second and later levels to a different column when possible
    if (this.levelRows.length > 0 && this.columnOptions.length > this.levelRows.length) {
      colSelect.value = String(this.levelRows.length + 1);
    }

    // Order selector
    const orderSelect = document.createElement('select');
    orderSelect.style.cssText = `border:1px solid #d0d0d0;border-radius:4px;padding:4px 6px;font-size:13px;width:100%;`;
    const ascOpt = document.createElement('option');
    ascOpt.value = 'asc';
    ascOpt.textContent = 'A → Z';
    const descOpt = document.createElement('option');
    descOpt.value = 'desc';
    descOpt.textContent = 'Z → A';
    orderSelect.appendChild(ascOpt);
    orderSelect.appendChild(descOpt);

    // Remove button
    const removeBtn = document.createElement('button');
    removeBtn.textContent = '×';
    removeBtn.title = 'Remove level';
    removeBtn.style.cssText = BTN_SMALL + 'font-size:14px;padding:2px 6px;';
    const levelRef: LevelRow = { el: row, colSelect, orderSelect };
    removeBtn.addEventListener('click', () => {
      const idx = this.levelRows.indexOf(levelRef);
      if (idx > -1) {
        this.levelRows.splice(idx, 1);
        row.remove();
        const addBtn = container.parentElement?.querySelector('button:not(.sd-remove)') as HTMLButtonElement | null;
        if (addBtn) this.refreshAddBtn(addBtn);
      }
    });
    removeBtn.className = 'sd-remove';

    row.appendChild(colSelect);
    row.appendChild(orderSelect);
    row.appendChild(removeBtn);
    container.appendChild(row);

    this.levelRows.push(levelRef);
  }

  private refreshAddBtn(btn: HTMLButtonElement): void {
    btn.disabled = this.levelRows.length >= MAX_LEVELS;
    btn.style.opacity = btn.disabled ? '0.5' : '1';
  }

  /** Heuristic: if all row-1 cells with data are strings, assume header row. */
  private guessHasHeader(store: CellStore): boolean {
    if (store.maxCol < 1 || store.maxRow < 2) return false;
    let stringCount = 0;
    let total = 0;
    for (let c = 1; c <= store.maxCol; c++) {
      const cell = store.get(1, c);
      if (cell && cell.value !== null && cell.value !== undefined && cell.value !== '') {
        total++;
        if (typeof cell.value === 'string' && isNaN(Number(cell.value))) stringCount++;
      }
    }
    return total > 0 && stringCount === total;
  }

  // ─── Sort apply ──────────────────────────────────────────────────────────

  private applySort(hasHeader: boolean): void {
    const cb = this.callbacks;
    if (!cb) return;
    const store = cb.getStore();
    if (!store) return;
    if (this.levelRows.length === 0) return;

    const levels: SortLevel[] = this.levelRows.map((r) => ({
      col: parseInt(r.colSelect.value, 10),
      order: r.orderSelect.value as 'asc' | 'desc',
    }));

    const selection = cb.getSelectionRange();
    const range = SortDialog.deriveSortRange(store, selection, hasHeader);

    if (range.firstRow > range.lastRow || range.firstCol > range.lastCol) {
      this.close();
      return;
    }

    const result = SortEngine.sort(store, range, levels);
    const sheetName = cb.getSheetName();
    this.close();
    cb.onSorted(sheetName, range, result.snapshot);
  }
}
