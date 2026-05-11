// FindReplaceDialog.ts - Floating Find & Replace panel for the spreadsheet

export type FindReplaceMode = 'find' | 'replace';

export interface FindReplaceCallbacks {
  /** Returns sheet names in tab order. */
  getSheetNames: () => string[];
  /** Returns the currently visible sheet name. */
  getActiveSheetName: () => string;
  /** Whether the workbook is in edit mode (replace requires edit mode). */
  isEditMode: () => boolean;
  /**
   * Iterate all non-empty cells in a sheet, providing the "raw" text —
   * formula text (with leading '=') for formula cells, string value otherwise.
   */
  iterateCells: (sheetName: string, cb: (row: number, col: number, raw: string) => void) => void;
  /** Get the raw editable content for a single cell. */
  getCellRaw: (sheetName: string, row: number, col: number) => string;
  /** Navigate to a cell, switching sheet if necessary. */
  onNavigate: (sheetName: string, row: number, col: number) => Promise<void>;
  /** Apply a new raw value to a cell and record it as an undoable action. */
  onReplace: (sheetName: string, row: number, col: number, newRaw: string) => void;
}

interface FindMatch {
  sheetName: string;
  row: number;
  col: number;
}

// ─── Button shared style ─────────────────────────────────────────────────────
const BTN = 'padding:4px 10px;border:1px solid #d0d0d0;border-radius:4px;cursor:pointer;background:#fff;font-size:12px;white-space:nowrap;color:#333;transition:background .15s';
const BTN_PRIMARY = 'padding:4px 10px;border:1px solid #1a73e8;border-radius:4px;cursor:pointer;background:#1a73e8;font-size:12px;white-space:nowrap;color:#fff;transition:background .15s';

// ─── helpers ─────────────────────────────────────────────────────────────────
function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Floating, non-modal Find & Replace panel.
 *
 * Usage:
 *   const dlg = new FindReplaceDialog();
 *   dlg.open('find', callbacks, tableContainer);
 *   // user interacts …
 *   // closes automatically via × or Escape
 */
export class FindReplaceDialog {
  private panel: HTMLElement | null = null;
  private matches: FindMatch[] = [];
  private activeIndex = -1;
  private callbacks: FindReplaceCallbacks | null = null;
  private tableContainer: HTMLElement | null = null;

  // ─── Public API ──────────────────────────────────────────────────────────

  /**
   * Open or bring-to-front the panel in the given mode.
   * If the panel is already open, just switches mode and focuses the search input.
   */
  open(
    mode: FindReplaceMode,
    cb: FindReplaceCallbacks,
    tableContainer: HTMLElement,
    initialQuery = '',
  ): void {
    this.callbacks = cb;
    this.tableContainer = tableContainer;

    if (this.panel) {
      this.setMode(mode);
      const input = this.panel.querySelector('.fr-search-input') as HTMLInputElement;
      if (initialQuery) {
        input.value = initialQuery;
        this.runSearch();
      }
      input.focus();
      input.select();
      return;
    }

    this.panel = this.buildPanel(mode, initialQuery);
    document.body.appendChild(this.panel);

    const input = this.panel.querySelector('.fr-search-input') as HTMLInputElement;
    if (initialQuery) this.runSearch();
    input.focus();
    if (initialQuery) input.select();
  }

  close(): void {
    this.clearHighlights();
    this.panel?.remove();
    this.panel = null;
    this.matches = [];
    this.activeIndex = -1;
    this.callbacks = null;
    this.tableContainer = null;
  }

  isOpen(): boolean {
    return this.panel !== null;
  }

  /**
   * Call after the active sheet changes so highlights are re-painted on the
   * newly visible sheet's cells.
   */
  refreshHighlights(): void {
    if (!this.panel) return;
    this.applyHighlights();
  }

  // ─── Panel builder ────────────────────────────────────────────────────────

  private setMode(mode: FindReplaceMode): void {
    const row = this.panel?.querySelector('.fr-replace-row') as HTMLElement | null;
    if (row) row.hidden = mode === 'find';
  }

  private buildPanel(mode: FindReplaceMode, initialQuery: string): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'fr-panel';
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', 'Find and Replace');
    panel.style.cssText = `
      position:fixed;top:60px;right:20px;z-index:8888;
      background:#fff;border:1px solid #d0d0d0;border-radius:8px;
      box-shadow:0 4px 20px rgba(0,0,0,.18);
      width:390px;max-width:96vw;
      font-family:system-ui,sans-serif;font-size:13px;
    `;

    panel.innerHTML = `
      <div style="display:flex;align-items:center;justify-content:space-between;
        padding:8px 12px 6px;border-bottom:1px solid #eee">
        <span style="font-weight:600;font-size:11px;color:#666;text-transform:uppercase;letter-spacing:.5px">
          Find &amp; Replace
        </span>
        <button class="fr-close-btn" title="Close (Esc)"
          style="background:none;border:none;font-size:19px;line-height:1;cursor:pointer;color:#777;padding:0 2px">×</button>
      </div>
      <div style="padding:10px 12px;display:flex;flex-direction:column;gap:8px">

        <!-- Find row -->
        <div style="display:flex;gap:6px;align-items:center">
          <span style="font-size:12px;color:#666;min-width:50px">Find</span>
          <input class="fr-search-input" type="text" placeholder="Search in cells…"
            value=""
            autocomplete="off" spellcheck="false"
            style="flex:1;padding:5px 8px;border:1px solid #ccc;border-radius:4px;font-size:13px;outline:none"/>
          <button class="fr-prev-btn" title="Previous match (Shift+Enter)" style="${BTN}">◀</button>
          <button class="fr-next-btn" title="Next match (Enter)" style="${BTN}">▶</button>
        </div>

        <!-- Options row -->
        <div style="display:flex;gap:14px;align-items:center;padding-left:56px">
          <label style="display:flex;align-items:center;gap:5px;cursor:pointer;font-size:12px;color:#555;user-select:none">
            <input type="checkbox" class="fr-case-cb"> Match case
          </label>
          <label style="display:flex;align-items:center;gap:5px;cursor:pointer;font-size:12px;color:#555;user-select:none">
            <input type="checkbox" class="fr-whole-cb"> Whole cell
          </label>
          <span class="fr-count" style="margin-left:auto;font-size:12px;color:#888;min-width:60px;text-align:right"></span>
        </div>

        <!-- Replace row (hidden in find mode) -->
        <div class="fr-replace-row" style="display:flex;gap:6px;align-items:center" ${mode === 'find' ? 'hidden' : ''}>
          <span style="font-size:12px;color:#666;min-width:50px">Replace</span>
          <input class="fr-replace-input" type="text" placeholder="Replace with…"
            autocomplete="off" spellcheck="false"
            style="flex:1;padding:5px 8px;border:1px solid #ccc;border-radius:4px;font-size:13px;outline:none"/>
          <button class="fr-rep-one-btn" style="${BTN}">Replace</button>
          <button class="fr-rep-all-btn" style="${BTN_PRIMARY}">Replace All</button>
        </div>

        <!-- Replace-mode edit-only notice -->
        <p class="fr-edit-notice" style="display:none;margin:0;padding:0;font-size:11px;color:#e65100;padding-left:56px">
          Enable Edit mode to use Replace.
        </p>
      </div>
    `;

    // DOM handles
    const searchInput = panel.querySelector('.fr-search-input') as HTMLInputElement;
    const replaceInput = panel.querySelector('.fr-replace-input') as HTMLInputElement;
    const countEl = panel.querySelector('.fr-count') as HTMLElement;
    const caseCheck = panel.querySelector('.fr-case-cb') as HTMLInputElement;
    const wholeCheck = panel.querySelector('.fr-whole-cb') as HTMLInputElement;
    const editNotice = panel.querySelector('.fr-edit-notice') as HTMLElement;

    if (initialQuery) searchInput.value = initialQuery;

    // Show/hide edit notice when replace row is revealed
    const syncEditNotice = (): void => {
      const replaceVisible = !(panel.querySelector('.fr-replace-row') as HTMLElement).hidden;
      editNotice.style.display = replaceVisible && !this.callbacks?.isEditMode() ? '' : 'none';
    };

    const runSearch = (): void => {
      this.runSearch();
      this.updateCount(countEl);
      syncEditNotice();
    };

    searchInput.addEventListener('input', runSearch);
    caseCheck.addEventListener('change', runSearch);
    wholeCheck.addEventListener('change', runSearch);

    searchInput.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        e.shiftKey ? void this.goPrev(countEl) : void this.goNext(countEl);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.close();
      }
    });

    replaceInput.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      if (e.key === 'Enter') { e.preventDefault(); void this.doReplaceOne(searchInput, replaceInput, caseCheck, wholeCheck, countEl); }
    });

    (panel.querySelector('.fr-close-btn') as HTMLButtonElement).addEventListener('click', () => this.close());
    (panel.querySelector('.fr-prev-btn') as HTMLButtonElement).addEventListener('click', () => void this.goPrev(countEl));
    (panel.querySelector('.fr-next-btn') as HTMLButtonElement).addEventListener('click', () => void this.goNext(countEl));

    (panel.querySelector('.fr-rep-one-btn') as HTMLButtonElement).addEventListener('click', () => {
      void this.doReplaceOne(searchInput, replaceInput, caseCheck, wholeCheck, countEl);
    });

    (panel.querySelector('.fr-rep-all-btn') as HTMLButtonElement).addEventListener('click', () => {
      this.doReplaceAll(searchInput, replaceInput, caseCheck, wholeCheck, countEl);
    });

    panel.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
    });

    return panel;
  }

  // ─── Search logic ─────────────────────────────────────────────────────────

  private runSearch(): void {
    const panel = this.panel;
    if (!panel || !this.callbacks) return;

    const searchText = (panel.querySelector('.fr-search-input') as HTMLInputElement).value;
    const matchCase = (panel.querySelector('.fr-case-cb') as HTMLInputElement).checked;
    const wholeCell = (panel.querySelector('.fr-whole-cb') as HTMLInputElement).checked;

    this.clearHighlights();

    if (!searchText) {
      this.matches = [];
      this.activeIndex = -1;
      return;
    }

    const needle = matchCase ? searchText : searchText.toLowerCase();
    const newMatches: FindMatch[] = [];

    for (const sheetName of this.callbacks.getSheetNames()) {
      this.callbacks.iterateCells(sheetName, (row, col, raw) => {
        const haystack = matchCase ? raw : raw.toLowerCase();
        const hit = wholeCell ? haystack === needle : haystack.includes(needle);
        if (hit) newMatches.push({ sheetName, row, col });
      });
    }

    this.matches = newMatches;

    // Keep the active index in range
    if (this.activeIndex >= this.matches.length) {
      this.activeIndex = this.matches.length - 1;
    }
    if (this.activeIndex < 0 && this.matches.length > 0) {
      this.activeIndex = 0;
    }

    this.applyHighlights();
  }

  private updateCount(countEl: HTMLElement): void {
    if (this.matches.length === 0) {
      const searchText = (this.panel?.querySelector('.fr-search-input') as HTMLInputElement | null)?.value ?? '';
      countEl.textContent = searchText ? 'No results' : '';
      countEl.style.color = searchText ? '#c00' : '#888';
    } else {
      countEl.textContent = `${this.activeIndex + 1} of ${this.matches.length}`;
      countEl.style.color = '#888';
    }
  }

  // ─── Navigation ───────────────────────────────────────────────────────────

  private async goNext(countEl: HTMLElement): Promise<void> {
    if (this.matches.length === 0) return;
    this.activeIndex = (this.activeIndex + 1) % this.matches.length;
    await this.navigateToActive();
    this.updateCount(countEl);
  }

  private async goPrev(countEl: HTMLElement): Promise<void> {
    if (this.matches.length === 0) return;
    this.activeIndex =
      this.activeIndex <= 0 ? this.matches.length - 1 : this.activeIndex - 1;
    await this.navigateToActive();
    this.updateCount(countEl);
  }

  private async navigateToActive(): Promise<void> {
    if (!this.callbacks || this.activeIndex < 0 || this.activeIndex >= this.matches.length) return;
    const m = this.matches[this.activeIndex];
    await this.callbacks.onNavigate(m.sheetName, m.row, m.col);
    this.applyHighlights();
  }

  // ─── Highlights ───────────────────────────────────────────────────────────

  private applyHighlights(): void {
    this.clearHighlights();
    const tc = this.tableContainer;
    if (!tc || !this.callbacks) return;
    const activeName = this.callbacks.getActiveSheetName();

    for (let i = 0; i < this.matches.length; i++) {
      const m = this.matches[i];
      if (m.sheetName !== activeName) continue;
      const td = tc.querySelector(
        `td[data-row-index="${m.row}"][data-col-index="${m.col}"]`,
      ) as HTMLElement | null;
      if (!td) continue;
      td.classList.add(i === this.activeIndex ? 'fr-highlight-active' : 'fr-highlight');
    }
  }

  private clearHighlights(): void {
    this.tableContainer
      ?.querySelectorAll('.fr-highlight, .fr-highlight-active')
      .forEach((el) => el.classList.remove('fr-highlight', 'fr-highlight-active'));
  }

  // ─── Replace logic ────────────────────────────────────────────────────────

  private async doReplaceOne(
    searchInput: HTMLInputElement,
    replaceInput: HTMLInputElement,
    caseCheck: HTMLInputElement,
    wholeCheck: HTMLInputElement,
    countEl: HTMLElement,
  ): Promise<void> {
    if (!this.callbacks?.isEditMode()) return;
    if (this.matches.length === 0) {
      this.runSearch();
      this.updateCount(countEl);
      return;
    }
    // If nothing is active, navigate to first match first
    if (this.activeIndex < 0) {
      this.activeIndex = 0;
      await this.navigateToActive();
      this.updateCount(countEl);
      return;
    }
    const m = this.matches[this.activeIndex];
    const oldRaw = this.callbacks.getCellRaw(m.sheetName, m.row, m.col);
    const newRaw = this.applyStringReplace(
      oldRaw, searchInput.value, replaceInput.value, caseCheck.checked, wholeCheck.checked,
    );
    if (newRaw !== oldRaw) {
      this.callbacks.onReplace(m.sheetName, m.row, m.col, newRaw);
    }
    // Re-search after a tick (let DOM settle) then advance
    setTimeout(() => {
      this.runSearch();
      void this.goNext(countEl);
    }, 30);
  }

  private doReplaceAll(
    searchInput: HTMLInputElement,
    replaceInput: HTMLInputElement,
    caseCheck: HTMLInputElement,
    wholeCheck: HTMLInputElement,
    countEl: HTMLElement,
  ): void {
    if (!this.callbacks?.isEditMode()) return;
    const searchText = searchInput.value;
    const replaceText = replaceInput.value;
    if (!searchText) return;

    let count = 0;
    const cb = this.callbacks;
    for (const m of this.matches) {
      const oldRaw = cb.getCellRaw(m.sheetName, m.row, m.col);
      const newRaw = this.applyStringReplace(oldRaw, searchText, replaceText, caseCheck.checked, wholeCheck.checked);
      if (newRaw !== oldRaw) {
        cb.onReplace(m.sheetName, m.row, m.col, newRaw);
        count++;
      }
    }

    setTimeout(() => {
      this.runSearch();
      if (count > 0) {
        countEl.textContent = `${count} replaced`;
        countEl.style.color = '#2e7d32';
      } else {
        countEl.textContent = 'No matches';
        countEl.style.color = '#c00';
      }
    }, 30);
  }

  /**
   * Apply a string replacement (with or without case sensitivity / whole-cell mode).
   * For formula cells (raw starts with '='), the formula text is modified.
   */
  private applyStringReplace(
    raw: string,
    search: string,
    replacement: string,
    matchCase: boolean,
    wholeCell: boolean,
  ): string {
    if (!search) return raw;
    if (wholeCell) {
      const equal = matchCase ? raw === search : raw.toLowerCase() === search.toLowerCase();
      return equal ? replacement : raw;
    }
    if (matchCase) {
      return raw.split(search).join(replacement);
    }
    return raw.replace(new RegExp(escapeRegex(search), 'gi'), replacement);
  }
}
