// WordFindReplaceDialog.ts — Floating Find & Replace panel for the Word app

export type WordFindReplaceMode = 'find' | 'replace';

export interface WordFindReplaceCallbacks {
  /** Iterate every run in the document, in document order. */
  iterateRuns(cb: (path: readonly number[], text: string) => void): void;
  /** Return the current text of a run at the given path. */
  getRunText(path: readonly number[]): string;
  /** Apply a replacement to a single run. */
  onReplace(path: readonly number[], newText: string): void;
  /** Scroll the run at the given path into view. */
  onNavigate(path: readonly number[]): void;
  /** Whether the document is in edit mode (replace requires edit mode). */
  isEditMode(): boolean;
}

interface WordMatch {
  path: readonly number[];
  /** Char offset of the match start inside the run's text (always 0 for whole-run; kept for future use). */
  offset: number;
  length: number;
}

// ─── Button shared styles ──────────────────────────────────────────────────
const BTN =
  'padding:4px 10px;border:1px solid #d0d0d0;border-radius:4px;cursor:pointer;background:#fff;font-size:12px;white-space:nowrap;color:#333;transition:background .15s';
const BTN_PRIMARY =
  'padding:4px 10px;border:1px solid #1a73e8;border-radius:4px;cursor:pointer;background:#1a73e8;font-size:12px;white-space:nowrap;color:#fff;transition:background .15s';

function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Floating, non-modal Find & Replace panel for the Word app.
 *
 * Usage:
 *   const dlg = new WordFindReplaceDialog();
 *   dlg.open('find', callbacks, documentContainer);
 */
export class WordFindReplaceDialog {
  private panel: HTMLElement | null = null;
  private matches: WordMatch[] = [];
  private activeIndex = -1;
  private callbacks: WordFindReplaceCallbacks | null = null;
  private documentContainer: HTMLElement | null = null;

  // ─── Public API ──────────────────────────────────────────────────────────

  open(
    mode: WordFindReplaceMode,
    cb: WordFindReplaceCallbacks,
    documentContainer: HTMLElement,
    initialQuery = '',
  ): void {
    this.callbacks = cb;
    this.documentContainer = documentContainer;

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
    this.documentContainer = null;
  }

  isOpen(): boolean {
    return this.panel !== null;
  }

  /** Re-apply highlights after the document re-renders (e.g. after a replace). */
  refreshHighlights(): void {
    if (!this.panel) return;
    this.runSearch();
    const countEl = this.panel.querySelector('.fr-count') as HTMLElement;
    this.updateCount(countEl);
  }

  // ─── Panel builder ────────────────────────────────────────────────────────

  private setMode(mode: WordFindReplaceMode): void {
    const row = this.panel?.querySelector('.fr-replace-row') as HTMLElement | null;
    if (row) row.hidden = mode === 'find';
  }

  private buildPanel(mode: WordFindReplaceMode, initialQuery: string): HTMLElement {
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
          <input class="fr-search-input" type="text" placeholder="Search in document…"
            value="${initialQuery.replace(/"/g, '&quot;')}"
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
            <input type="checkbox" class="fr-whole-cb"> Whole run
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

    const searchInput = panel.querySelector('.fr-search-input') as HTMLInputElement;
    const replaceInput = panel.querySelector('.fr-replace-input') as HTMLInputElement;
    const countEl = panel.querySelector('.fr-count') as HTMLElement;
    const caseCheck = panel.querySelector('.fr-case-cb') as HTMLInputElement;
    const wholeCheck = panel.querySelector('.fr-whole-cb') as HTMLInputElement;
    const editNotice = panel.querySelector('.fr-edit-notice') as HTMLElement;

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
        e.shiftKey ? this.goPrev(countEl) : this.goNext(countEl);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.close();
      }
    });

    replaceInput.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      if (e.key === 'Enter') { e.preventDefault(); this.doReplaceOne(searchInput, replaceInput, caseCheck, wholeCheck, countEl); }
    });

    (panel.querySelector('.fr-close-btn') as HTMLButtonElement).addEventListener('click', () => this.close());
    (panel.querySelector('.fr-prev-btn') as HTMLButtonElement).addEventListener('click', () => this.goPrev(countEl));
    (panel.querySelector('.fr-next-btn') as HTMLButtonElement).addEventListener('click', () => this.goNext(countEl));

    (panel.querySelector('.fr-rep-one-btn') as HTMLButtonElement).addEventListener('click', () => {
      this.doReplaceOne(searchInput, replaceInput, caseCheck, wholeCheck, countEl);
    });

    (panel.querySelector('.fr-rep-all-btn') as HTMLButtonElement).addEventListener('click', () => {
      this.doReplaceAll(searchInput, replaceInput, caseCheck, wholeCheck, countEl);
    });

    panel.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.preventDefault(); this.close(); }
    });

    return panel;
  }

  // ─── Search logic ────────────────────────────────────────────────────────

  private runSearch(): void {
    const panel = this.panel;
    if (!panel || !this.callbacks) return;

    const searchText = (panel.querySelector('.fr-search-input') as HTMLInputElement).value;
    const matchCase = (panel.querySelector('.fr-case-cb') as HTMLInputElement).checked;
    const wholeRun = (panel.querySelector('.fr-whole-cb') as HTMLInputElement).checked;

    this.clearHighlights();

    if (!searchText) {
      this.matches = [];
      this.activeIndex = -1;
      return;
    }

    const needle = matchCase ? searchText : searchText.toLowerCase();
    const newMatches: WordMatch[] = [];

    this.callbacks.iterateRuns((path, text) => {
      const haystack = matchCase ? text : text.toLowerCase();
      const hit = wholeRun ? haystack === needle : haystack.includes(needle);
      if (hit) {
        newMatches.push({ path, offset: 0, length: text.length });
      }
    });

    this.matches = newMatches;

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

  private goNext(countEl: HTMLElement): void {
    if (this.matches.length === 0) return;
    this.activeIndex = (this.activeIndex + 1) % this.matches.length;
    this.navigateToActive();
    this.updateCount(countEl);
  }

  private goPrev(countEl: HTMLElement): void {
    if (this.matches.length === 0) return;
    this.activeIndex = this.activeIndex <= 0 ? this.matches.length - 1 : this.activeIndex - 1;
    this.navigateToActive();
    this.updateCount(countEl);
  }

  private navigateToActive(): void {
    if (!this.callbacks || this.activeIndex < 0 || this.activeIndex >= this.matches.length) return;
    const m = this.matches[this.activeIndex];
    this.callbacks.onNavigate(m.path);
    this.applyHighlights();
  }

  // ─── Highlights ───────────────────────────────────────────────────────────

  private applyHighlights(): void {
    this.clearHighlights();
    const container = this.documentContainer;
    if (!container) return;

    for (let i = 0; i < this.matches.length; i++) {
      const m = this.matches[i];
      const pathStr = m.path.join('.');
      const el = container.querySelector<HTMLElement>(`[data-doc-path="${pathStr}"]`);
      if (!el) continue;
      el.classList.add(i === this.activeIndex ? 'fr-highlight-active' : 'fr-highlight');
    }
  }

  private clearHighlights(): void {
    this.documentContainer
      ?.querySelectorAll('.fr-highlight, .fr-highlight-active')
      .forEach((el) => el.classList.remove('fr-highlight', 'fr-highlight-active'));
  }

  // ─── Replace logic ────────────────────────────────────────────────────────

  private doReplaceOne(
    searchInput: HTMLInputElement,
    replaceInput: HTMLInputElement,
    caseCheck: HTMLInputElement,
    wholeCheck: HTMLInputElement,
    countEl: HTMLElement,
  ): void {
    if (!this.callbacks?.isEditMode()) return;
    if (this.matches.length === 0) {
      this.runSearch();
      this.updateCount(countEl);
      return;
    }
    if (this.activeIndex < 0) {
      this.activeIndex = 0;
      this.navigateToActive();
      this.updateCount(countEl);
      return;
    }
    const m = this.matches[this.activeIndex];
    const oldText = this.callbacks.getRunText(m.path);
    const newText = applyStringReplace(oldText, searchInput.value, replaceInput.value, caseCheck.checked, wholeCheck.checked);
    if (newText !== oldText) {
      this.callbacks.onReplace(m.path, newText);
    }
    // Re-search then advance
    setTimeout(() => {
      this.runSearch();
      this.goNext(countEl);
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
    // Replace in reverse order so path indices stay valid
    for (let i = this.matches.length - 1; i >= 0; i--) {
      const m = this.matches[i];
      const oldText = cb.getRunText(m.path);
      const newText = applyStringReplace(oldText, searchText, replaceText, caseCheck.checked, wholeCheck.checked);
      if (newText !== oldText) {
        cb.onReplace(m.path, newText);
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
}

/**
 * Apply a string replacement in a single run's text.
 * Exported for unit testing.
 */
export function applyStringReplace(
  raw: string,
  search: string,
  replacement: string,
  matchCase: boolean,
  wholeRun: boolean,
): string {
  if (!search) return raw;
  if (wholeRun) {
    const equal = matchCase ? raw === search : raw.toLowerCase() === search.toLowerCase();
    return equal ? replacement : raw;
  }
  if (matchCase) {
    return raw.split(search).join(replacement);
  }
  return raw.replace(new RegExp(escapeRegex(search), 'gi'), replacement);
}
