// PrintDialog.ts — Modal print-preview dialog used by Word and Slides apps.
//
// Accepts an IPrintSource that supplies pages lazily.
// Supports: all pages, even pages, odd pages, custom range (e.g. "1, 3-5").
// Keyboard: Escape to close, ArrowLeft/Right to navigate pages.

import { BaseDialog } from './BaseDialog';

/** Contract that each app must fulfill to supply pages to the print dialog. */
export interface IPrintSource {
  /** Total number of printable pages. */
  readonly pageCount: number;
  /** Human-readable label for the given page index (0-based). */
  getPageTitle(index: number): string;
  /** Render a preview of the page into the provided container element. */
  renderPagePreview(index: number, container: HTMLElement): void | Promise<void>;
  /** Build a complete HTML document string for the selected page indices (0-based). */
  buildPrintDocument(indices: number[]): string;
}

type PageRangeMode = 'all' | 'even' | 'odd' | 'custom';

export class PrintDialog extends BaseDialog {
  private previewContent!: HTMLElement;
  private pageInfoLabel!: HTMLElement;
  private prevBtn!: HTMLButtonElement;
  private nextBtn!: HTMLButtonElement;
  private rangeSelect!: HTMLSelectElement;
  private customRangeRow!: HTMLElement;
  private customRangeInput!: HTMLInputElement;
  private currentPage = 0;

  constructor(private readonly source: IPrintSource) {
    super('Print Preview');
  }

  // ── BaseDialog implementation ───────────────────────────────────────────────

  protected override buildContent(container: HTMLElement): void {
    this.currentPage = 0;
    // Add print-specific class alongside the base .dialog class
    container.classList.add('print-dialog');
    this.overlay.classList.add('print-dialog-overlay');

    container.innerHTML = `
      <div class="print-dialog__header">
        <h2 class="print-dialog__title">Print Preview</h2>
        <button class="print-dialog__close" title="Close (Esc)" aria-label="Close">✕</button>
      </div>
      <div class="print-dialog__body">
        <aside class="print-dialog__sidebar">
          <div class="print-dialog__option-group">
            <label for="print-range-select" class="print-dialog__label">Pages</label>
            <select id="print-range-select" class="print-dialog__range-select">
              <option value="all">All pages</option>
              <option value="even">Even pages only</option>
              <option value="odd">Odd pages only</option>
              <option value="custom">Custom range…</option>
            </select>
          </div>
          <div class="print-dialog__option-group print-dialog__custom-range" hidden>
            <label for="print-custom-input" class="print-dialog__label">Pages (e.g. 1, 3-5)</label>
            <input id="print-custom-input" type="text" class="print-dialog__custom-input" placeholder="1, 3-5">
          </div>
          <button class="print-dialog__print-btn">Print</button>
        </aside>
        <div class="print-dialog__preview-area">
          <div class="print-dialog__preview-content"></div>
        </div>
      </div>
      <div class="print-dialog__footer">
        <button class="print-dialog__prev-btn print-dialog__nav-btn" aria-label="Previous page">◀ Prev</button>
        <span class="print-dialog__page-info">Page 1 of 1</span>
        <button class="print-dialog__next-btn print-dialog__nav-btn" aria-label="Next page">Next ▶</button>
      </div>
    `;

    container.querySelector('.print-dialog__close')!.addEventListener('click', () => this.close());

    this.previewContent = container.querySelector('.print-dialog__preview-content') as HTMLElement;
    this.pageInfoLabel = container.querySelector('.print-dialog__page-info') as HTMLElement;
    this.prevBtn = container.querySelector('.print-dialog__prev-btn') as HTMLButtonElement;
    this.nextBtn = container.querySelector('.print-dialog__next-btn') as HTMLButtonElement;
    this.rangeSelect = container.querySelector('.print-dialog__range-select') as HTMLSelectElement;
    this.customRangeRow = container.querySelector('.print-dialog__custom-range') as HTMLElement;
    this.customRangeInput = container.querySelector('.print-dialog__custom-input') as HTMLInputElement;

    this.prevBtn.addEventListener('click', () => this.navigate(-1));
    this.nextBtn.addEventListener('click', () => this.navigate(1));
    this.rangeSelect.addEventListener('change', () => this.onRangeChange());
    container.querySelector('.print-dialog__print-btn')!.addEventListener('click', () => {
      void this.executePrint();
    });

    void this.renderCurrentPage();
  }

  protected override onKeyDown(e: KeyboardEvent): void {
    switch (e.key) {
      case 'Escape':
        this.close();
        break;
      case 'ArrowLeft':
        this.navigate(-1);
        break;
      case 'ArrowRight':
        this.navigate(1);
        break;
    }
  }

  private navigate(delta: number): void {
    const next = this.currentPage + delta;
    if (next >= 0 && next < this.source.pageCount) {
      this.currentPage = next;
      void this.renderCurrentPage();
    }
  }

  private onRangeChange(): void {
    this.customRangeRow.hidden = (this.rangeSelect.value as PageRangeMode) !== 'custom';
  }

  private async renderCurrentPage(): Promise<void> {
    this.previewContent.innerHTML = '';
    const total = this.source.pageCount;
    const current = this.currentPage + 1;
    this.pageInfoLabel.textContent = `Page ${current} of ${total}`;
    this.prevBtn.disabled = this.currentPage === 0;
    this.nextBtn.disabled = this.currentPage === total - 1;
    await this.source.renderPagePreview(this.currentPage, this.previewContent);
  }

  // ── Page range resolution ───────────────────────────────────────────────────

  private getSelectedIndices(): number[] {
    const total = this.source.pageCount;
    const all = Array.from({ length: total }, (_, i) => i);
    const mode = this.rangeSelect.value as PageRangeMode;

    if (mode === 'all') return all;
    if (mode === 'even') return all.filter(i => (i + 1) % 2 === 0);
    if (mode === 'odd') return all.filter(i => (i + 1) % 2 !== 0);
    if (mode === 'custom') return this.parseCustomRange(this.customRangeInput.value, total);
    return all;
  }

  /** Parse a compact range string like "1, 3-5, 8" into 0-based indices. */
  private parseCustomRange(input: string, total: number): number[] {
    const result = new Set<number>();
    for (const part of input.split(',')) {
      const trimmed = part.trim();
      if (trimmed.includes('-')) {
        const [rawA, rawB] = trimmed.split('-');
        const a = parseInt(rawA.trim(), 10);
        const b = parseInt(rawB.trim(), 10);
        if (!Number.isNaN(a) && !Number.isNaN(b)) {
          for (let i = Math.max(1, a); i <= Math.min(total, b); i++) {
            result.add(i - 1);
          }
        }
      } else {
        const page = parseInt(trimmed, 10);
        if (!Number.isNaN(page) && page >= 1 && page <= total) {
          result.add(page - 1);
        }
      }
    }
    return Array.from(result).sort((a, b) => a - b);
  }

  // ── Printing ───────────────────────────────────────────────────────────────

  private async executePrint(): Promise<void> {
    const indices = this.getSelectedIndices();
    if (indices.length === 0) return;

    const html = this.source.buildPrintDocument(indices);
    const win = window.open('', '_blank', 'width=900,height=700');
    if (!win) {
      // Popup blocker fallback — download as blob
      const blob = new Blob([html], { type: 'text/html' });
      const url = URL.createObjectURL(blob);
      const anchor = document.createElement('a');
      anchor.href = url;
      anchor.target = '_blank';
      anchor.click();
      setTimeout(() => URL.revokeObjectURL(url), 10_000);
      return;
    }

    win.document.write(html);
    win.document.close();
    win.addEventListener('load', () => {
      win.print();
    });
  }
}
