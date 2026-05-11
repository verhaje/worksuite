import type { ShapeBase, TextContent, TextRun } from '../types';

/**
 * TextEditor manages contentEditable text editing on a shape's text box.
 * On deactivation it reads the edited paragraphs back into the shape model.
 */
export class TextEditor {
  private textBoxEl: HTMLElement | null = null;
  private onCommit: ((updatedShape: Partial<ShapeBase>) => void) | null = null;
  private shape: ShapeBase | null = null;
  private boundBlur: () => void;
  private boundKeyDown: (e: KeyboardEvent) => void;

  constructor() {
    this.boundBlur = () => this.deactivate();
    this.boundKeyDown = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        this.deactivate();
      }
    };
  }

  get isActive(): boolean {
    return this.textBoxEl !== null;
  }

  contains(el: HTMLElement): boolean {
    return this.textBoxEl?.contains(el) ?? false;
  }

  activate(
    textBoxEl: HTMLElement,
    shape: ShapeBase,
    onCommit: (updatedShape: Partial<ShapeBase>) => void,
  ): void {
    if (this.textBoxEl) this.deactivate();

    this.textBoxEl = textBoxEl;
    this.shape = shape;
    this.onCommit = onCommit;

    textBoxEl.contentEditable = 'true';
    textBoxEl.spellcheck = true;
    textBoxEl.classList.add('text-editing-active');
    textBoxEl.focus();

    // Place cursor at end
    const range = document.createRange();
    const sel = window.getSelection();
    range.selectNodeContents(textBoxEl);
    range.collapse(false);
    sel?.removeAllRanges();
    sel?.addRange(range);

    textBoxEl.addEventListener('blur', this.boundBlur);
    textBoxEl.addEventListener('keydown', this.boundKeyDown);
  }

  deactivate(): void {
    if (!this.textBoxEl) return;

    const textBoxEl = this.textBoxEl;
    const shape = this.shape;
    const onCommit = this.onCommit;

    textBoxEl.contentEditable = 'false';
    textBoxEl.spellcheck = false;
    textBoxEl.classList.remove('text-editing-active');
    textBoxEl.removeEventListener('blur', this.boundBlur);
    textBoxEl.removeEventListener('keydown', this.boundKeyDown);

    this.textBoxEl = null;
    this.shape = null;
    this.onCommit = null;

    if (shape && onCommit) {
      const updatedText = this.readTextContent(textBoxEl, shape.text ?? null);
      onCommit({ text: updatedText as unknown as TextContent });
    }
  }

  // ─── DOM → Model ──────────────────────────────────────────────────────────

  /**
   * Read the contentEditable DOM back into the TextContent model.
   * Preserves formatting from the original first run of each paragraph.
   */
  private readTextContent(el: HTMLElement, original: TextContent | null | undefined): TextContent {
    const paragraphEls = el.querySelectorAll('.pptx-paragraph');

    if (paragraphEls.length === 0) {
      // No paragraph structure — treat entire content as one paragraph
      const text = el.textContent ?? '';
      const baseRun = original?.paragraphs?.[0]?.[0] ?? {};
      return { paragraphs: [[{ ...baseRun, text }]] };
    }

    const paragraphs: TextRun[][] = [];
    let paraIdx = 0;

    for (const paraEl of paragraphEls) {
      const originalPara = original?.paragraphs?.[paraIdx] ?? [];
      const baseRun: TextRun = originalPara[0] ?? { text: '' };

      // Try to preserve inline runs if the DOM structure is intact
      const runs = this.readRunsFromParagraph(paraEl as HTMLElement, originalPara, baseRun);
      const paragraphAlign = this.readParagraphAlign(paraEl as HTMLElement, baseRun.align);
      if (runs.length > 0 && paragraphAlign) {
        runs[0] = { ...runs[0], align: paragraphAlign };
      }
      paragraphs.push(runs);
      paraIdx++;
    }

    return { paragraphs };
  }

  private readRunsFromParagraph(
    paraEl: HTMLElement,
    originalRuns: TextRun[],
    baseRun: TextRun,
  ): TextRun[] {
    // Walk child elements looking for original run spans
    const runEls = paraEl.querySelectorAll(':scope > span, :scope > .pptx-bullet-content > span');

    if (runEls.length === 0) {
      // Plain text paragraph
      const text = (paraEl.querySelector('.pptx-bullet-content') ?? paraEl).textContent ?? '';
      return [{ ...baseRun, text }];
    }

    const runs: TextRun[] = [];
    let runIdx = 0;
    for (const runEl of runEls) {
      const originalRun = originalRuns[runIdx] ?? baseRun;
      const text = runEl.textContent ?? '';
      if (text) runs.push({ ...originalRun, text });
      runIdx++;
    }

    if (runs.length === 0) {
      runs.push({ ...baseRun, text: paraEl.textContent ?? '' });
    }
    return runs;
  }

  private readParagraphAlign(paraEl: HTMLElement, fallbackAlign?: string): string {
    const styleAlign = (paraEl.style.textAlign || '').toLowerCase();
    if (styleAlign) return this.normalizeParagraphAlign(styleAlign) ?? (fallbackAlign ?? 'left');

    const computedAlign = getComputedStyle(paraEl).textAlign.toLowerCase();
    return this.normalizeParagraphAlign(computedAlign) ?? (fallbackAlign ?? 'left');
  }

  private normalizeParagraphAlign(align: string): string | null {
    if (align === 'center' || align === 'ctr') return 'center';
    if (align === 'right' || align === 'r' || align === 'end') return 'right';
    if (align === 'justify' || align === 'just') return 'justify';
    if (align === 'left' || align === 'l' || align === 'start') return 'left';
    return null;
  }
}
