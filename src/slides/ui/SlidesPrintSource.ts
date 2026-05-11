// SlidesPrintSource.ts — IPrintSource implementation for presentations.
//
// Each ParsedSlide maps to one print page. The SlideRenderer is reused to
// produce preview HTML (same as the main view) so the preview is accurate.

import { SlideRenderer } from '../renderers/slide-renderer';
import type { ParsedSlide } from '../types';
import type { IPrintSource } from '@/shared/ui/PrintDialog';

/** Collect all CSS text from the current document's stylesheets for injection into the print window. */
function collectStyles(): string {
  const parts: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      parts.push(Array.from(sheet.cssRules).map(r => r.cssText).join('\n'));
    } catch {
      // Cross-origin stylesheet — skip
    }
  }
  return parts.join('\n');
}

export class SlidesPrintSource implements IPrintSource {
  constructor(
    private readonly slides: ParsedSlide[],
    private readonly renderer: SlideRenderer,
  ) {}

  get pageCount(): number {
    return this.slides.length;
  }

  getPageTitle(index: number): string {
    return `Slide ${index + 1}`;
  }

  renderPagePreview(index: number, container: HTMLElement): void {
    const slide = this.slides[index];
    if (!slide) return;

    const wrapper = document.createElement('div');
    wrapper.className = 'print-slide-preview';
    wrapper.innerHTML = this.renderer.createSlideHTML(slide, false);
    container.appendChild(wrapper);
  }

  buildPrintDocument(indices: number[]): string {
    const styles = collectStyles();
    const slidesHtml = indices
      .map(i => {
        const slide = this.slides[i];
        if (!slide) return '';
        return `<div class="print-slide-page">${this.renderer.createSlideHTML(slide, false)}</div>`;
      })
      .filter(Boolean)
      .join('\n');

    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Print Presentation</title>
  <style>
    ${styles}
    @page { size: landscape; margin: 0; }
    * { box-sizing: border-box; }
    html, body { margin: 0; padding: 0; background: white; }
    .print-slide-page {
      width: 100vw;
      height: 100vh;
      display: flex;
      justify-content: center;
      align-items: center;
      break-after: page;
      overflow: hidden;
    }
    .print-slide-page:last-child { break-after: avoid; }
    .print-slide-page .slide-wrapper {
      width: 100%;
      height: 100%;
    }
    /* Remove decorative styling — no border or shadow on print */
    .print-slide-page .slide {
      border-radius: 0 !important;
      box-shadow: none !important;
      width: 100% !important;
      height: 100% !important;
      max-width: none !important;
      max-height: none !important;
    }
  </style>
</head>
<body>${slidesHtml}</body>
</html>`;
  }
}
