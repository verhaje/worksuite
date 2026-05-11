// WordPrintSource.ts — IPrintSource implementation for Word documents.
//
// The HtmlDocumentRenderer already produces real paginated .docx-document elements
// inside a .docx-pages container. This source wraps those existing pages for
// the PrintDialog without any additional pagination logic.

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

export class WordPrintSource implements IPrintSource {
  private readonly pages: HTMLElement[];

  /**
   * @param contentEl — The viewer-content element whose first child is the
   *                    .docx-pages container produced by HtmlDocumentRenderer.
   */
  constructor(contentEl: HTMLElement) {
    const pagesContainer =
      contentEl.querySelector<HTMLElement>('.docx-pages') ??
      (contentEl.firstElementChild as HTMLElement | null) ??
      contentEl;
    this.pages = Array.from(pagesContainer.querySelectorAll<HTMLElement>('.docx-document'));
  }

  get pageCount(): number {
    return Math.max(1, this.pages.length);
  }

  getPageTitle(index: number): string {
    return `Page ${index + 1}`;
  }

  renderPagePreview(index: number, container: HTMLElement): void {
    const page = this.pages[index];
    if (!page) return;

    const wrapper = document.createElement('div');
    wrapper.className = 'print-word-page-preview';

    const cloned = page.cloneNode(true) as HTMLElement;
    wrapper.appendChild(cloned);
    container.appendChild(wrapper);

    // Scale the page to fit the preview container width
    requestAnimationFrame(() => {
      const pageWidth = cloned.offsetWidth || 816;
      const containerWidth = container.offsetWidth;
      if (containerWidth > 0 && pageWidth > containerWidth) {
        const scale = containerWidth / pageWidth;
        cloned.style.transform = `scale(${scale})`;
        cloned.style.transformOrigin = 'top left';
        wrapper.style.height = `${Math.round(cloned.offsetHeight * scale)}px`;
      }
    });
  }

  buildPrintDocument(indices: number[]): string {
    const styles = collectStyles();
    const pagesHtml = indices
      .map(i => this.pages[i]?.outerHTML ?? '')
      .filter(Boolean)
      .join('\n');

    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Print</title>
  <style>
    ${styles}
    @page { size: letter; margin: 0; }
    * { box-sizing: border-box; }
    html, body { margin: 0; padding: 0; background: white; }
    /* Each page wrapper occupies exactly one printed sheet */
    .docx-document {
      width: 816px !important;
      height: 1056px !important;
      max-width: 100% !important;
      /* Remove decorative app chrome */
      border-radius: 0 !important;
      box-shadow: none !important;
      /* Ensure content is never clipped */
      overflow: visible !important;
      break-after: page;
      margin: 0 auto;
    }
    .docx-document:last-child { break-after: avoid; }
    /* Ensure page body content is never clipped */
    .docx-page-body {
      overflow: visible !important;
      flex: 1;
    }
    /* Remove visual dividers that look odd on paper */
    .docx-page-header { border-bottom: none !important; }
    .docx-page-footer { border-top: none !important; }
  </style>
</head>
<body>${pagesHtml}</body>
</html>`;
  }
}
