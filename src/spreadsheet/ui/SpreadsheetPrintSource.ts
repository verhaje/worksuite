import type { IPrintSource } from '@/shared/ui/PrintDialog';

function collectStyles(): string {
  const parts: string[] = [];
  for (const sheet of Array.from(document.styleSheets)) {
    try {
      parts.push(Array.from(sheet.cssRules).map((rule) => rule.cssText).join('\n'));
    } catch {
      // Ignore cross-origin stylesheets.
    }
  }
  return parts.join('\n');
}

/**
 * Each sheet in the workbook is treated as one "page" in the print dialog.
 * This lets the user navigate between sheets and choose which ones to print
 * via the existing page-range controls.
 */
export class SpreadsheetPrintSource implements IPrintSource {
  constructor(
    private readonly sheetNames: readonly string[],
    private readonly getSheetTable: (sheetName: string) => HTMLTableElement | null,
  ) {}

  get pageCount(): number {
    return Math.max(1, this.sheetNames.length);
  }

  getPageTitle(index: number): string {
    return this.sheetNames[index] ?? `Sheet ${index + 1}`;
  }

  renderPagePreview(index: number, container: HTMLElement): void {
    const name = this.sheetNames[index];
    const table = name ? this.getSheetTable(name) : null;

    const wrapper = document.createElement('div');
    wrapper.className = 'print-spreadsheet-page-preview';
    if (table) {
      wrapper.appendChild(table.cloneNode(true));
    } else {
      const msg = document.createElement('p');
      msg.style.cssText = 'padding: 16px; color: #666; font-style: italic;';
      msg.textContent = name
        ? `"${name}" has not been loaded yet. Open this sheet first to include it in the print preview.`
        : 'No sheet content available.';
      wrapper.appendChild(msg);
    }
    container.appendChild(wrapper);
  }

  buildPrintDocument(indices: number[]): string {
    if (indices.length === 0) return '';

    const styles = collectStyles();
    const sheetSections = indices
      .map((i) => {
        const name = this.sheetNames[i];
        const table = name ? this.getSheetTable(name) : null;
        if (!table) return `<p style="padding:16px;color:#666;">${name ? `Sheet "${name}" was not loaded.` : 'Empty sheet.'}</p>`;
        return `<div class="print-sheet-section"><h3 class="print-sheet-name">${name}</h3>${table.outerHTML}</div>`;
      })
      .join('<div style="page-break-after: always;"></div>');

    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Print Spreadsheet</title>
  <style>
    ${styles}
    @page { size: auto; margin: 0.5in; }
    html, body { margin: 0; padding: 0; background: white; }
    .print-sheet-name { font-size: 14px; margin: 0 0 8px 0; color: #333; }
    .print-sheet-section { margin-bottom: 16px; }
    .sheet-table {
      width: 100% !important;
      border-collapse: collapse !important;
      table-layout: fixed;
    }
    .sheet-table td,
    .sheet-table th {
      overflow: visible !important;
      white-space: pre-wrap !important;
      word-break: break-word;
    }
  </style>
</head>
<body>
  ${sheetSections}
</body>
</html>`;
  }
}
