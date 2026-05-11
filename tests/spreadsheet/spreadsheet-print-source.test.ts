import { describe, it, expect, beforeEach } from 'vitest';
import { SpreadsheetPrintSource } from '../../src/spreadsheet/ui/SpreadsheetPrintSource';

describe('SpreadsheetPrintSource', () => {
  let tableContainer: HTMLElement;
  let sheetTable: HTMLTableElement;

  beforeEach(() => {
    tableContainer = document.createElement('div');
    tableContainer.innerHTML = `
      <table class="sheet-table">
        <tbody>
          <tr>
            <td data-row-index="1" data-col-index="1">42</td>
          </tr>
        </tbody>
      </table>
    `;
    document.body.appendChild(tableContainer);
    sheetTable = tableContainer.querySelector('.sheet-table') as HTMLTableElement;
  });

  it('builds a print document containing the current sheet table', () => {
    const source = new SpreadsheetPrintSource(['Sheet1'], (name) =>
      name === 'Sheet1' ? sheetTable : null,
    );

    const html = source.buildPrintDocument([0]);

    expect(source.pageCount).toBe(1);
    expect(source.getPageTitle(0)).toBe('Sheet1');
    expect(html).toContain('sheet-table');
    expect(html).toContain('42');
  });

  it('renders a cloned sheet table in preview container', () => {
    const source = new SpreadsheetPrintSource(['Sheet1'], (name) =>
      name === 'Sheet1' ? sheetTable : null,
    );
    const previewContainer = document.createElement('div');

    source.renderPagePreview(0, previewContainer);

    expect(previewContainer.querySelector('.print-spreadsheet-page-preview')).not.toBeNull();
    expect(previewContainer.querySelector('.sheet-table')).not.toBeNull();
  });

  it('treats each sheet as a separate page', () => {
    const tables = new Map<string, HTMLTableElement>();
    tables.set('Sheet1', sheetTable);
    const source = new SpreadsheetPrintSource(['Sheet1', 'Sheet2'], (name) => tables.get(name) ?? null);

    expect(source.pageCount).toBe(2);
    expect(source.getPageTitle(0)).toBe('Sheet1');
    expect(source.getPageTitle(1)).toBe('Sheet2');
  });

  it('shows placeholder message for unloaded sheets', () => {
    const source = new SpreadsheetPrintSource(['Sheet1', 'Unloaded'], (name) =>
      name === 'Sheet1' ? sheetTable : null,
    );
    const previewContainer = document.createElement('div');

    source.renderPagePreview(1, previewContainer);

    const msg = previewContainer.querySelector('p');
    expect(msg?.textContent).toContain('Unloaded');
  });
});
