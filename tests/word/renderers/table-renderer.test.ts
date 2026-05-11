import { describe, it, expect } from 'vitest';
import { TableRenderer } from '../../../src/word/renderers/TableRenderer';
import { TableElement, TableRowElement, TableCellElement } from '../../../src/word/models';

describe('TableRenderer', () => {
  it('keeps authored table width without forcing max-width clamp', () => {
    const renderer = new TableRenderer();
    const table = new TableElement([
      new TableRowElement([
        new TableCellElement([]),
      ]),
    ]);

    table.style.width = '560px';

    const result = renderer.render(table, (child) => renderer.render(child, () => document.createElement('span')));
    const htmlTable = result.querySelector('table') as HTMLTableElement;

    expect(htmlTable.style.width).toBe('560px');
    expect(htmlTable.style.maxWidth).toBe('');
  });
});
