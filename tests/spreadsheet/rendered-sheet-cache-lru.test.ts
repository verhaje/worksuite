import { describe, expect, it } from 'vitest';
import { SpreadsheetApp } from '../../src/spreadsheet/SpreadsheetApp';

describe('SpreadsheetApp rendered sheet cache LRU', () => {
  function createApp(): any {
    const statusOverlay = {
      showLoading: () => {},
      hide: () => {},
      showError: () => {},
    };
    return new SpreadsheetApp(statusOverlay as any) as any;
  }

  function cacheEntry(name: string): { table: HTMLTableElement; scrollTop: number; scrollLeft: number } {
    const table = document.createElement('table');
    table.dataset.name = name;
    return { table, scrollTop: 0, scrollLeft: 0 };
  }

  it('evicts oldest non-protected sheet when exceeding max cache size', () => {
    const app = createApp();
    const max = (SpreadsheetApp as any).MAX_RENDERED_SHEET_CACHE as number;

    for (let i = 0; i < max; i += 1) {
      const name = `Sheet${i + 1}`;
      app.setRenderedSheetCache(name, cacheEntry(name), name);
    }

    app.setRenderedSheetCache('ActiveSheet', cacheEntry('ActiveSheet'), 'ActiveSheet');

    expect(app.renderedSheetCache.size).toBe(max);
    expect(app.renderedSheetCache.has('Sheet1')).toBe(false);
    expect(app.renderedSheetCache.has('ActiveSheet')).toBe(true);
  });

  it('touching a cached sheet makes it recently used and avoids immediate eviction', () => {
    const app = createApp();
    const max = (SpreadsheetApp as any).MAX_RENDERED_SHEET_CACHE as number;

    for (let i = 0; i < max; i += 1) {
      const name = `Sheet${i + 1}`;
      app.setRenderedSheetCache(name, cacheEntry(name), name);
    }

    app.touchRenderedSheetCache('Sheet1');
    app.setRenderedSheetCache('SheetX', cacheEntry('SheetX'), 'SheetX');

    expect(app.renderedSheetCache.has('Sheet1')).toBe(true);
    expect(app.renderedSheetCache.has('Sheet2')).toBe(false);
    expect(app.renderedSheetCache.has('SheetX')).toBe(true);
  });
});
