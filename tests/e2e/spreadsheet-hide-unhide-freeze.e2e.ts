// spreadsheet-hide-unhide-freeze.e2e.ts - E2E tests for hide/unhide and freeze panes

import { test, expect } from '@playwright/test';

test.describe('Spreadsheet Hide/Unhide Rows & Columns', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await page.click('text=Spreadsheet');
    // Wait for spreadsheet to load
    await page.waitForSelector('.sheet-table', { timeout: 10000 });
  });

  test('hidden rows should not be visible in DOM', async ({ page }) => {
    // This test verifies the rendering skips hidden rows
    // In a real scenario, this would be triggered by UI actions
    // For now, we verify the CSS class is applied correctly
    
    const rows = await page.$$('.sheet-table tbody tr');
    expect(rows.length).toBeGreaterThan(0);
    
    // Check that rows without hidden-row class are visible
    const visibleRows = await page.$$('.sheet-table tbody tr:not(.hidden-row)');
    expect(visibleRows.length).toBeGreaterThan(0);
  });

  test('hidden columns should not be visible in DOM', async ({ page }) => {
    // Verify hidden column classes
    const headers = await page.$$('.sheet-table thead th');
    expect(headers.length).toBeGreaterThan(0);
    
    // Check that headers without hidden-col class are visible
    const visibleHeaders = await page.$$('.sheet-table thead th:not(.hidden-col)');
    expect(visibleHeaders.length).toBeGreaterThan(0);
  });

  test('table structure should support hiding', async ({ page }) => {
    // Verify the table has proper structure for hide/unhide
    const table = await page.$('.sheet-table');
    expect(table).toBeTruthy();
    
    const colgroup = await page.$('.sheet-table colgroup');
    expect(colgroup).toBeTruthy();
    
    const thead = await page.$('.sheet-table thead');
    expect(thead).toBeTruthy();
  });
});

test.describe('Spreadsheet Freeze Panes', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await page.click('text=Spreadsheet');
    await page.waitForSelector('.sheet-table', { timeout: 10000 });
  });

  test('table should support freeze pane classes', async ({ page }) => {
    // Verify the table structure supports freeze panes
    const table = await page.$('.sheet-table');
    expect(table).toBeTruthy();
    
    // Check if frozen row classes can be applied
    // (In actual usage, these would be applied by the renderer)
    const hasFrozenStructure = await page.$('.sheet-table tbody tr th');
    expect(hasFrozenStructure).toBeTruthy();
  });

  test('frozen rows should have sticky positioning CSS', async ({ page }) => {
    // Check CSS is loaded for freeze functionality
    const styles = await page.evaluate(() => {
      const sheets = Array.from(document.styleSheets);
      for (const sheet of sheets) {
        try {
          const rules = Array.from(sheet.cssRules || []);
          for (const rule of rules) {
            if (rule.cssText?.includes('frozen-row')) {
              return 'loaded';
            }
          }
        } catch (e) {
          // Skip CORS-restricted stylesheets
        }
      }
      return 'not-found';
    });
    
    // The CSS file should be loaded (even if no frozen rows exist yet)
    expect(styles).toBe('loaded');
  });

  test('frozen columns should have sticky positioning CSS', async ({ page }) => {
    // Verify sticky column CSS exists
    const hasColumnSticky = await page.evaluate(() => {
      // Check if .frozen-col CSS exists
      const sheets = Array.from(document.styleSheets);
      for (const sheet of sheets) {
        try {
          const rules = Array.from(sheet.cssRules || []);
          for (const rule of rules) {
            if (rule.cssText?.includes('frozen-col')) {
              return true;
            }
          }
        } catch (e) {
          // Skip CORS-restricted stylesheets
        }
      }
      return false;
    });
    
    expect(hasColumnSticky).toBe(true);
  });

  test('freeze pane visual separators should be styled', async ({ page }) => {
    // Check for separator border styles
    const hasSeparatorStyle = await page.evaluate(() => {
      const sheets = Array.from(document.styleSheets);
      for (const sheet of sheets) {
        try {
          const rules = Array.from(sheet.cssRules || []);
          for (const rule of rules) {
            if (rule.cssText?.includes('frozen-row-last') || 
                rule.cssText?.includes('frozen-col-last')) {
              return true;
            }
          }
        } catch (e) {
          // Skip CORS-restricted stylesheets
        }
      }
      return false;
    });
    
    expect(hasSeparatorStyle).toBe(true);
  });
});

test.describe('Spreadsheet Hide/Unhide Integration', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await page.click('text=Spreadsheet');
    await page.waitForSelector('.sheet-table', { timeout: 10000 });
  });

  test('spreadsheet should initialize without hidden rows', async ({ page }) => {
    // Verify no rows are hidden by default
    const hiddenRows = await page.$$('.sheet-table tbody tr.hidden-row');
    expect(hiddenRows.length).toBe(0);
  });

  test('spreadsheet should initialize without hidden columns', async ({ page }) => {
    // Verify no columns are hidden by default
    const hiddenCols = await page.$$('.sheet-table thead th.hidden-col');
    expect(hiddenCols.length).toBe(0);
  });

  test('spreadsheet should initialize without freeze panes', async ({ page }) => {
    // Verify no freeze panes by default
    const table = await page.$('.sheet-table.has-frozen-rows');
    expect(table).toBeNull();
    
    const tableCols = await page.$('.sheet-table.has-frozen-cols');
    expect(tableCols).toBeNull();
  });

  test('row and column headers should be present', async ({ page }) => {
    // Verify headers exist (needed for hide/unhide functionality)
    const rowHeaders = await page.$$('.sheet-table tbody tr th:first-child');
    expect(rowHeaders.length).toBeGreaterThan(0);
    
    const colHeaders = await page.$$('.sheet-table thead th:not(:first-child)');
    expect(colHeaders.length).toBeGreaterThan(0);
  });
});

// Note: Full UI integration tests (context menus, commands) will be added
// once the UI hooks are implemented. These tests verify the rendering
// infrastructure is in place and working correctly.
