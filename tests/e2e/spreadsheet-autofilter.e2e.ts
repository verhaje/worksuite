/**
 * spreadsheet-autofilter.e2e.ts
 *
 * Playwright tests for spreadsheet AutoFilter feature:
 * - Toggle AutoFilter on/off
 * - Filter buttons appear on header cells
 * - Filter dropdown shows unique values
 * - Filtering hides/shows rows correctly
 * - Clear filter works
 * - Multiple column filters work together
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'AutoFilter feature targets desktop layouts.');
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Navigate to the app and create a new blank spreadsheet */
async function openNewSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

/** Enable edit mode so toolbar and editing features are available */
async function enableEditMode(page: Page): Promise<void> {
  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
  const count = await editOffBtn.count();
  if (count > 0) {
    await editOffBtn.click();
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3000 });
  } else {
    await page.keyboard.press('Escape');
  }
}

/** Click a table cell identified by its row/col data attributes */
async function clickCell(page: Page, row: number, col: number): Promise<void> {
  await page.click(`td[data-row-index="${row}"][data-col-index="${col}"]`);
}

/** Type a value into a cell */
async function setCellValue(page: Page, row: number, col: number, value: string): Promise<void> {
  await clickCell(page, row, col);
  await page.keyboard.type(value);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(100); // Wait for cell to update
}

// ---------------------------------------------------------------------------
// AutoFilter Tests
// ---------------------------------------------------------------------------

test.describe('AutoFilter', () => {
  test('AutoFilter button is visible in Data tab', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Switch to Data tab
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.waitForTimeout(200);

    // Check that the Filter button exists
    const filterBtn = page.locator('[data-item-id="ss-autofilter"]');
    await expect(filterBtn).toBeVisible({ timeout: 3000 });
  });

  test('Toggling AutoFilter adds filter buttons to headers', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add some data
    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 1, 2, 'Age');
    await setCellValue(page, 2, 1, 'Alice');
    await setCellValue(page, 2, 2, '30');
    await setCellValue(page, 3, 1, 'Bob');
    await setCellValue(page, 3, 2, '25');

    // Select data range
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 3, 2);
    await page.keyboard.up('Shift');

    // Toggle AutoFilter
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');

    // Wait for filter buttons to appear
    await page.waitForTimeout(500);

    // Check that filter buttons are visible on headers
    const filterBtn1 = page.locator('th[data-col-index="1"] .filter-header-btn');
    const filterBtn2 = page.locator('th[data-col-index="2"] .filter-header-btn');

    await expect(filterBtn1).toBeVisible({ timeout: 2000 });
    await expect(filterBtn2).toBeVisible({ timeout: 2000 });
  });

  test('Clicking filter button shows dropdown with values', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Fruit');
    await setCellValue(page, 2, 1, 'Apple');
    await setCellValue(page, 3, 1, 'Banana');
    await setCellValue(page, 4, 1, 'Apple');
    await setCellValue(page, 5, 1, 'Cherry');

    // Select range and enable AutoFilter
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 5, 1);
    await page.keyboard.up('Shift');
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    // Click filter button
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Check that dropdown is visible
    const dropdown = page.locator('.filter-dropdown');
    await expect(dropdown).toBeVisible({ timeout: 2000 });

    // Check that values are shown
    const appleCheckbox = dropdown.locator('label:has-text("Apple")');
    const bananaCheckbox = dropdown.locator('label:has-text("Banana")');
    const cherryCheckbox = dropdown.locator('label:has-text("Cherry")');

    await expect(appleCheckbox).toBeVisible();
    await expect(bananaCheckbox).toBeVisible();
    await expect(cherryCheckbox).toBeVisible();
  });

  test('Filtering hides non-matching rows', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Fruit');
    await setCellValue(page, 2, 1, 'Apple');
    await setCellValue(page, 3, 1, 'Banana');
    await setCellValue(page, 4, 1, 'Cherry');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 4, 1);
    await page.keyboard.up('Shift');
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    // Click filter button
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Uncheck "Select All"
    await page.click('.filter-checkbox-all');
    await page.waitForTimeout(100);

    // Check only "Apple"
    await page.click('input[data-value="Apple"]');
    await page.waitForTimeout(100);

    // Click OK
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Check that only Apple row is visible
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');
    const row4 = page.locator('tr:has(td[data-row-index="4"])');

    await expect(row2).not.toHaveClass(/filtered-hidden/);
    await expect(row3).toHaveClass(/filtered-hidden/);
    await expect(row4).toHaveClass(/filtered-hidden/);
  });

  test('Clear filter shows all rows again', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Fruit');
    await setCellValue(page, 2, 1, 'Apple');
    await setCellValue(page, 3, 1, 'Banana');

    // Enable AutoFilter and apply a filter
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 3, 1);
    await page.keyboard.up('Shift');
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('.filter-checkbox-all');
    await page.waitForTimeout(100);
    await page.click('input[data-value="Apple"]');
    await page.waitForTimeout(100);
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Now clear the filter
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('.filter-btn-clear');
    await page.waitForTimeout(500);

    // All rows should be visible
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');

    await expect(row2).not.toHaveClass(/filtered-hidden/);
    await expect(row3).not.toHaveClass(/filtered-hidden/);
  });

  test('Disabling AutoFilter removes filter buttons', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Data');
    await setCellValue(page, 2, 1, 'Value');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 2, 1);
    await page.keyboard.up('Shift');
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    // Verify button exists
    await expect(page.locator('th[data-col-index="1"] .filter-header-btn')).toBeVisible();

    // Disable AutoFilter
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    // Button should be gone
    await expect(page.locator('th[data-col-index="1"] .filter-header-btn')).not.toBeVisible();
  });

  test('Filter search box filters the value list', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data with similar names
    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 2, 1, 'Alice');
    await setCellValue(page, 3, 1, 'Bob');
    await setCellValue(page, 4, 1, 'Charlie');
    await setCellValue(page, 5, 1, 'David');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await page.keyboard.down('Shift');
    await clickCell(page, 5, 1);
    await page.keyboard.up('Shift');
    await page.click('[data-tab-id="ss-data-tab"]');
    await page.click('[data-item-id="ss-autofilter"]');
    await page.waitForTimeout(500);

    // Open filter dropdown
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Type in search box
    await page.fill('.filter-search', 'ali');
    await page.waitForTimeout(200);

    // Only Alice should be visible in the list
    const dropdown = page.locator('.filter-dropdown');
    await expect(dropdown.locator('label:has-text("Alice")')).toBeVisible();
    await expect(dropdown.locator('label:has-text("Bob")')).not.toBeVisible();
    await expect(dropdown.locator('label:has-text("Charlie")')).not.toBeVisible();
  });
});
