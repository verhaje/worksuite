/**
 * spreadsheet-advanced-filters.e2e.ts
 *
 * Playwright tests for advanced AutoFilter features:
 * - Text filters (Contains, Begins With, Ends With, etc.)
 * - Number filters (Greater Than, Less Than, Between, etc.)
 * - Sort from filter menu (A→Z, Z→A)
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Advanced filter features target desktop layouts.');
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

async function openNewSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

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

async function clickCell(page: Page, row: number, col: number): Promise<void> {
  await page.click(`td[data-row-index="${row}"][data-col-index="${col}"]`);
}

async function setCellValue(page: Page, row: number, col: number, value: string): Promise<void> {
  await clickCell(page, row, col);
  await page.keyboard.type(value);
  await page.keyboard.press('Enter');
  await page.waitForTimeout(100);
}

async function enableAutoFilter(page: Page): Promise<void> {
  await page.click('[data-tab-id="ss-data-tab"]');
  await page.click('[data-item-id="ss-autofilter"]');
  await page.waitForTimeout(500);
}

// ---------------------------------------------------------------------------
// Advanced Filter Tests
// ---------------------------------------------------------------------------

test.describe('Advanced Filters - Menu', () => {
  test('Filter menu shows when advanced filter is enabled', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 2, 1, 'Alice');
    await setCellValue(page, 3, 1, 'Bob');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Click filter button
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Check for menu items
    const menu = page.locator('.filter-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    await expect(page.locator('[data-action="sort-asc"]')).toBeVisible();
    await expect(page.locator('[data-action="text-filter"]')).toBeVisible();
    await expect(page.locator('[data-action="number-filter"]')).toBeVisible();
  });
});

test.describe('Advanced Filters - Text Filters', () => {
  test('Text filter "Contains" works correctly', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Fruit');
    await setCellValue(page, 2, 1, 'Apple');
    await setCellValue(page, 3, 1, 'Banana');
    await setCellValue(page, 4, 1, 'Pineapple');
    await setCellValue(page, 5, 1, 'Cherry');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open filter menu
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Click Text Filters
    await page.click('[data-action="text-filter"]');
    await page.waitForTimeout(300);

    // Select "Contains" (should be default), enter "app"
    await page.fill('.filter-text-input', 'app');
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Check filtered rows (should show Apple and Pineapple)
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');
    const row4 = page.locator('tr:has(td[data-row-index="4"])');
    const row5 = page.locator('tr:has(td[data-row-index="5"])');

    await expect(row2).not.toHaveClass(/filtered-hidden/);
    await expect(row3).toHaveClass(/filtered-hidden/);
    await expect(row4).not.toHaveClass(/filtered-hidden/);
    await expect(row5).toHaveClass(/filtered-hidden/);
  });

  test('Text filter "Begins With" works correctly', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 2, 1, 'Alice');
    await setCellValue(page, 3, 1, 'Bob');
    await setCellValue(page, 4, 1, 'Alex');
    await setCellValue(page, 5, 1, 'Amanda');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open text filter
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="text-filter"]');
    await page.waitForTimeout(300);

    // Select "Begins With" and enter "Al"
    await page.selectOption('.filter-condition-select', 'beginsWith');
    await page.fill('.filter-text-input', 'Al');
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Check results (Alice and Alex)
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');
    const row4 = page.locator('tr:has(td[data-row-index="4"])');
    const row5 = page.locator('tr:has(td[data-row-index="5"])');

    await expect(row2).not.toHaveClass(/filtered-hidden/);
    await expect(row3).toHaveClass(/filtered-hidden/);
    await expect(row4).not.toHaveClass(/filtered-hidden/);
    await expect(row5).toHaveClass(/filtered-hidden/);
  });
});

test.describe('Advanced Filters - Number Filters', () => {
  test('Number filter "Greater Than" works correctly', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Score');
    await setCellValue(page, 2, 1, '50');
    await setCellValue(page, 3, 1, '100');
    await setCellValue(page, 4, 1, '75');
    await setCellValue(page, 5, 1, '150');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open number filter
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="number-filter"]');
    await page.waitForTimeout(300);

    // Select "Greater Than" and enter 75
    await page.selectOption('.filter-condition-select', 'greaterThan');
    await page.fill('.filter-number-input', '75');
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Check results (100 and 150 should be visible)
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');
    const row4 = page.locator('tr:has(td[data-row-index="4"])');
    const row5 = page.locator('tr:has(td[data-row-index="5"])');

    await expect(row2).toHaveClass(/filtered-hidden/);
    await expect(row3).not.toHaveClass(/filtered-hidden/);
    await expect(row4).toHaveClass(/filtered-hidden/);
    await expect(row5).not.toHaveClass(/filtered-hidden/);
  });

  test('Number filter "Between" works correctly', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Age');
    await setCellValue(page, 2, 1, '20');
    await setCellValue(page, 3, 1, '35');
    await setCellValue(page, 4, 1, '50');
    await setCellValue(page, 5, 1, '60');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open number filter
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="number-filter"]');
    await page.waitForTimeout(300);

    // Select "Between" and enter 30 to 55
    await page.selectOption('.filter-condition-select', 'between');
    await page.waitForTimeout(200);
    await page.fill('.filter-number-input', '30');
    await page.fill('.filter-number-input2', '55');
    await page.click('.filter-btn-ok');
    await page.waitForTimeout(500);

    // Check results (35 and 50 should be visible)
    const row2 = page.locator('tr:has(td[data-row-index="2"])');
    const row3 = page.locator('tr:has(td[data-row-index="3"])');
    const row4 = page.locator('tr:has(td[data-row-index="4"])');
    const row5 = page.locator('tr:has(td[data-row-index="5"])');

    await expect(row2).toHaveClass(/filtered-hidden/);
    await expect(row3).not.toHaveClass(/filtered-hidden/);
    await expect(row4).not.toHaveClass(/filtered-hidden/);
    await expect(row5).toHaveClass(/filtered-hidden/);
  });
});

test.describe('Advanced Filters - Sort', () => {
  test('Sort A→Z sorts data ascending', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 2, 1, 'Charlie');
    await setCellValue(page, 3, 1, 'Alice');
    await setCellValue(page, 4, 1, 'Bob');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open filter menu and sort
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="sort-asc"]');
    await page.waitForTimeout(1000);

    // Check order (should be Alice, Bob, Charlie)
    const cell2 = page.locator('td[data-row-index="2"][data-col-index="1"]');
    const cell3 = page.locator('td[data-row-index="3"][data-col-index="1"]');
    const cell4 = page.locator('td[data-row-index="4"][data-col-index="1"]');

    await expect(cell2).toContainText('Alice');
    await expect(cell3).toContainText('Bob');
    await expect(cell4).toContainText('Charlie');
  });

  test('Sort Z→A sorts data descending', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Add data
    await setCellValue(page, 1, 1, 'Number');
    await setCellValue(page, 2, 1, '10');
    await setCellValue(page, 3, 1, '30');
    await setCellValue(page, 4, 1, '20');

    // Enable AutoFilter
    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open filter menu and sort descending
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="sort-desc"]');
    await page.waitForTimeout(1000);

    // Check order (should be 30, 20, 10)
    const cell2 = page.locator('td[data-row-index="2"][data-col-index="1"]');
    const cell3 = page.locator('td[data-row-index="3"][data-col-index="1"]');
    const cell4 = page.locator('td[data-row-index="4"][data-col-index="1"]');

    await expect(cell2).toContainText('30');
    await expect(cell3).toContainText('20');
    await expect(cell4).toContainText('10');
  });
});

test.describe('Advanced Filters - Navigation', () => {
  test('Back button returns to menu from text filter', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await setCellValue(page, 1, 1, 'Name');
    await setCellValue(page, 2, 1, 'Test');

    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open text filter
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);
    await page.click('[data-action="text-filter"]');
    await page.waitForTimeout(300);

    // Click back
    await page.click('.filter-back-btn');
    await page.waitForTimeout(200);

    // Should be back at menu
    await expect(page.locator('.filter-menu')).toBeVisible();
  });

  test('Can navigate to values view from menu', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await setCellValue(page, 1, 1, 'Data');
    await setCellValue(page, 2, 1, 'A');
    await setCellValue(page, 3, 1, 'B');

    await clickCell(page, 1, 1);
    await enableAutoFilter(page);

    // Open menu
    await page.click('th[data-col-index="1"] .filter-header-btn');
    await page.waitForTimeout(300);

    // Click "Filter by Values"
    await page.click('[data-action="value-filter"]');
    await page.waitForTimeout(300);

    // Should show value list
    await expect(page.locator('.filter-search')).toBeVisible();
    await expect(page.locator('.filter-select-all')).toBeVisible();
  });
});
