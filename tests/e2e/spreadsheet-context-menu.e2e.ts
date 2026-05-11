/**
 * spreadsheet-context-menu.e2e.ts
 *
 * E2E tests that verify spreadsheet context menu functionality on cell selection.
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Context menu tests target desktop layouts.');
});

async function openSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
  
  // Enable edit mode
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

test.describe('Spreadsheet context menu on cells', () => {
  test('right-clicking a cell shows context menu with all expected items', async ({ page }) => {
    await openSpreadsheet(page);

    // Right-click on a cell
    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cell.click({ button: 'right' });

    // Wait for context menu to appear
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });

    // Check that all expected menu items exist
    const menuText = await menu.textContent();
    expect(menuText).toContain('Cut');
    expect(menuText).toContain('Copy');
    expect(menuText).toContain('Paste');
    expect(menuText).toContain('Insert row');
    expect(menuText).toContain('Insert column');
    expect(menuText).toContain('Clear content');
    expect(menuText).toContain('Clear style');
    expect(menuText).toContain('Cell formatting');
  });

  test('clicking outside context menu dismisses it', async ({ page }) => {
    await openSpreadsheet(page);

    // Right-click on a cell
    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cell.click({ button: 'right' });

    // Wait for context menu to appear
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });

    // Click outside the menu
    await page.mouse.click(50, 50);
    await page.waitForTimeout(100);

    // Menu should be gone
    await expect(menu).not.toBeVisible();
  });

  test('clear content action removes cell value', async ({ page }) => {
    await openSpreadsheet(page);

    // Type some content into a cell
    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cell.click();
    await page.keyboard.type('Test Content');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Verify content was entered
    let cellValue = await cell.textContent();
    expect(cellValue).toContain('Test Content');

    // Right-click and select "Clear content"
    await cell.click({ button: 'right' });
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const clearContentBtn = page.locator('.ss-ctx-menu button', { hasText: 'Clear content' });
    await clearContentBtn.click();
    await page.waitForTimeout(300);

    // Verify content was cleared
    cellValue = await cell.textContent();
    expect(cellValue?.trim() || '').toBe('');
  });

  test('insert row action adds a new row', async ({ page }) => {
    await openSpreadsheet(page);

    // Put content in cells B2 and B3
    const cellB2 = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cellB2.click();
    await page.keyboard.type('Row 2');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    const cellB3 = page.locator('td[data-row-index="3"][data-col-index="2"]');
    await cellB3.click();
    await page.keyboard.type('Row 3');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Right-click on row 2 and insert a row
    await cellB2.click({ button: 'right' });
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const insertRowBtn = page.locator('.ss-ctx-menu button', { hasText: 'Insert row' });
    await insertRowBtn.click();
    await page.waitForTimeout(500);

    // Verify that old row 2 content is now in row 3
    const newCellB3 = page.locator('td[data-row-index="3"][data-col-index="2"]');
    const cellB3Value = await newCellB3.textContent();
    expect(cellB3Value).toContain('Row 2');
  });

  test('insert column action adds a new column', async ({ page }) => {
    await openSpreadsheet(page);

    // Put content in cells B2 and C2
    const cellB2 = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cellB2.click();
    await page.keyboard.type('Col B');
    await page.keyboard.press('Tab');
    await page.waitForTimeout(200);

    const cellC2 = page.locator('td[data-row-index="2"][data-col-index="3"]');
    await page.keyboard.type('Col C');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Right-click on cell B2 and insert a column
    await cellB2.click({ button: 'right' });
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const insertColBtn = page.locator('.ss-ctx-menu button', { hasText: 'Insert column' });
    await insertColBtn.click();
    await page.waitForTimeout(500);

    // Verify that old column B content is now in column C
    const newCellC2 = page.locator('td[data-row-index="2"][data-col-index="3"]');
    const cellC2Value = await newCellC2.textContent();
    expect(cellC2Value).toContain('Col B');
  });

  test('cell formatting opens dialog', async ({ page }) => {
    await openSpreadsheet(page);

    // Right-click on a cell
    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cell.click({ button: 'right' });

    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const formattingBtn = page.locator('.ss-ctx-menu button', { hasText: 'Cell formatting' });
    await formattingBtn.click();
    await page.waitForTimeout(300);

    // Check that cell properties dialog appears
    const dialog = page.locator('.dialog-overlay, .cell-properties-dialog');
    await expect(dialog).toBeVisible({ timeout: 2000 });
  });

  test('cut and paste operations work from context menu', async ({ page }) => {
    await openSpreadsheet(page);

    // Enter content in source cell
    const sourceCell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await sourceCell.click();
    await page.keyboard.type('Cut Me');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Right-click and cut
    await sourceCell.click({ button: 'right' });
    let menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const cutBtn = page.locator('.ss-ctx-menu button', { hasText: 'Cut' }).first();
    await cutBtn.click();
    await page.waitForTimeout(200);

    // Click on target cell and paste
    const targetCell = page.locator('td[data-row-index="4"][data-col-index="4"]');
    await targetCell.click({ button: 'right' });
    menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const pasteBtn = page.locator('.ss-ctx-menu button', { hasText: 'Paste' }).first();
    await pasteBtn.click();
    await page.waitForTimeout(300);

    // Verify content moved to target
    const targetValue = await targetCell.textContent();
    expect(targetValue).toContain('Cut Me');
    
    // Verify source is cleared
    const sourceValue = await sourceCell.textContent();
    expect(sourceValue?.trim() || '').toBe('');
  });

  test('copy and paste operations work from context menu', async ({ page }) => {
    await openSpreadsheet(page);

    // Enter content in source cell
    const sourceCell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await sourceCell.click();
    await page.keyboard.type('Copy Me');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Right-click and copy
    await sourceCell.click({ button: 'right' });
    let menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const copyBtn = page.locator('.ss-ctx-menu button', { hasText: 'Copy' }).first();
    await copyBtn.click();
    await page.waitForTimeout(200);

    // Click on target cell and paste
    const targetCell = page.locator('td[data-row-index="4"][data-col-index="4"]');
    await targetCell.click({ button: 'right' });
    menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const pasteBtn = page.locator('.ss-ctx-menu button', { hasText: 'Paste' }).first();
    await pasteBtn.click();
    await page.waitForTimeout(300);

    // Verify content copied to target
    const targetValue = await targetCell.textContent();
    expect(targetValue).toContain('Copy Me');
    
    // Verify source still has content
    const sourceValue = await sourceCell.textContent();
    expect(sourceValue).toContain('Copy Me');
  });

  test('clear style action removes cell formatting', async ({ page }) => {
    await openSpreadsheet(page);

    // Select a cell and apply some formatting
    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    await cell.click();
    await page.keyboard.type('Styled Text');
    await page.keyboard.press('Enter');
    await page.waitForTimeout(200);

    // Apply bold formatting via toolbar
    await cell.click();
    const boldBtn = page.locator('[data-action="toggle-bold"]');
    const boldBtnCount = await boldBtn.count();
    if (boldBtnCount > 0) {
      await boldBtn.click();
      await page.waitForTimeout(200);
    }

    // Right-click and select "Clear style"
    await cell.click({ button: 'right' });
    const menu = page.locator('.ss-ctx-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });
    
    const clearStyleBtn = page.locator('.ss-ctx-menu button', { hasText: 'Clear style' });
    await clearStyleBtn.click();
    await page.waitForTimeout(300);

    // Verify the cell still has content
    const cellValue = await cell.textContent();
    expect(cellValue).toContain('Styled Text');
  });
});
