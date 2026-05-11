/**
 * spreadsheet-cell-cursor.e2e.ts
 *
 * E2E tests that verify spreadsheet cells show the text cursor on hover.
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Spreadsheet cursor/formula bar checks target non-mobile layouts.');
});

async function openSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

test.describe('Spreadsheet cell cursor', () => {
  test('data cells (td) have cursor: text style', async ({ page }) => {
    await openSpreadsheet(page);

    const cursor = await page.evaluate(() => {
      const td = document.querySelector<HTMLElement>('.sheet-table td');
      if (!td) return null;
      return window.getComputedStyle(td).cursor;
    });

    expect(cursor).toBe('text');
  });

  test('header cells (th) do NOT have cursor: text', async ({ page }) => {
    await openSpreadsheet(page);

    const cursor = await page.evaluate(() => {
      // Get the first th that is NOT the corner (first-child) — a column header
      const th = document.querySelector<HTMLElement>('.sheet-table thead th:nth-child(2)');
      if (!th) return null;
      return window.getComputedStyle(th).cursor;
    });

    // Header cells should have auto or default cursor, not text
    expect(cursor).not.toBe('text');
  });
});

test.describe('Spreadsheet cell click updates formula bar', () => {
  test('clicking a cell updates the formula bar input and reference', async ({ page }) => {
    await openSpreadsheet(page);

    // Enable edit mode so the formula bar is editable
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

    // Click a cell and verify the formula bar input is focused
    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    await cell.click();
    await page.waitForTimeout(200);

    // Verify formula-cell-ref shows the selected cell
    const cellRef = await page.evaluate(() => {
      const ref = document.querySelector<HTMLInputElement>('.formula-cell-ref');
      return ref?.value ?? ref?.textContent ?? 'not-found';
    });
    expect(cellRef).toBe('A1');

    // Verify formula input is visible and editable (focus remains on grid selection)
    const formulaBarState = await page.evaluate(() => {
      const input = document.querySelector<HTMLInputElement>('.formula-input');
      return {
        exists: Boolean(input),
        visible: input ? !input.hidden : false,
        disabled: input ? input.disabled : true,
      };
    });
    expect(formulaBarState.exists).toBe(true);
    expect(formulaBarState.visible).toBe(true);
    expect(formulaBarState.disabled).toBe(false);
  });
});
