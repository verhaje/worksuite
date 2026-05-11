/**
 * spreadsheet-save-and-reload.e2e.ts
 *
 * Creates a new spreadsheet, enters values (text, numbers, and a formula) into
 * cells, saves the workbook as .xlsx, re-opens the downloaded file, and verifies
 * that every cell value survived the round-trip.
 */
import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';

interface SavedSpreadsheet {
  fileName: string;
  buffer: Buffer;
}

// ─── helpers ─────────────────────────────────────────────────────────────────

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
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3_000 });
  } else {
    // Already in edit mode – close the dropdown
    await page.keyboard.press('Escape');
  }
}

/**
 * Click a cell to select it (and focus the formula bar), type a value, then
 * press Enter to commit.
 */
async function enterCellValue(
  page: Page,
  row: number,
  col: number,
  value: string,
): Promise<void> {
  await page.click(`td[data-row-index="${row}"][data-col-index="${col}"]`);
  // After clicking, the formula-input is focused; type the value there.
  const formulaInput = page.locator('.formula-input');
  await formulaInput.fill(value);
  await page.keyboard.press('Enter');
}

async function saveSpreadsheet(page: Page): Promise<SavedSpreadsheet> {
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 120_000 }),
    (async () => {
      await page.getByRole('button', { name: 'Menu' }).click();
      await page.getByRole('menuitem', { name: 'Save' }).click();
      const dialog = page.getByRole('dialog', { name: /Save Spreadsheet/i });
      await expect(dialog).toBeVisible({ timeout: 120_000 });
      await dialog.getByLabel('File name').fill('spreadsheet-save-and-reload.xlsx');
      await dialog.getByRole('button', { name: 'Download' }).click();
    })(),
  ]);

  const downloadPath = await download.path();
  expect(downloadPath).not.toBeNull();
  const bytes = await readFile(downloadPath!);

  return {
    fileName: download.suggestedFilename(),
    buffer: Buffer.from(bytes),
  };
}

async function reloadSpreadsheet(page: Page, saved: SavedSpreadsheet): Promise<void> {
  await page.locator('.open-file-input').setInputFiles({
    name: saved.fileName,
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    buffer: saved.buffer,
  });
  await page.waitForSelector('.sheet-table', { timeout: 20_000 });
}

async function getCellText(page: Page, row: number, col: number): Promise<string> {
  const cell = page.locator(`td[data-row-index="${row}"][data-col-index="${col}"]`);
  return ((await cell.textContent()) ?? '').trim();
}

async function expectCellText(page: Page, row: number, col: number, expected: string): Promise<void> {
  await expect
    .poll(() => getCellText(page, row, col), { timeout: 10_000 })
    .toBe(expected);
}

// ─── tests ───────────────────────────────────────────────────────────────────

test.describe('Spreadsheet – save and reload', () => {
  test.describe.configure({ timeout: 180_000 });

  test.beforeEach(async ({ page }, testInfo) => {
    test.skip(
      testInfo.project.name !== 'desktop',
      'Spreadsheet save-and-reload tests run on desktop viewport only.',
    );
  });

  test('text cell value survives save and reload', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await enterCellValue(page, 1, 1, 'Hello World');

    const saved = await saveSpreadsheet(page);
    await reloadSpreadsheet(page, saved);

    await expectCellText(page, 1, 1, 'Hello World');
  });

  test('numeric cell value survives save and reload', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await enterCellValue(page, 1, 1, '42');

    const saved = await saveSpreadsheet(page);
    await reloadSpreadsheet(page, saved);

    await expectCellText(page, 1, 1, '42');
  });

  test('formula computed value survives save and reload', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    // A1 = 10, B1 = =A1*5  →  B1 should render as 50
    await enterCellValue(page, 1, 1, '10');
    await enterCellValue(page, 1, 2, '=A1*5');

    const saved = await saveSpreadsheet(page);
    await reloadSpreadsheet(page, saved);

    await expectCellText(page, 1, 2, '50');
  });

  test('multiple cell values survive save and reload', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await enterCellValue(page, 1, 1, 'Name');
    await enterCellValue(page, 1, 2, 'Score');
    await enterCellValue(page, 2, 1, 'Alice');
    await enterCellValue(page, 2, 2, '95');

    const saved = await saveSpreadsheet(page);
    await reloadSpreadsheet(page, saved);

    await expectCellText(page, 1, 1, 'Name');
    await expectCellText(page, 1, 2, 'Score');
    await expectCellText(page, 2, 1, 'Alice');
    await expectCellText(page, 2, 2, '95');
  });
});
