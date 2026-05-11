/**
 * spreadsheet-rich-text.e2e.ts
 *
 * Playwright tests for rich text rendering in the spreadsheet.
 * Uses tests/spreadsheet/fixtures/rich-text.xlsx which contains:
 *   A1 – plain text "Hello"
 *   A2 – rich text: "Bold " (bold) + "Italic" (italic) via shared string
 *   A3 – number 42
 */
import { test, expect, type Page } from '@playwright/test';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Spreadsheet grid rendering checks target non-mobile layouts.');
});

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const XLSX_PATH = path.resolve(__dirname, '../spreadsheet/fixtures/rich-text.xlsx');

async function loadRichTextWorkbook(page: Page): Promise<void> {
  await page.goto('/');
  const fileInput = page.locator('.open-file-input');
  await fileInput.setInputFiles(XLSX_PATH);
  await page.waitForSelector('.sheet-table', { timeout: 20_000 });
}

// ── Plain cell rendering ─────────────────────────────────────────────────────

test.describe('Rich text spreadsheet rendering', () => {
  test('plain text cell A1 shows "Hello" as plain text', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    await expect(cell).toBeVisible();
    await expect(cell).toContainText('Hello');
  });

  test('plain number cell A3 shows 42', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="3"][data-col-index="1"]');
    await expect(cell).toBeVisible();
    await expect(cell).toContainText('42');
  });

  test('rich text cell A2 renders as multiple <span> elements', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="2"][data-col-index="1"]');
    await expect(cell).toBeVisible();

    // Cell should contain at least one <span> for the runs
    const spans = cell.locator('span');
    await expect(spans).toHaveCount(2);
  });

  test('rich text cell A2 bold span has font-weight bold', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="2"][data-col-index="1"]');

    // First run should be "Bold " with font-weight: bold
    const boldSpan = cell.locator('span').first();
    await expect(boldSpan).toContainText('Bold');
    const fontWeight = await boldSpan.evaluate(
      (el) => window.getComputedStyle(el).fontWeight,
    );
    // font-weight:bold is either "bold" or "700"
    expect(['bold', '700']).toContain(fontWeight);
  });

  test('rich text cell A2 italic span has font-style italic', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="2"][data-col-index="1"]');

    // Second run should be "Italic" with font-style: italic
    const italicSpan = cell.locator('span').nth(1);
    await expect(italicSpan).toContainText('Italic');
    const fontStyle = await italicSpan.evaluate(
      (el) => window.getComputedStyle(el).fontStyle,
    );
    expect(fontStyle).toBe('italic');
  });

  test('full text content of A2 is "Bold Italic"', async ({ page }) => {
    await loadRichTextWorkbook(page);
    const cell = page.locator('td[data-row-index="2"][data-col-index="1"]');
    const text = await cell.textContent();
    expect(text?.trim()).toBe('Bold Italic');
  });
});
