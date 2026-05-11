/**
 * save-and-reload.e2e.ts  (Word)
 *
 * Creates a new Word document containing text with bold/italic styling plus a
 * shape, image, table, and chart; saves it as .docx; re-opens the downloaded
 * file; and verifies that every element and style survived the round-trip.
 */
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

// ─── helpers ─────────────────────────────────────────────────────────────────

async function extractDocumentXml(downloadPath: string): Promise<string> {
  const bytes = await readFile(downloadPath);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('word/document.xml')?.async('string');
  if (!xml) throw new Error('word/document.xml not found in DOCX archive');
  return xml;
}

/**
 * Build a document with:
 *  – paragraph 1: bold text
 *  – paragraph 2: italic text
 *  – an inline shape
 *  – an inline image
 *  – a 3×3 table
 *  – a chart
 */
async function buildDocument(page: Page): Promise<void> {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.waitForSelector('.docx-page-body', { timeout: 10_000 });

  // Bold on the first paragraph
  await page.locator('.docx-page-body p').first().click();
  await page.getByRole('button', { name: 'B', exact: true }).click();

  // Add a second paragraph with italic
  const firstRun = page.locator('[data-doc-path="0.0"]');
  await firstRun.click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await page.locator('[data-doc-path="1.0"]').click();
  await page.getByRole('button', { name: 'I', exact: true }).click();

  // Insert actions live on the Insert ribbon tab.
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  // Insert shape
  await page.locator('[data-item-id="word-insert-shape"]').click();
  await page.locator('.shape-picker-btn').first().click();
  await expect(page.locator('[data-doc-type="shape"]').first()).toBeVisible({ timeout: 5_000 });

  // Insert image
  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Image' }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');
  await expect(page.locator('[data-doc-type="image"]').first()).toBeVisible({ timeout: 5_000 });

  // Insert 3×3 table
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '3 × 3 table' }).click();
  await expect(page.locator('[data-doc-type="table"]').first()).toBeVisible({ timeout: 5_000 });

  // Insert chart
  await page.locator('[data-item-id="word-insert-chart"]').click();
  await expect(page.locator('[data-doc-type="chart"]').first()).toBeVisible({ timeout: 5_000 });
}

async function saveDocument(page: Page): Promise<string> {
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    (async () => {
      await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
      await page.locator('[data-item-id="word-save-docx"]').click();
      const dialog = page.getByRole('dialog', { name: 'Save Word Document' });
      await expect(dialog).toBeVisible();
      await dialog.getByLabel('File name').fill('word-save-and-reload.docx');
      await dialog.getByRole('button', { name: 'Download' }).click();
    })(),
  ]);
  const downloadPath = await download.path();
  expect(downloadPath).not.toBeNull();
  return downloadPath!;
}

async function reloadDocument(page: Page, filePath: string): Promise<void> {
  await page.locator('.open-file-input').setInputFiles(filePath);
  await page.waitForSelector('.docx-document', { timeout: 20_000 });
}

// ─── tests ───────────────────────────────────────────────────────────────────

test.describe('Word – save and reload', () => {
  test.beforeEach(async ({ page }, testInfo) => {
    test.skip(
      testInfo.project.name !== 'desktop',
      'Save-and-reload tests run on desktop only.',
    );
  });

  test('bold styling is preserved in XML after save', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    const xml = await extractDocumentXml(path);
    expect(xml).toContain('<w:b/>');
  });

  test('italic styling is preserved in XML after save', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    const xml = await extractDocumentXml(path);
    expect(xml).toContain('<w:i/>');
  });

  test('shape survives save and reload', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    await reloadDocument(page, path);
    await expect(page.locator('[data-doc-type="shape"]').first()).toBeVisible({ timeout: 10_000 });
  });

  test('image survives save and reload', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    await reloadDocument(page, path);
    await expect(page.locator('[data-doc-type="image"]').first()).toBeVisible({ timeout: 10_000 });
  });

  test('table survives save and reload', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    await reloadDocument(page, path);
    await expect(page.locator('[data-doc-type="table"]').first()).toBeVisible({ timeout: 10_000 });
  });

  test('chart survives save and reload', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    await reloadDocument(page, path);
    await expect(page.locator('[data-doc-type="chart"]').first()).toBeVisible({ timeout: 10_000 });
  });

  test('bold run has font-weight 700 after reload', async ({ page }) => {
    await buildDocument(page);
    const path = await saveDocument(page);
    await reloadDocument(page, path);
    // The first run in the reloaded document was the bold paragraph
    const run = page.locator('[data-doc-type="run"]').first();
    await expect(run).toHaveCSS('font-weight', '700', { timeout: 10_000 });
  });
});
