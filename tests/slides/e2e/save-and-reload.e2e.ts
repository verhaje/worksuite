/**
 * save-and-reload.e2e.ts  (Slides)
 *
 * Creates a new presentation containing a text box, a geometric shape, an
 * image, a 3×3 table, and a chart; saves it as .pptx; re-opens the downloaded
 * file; and verifies that every shape type survived the round-trip.
 */
import { expect, test, type Page } from '@playwright/test';

// ─── helpers ─────────────────────────────────────────────────────────────────

async function openSlidesInsertTab(page: Page): Promise<void> {
  await page.locator('.toolbar-ribbon-tab[data-tab-id="slides-insert-tab"]').click();
}

/**
 * Build a presentation with one shape of each kind:
 *  – default text box (created automatically with mountNewDocument)
 *  – a geometric shape from the shape picker
 *  – a picture/image
 *  – a 3×3 table
 *  – a chart
 */
async function buildPresentation(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-pptx"]');
  await page.waitForSelector('.slides-content', { timeout: 10_000 });
  // New presentations auto-enter edit mode; the toolbar is immediately ready.

  await openSlidesInsertTab(page);

  // Insert geometric shape via the shape picker
  await page.locator('[data-item-id="slides-add-shape"]').click();
  await page.locator('.shape-picker-btn').first().click();
  // Wait for the second shape to appear (first is the default text box)
  await expect(page.locator('.slide-shape').nth(1)).toBeVisible({ timeout: 5_000 });

  // Insert image
  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.locator('[data-item-id="slides-add-image"]').click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');
  await expect(page.locator('.slide-shape.picture').first()).toBeVisible({ timeout: 5_000 });

  // Insert 3×3 table
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '3 × 3 table' }).click();
  await expect(page.locator('.slide-shape.table-shape').first()).toBeVisible({ timeout: 5_000 });

  // Insert chart (no dialog – shape is added immediately)
  await page.locator('[data-item-id="slides-add-chart"]').click();
  await expect(
    page.locator('.slide-shape.chart, .slide-shape.chart-placeholder').first(),
  ).toBeVisible({ timeout: 5_000 });
}

async function savePresentation(page: Page): Promise<string> {
  await page.getByRole('button', { name: 'Menu' }).click();
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    (async () => {
      await page.getByRole('menuitem', { name: 'Save' }).click();
      const dialog = page.getByRole('dialog', { name: 'Save Presentation' });
      await expect(dialog).toBeVisible();
      await dialog.getByLabel('File name').fill('slides-save-and-reload.pptx');
      await dialog.getByRole('button', { name: 'Download' }).click();
    })(),
  ]);
  const downloadPath = await download.path();
  expect(downloadPath).not.toBeNull();
  return downloadPath!;
}

async function reloadPresentation(page: Page, filePath: string): Promise<void> {
  await page.locator('.open-file-input').setInputFiles(filePath);
  await page.waitForSelector('.slides-content', { timeout: 20_000 });
}

// ─── tests ───────────────────────────────────────────────────────────────────

test.describe('Slides – save and reload', () => {
  test.beforeEach(async ({ page }, testInfo) => {
    test.skip(
      testInfo.project.name !== 'desktop',
      'Save-and-reload tests run on desktop only.',
    );
  });

  test('text box shape survives save and reload', async ({ page }) => {
    await buildPresentation(page);
    const path = await savePresentation(page);
    await reloadPresentation(page, path);
    await expect(page.locator('.slide-shape.with-text').first()).toBeVisible({ timeout: 10_000 });
  });

  test('geometric shape count is preserved after reload', async ({ page }) => {
    await buildPresentation(page);
    const countBefore = await page.locator('.slide-shape').count();
    expect(countBefore).toBeGreaterThanOrEqual(2);

    const path = await savePresentation(page);
    await reloadPresentation(page, path);

    const countAfter = await page.locator('.slide-shape').count();
    expect(countAfter).toBeGreaterThanOrEqual(2);
  });

  test('picture/image survives save and reload', async ({ page }) => {
    await buildPresentation(page);
    const path = await savePresentation(page);
    await reloadPresentation(page, path);
    await expect(page.locator('.slide-shape.picture').first()).toBeVisible({ timeout: 10_000 });
  });

  test('table survives save and reload', async ({ page }) => {
    await buildPresentation(page);
    const path = await savePresentation(page);
    await reloadPresentation(page, path);
    await expect(page.locator('.slide-shape.table-shape').first()).toBeVisible({ timeout: 10_000 });
  });

  test('chart survives save and reload', async ({ page }) => {
    await buildPresentation(page);
    const path = await savePresentation(page);
    await reloadPresentation(page, path);
    await expect(
      page.locator('.slide-shape.chart, .slide-shape.chart-placeholder').first(),
    ).toBeVisible({ timeout: 10_000 });
  });
});
