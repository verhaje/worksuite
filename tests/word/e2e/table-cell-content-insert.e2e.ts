/**
 * table-cell-content-insert.e2e.ts
 *
 * Playwright tests verifying that images and shapes can be inserted into table cells.
 */
import { expect, test, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word table cell insertion coverage targets non-mobile layouts.');
});

async function openDocWithTable(page: Page): Promise<void> {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '3 × 3 table' }).click();
  await expect(page.locator('[data-doc-type="table"]')).toBeVisible();
}

test('inserts an image into a table cell', async ({ page }) => {
  await openDocWithTable(page);

  // Click the first cell (use specific path, force to bypass row resize handle overlay)
  await page.locator('[data-doc-path="1.0.0"]').click({ force: true });
  await expect(page.locator('[data-doc-path="1.0.0"]')).toBeVisible();

  // Insert an image
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Image' }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');

  // Image should appear inside a table cell
  const imageInCell = page.locator('[data-doc-type="tableCell"] [data-doc-type="image"]');
  await expect(imageInCell).toHaveCount(1);
});

test('inserts a shape into a table cell', async ({ page }) => {
  await openDocWithTable(page);

  // Click the second cell in the first row (force to bypass row resize handle overlay)
  await page.locator('[data-doc-path="1.0.1"]').click({ force: true });
  await expect(page.locator('[data-doc-path="1.0.1"]')).toBeVisible();

  // Open the shape picker and select the first shape
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Shapes' }).click();
  await page.locator('.shape-picker-btn').first().click();

  // Shape should appear inside a table cell
  const shapeInCell = page.locator('[data-doc-type="tableCell"] [data-doc-type="shape"]');
  await expect(shapeInCell).toHaveCount(1);
});
