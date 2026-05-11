import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word insert/delete interaction coverage targets non-mobile layouts.');
});

test('Delete key removes selected image, shape, chart, and table elements', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Image' }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');

  const image = page.locator('[data-doc-type="image"]').first();
  await expect(image).toBeVisible();
  await image.click();
  await page.keyboard.press('Delete');
  await expect(page.locator('[data-doc-type="image"]')).toHaveCount(0);

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Shapes' }).click();
  await page.locator('.shape-picker-btn').first().click();
  const shape = page.locator('[data-doc-type="shape"]').first();
  await expect(shape).toBeVisible();
  await shape.click();
  await page.keyboard.press('Delete');
  await expect(page.locator('[data-doc-type="shape"]')).toHaveCount(0);

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.locator('[data-item-id="word-insert-chart"]').click();
  const chart = page.locator('[data-doc-type="chart"]').first();
  await expect(chart).toBeVisible();
  await chart.click();
  await page.keyboard.press('Delete');
  await expect(page.locator('[data-doc-type="chart"]')).toHaveCount(0);

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '3 × 3 table' }).click();
  const table = page.locator('[data-doc-type="table"]').first();
  await expect(table).toBeVisible();
  await table.click({ force: true });
  await page.keyboard.press('Delete');
  await expect(page.locator('[data-doc-type="table"]')).toHaveCount(0);
});
