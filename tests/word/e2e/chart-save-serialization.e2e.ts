import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word chart insertion coverage targets non-mobile layouts.');
});

test('saving a Word document with a chart keeps the chart rendered in the editor', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  await page.locator('[data-item-id="word-insert-chart"]').click();
  const chart = page.locator('.docx-chart[data-user-chart="true"]').first();
  await expect(chart).toBeVisible();

  await page.getByRole('button', { name: 'Menu' }).click();
  await page.getByRole('menuitem', { name: 'Save' }).click();
  await expect(chart).toBeVisible();
});
