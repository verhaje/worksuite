import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word shape interaction coverage targets non-mobile layouts.');
});

test('shows shape context tools after selecting a shape', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  await page.locator('[data-item-id="word-insert-shape"]').click();
  await page.locator('.shape-picker-btn').first().click();

  const shape = page.locator('[data-doc-type="shape"]').first();
  await expect(shape).toBeVisible();
  await shape.click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-shape-tab"]').click();

  await expect(page.locator('[data-item-id="word-shape-fill"]:visible')).toBeVisible();
  await expect(page.locator('[data-item-id="word-shape-border-color"]:visible')).toBeVisible();
  const borderStyleSelect = page.locator('[data-item-id="word-shape-border-style"]:visible');
  await expect(borderStyleSelect).toBeVisible();
});
