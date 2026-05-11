import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word image insertion coverage targets non-mobile layouts.');
});

// Default content width = 816 − 96 − 96 = 624 px.
const MAX_CONTENT_WIDTH = 624;

test('inserted image is scaled down to fit the page content width', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Image' }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');

  const imageWrapper = page.locator('[data-doc-type="image"]');
  await expect(imageWrapper).toHaveCount(1);

  // The wrapper width should equal the max content width.
  const wrapperWidth = await imageWrapper.evaluate((el: HTMLElement) => el.offsetWidth);
  expect(wrapperWidth).toBeLessThanOrEqual(MAX_CONTENT_WIDTH);

  const img = imageWrapper.locator('img');
  const imgHeight = await img.evaluate((el: HTMLImageElement) => el.offsetHeight);
  expect(imgHeight).toBeGreaterThan(0);
});
