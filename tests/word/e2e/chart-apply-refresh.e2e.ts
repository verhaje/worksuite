import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word chart insertion coverage targets non-mobile layouts.');
});

test('applying chart changes refreshes the chart view in Word', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  await page.locator('[data-item-id="word-insert-chart"]').click();

  const chart = page.locator('.docx-chart[data-user-chart="true"]').first();
  await expect(chart).toBeVisible();

  const beforeDataUrl = await chart.locator('canvas').evaluate((el) => (el as HTMLCanvasElement).toDataURL());

  await chart.dblclick();
  const dialog = page.locator('.static-chart-config-dialog');
  await expect(dialog).toBeVisible();

  await dialog.getByRole('button', { name: 'Pie' }).click();
  await dialog.getByRole('button', { name: 'Apply' }).click();
  await expect(dialog).toHaveCount(0);

  const refreshedChart = page.locator('.docx-chart[data-user-chart="true"]').first();
  const afterDataUrl = await refreshedChart.locator('canvas').evaluate((el) => (el as HTMLCanvasElement).toDataURL());

  expect(afterDataUrl).not.toBe(beforeDataUrl);
});
