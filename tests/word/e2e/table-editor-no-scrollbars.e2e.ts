import { expect, test } from '@playwright/test';

test('double-click on a Word table does not open the shared table editor', async ({ page }, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word table insertion checks rely on non-mobile ribbon layout.');
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '3 × 3 table' }).click();

  const tableWrapper = page.locator('[data-doc-path="1"][data-doc-type="table"]').first();
  await expect(tableWrapper).toBeVisible();

  const hasHorizontalOverflow = await tableWrapper.evaluate(
    (el) => el.scrollWidth - el.clientWidth > 1,
  );
  expect(hasHorizontalOverflow).toBe(false);
  const overflowX = await tableWrapper.evaluate((el) => window.getComputedStyle(el).overflowX);
  expect(overflowX).toBe('visible');

  await page.locator('[data-doc-path="1.0.0"]').dblclick({ force: true });
  await expect(page.locator('.table-editor')).toHaveCount(0);
  await expect(tableWrapper).toBeVisible();
});
