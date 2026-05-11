/**
 * toolbar-insert-section.e2e.ts
 *
 * Playwright tests verifying the word toolbar insert section:
 * - Header and Footer buttons are absent
 * - Insert Link is rendered as an icon-button (SVG icon, no text label)
 * - Edit-link and Remove-link icon buttons are absent
 */
import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word insert toolbar coverage targets non-mobile layouts.');
});

test.beforeEach(async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.waitForSelector('.docx-page-body', { timeout: 10_000 });
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
});

test('Header and Footer buttons are not present in the toolbar', async ({ page }) => {
  await expect(page.getByRole('button', { name: 'Header' })).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Footer' })).toHaveCount(0);
});

test('Cover button is not present in the insert toolbar', async ({ page }) => {
  await expect(page.locator('[data-item-id="word-insert-cover-page"]')).toHaveCount(0);
  await expect(page.getByRole('button', { name: 'Cover' })).toHaveCount(0);
});

test('Insert link is rendered as an icon-button with an SVG icon', async ({ page }) => {
  const linkBtn = page.locator('[data-item-id="word-add-link"]');
  await expect(linkBtn).toBeVisible();
  // Must contain an SVG (icon-button), not plain text "+"
  await expect(linkBtn.locator('svg')).toBeVisible();
  // The old plain-text label "+ Link" should not appear
  await expect(page.getByRole('button', { name: '+ Link' })).toHaveCount(0);
});

test('Edit-link and Remove-link icon buttons are not present in the toolbar', async ({ page }) => {
  await expect(page.locator('[data-item-id="word-edit-link"]')).toHaveCount(0);
  await expect(page.locator('[data-item-id="word-remove-link"]')).toHaveCount(0);
});
