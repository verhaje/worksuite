import { expect, test, type Page } from '@playwright/test';

async function openNewPresentation(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-pptx"]');
  await page.waitForSelector('.slides-content', { timeout: 10000 });
}

async function enableEditMode(page: Page): Promise<void> {
  await page.getByRole('button', { name: 'Menu' }).click();
  const editItem = page.getByRole('menuitem', { name: /Edit:/i }).first();
  const label = (await editItem.innerText()).trim();
  if (label.includes('Edit: Off')) {
    await editItem.click();
  } else {
    await page.keyboard.press('Escape');
  }

}

test('double-click in Slides does not open the shared table editor', async ({ page }) => {
  await openNewPresentation(page);
  await enableEditMode(page);

  const firstShape = page.locator('.slide-shape').first();
  await expect(firstShape).toBeVisible();

  await firstShape.dblclick({ force: true });
  await expect(page.locator('.table-editor')).toHaveCount(0);
  await expect(firstShape).toBeVisible();
});
