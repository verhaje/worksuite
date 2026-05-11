import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Spreadsheet selection overlay resize checks target non-mobile layouts.');
});

async function openNewSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

async function enableEditMode(page: Page): Promise<void> {
  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
  if (await editOffBtn.count()) {
    await editOffBtn.click();
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3_000 });
  } else {
    await page.keyboard.press('Escape');
  }
}

test('selection overlay resizes when column width changes', async ({ page }) => {
  await openNewSpreadsheet(page);
  await enableEditMode(page);

  await page.click('td[data-row-index="2"][data-col-index="1"]');
  const overlay = page.locator('.selection-overlay');
  await expect(overlay).toBeVisible();

  const before = await overlay.boundingBox();
  expect(before).not.toBeNull();

  // Resize is now handled via event delegation on the table — no DOM handle
  // element is added per column. Instead we hover near the right edge of the
  // first data column header (within EDGE_THRESHOLD = 6px) to trigger the
  // col-resize cursor, then drag.
  const firstDataTh = page.locator('thead th').nth(1);
  await expect(firstDataTh).toBeVisible();
  const thBox = await firstDataTh.boundingBox();
  expect(thBox).not.toBeNull();

  if (!thBox) {
    throw new Error('Column header bounding box is missing');
  }

  // Position 3px from the right edge — within the 6px threshold.
  const edgeX = thBox.x + thBox.width - 3;
  const midY = thBox.y + thBox.height / 2;

  await page.mouse.move(edgeX, midY);
  await page.mouse.down();
  await page.mouse.move(edgeX + 60, midY);
  await page.mouse.up();

  const after = await overlay.boundingBox();
  expect(after).not.toBeNull();
  expect((after?.width ?? 0) - (before?.width ?? 0)).toBeGreaterThan(20);
});
