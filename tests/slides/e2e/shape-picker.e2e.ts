import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Shape picker coverage targets non-mobile layouts.');
});

async function openSlidesInsertTab(page: import('@playwright/test').Page): Promise<void> {
  await page.locator('.toolbar-ribbon-tab[data-tab-id="slides-insert-tab"]').click();
}

test.describe('Shape Picker', () => {
  test('shows all shape categories including new ones', async ({ page }) => {
    await page.goto('/');
    await page.click('[data-action="new-pptx"]');
    await page.waitForSelector('.slides-content', { timeout: 10_000 });

    await openSlidesInsertTab(page);
    await page.locator('[data-item-id="slides-add-shape"]').click();

    const panel = page.locator('.shape-picker-panel');
    await expect(panel).toBeVisible();

    const categoryTitles = page.locator('.shape-picker-category__title');
    const texts = await categoryTitles.allTextContents();

    expect(texts).toContain('Basic');
    expect(texts).toContain('Arrows');
    expect(texts).toContain('Stars & Banners');
    expect(texts).toContain('Callouts');
    expect(texts).toContain('Flowchart');
    expect(texts).toContain('3D & Misc');
  });

  test('shape picker contains new shapes: heptagon, upDownArrow, lightning, flowchart shapes', async ({ page }) => {
    await page.goto('/');
    await page.click('[data-action="new-pptx"]');
    await page.waitForSelector('.slides-content', { timeout: 10_000 });

    await openSlidesInsertTab(page);
    await page.locator('[data-item-id="slides-add-shape"]').click();

    const panel = page.locator('.shape-picker-panel');
    await expect(panel).toBeVisible();

    await expect(page.locator('.shape-picker-btn[aria-label="Heptagon"]')).toBeVisible();
    await expect(page.locator('.shape-picker-btn[aria-label="Up-Down Arrow"]')).toBeVisible();
    await expect(page.locator('.shape-picker-btn[aria-label="Lightning Bolt"]')).toBeVisible();
    await expect(page.locator('.shape-picker-btn[aria-label="Process"]')).toBeVisible();
    await expect(page.locator('.shape-picker-btn[aria-label="Decision"]')).toBeVisible();
    await expect(page.locator('.shape-picker-btn[aria-label="Cone"]')).toBeVisible();
  });

  test('inserting a flowchart shape creates a shape on the slide', async ({ page }) => {
    await page.goto('/');
    await page.click('[data-action="new-pptx"]');
    await page.waitForSelector('.slides-content', { timeout: 10_000 });

    await openSlidesInsertTab(page);
    await page.locator('[data-item-id="slides-add-shape"]').click();
    await page.locator('.shape-picker-btn[aria-label="Decision"]').click();

    const shape = page.locator('.slide-shape, [data-shape-type]').first();
    await expect(shape).toBeVisible({ timeout: 5_000 });
  });
});
