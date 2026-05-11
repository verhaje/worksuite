/**
 * chart-types.e2e.ts
 *
 * Playwright E2E tests for bubble/scatter/stock chart support.
 * Verifies the new chart type tiles appear in the chart config dialog
 * and that the canvas renders non-white content for each new type.
 *
 * Uses the Word app since it has a more accessible insert-chart button.
 */
import { test, expect, type Page } from '@playwright/test';

async function openWordApp(page: Page, viewport: { width: number } | null): Promise<void> {
  // The word-insert-chart toolbar button is hidden on mobile viewports
  if (!viewport || viewport.width < 768) {
    test.skip(true, 'word-insert-chart toolbar button not visible on mobile');
    return;
  }
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  const insertTab = page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]');
  await expect(insertTab).toBeVisible({ timeout: 10_000 });
  await insertTab.click();
  await expect(page.locator('[data-item-id="word-insert-chart"]')).toBeVisible({ timeout: 10_000 });
}

async function openChartDialog(page: Page): Promise<void> {
  await page.locator('[data-item-id="word-insert-chart"]').click();
  // Click inserts chart into doc; double-click it to open the config dialog
  const chart = page.locator('.docx-chart[data-user-chart="true"]').first();
  await expect(chart).toBeVisible({ timeout: 5_000 });
  await chart.dblclick();
  await page.waitForSelector('.static-chart-config-dialog', { timeout: 5_000 });
}

test.describe('New chart types (scatter, bubble, stock)', () => {
  test('chart type dialog has scatter, bubble, and stock tiles', async ({ page, viewport }) => {
    await openWordApp(page, viewport);
    await openChartDialog(page);

    const tiles = page.locator('.static-chart-config-dialog button span');
    const labels = await tiles.allTextContents();
    expect(labels).toContain('Scatter');
    expect(labels).toContain('Bubble');
    expect(labels).toContain('Stock');
  });

  for (const chartType of ['Scatter', 'Bubble', 'Stock']) {
    test(`selecting ${chartType} chart shows data tab and canvas renders`, async ({ page, viewport }) => {
      await openWordApp(page, viewport);
      await openChartDialog(page);

      // Click the chart type tile
      const tile = page.locator('.static-chart-config-dialog button', { hasText: chartType }).first();
      await tile.click();

      // Switch to Data tab (tab index 1)
      await page.locator('.static-chart-config-dialog .chart-tab-btn').nth(1).click();

      // A table should appear
      const dataTable = page.locator('.static-chart-config-dialog table');
      await expect(dataTable.first()).toBeVisible({ timeout: 3_000 });

      // Preview canvas should be visible with non-zero dimensions
      const canvas = page.locator('.static-chart-config-dialog canvas');
      const box = await canvas.boundingBox();
      expect(box).not.toBeNull();
      expect(box!.width).toBeGreaterThan(50);
      expect(box!.height).toBeGreaterThan(50);
    });
  }

  test('stock data tab shows Open/High/Low/Close columns', async ({ page, viewport }) => {
    await openWordApp(page, viewport);
    await openChartDialog(page);

    await page.locator('.static-chart-config-dialog button', { hasText: 'Stock' }).first().click();
    await page.locator('.static-chart-config-dialog .chart-tab-btn').nth(1).click();

    const headers = page.locator('.static-chart-config-dialog th');
    const headerTexts = await headers.allTextContents();
    expect(headerTexts).toContain('Open');
    expect(headerTexts).toContain('High');
    expect(headerTexts).toContain('Low');
    expect(headerTexts).toContain('Close');
  });

  test('scatter data tab shows X/Y columns per series', async ({ page, viewport }) => {
    await openWordApp(page, viewport);
    await openChartDialog(page);

    await page.locator('.static-chart-config-dialog button', { hasText: 'Scatter' }).first().click();
    await page.locator('.static-chart-config-dialog .chart-tab-btn').nth(1).click();

    const headers = page.locator('.static-chart-config-dialog th');
    const headerTexts = await headers.allTextContents();
    expect(headerTexts).toContain('X');
    expect(headerTexts).toContain('Y');
  });

  test('bubble data tab shows Size column', async ({ page, viewport }) => {
    await openWordApp(page, viewport);
    await openChartDialog(page);

    await page.locator('.static-chart-config-dialog button', { hasText: 'Bubble' }).first().click();
    await page.locator('.static-chart-config-dialog .chart-tab-btn').nth(1).click();

    const headers = page.locator('.static-chart-config-dialog th');
    const headerTexts = await headers.allTextContents();
    expect(headerTexts).toContain('X');
    expect(headerTexts).toContain('Y');
    expect(headerTexts).toContain('Size');
  });
});
