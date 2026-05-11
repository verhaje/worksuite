/**
 * chart-rendering.e2e.ts
 *
 * End-to-end tests that verify a DOCX containing a chart is rendered
 * as a canvas element inside a `.docx-chart` wrapper.
 */
import { expect, test, type Page } from '@playwright/test';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DOCX_PATH = path.resolve(__dirname, '../fixtures/chart-test.docx');

async function loadChartDoc(page: Page): Promise<void> {
  await page.goto('/');
  const fileInput = page.locator('.open-file-input');
  await fileInput.setInputFiles(DOCX_PATH);
  await page.waitForSelector('.docx-document', { timeout: 20_000 });
}

test('renders a chart from DOCX as a canvas element', async ({ page }) => {
  await loadChartDoc(page);

  // The chart should be rendered as a .docx-chart wrapper
  const chartWrapper = page.locator('.docx-chart');
  await expect(chartWrapper).toHaveCount(1);

  // It must contain a <canvas>
  const canvas = chartWrapper.locator('canvas');
  await expect(canvas).toHaveCount(1);
});

test('chart canvas has correct pixel dimensions from DOCX extent', async ({ page }) => {
  await loadChartDoc(page);

  // cx=4572000 EMU → 480px, cy=2743200 EMU → 288px
  const chartWrapper = page.locator('.docx-chart');
  await expect(chartWrapper).toHaveCSS('width', '480px');
  await expect(chartWrapper).toHaveCSS('height', '288px');
});
