/**
 * image-settings-dialog.e2e.ts
 *
 * Playwright tests for the shared ImageSettingsDialog:
 * - Spreadsheet: double-clicking an inserted image opens the settings dialog
 * - Word: double-clicking an inserted image opens the settings dialog
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Image settings dialog editor interactions are not supported in mobile layout.');
});

// ---------------------------------------------------------------------------
// Shared helpers
// ---------------------------------------------------------------------------

const MINIMAL_PNG_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function insertSpreadsheetImage(page: Page): Promise<void> {
  // Click a cell so the image is anchored there
  await page.click('td[data-row-index="2"][data-col-index="2"]');

  const [fileChooser] = await Promise.all([
    page.waitForEvent('filechooser', { timeout: 5_000 }),
    page.locator('[data-item-id="ss-insert-image"]').click(),
  ]);

  await fileChooser.setFiles({
    name: 'test-image.png',
    mimeType: 'image/png',
    buffer: Buffer.from(MINIMAL_PNG_BASE64, 'base64'),
  });

  await expect(page.locator('.table-container .ss-user-image-wrap')).toBeVisible({ timeout: 5_000 });
}

async function openNewSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-xlsx"]');
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

async function enableSpreadsheetEditMode(page: Page): Promise<void> {
  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
  const count = await editOffBtn.count();
  if (count > 0) {
    await editOffBtn.click();
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3_000 });
  } else {
    await page.keyboard.press('Escape');
  }
}

// ---------------------------------------------------------------------------
// Spreadsheet tests
// ---------------------------------------------------------------------------

test.describe('Image settings dialog – Spreadsheet', () => {
  test('double-clicking an inserted image opens the image settings dialog', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableSpreadsheetEditMode(page);
    await insertSpreadsheetImage(page);

    const wrap = page.locator('.table-container .ss-user-image-wrap').first();
    await wrap.dblclick();

    await expect(page.locator('.image-settings-dialog')).toBeVisible({ timeout: 3_000 });
  });

  test('image settings dialog can be closed with Cancel', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableSpreadsheetEditMode(page);
    await insertSpreadsheetImage(page);

    const wrap = page.locator('.table-container .ss-user-image-wrap').first();
    await wrap.dblclick();

    await expect(page.locator('.image-settings-dialog')).toBeVisible({ timeout: 3_000 });
    await page.locator('.image-settings-dialog .btn--ghost').click();
    await expect(page.locator('.image-settings-dialog')).not.toBeVisible({ timeout: 3_000 });
  });

  test('dialog body maintains fixed height when switching tabs', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableSpreadsheetEditMode(page);
    await insertSpreadsheetImage(page);

    const wrap = page.locator('.table-container .ss-user-image-wrap').first();
    await wrap.dblclick();

    await expect(page.locator('.image-settings-dialog')).toBeVisible({ timeout: 3_000 });

    const dialogBody = page.locator('.image-settings-dialog__body');
    
    // Get initial height on Position tab (4 fields - tallest content)
    const initialHeight = await dialogBody.evaluate((el) => el.offsetHeight);
    expect(initialHeight).toBeGreaterThanOrEqual(220); // min-height

    // Switch to Shadow tab (1 checkbox - smallest content)
    await page.locator('.image-settings-dialog__tab', { hasText: 'Shadow' }).click();
    await page.waitForTimeout(200); // Wait for any potential animations
    
    const shadowHeight = await dialogBody.evaluate((el) => el.offsetHeight);
    
    // Switch to Transparency tab (slider)
    await page.locator('.image-settings-dialog__tab', { hasText: 'Transparency' }).click();
    await page.waitForTimeout(200);
    
    const transparencyHeight = await dialogBody.evaluate((el) => el.offsetHeight);
    
    // Switch to Crop tab (4 fields)
    await page.locator('.image-settings-dialog__tab', { hasText: 'Crop' }).click();
    await page.waitForTimeout(200);
    
    const cropHeight = await dialogBody.evaluate((el) => el.offsetHeight);
    
    // Switch to Hyperlink tab (1 input)
    await page.locator('.image-settings-dialog__tab', { hasText: 'Hyperlink' }).click();
    await page.waitForTimeout(200);
    
    const hyperlinkHeight = await dialogBody.evaluate((el) => el.offsetHeight);

    // All heights should be the same (fixed by min-height)
    expect(shadowHeight).toBe(initialHeight);
    expect(transparencyHeight).toBe(initialHeight);
    expect(cropHeight).toBe(initialHeight);
    expect(hyperlinkHeight).toBe(initialHeight);
  });
});

// ---------------------------------------------------------------------------
// Word tests
// ---------------------------------------------------------------------------

async function openNewWordDoc(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-docx"]');
  await page.waitForSelector('.docx-document', { timeout: 10_000 });
}

async function enableWordEditMode(page: Page): Promise<void> {
  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
  const count = await editOffBtn.count();
  if (count > 0) {
    await editOffBtn.click();
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3_000 });
  } else {
    await page.keyboard.press('Escape');
  }
}

async function insertWordImage(page: Page): Promise<void> {
  // Ensure edit mode is active before inserting
  await enableWordEditMode(page);

  const insertTab = page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]');
  const imageButton = page.locator('[data-item-id="word-image"]');

  // On mobile, ribbon tabs/buttons can be collapsed behind the top-right menu.
  const tabVisible = await insertTab.isVisible().catch(() => false);
  if (tabVisible) {
    await insertTab.click();
  } else {
    await page.getByRole('button', { name: 'Menu' }).click();
  }

  await expect(imageButton).toBeVisible({ timeout: 5_000 });

  const [fileChooser] = await Promise.all([
    page.waitForEvent('filechooser', { timeout: 5_000 }),
    imageButton.click(),
  ]);

  await fileChooser.setFiles({
    name: 'test-image.png',
    mimeType: 'image/png',
    buffer: Buffer.from(MINIMAL_PNG_BASE64, 'base64'),
  });

  await expect(page.locator('[data-doc-type="image"]')).toBeVisible({ timeout: 5_000 });
}

test.describe('Image settings dialog – Word', () => {
  test('double-clicking an inserted image opens the image settings dialog', async ({ page }) => {
    await openNewWordDoc(page);
    await enableWordEditMode(page);
    await insertWordImage(page);

    const imageHost = page.locator('[data-doc-type="image"]').first();
    await expect(imageHost).toBeVisible({ timeout: 3_000 });

    // Playwright's synthetic dblclick can be intercepted by the contenteditable context.
    // Dispatch via page.evaluate to ensure the event reaches our capture-phase handler.
    await page.evaluate(() => {
      const el = document.querySelector<HTMLElement>('[data-doc-type="image"]');
      el?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
    });

    await expect(page.locator('.image-settings-dialog')).toBeVisible({ timeout: 3_000 });
  });

  test('image settings dialog can be closed with Cancel in Word', async ({ page }) => {
    await openNewWordDoc(page);
    await enableWordEditMode(page);
    await insertWordImage(page);

    const imageHost = page.locator('[data-doc-type="image"]').first();
    await expect(imageHost).toBeVisible({ timeout: 3_000 });

    await page.evaluate(() => {
      const el = document.querySelector<HTMLElement>('[data-doc-type="image"]');
      el?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
    });

    await expect(page.locator('.image-settings-dialog')).toBeVisible({ timeout: 3_000 });
    await page.locator('.image-settings-dialog .btn--ghost').click();
    await expect(page.locator('.image-settings-dialog')).not.toBeVisible({ timeout: 3_000 });
  });
});
