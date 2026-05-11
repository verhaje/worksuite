import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word style editing coverage targets non-mobile layouts.');
});

async function extractDocumentXml(downloadPath: string): Promise<string> {
  const archiveBytes = await readFile(downloadPath);
  const archive = await JSZip.loadAsync(archiveBytes);
  const documentXml = await archive.file('word/document.xml')?.async('string');

  if (!documentXml) {
    throw new Error('The downloaded DOCX archive did not contain word/document.xml.');
  }

  return documentXml;
}

async function saveWordDocument(page: Page, fileName: string): Promise<string> {
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    (async () => {
      await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
      await page.locator('[data-item-id="word-save-docx"]').click();
      const dialog = page.getByRole('dialog', { name: 'Save Word Document' });
      await expect(dialog).toBeVisible();
      await dialog.getByLabel('File name').fill(fileName);
      await dialog.getByRole('button', { name: 'Download' }).click();
    })(),
  ]);

  const downloadPath = await download.path();
  expect(downloadPath).not.toBeNull();
  return downloadPath!;
}

test('applies inline styling when clicking the paragraph surface in edit mode', async ({ page }) => {
  await page.goto('/');

  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.docx-page-body p').click();
  await page.getByRole('button', { name: 'B', exact: true }).click();

  const boldButton = page.getByRole('button', { name: 'B', exact: true });
  await expect(boldButton).toHaveClass(/toolbar-btn--active/);

  const run = page.locator('[data-doc-type="run"]').first();
  await expect(run).toHaveCSS('font-weight', '700');

  const documentXml = await extractDocumentXml(await saveWordDocument(page, 'style-editing-inline.docx'));
  expect(documentXml).toContain('<w:b/>');
});

test('supports editing a new paragraph and inserting a line break', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  const firstRun = page.locator('[data-doc-path="0.0"]');
  await firstRun.click();
  await page.keyboard.press('End');

  await page.keyboard.press('Enter');
  await page.evaluate(() => {
    const secondRun = document.querySelector<HTMLElement>('[data-doc-path="1.0"]');
    if (!secondRun) {
      throw new Error('Expected second paragraph run after Enter.');
    }

    secondRun.textContent = 'New paragraph text';
    secondRun.dispatchEvent(new Event('blur', { bubbles: true }));
  });
  await expect(page.locator('[data-doc-path="1.0"]')).toHaveText('New paragraph text');

  await page.locator('[data-doc-path="1"]').click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.locator('[data-item-id="word-line-break"]').click();

  const documentXml = await extractDocumentXml(await saveWordDocument(page, 'style-editing-line-break.docx'));
  expect(documentXml).toContain('<w:br/>');
});

test('deletes an empty paragraph with Backspace in edit mode', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  const firstRun = page.locator('[data-doc-path="0.0"]');
  await firstRun.click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');

  const secondRun = page.locator('[data-doc-path="1.0"]');
  await expect(secondRun).toHaveCount(1);

  await secondRun.click();
  await page.keyboard.press('Backspace');

  await expect(page.locator('[data-doc-path="1"]')).toHaveCount(0);
  await expect(page.locator('[data-doc-path="0"]')).toHaveCount(1);
});
