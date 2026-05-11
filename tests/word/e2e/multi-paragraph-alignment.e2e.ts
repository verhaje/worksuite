import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word paragraph alignment coverage targets non-mobile layouts.');
});

test('select two paragraphs, change alignment once, both update', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();

  const firstRun = page.locator('[data-doc-path="0.0"]');
  await firstRun.click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');

  await page.evaluate(() => {
    const secondRun = document.querySelector<HTMLElement>('[data-doc-path="1.0"]');
    if (!secondRun) {
      throw new Error('Expected second paragraph run after pressing Enter.');
    }

    secondRun.textContent = 'Second paragraph';
    secondRun.dispatchEvent(new Event('blur', { bubbles: true }));
  });

  const firstParagraph = page.locator('[data-doc-path="0"]');
  const secondParagraph = page.locator('[data-doc-path="1"]');
  await expect(firstParagraph).toHaveCount(1);
  await expect(secondParagraph).toHaveCount(1);

  // Select across both paragraphs using native text drag (run text to run text).
  // In edit mode, paragraph block-selection is disabled; users select text like a real word processor.
  const firstRunEl = page.locator('[data-doc-path="0.0"]');
  const secondRunEl = page.locator('[data-doc-path="1.0"]');
  const firstRunBox = await firstRunEl.boundingBox();
  const secondRunBox = await secondRunEl.boundingBox();
  if (!firstRunBox || !secondRunBox) {
    throw new Error('Expected run bounding boxes for text drag selection.');
  }

  await page.mouse.move(firstRunBox.x + 2, firstRunBox.y + firstRunBox.height / 2);
  await page.mouse.down();
  await page.mouse.move(secondRunBox.x + secondRunBox.width - 2, secondRunBox.y + secondRunBox.height / 2, { steps: 12 });
  await page.mouse.up();

  await page.getByRole('button', { name: 'Align Center' }).click();

  await expect(firstParagraph).toHaveCSS('text-align', 'center');
  await expect(secondParagraph).toHaveCSS('text-align', 'center');
});
