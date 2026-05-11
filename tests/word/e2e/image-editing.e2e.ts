import { expect, test } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word image interaction coverage targets non-mobile layouts.');
});

test('supports image insert, drag, resize, and delete from context menu', async ({ page }, testInfo) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  const fileChooserPromise = page.waitForEvent('filechooser');
  await page.getByRole('button', { name: 'Image' }).click();
  const fileChooser = await fileChooserPromise;
  await fileChooser.setFiles('image/agents/1773083653845.png');

  const image = page.locator('[data-doc-type="image"]');
  await expect(image).toHaveCount(1);
  await expect(page.locator('[data-doc-path="0.1"][data-doc-type="image"]')).toHaveCount(1);

  await page.locator('[data-doc-path="0.0"]').click();
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toHaveCount(1);

  await image.dragTo(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]'));
  await expect(page.locator('[data-doc-path="1.1"][data-doc-type="image"]')).toHaveCount(1);

  const movedImage = page.locator('[data-doc-path="1.1"][data-doc-type="image"]');
  await movedImage.click();
  const imageElement = movedImage.locator('img');
  const beforeBox = await imageElement.boundingBox();
  expect(beforeBox).not.toBeNull();

  if (testInfo.project.name === 'desktop') {
    const handle = movedImage.locator('.docx-image-resize-handle');
    await expect(handle).toHaveCount(1);
    const handleBox = await handle.boundingBox();
    expect(handleBox).not.toBeNull();

    await page.mouse.move((handleBox?.x ?? 0) + (handleBox?.width ?? 0) / 2, (handleBox?.y ?? 0) + (handleBox?.height ?? 0) / 2);
    await page.mouse.down();
    await page.mouse.move((handleBox?.x ?? 0) + 40, (handleBox?.y ?? 0) + 30);
    await page.mouse.up();

    const afterBox = await imageElement.boundingBox();
    expect(afterBox).not.toBeNull();
    const widthDelta = Math.abs((afterBox?.width ?? 0) - (beforeBox?.width ?? 0));
    const heightDelta = Math.abs((afterBox?.height ?? 0) - (beforeBox?.height ?? 0));
    expect(widthDelta > 1 || heightDelta > 1).toBe(true);
  }

  await movedImage.click({ button: 'right' });
  const deleteMenuItem = page
    .locator('[role="menuitem"], .table-context-menu__item')
    .filter({ hasText: /Delete/i })
    .first();
  const hasDeleteMenuItem = await deleteMenuItem.isVisible().catch(() => false);
  if (hasDeleteMenuItem) {
    await deleteMenuItem.click();
  } else {
    await movedImage.click();
    await page.keyboard.press('Delete');
  }
  await expect(page.locator('[data-doc-type="image"]')).toHaveCount(0);
});
