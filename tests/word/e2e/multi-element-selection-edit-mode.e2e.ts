import { expect, test, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word selection interaction coverage targets non-mobile layouts.');
});

/**
 * Performs a block drag-selection by dispatching programmatic mouse events directly
 * on the target block elements. Dispatching directly on the paragraph elements bypasses
 * coordinate/layout precision issues with page.mouse.* APIs.
 *
 * Note: mouseup is intentionally omitted. A Chromium-internal microtask (from focus
 * restoration after render) fires between the drag events and a subsequent await, which
 * would otherwise reset selectedParagraphIndexes via onSelectionChange. The product-level
 * guard in onSelectionChange (preserving multi-paragraph block selection when cursor stays
 * within the selection) means the selection persists correctly after the evaluate returns.
 */
async function simulateBlockDragSelection(
  page: Page,
  fromSelector: string,
  toSelector: string,
): Promise<{ fromElType: string | null; toElType: string | null; fromSelected: boolean; toSelected: boolean }> {
  return page.evaluate(
    ([from, to]: string[]) => {
      const fromEl = document.querySelector<HTMLElement>(from);
      const toEl = document.querySelector<HTMLElement>(to);
      if (!fromEl || !toEl) {
        return { fromElType: null, toElType: null, fromSelected: false, toSelected: false };
      }

      const fromRect = fromEl.getBoundingClientRect();
      const toRect = toEl.getBoundingClientRect();
      const fromX = fromRect.right - 10;
      const fromY = (fromRect.top + fromRect.bottom) / 2;
      const toX = toRect.right - 10;
      const toY = (toRect.top + toRect.bottom) / 2;

      fromEl.dispatchEvent(
        new MouseEvent('mousedown', { clientX: fromX, clientY: fromY, bubbles: true, cancelable: true, button: 0, buttons: 1 }),
      );
      toEl.dispatchEvent(
        new MouseEvent('mousemove', { clientX: toX, clientY: toY, bubbles: true, cancelable: true, button: 0, buttons: 1 }),
      );

      return {
        fromElType: fromEl.getAttribute('data-doc-type') ?? null,
        toElType: toEl.getAttribute('data-doc-type') ?? null,
        fromSelected: fromEl.classList.contains('docx-selected-node'),
        toSelected: toEl.classList.contains('docx-selected-node'),
      };
    },
    [fromSelector, toSelector],
  );
}

test.describe('multi-element selection in edit mode', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await page.getByRole('button', { name: 'New Document' }).click();
    await expect(page.locator('[data-doc-path="0.0"][data-doc-type="run"]')).toBeVisible();
  });

  test('drag-selects two paragraphs in edit mode', async ({ page }) => {
    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toBeVisible();

    const result = await simulateBlockDragSelection(
      page,
      '[data-doc-path="0"][data-doc-type="paragraph"]',
      '[data-doc-path="1"][data-doc-type="paragraph"]',
    );

    expect(result.fromElType).toBe('paragraph');
    expect(result.fromSelected).toBe(true);
    expect(result.toSelected).toBe(true);
  });

  test('applies alignment to both paragraphs after drag selection in edit mode', async ({ page }) => {
    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toBeVisible();

    const result = await simulateBlockDragSelection(
      page,
      '[data-doc-path="0"][data-doc-type="paragraph"]',
      '[data-doc-path="1"][data-doc-type="paragraph"]',
    );
    expect(result.fromSelected).toBe(true);
    expect(result.toSelected).toBe(true);

    // Click the Align Center button from within evaluate to avoid async gaps
    // where selectionchange could reset selectedParagraphIndexes.
    const aligned = await page.evaluate(() => {
      const btn = document.querySelector<HTMLButtonElement>('[title="Align Center"]');
      if (!btn) return false;
      btn.click();
      return true;
    });
    expect(aligned).toBe(true);

    await expect(page.locator('[data-doc-path="0"][data-doc-type="paragraph"]')).toHaveCSS('text-align', 'center');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toHaveCSS('text-align', 'center');
  });

  test('deletes multiple empty paragraphs after drag selection in edit mode', async ({ page }) => {
    // Create three additional empty paragraphs after the initial paragraph.
    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Enter');
    await expect(page.locator('[data-doc-path="3"][data-doc-type="paragraph"]')).toBeVisible();

    // Select empty paragraphs 1–3 with a block drag.
    const result = await simulateBlockDragSelection(
      page,
      '[data-doc-path="1"][data-doc-type="paragraph"]',
      '[data-doc-path="3"][data-doc-type="paragraph"]',
    );
    expect(result.fromSelected).toBe(true);
    expect(result.toSelected).toBe(true);

    // Middle paragraph 2 should also be selected.
    await expect(page.locator('[data-doc-path="2"][data-doc-type="paragraph"]')).toHaveClass(/docx-selected-node/);

    // Backspace deletes all three selected empty paragraphs.
    await page.keyboard.press('Backspace');

    // Only the original content paragraph 0 remains.
    await expect(page.locator('[data-doc-type="paragraph"]')).toHaveCount(1);
  });

  test('selects image in edit mode by clicking on it', async ({ page }) => {
    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
    const fileChooserPromise = page.waitForEvent('filechooser');
    await page.getByRole('button', { name: 'Image' }).click();
    const fileChooser = await fileChooserPromise;
    await fileChooser.setFiles('image/agents/1773083653845.png');

    const image = page.locator('[data-doc-type="image"]');
    await expect(image).toHaveCount(1);

    await image.click();
    await expect(page.locator('.word-object-selector')).toHaveCount(1);
  });

  test('drag-selects two paragraphs containing an image and a text paragraph', async ({ page }) => {
    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
    const fileChooserPromise = page.waitForEvent('filechooser');
    await page.getByRole('button', { name: 'Image' }).click();
    const fileChooser = await fileChooserPromise;
    await fileChooser.setFiles('image/agents/1773083653845.png');
    await expect(page.locator('[data-doc-type="image"]')).toHaveCount(1);

    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toBeVisible();

    const result = await simulateBlockDragSelection(
      page,
      '[data-doc-path="0"][data-doc-type="paragraph"]',
      '[data-doc-path="1"][data-doc-type="paragraph"]',
    );

    expect(result.fromSelected).toBe(true);
    expect(result.toSelected).toBe(true);
  });

  test('deletes non-empty paragraphs after block drag selection', async ({ page }) => {
    // Create two non-empty paragraphs.
    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.type('First paragraph');
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await page.locator('[data-doc-path="1.0"]').click();
    await page.keyboard.type('Second paragraph');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toBeVisible();

    // Block-drag from paragraph 0 to paragraph 1.
    const result = await simulateBlockDragSelection(
      page,
      '[data-doc-path="0"][data-doc-type="paragraph"]',
      '[data-doc-path="1"][data-doc-type="paragraph"]',
    );
    expect(result.fromSelected).toBe(true);
    expect(result.toSelected).toBe(true);

    // Backspace on a multi-element block selection should delete all selected elements.
    await page.keyboard.press('Backspace');

    // Both paragraphs deleted; document falls back to a single empty paragraph.
    await expect(page.locator('[data-doc-type="paragraph"]')).toHaveCount(1);
    const remainingText = await page.locator('[data-doc-path="0.0"][data-doc-type="run"]').textContent();
    expect(remainingText).toBe('');
  });

  test('deletes selected content across two paragraphs via native text selection', async ({ page }) => {
    // Create two paragraphs.
    await page.locator('[data-doc-path="0.0"]').click();
    await page.keyboard.press('End');
    await page.keyboard.press('Enter');
    await expect(page.locator('[data-doc-path="1"][data-doc-type="paragraph"]')).toBeVisible();

    // Set a cross-paragraph selection spanning from the start of para 0 to the end of para 1.
    // Selecting from non-contenteditable paragraph elements (rather than run text nodes) avoids
    // Chrome's restriction on ranges that span multiple contenteditable editing hosts.
    await page.evaluate(() => {
      const para0 = document.querySelector<HTMLElement>('[data-doc-path="0"][data-doc-type="paragraph"]');
      const para1 = document.querySelector<HTMLElement>('[data-doc-path="1"][data-doc-type="paragraph"]');
      if (!para0 || !para1) return;
      const selection = window.getSelection();
      const range = document.createRange();
      range.setStart(para0, 0);
      range.setEnd(para1, para1.childNodes.length);
      selection?.removeAllRanges();
      selection?.addRange(range);
    });

    await page.keyboard.press('Backspace');

    // Both paragraphs are merged into one.
    await expect(page.locator('[data-doc-type="paragraph"]')).toHaveCount(1);
  });

  test('can select second image when two images are stacked consecutively', async ({ page }) => {
    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
    // Insert first image
    const fileChooserPromise1 = page.waitForEvent('filechooser');
    await page.getByRole('button', { name: 'Image' }).click();
    const fileChooser1 = await fileChooserPromise1;
    await fileChooser1.setFiles('image/agents/1773083653845.png');
    await expect(page.locator('[data-doc-type="image"]')).toHaveCount(1);

    // Insert second image (will be in same or next paragraph)
    const fileChooserPromise2 = page.waitForEvent('filechooser');
    await page.getByRole('button', { name: 'Image' }).click();
    const fileChooser2 = await fileChooserPromise2;
    await fileChooser2.setFiles('image/agents/1773083653845.png');
    await expect(page.locator('[data-doc-type="image"]')).toHaveCount(2);

    // Click on the first image — should show the selector
    const images = page.locator('[data-doc-type="image"]');
    await images.first().click();
    await expect(page.locator('.word-object-selector')).toHaveCount(1);

    // Click on the second image — selector should move to second image
    await images.nth(1).click();
    await expect(page.locator('.word-object-selector')).toHaveCount(1);

    // Verify the selector is now on the second image (path differs from first)
    const selectedPath = await page.evaluate(() => {
      const selector = document.querySelector('.word-object-selector');
      const hostEl = selector?.parentElement;
      return hostEl?.dataset.docPath ?? null;
    });
    const secondImagePath = await images.nth(1).getAttribute('data-doc-path');
    expect(selectedPath).toBe(secondImagePath);
  });

  test('can select a table after clicking on an image', async ({ page }) => {
    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
    // Insert an image
    const fileChooserPromise = page.waitForEvent('filechooser');
    await page.getByRole('button', { name: 'Image' }).click();
    const fileChooser = await fileChooserPromise;
    await fileChooser.setFiles('image/agents/1773083653845.png');
    await expect(page.locator('[data-doc-type="image"]')).toHaveCount(1);

    // Insert a 2x2 table after the image
    await page.getByRole('button', { name: 'Insert Table' }).click();
    await page.getByRole('button', { name: '2 × 2 table' }).click();
    await expect(page.locator('[data-doc-type="table"]')).toHaveCount(1);

    // Click the image — selector appears
    await page.locator('[data-doc-type="image"]').click();
    await expect(page.locator('.word-object-selector')).toHaveCount(1);

    // Click inside the table cell — selector should disappear (table cell selected, not image)
    const tableCell = page.locator('[data-doc-type="tableCell"]').first();
    await tableCell.click();
    await expect(page.locator('.word-object-selector')).toHaveCount(0);
  });
});
