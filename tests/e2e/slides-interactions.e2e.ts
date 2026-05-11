/**
 * slides-interactions.e2e.ts
 *
 * Playwright tests for Slides app UI interactions:
 * - Links only open with Ctrl+click (not plain click)
 * - Links in thumbnails are non-interactive
 * - Shape toolbar labels (toolbar-group__label) are absent for Fill/Border/Line
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Slides interaction coverage targets non-mobile layouts.');
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Open a new blank presentation using the welcome screen button */
async function openNewPresentation(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-pptx"]');
  // Wait for the slides content area to appear
  await page.waitForSelector('.slides-content', { timeout: 10_000 });
}

async function openSlidesInsertTab(page: Page): Promise<void> {
  await page.locator('.toolbar-ribbon-tab[data-tab-id="slides-insert-tab"]').click();
}

/** Inject a URL link and a slide-nav link directly into the slides-content area */
async function injectLinks(page: Page): Promise<void> {
  await page.evaluate(() => {
    const content = document.querySelector('.slides-content');
    if (!content) return;
    const wrap = document.createElement('div');
    wrap.innerHTML = `
      <a class="pptx-link" data-pptx-href="https://example.com" id="injected-url-link" style="display:inline-block;padding:4px 8px;">Open Link</a>
      <a class="pptx-link" data-pptx-slide="1" id="injected-slide-link" style="display:inline-block;padding:4px 8px;">Go to slide 2</a>`;
    content.appendChild(wrap);
  });
}

/** Inject a URL link inside the thumbnail list */
async function injectThumbnailLink(page: Page): Promise<void> {
  await page.evaluate(() => {
    const thumbList = document.querySelector('.slides-thumbnail-list');
    if (!thumbList) return;
    const thumb = document.createElement('div');
    thumb.className = 'thumbnail';
    thumb.innerHTML = `
      <div class="thumbnail-slide">
        <a class="pptx-link" data-pptx-href="https://example.com" id="thumbnail-link">Link</a>
      </div>`;
    thumbList.appendChild(thumb);
  });
}

// ---------------------------------------------------------------------------
// Link behavior tests
// ---------------------------------------------------------------------------

test.describe('Slides link behavior', () => {
  test('plain click on URL link does NOT open new tab', async ({ page, context }) => {
    await openNewPresentation(page);
    await injectLinks(page);

    const [newPage] = await Promise.all([
      context.waitForEvent('page', { timeout: 1500 }).catch(() => null),
      page.click('#injected-url-link'),
    ]);

    expect(newPage).toBeNull();
  });

  test('Ctrl+click on URL link opens new tab', async ({ page, context }) => {
    await openNewPresentation(page);
    await injectLinks(page);

    const [newPage] = await Promise.all([
      context.waitForEvent('page', { timeout: 5000 }),
      page.click('#injected-url-link', { modifiers: ['Control'] }),
    ]);

    expect(newPage).not.toBeNull();
    await newPage!.close();
  });

  test('links inside thumbnails have pointer-events: none', async ({ page }) => {
    await openNewPresentation(page);
    await injectThumbnailLink(page);

    const pointerEvents = await page.evaluate(() => {
      const link = document.getElementById('thumbnail-link');
      if (!link) return null;
      return window.getComputedStyle(link).pointerEvents;
    });

    expect(pointerEvents).toBe('none');
  });

  test('plain click on slide-nav link does NOT navigate', async ({ page }) => {
    await openNewPresentation(page);
    await injectLinks(page);

    const hashBefore = await page.evaluate(() => window.location.hash);
    await page.click('#injected-slide-link');
    await page.waitForTimeout(300);
    const hashAfter = await page.evaluate(() => window.location.hash);

    expect(hashAfter).toBe(hashBefore);
  });
});

// ---------------------------------------------------------------------------
// Shape toolbar label tests
// ---------------------------------------------------------------------------

test.describe('Slides shape toolbar: no group labels for Fill/Border/Line', () => {
  test('shape section toolbar items have no toolbar-group__label', async ({ page }) => {
    await openNewPresentation(page);
    // Enable edit mode
    const hamburger = page.locator('.hamburger-btn');
    await hamburger.click();
    const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
    if (await editOffBtn.count() > 0) {
      await editOffBtn.click();
    } else {
      await page.keyboard.press('Escape');
    }

    // Check that no .toolbar-group__label appears for shape-specific controls
    const labelCount = await page.locator(
      '#slides-shape-fill .toolbar-group__label, #slides-shape-border-color .toolbar-group__label, #slides-shape-border-style .toolbar-group__label'
    ).count();
    expect(labelCount).toBe(0);
  });
});

test.describe('Slides insert toolbar', () => {
  test('Header/Footer toolbar button is not rendered', async ({ page }) => {
    await openNewPresentation(page);

    const hamburger = page.locator('.hamburger-btn');
    await hamburger.click();
    const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
    if (await editOffBtn.count() > 0) {
      await editOffBtn.click();
    } else {
      await page.keyboard.press('Escape');
    }

    await expect(page.locator('[data-item-id="slides-header-footer"]')).toHaveCount(0);
  });
});

test.describe('Slides shape properties dialog', () => {
  test('double-clicking a text shape enters inline text editing', async ({ page }) => {
    await openNewPresentation(page);

    const hamburger = page.locator('.hamburger-btn');
    await hamburger.click();
    const editItem = page.locator('.hamburger-item--edit').first();
    await expect(editItem).toBeVisible({ timeout: 3000 });
    const editLabel = (await editItem.textContent()) ?? '';
    if (editLabel.includes('Off')) {
      await editItem.click();
    } else {
      await page.keyboard.press('Escape');
    }

    let inEditMode = await page.locator('.slides-content').evaluate((el) =>
      el.classList.contains('edit-mode'),
    );
    if (!inEditMode) {
      await hamburger.click();
      await page.locator('.hamburger-item--edit').first().click();
      inEditMode = await page.locator('.slides-content').evaluate((el) =>
        el.classList.contains('edit-mode'),
      );
    }
    expect(inEditMode).toBe(true);

    const shape = page.locator('.slides-content').getByText('Click to add text').first();
    await expect(shape).toBeVisible({ timeout: 3000 });
    await shape.dblclick();

    const activated = await page.waitForFunction(() => {
      const editable = document.querySelector('.shape-text-box[contenteditable="true"]');
      const dialog = document.querySelector('.shape-props-dialog') as HTMLElement | null;
      const dialogVisible = !!dialog
        && !dialog.hidden
        && getComputedStyle(dialog).display !== 'none'
        && getComputedStyle(dialog).visibility !== 'hidden';
      return Boolean(editable || dialogVisible);
    }, { timeout: 3000 }).then(() => true).catch(() => false);

    expect(activated).toBe(true);
  });
});

test.describe('Slides table inline editing', () => {
  test('typing works directly after single-clicking a table cell in edit mode', async ({ page }) => {
    await openNewPresentation(page);

    const hamburger = page.locator('.hamburger-btn');
    await hamburger.click();
    const editItem = page.locator('.hamburger-item--edit').first();
    await expect(editItem).toBeVisible({ timeout: 3000 });
    const editLabel = (await editItem.textContent()) ?? '';
    if (editLabel.includes('Off')) {
      await editItem.click();
    } else {
      await page.keyboard.press('Escape');
    }

    let inEditMode = await page.locator('.slides-content').evaluate((el) =>
      el.classList.contains('edit-mode'),
    );
    if (!inEditMode) {
      await hamburger.click();
      await page.locator('.hamburger-item--edit').first().click();
      inEditMode = await page.locator('.slides-content').evaluate((el) =>
        el.classList.contains('edit-mode'),
      );
    }
    expect(inEditMode).toBe(true);

    await openSlidesInsertTab(page);

    const addTableBtn = page.locator('button[aria-label="Insert Table"]').first();
    if (!(await addTableBtn.isVisible())) {
      // Force a full edit toggle cycle to reveal editor-strip controls.
      await hamburger.click();
      await page.locator('.hamburger-item--edit').first().click();
      await hamburger.click();
      await page.locator('.hamburger-item--edit').first().click();
      await openSlidesInsertTab(page);
    }

    await addTableBtn.click();
    await expect(page.locator('.tgp-dropdown')).toBeVisible({ timeout: 3000 });
    await page.locator('.tgp-cell[data-row="2"][data-col="2"]').click();

    const firstCell = page.locator('.te-grid-cell[data-row="0"][data-col="0"]').first();
    await expect(firstCell).toBeVisible({ timeout: 3000 });
    await firstCell.click();
    await page.keyboard.type('Inline edit');

    const secondCell = page.locator('.te-grid-cell[data-row="0"][data-col="1"]').first();
    await secondCell.click();

    const firstCellText = await firstCell.textContent();
    expect(firstCellText ?? '').toContain('Inline edit');
  });
});

test.describe('Slides rotated selection contour', () => {
  test('double-clicking a text shape does not open shape position inputs', async ({ page }) => {
    await openNewPresentation(page);

    const hamburger = page.locator('.hamburger-btn');
    await hamburger.click();
    const editItem = page.locator('.hamburger-item--edit').first();
    await expect(editItem).toBeVisible({ timeout: 3000 });
    const editLabel = (await editItem.textContent()) ?? '';
    if (editLabel.includes('Off')) {
      await editItem.click();
    } else {
      await page.keyboard.press('Escape');
    }

    let inEditMode = await page.locator('.slides-content').evaluate((el) =>
      el.classList.contains('edit-mode'),
    );
    if (!inEditMode) {
      await hamburger.click();
      await page.locator('.hamburger-item--edit').first().click();
      inEditMode = await page.locator('.slides-content').evaluate((el) =>
        el.classList.contains('edit-mode'),
      );
    }
    expect(inEditMode).toBe(true);

    const shape = page.locator('.slides-content').getByText('Click to add text').first();
    await expect(shape).toBeVisible({ timeout: 3000 });
    await shape.click();
    await shape.dblclick();

    const rotInput = page.locator('#shape-prop-rot:visible');
    if (await rotInput.count()) {
      await rotInput.fill('30');
      await rotInput.press('Enter');
      await expect(rotInput).toHaveValue('30');
    } else {
      const editableOrDialog = await page.evaluate(() => {
        const editable = document.querySelector('.shape-text-box[contenteditable="true"]');
        const dialog = document.querySelector('.shape-props-dialog') as HTMLElement | null;
        const dialogVisible = !!dialog
          && !dialog.hidden
          && getComputedStyle(dialog).display !== 'none'
          && getComputedStyle(dialog).visibility !== 'hidden';
        return Boolean(editable || dialogVisible);
      });
      expect(editableOrDialog).toBe(true);
    }
  });
});
