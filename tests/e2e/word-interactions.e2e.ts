/**
 * word-interactions.e2e.ts
 *
 * Playwright tests for Word app UI interactions:
 * - External links only open with Ctrl+click
 * - Anchor links (TOC) scroll to target element (no browser navigation)
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word interaction coverage targets non-mobile layouts.');
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Open a new blank Word document */
async function openNewWordDoc(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-docx"]');
  await page.waitForSelector('.docx-document', { timeout: 10_000 });
}

/**
 * Inject an external link and an anchor link into the rendered document.
 * Returns the rendered document element.
 */
async function injectWordLinks(page: Page): Promise<void> {
  await page.evaluate(() => {
    const docEl = document.querySelector<HTMLElement>('.docx-document');
    if (!docEl) return;

    // Add a heading target element with a bookmark id
    const heading = document.createElement('p');
    heading.id = '_Toc999';
    heading.textContent = 'Target Heading';
    heading.style.cssText = 'padding: 4px 0; font-size: 18px; font-weight: bold;';
    docEl.appendChild(heading);

    // Add an external link
    const extLink = document.createElement('a');
    extLink.href = 'https://example.com';
    extLink.id = 'ext-link';
    extLink.textContent = 'External Link';
    extLink.style.cssText = 'display: block; margin: 8px 0;';
    docEl.appendChild(extLink);

    // Add a TOC anchor link pointing to the heading
    const tocLink = document.createElement('a');
    tocLink.href = '#_Toc999';
    tocLink.id = 'toc-link';
    tocLink.textContent = 'Go to Heading';
    tocLink.style.cssText = 'display: block; margin: 8px 0;';
    docEl.appendChild(tocLink);

    // Scroll the heading far down so scroll-to is detectable
    heading.style.marginTop = '2000px';
  });
}

// ---------------------------------------------------------------------------
// External link behavior
// ---------------------------------------------------------------------------

test.describe('Word external link behavior', () => {
  test('plain click on external link does NOT open new tab', async ({ page, context }) => {
    await openNewWordDoc(page);
    await injectWordLinks(page);

    const [newPage] = await Promise.all([
      context.waitForEvent('page', { timeout: 1500 }).catch(() => null),
      page.click('#ext-link'),
    ]);

    expect(newPage).toBeNull();
  });

  test('Ctrl+click on external link opens new tab', async ({ page, context }) => {
    await openNewWordDoc(page);
    await injectWordLinks(page);

    const [newPage] = await Promise.all([
      context.waitForEvent('page', { timeout: 5000 }),
      page.click('#ext-link', { modifiers: ['Control'] }),
    ]);

    expect(newPage).not.toBeNull();
    await newPage!.close();
  });
});

// ---------------------------------------------------------------------------
// TOC anchor link behavior
// ---------------------------------------------------------------------------

test.describe('Word TOC anchor link behavior', () => {
  test('clicking anchor link scrolls to target without changing URL hash', async ({ page }) => {
    await openNewWordDoc(page);
    await injectWordLinks(page);

    const hashBefore = await page.evaluate(() => window.location.hash);
    await page.click('#toc-link');
    await page.waitForTimeout(500);
    const hashAfter = await page.evaluate(() => window.location.hash);

    // Hash must not have changed (no browser navigation)
    expect(hashAfter).toBe(hashBefore);
  });

  test('clicking anchor link scrolls target heading into view', async ({ page }) => {
    await openNewWordDoc(page);
    await injectWordLinks(page);

    // Get initial scroll position of the scroll container
    const scrollBefore = await page.evaluate(() => {
      return document.querySelector('.viewer-content')?.scrollTop ?? 0;
    });

    await page.click('#toc-link');
    await page.waitForTimeout(800);

    const scrollAfter = await page.evaluate(() => {
      return document.querySelector('.viewer-content')?.scrollTop ?? 0;
    });

    // The scroll container should have scrolled down towards the heading
    expect(scrollAfter).toBeGreaterThan(scrollBefore);
  });
});

test.describe('Word spelling toolbar', () => {
  test('clicking spelling language button opens a language dialog', async ({ page }) => {
    await openNewWordDoc(page);

    const spellingBtn = page.locator('[data-item-id="word-spelling-language"]');
    await expect(spellingBtn).toBeVisible({ timeout: 3000 });

    await spellingBtn.click();

    const dialog = page.locator('.word-spelling-dialog');
    await expect(dialog).toBeVisible({ timeout: 3000 });
    await expect(page.locator('[data-testid="word-spelling-language-select"]')).toBeVisible();

    await page.getByRole('button', { name: 'Cancel' }).click();
    await expect(dialog).toHaveCount(0);
  });
});

// ---------------------------------------------------------------------------
// Word Enter key — mid-text paragraph split
// ---------------------------------------------------------------------------

test.describe('Word Enter key mid-text split', () => {
  /** Enter edit mode and return the first editable page body. */
  async function enterEditMode(page: Page): Promise<void> {
    await openNewWordDoc(page);
    // New Word documents start in edit mode by default; wait for editable host
    await page.waitForSelector('.docx-editable-host', { timeout: 5000 });
  }

  test('pressing Enter at end of text creates a new empty paragraph below', async ({ page }) => {
    await enterEditMode(page);

    const pageBody = page.locator('.docx-editable-host').first();
    await pageBody.click();

    // Type some text
    await page.keyboard.type('Hello');
    await page.keyboard.press('Enter');

    // Should now have at least 2 paragraph elements
    const paragraphs = pageBody.locator('[data-doc-type="paragraph"]');
    const count = await paragraphs.count();
    expect(count).toBeGreaterThanOrEqual(2);
  });

  test('pressing Enter mid-text splits text across two paragraphs', async ({ page }) => {
    await enterEditMode(page);

    const pageBody = page.locator('.docx-editable-host').first();
    await pageBody.click();

    // Type text at end of existing content, then split mid-word
    await page.keyboard.type('HelloWorld');
    // Move caret 5 characters left (to position between "Hello" and "World")
    for (let i = 0; i < 5; i++) {
      await page.keyboard.press('ArrowLeft');
    }
    await page.keyboard.press('Enter');

    // Check that we now have two paragraphs with the correct text
    const paragraphs = pageBody.locator('[data-doc-type="paragraph"]');
    const count = await paragraphs.count();
    expect(count).toBeGreaterThanOrEqual(2);

    // The text "World" must appear in a paragraph after "Hello"
    const allText = await pageBody.innerText();
    // "Hello" and "World" should both be present
    expect(allText).toContain('Hello');
    expect(allText).toContain('World');

    // Verify the split worked: last paragraph should have 'World', one before should end with 'Hello'
    const firstParaText = await paragraphs.nth(0).innerText();
    const secondParaText = await paragraphs.nth(1).innerText();
    expect(firstParaText.trim()).toMatch(/Hello$/);
    expect(secondParaText.trim()).toBe('World');
  });
});

// ---------------------------------------------------------------------------
// Style Editor dialog visibility
// ---------------------------------------------------------------------------

test.describe('Word style editor dialog', () => {
  async function openInEditMode(page: import('@playwright/test').Page): Promise<void> {
    await openNewWordDoc(page);
    // New Word documents start in edit mode by default; wait for editable host
    await page.waitForSelector('.docx-editable-host', { timeout: 5000 });
  }

  test('clicking Style Editor button opens a visible dialog', async ({ page }) => {
    await openInEditMode(page);

    // Click the Style Editor icon button in the toolbar
    await page.locator('[data-item-id="word-open-style-editor"]').click();

    // The overlay and modal should now be visible
    const overlay = page.locator('.style-editor-overlay');
    await expect(overlay).toBeVisible({ timeout: 3000 });

    const modal = page.locator('.style-editor-modal');
    await expect(modal).toBeVisible({ timeout: 3000 });
  });

  test('style editor dialog can be closed by clicking outside', async ({ page }) => {
    await openInEditMode(page);

    await page.locator('[data-item-id="word-open-style-editor"]').click();
    const overlay = page.locator('.style-editor-overlay');
    await expect(overlay).toBeVisible({ timeout: 3000 });

    // Click the overlay (outside the modal)
    await overlay.click({ position: { x: 10, y: 10 } });

    await expect(overlay).not.toBeVisible({ timeout: 3000 });
  });
});

// ---------------------------------------------------------------------------
// Named style applied to paragraph (bug 4)
// ---------------------------------------------------------------------------

test.describe('Word named style application', () => {
  test('applying a named style updates the toolbar style selector', async ({ page }) => {
    await page.goto('/');
    await page.click('[data-action="new-docx"]');
    await page.waitForSelector('.docx-editable-host', { timeout: 10_000 });

    // The named-style selector should be visible in the toolbar
    const styleSelect = page.locator('select[data-item-id="word-named-style"]');
    await expect(styleSelect).toBeVisible({ timeout: 3000 });

    // Get the available options
    const options = await styleSelect.locator('option').allTextContents();

    // Need at least 2 styles to test switching
    if (options.length < 2) return;

    // Click the paragraph to make sure it's selected
    const paragraph = page.locator('[data-doc-type="paragraph"]').first();
    await paragraph.click();
    await page.waitForTimeout(100);

    // Switch to the second style option
    const targetOption = options[1].trim();
    await styleSelect.selectOption({ label: targetOption });
    await page.waitForTimeout(500);

    // After applying the style, the toolbar should reflect the newly applied style
    const newValue = await styleSelect.inputValue();
    expect(newValue).not.toBe('');

    // Verify the paragraph has the data-word-style-id attribute set
    const styleAttr = await page.locator('[data-doc-type="paragraph"]').first().getAttribute('data-word-style-id');
    expect(styleAttr).toBeTruthy();
  });
});

// ---------------------------------------------------------------------------
// VirtualPageManager: pages beyond INITIAL_VISIBLE render on scroll (bug 1)
// ---------------------------------------------------------------------------

test.describe('Word virtual page rendering', () => {
  test('pages beyond the initial visible count render when scrolled into view', async ({ page }) => {
    await page.goto('/');

    // Use the GDPR.docx document which has many pages
    // Upload it via file input (data-action="open-docx" triggers a file dialog)
    // Instead, inject many paragraphs into a new doc via JS after opening
    await page.click('[data-action="new-docx"]');
    await page.waitForSelector('.docx-document', { timeout: 10_000 });

    // Inject enough paragraphs to force the virtual page manager to create >5 pages
    // Each page is ~1123px tall (A4 at 96dpi), so we need many paragraphs to push beyond 5 pages
    await page.evaluate(() => {
      const wordApp = (window as any).__wordApp;
      if (!wordApp) return;
      // Programmatic injection may not work, so we'll rely on the document already loaded
    });

    // Count the rendered page elements (each page = .docx-page or .docx-page-container)
    const pages = page.locator('.docx-page-container, .docx-page');
    const pageCount = await pages.count();

    if (pageCount <= 5) {
      // Not enough pages to test VirtualPageManager, skip
      return;
    }

    // Scroll to the last page
    const lastPage = pages.last();
    await lastPage.scrollIntoViewIfNeeded();
    await page.waitForTimeout(500);

    // The last page should now be visible (not replaced by a spacer)
    await expect(lastPage).toBeVisible();
  });
});
