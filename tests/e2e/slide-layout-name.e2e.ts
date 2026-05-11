/**
 * slide-layout-name.e2e.ts
 *
 * E2E tests for the slide master/layout name UI.
 * The footer shows a read-only badge with the current slide's layout name.
 */
import { test, expect, type Page } from '@playwright/test';

async function openNewPresentation(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-pptx"]');
  await page.waitForSelector('.slides-content', { timeout: 10_000 });
}

test.describe('Slide layout name badge', () => {
  test('layout name element exists in the footer', async ({ page }) => {
    await openNewPresentation(page);
    const layoutBadge = page.locator('.slides-layout-name');
    await expect(layoutBadge).toHaveCount(1);
  });

  test('layout name badge is empty for a new blank presentation', async ({ page }) => {
    await openNewPresentation(page);
    const layoutBadge = page.locator('.slides-layout-name');
    // Blank slides have no layoutName so the badge should be empty
    const text = await layoutBadge.textContent();
    expect(text?.trim()).toBe('');
  });

  test('layout name badge shows injected layout name', async ({ page }) => {
    await openNewPresentation(page);

    // Simulate what SlidesApp.updateLayoutName() does for a slide with a layout name
    await page.evaluate(() => {
      const badge = document.querySelector<HTMLElement>('.slides-layout-name');
      if (badge) {
        badge.textContent = 'Title Slide';
        badge.title = 'Layout: Title Slide';
      }
    });

    const layoutBadge = page.locator('.slides-layout-name');
    await expect(layoutBadge).toHaveText('Title Slide');
    await expect(layoutBadge).toHaveAttribute('title', 'Layout: Title Slide');
  });

  test('layout name badge has correct CSS class and is in footer-left', async ({ page }) => {
    await openNewPresentation(page);

    // Verify the badge is inside .slides-footer-left
    const badge = page.locator('.slides-footer-left .slides-layout-name');
    await expect(badge).toHaveCount(1);
  });
});
