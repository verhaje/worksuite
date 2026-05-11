import { expect, test } from '@playwright/test';

test('word document viewer fits inside the app viewport', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.waitForSelector('.document-viewer', { timeout: 10_000 });

  const layout = await page.evaluate(() => {
    const app = document.querySelector('.app-container') as HTMLElement | null;
    const viewer = document.querySelector('.document-viewer') as HTMLElement | null;
    const viewerStyle = viewer ? window.getComputedStyle(viewer) : null;
    const appRect = app?.getBoundingClientRect();
    const viewerRect = viewer?.getBoundingClientRect();

    return {
      appBottom: appRect?.bottom ?? 0,
      viewerBottom: viewerRect?.bottom ?? 0,
      viewerMinHeight: viewerStyle?.minHeight ?? '',
      viewerHeight: viewerStyle?.height ?? '',
      rootScrollHeight: document.documentElement.scrollHeight,
      viewportHeight: window.innerHeight,
    };
  });

  expect(layout.viewerMinHeight).toBe('0px');
  expect(layout.viewerHeight).not.toBe('0px');
  expect(layout.viewerBottom).toBeLessThanOrEqual(layout.appBottom + 1);
  expect(layout.rootScrollHeight).toBeLessThanOrEqual(layout.viewportHeight + 1);
});
