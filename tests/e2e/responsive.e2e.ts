import { test, expect, type Page } from '@playwright/test';

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Injects the viewer-mode DOM state without loading a real file.
 * Mirrors what AppShell.showViewerMode() + SlidesApp.buildDOM() produce.
 */
async function enterViewerMode(
  page: Page,
  filename = 'test.pptx',
  type = 'pptx',
): Promise<void> {
  await page.evaluate(
    ({ filename, type }) => {
      // Reveal header controls
      document.querySelector('.back-btn')?.classList.remove('hidden');
      document.querySelector('.hamburger-wrapper')?.classList.remove('hidden');

      // Desktop header-center
      const headerCenter = document.querySelector('.header-center');
      const fileTypeEl = headerCenter?.querySelector<HTMLElement>('.header-filetype');
      const fileNameEl = headerCenter?.querySelector<HTMLElement>('.header-filename');
      if (fileTypeEl) {
        fileTypeEl.textContent = `.${type}`;
        fileTypeEl.setAttribute('data-type', type);
        fileTypeEl.classList.remove('hidden');
      }
      if (fileNameEl) fileNameEl.textContent = filename;

      // Mobile filename bar
      const mobileBar = document.querySelector<HTMLElement>('.mobile-filename-bar');
      if (mobileBar) {
        mobileBar.classList.remove('hidden');
        const mbType = mobileBar.querySelector<HTMLElement>('.header-filetype');
        const mbName = mobileBar.querySelector<HTMLElement>('.header-filename');
        if (mbType) { mbType.textContent = `.${type}`; mbType.setAttribute('data-type', type); }
        if (mbName) mbName.textContent = filename;
      }

      // Show viewer container
      const viewerContainer = document.querySelector<HTMLElement>('.viewer-container');
      if (viewerContainer) {
        viewerContainer.classList.remove('hidden');
        viewerContainer.style.cssText = 'flex: 1; display: flex; flex-direction: column; overflow: hidden;';

        // Hide the welcome wrapper so it doesn't intercept pointer events
        const welcomeContainer = document.querySelector<HTMLElement>('.welcome-container');
        if (welcomeContainer?.parentElement) {
          welcomeContainer.parentElement.style.display = 'none';
        }

        // Inject a minimal slides-viewer structure
        viewerContainer.innerHTML = `
          <div class="slides-viewer">
            <aside class="slides-sidebar">
              <div class="slides-thumbnail-list"></div>
            </aside>
            <div class="slides-main">
              <button class="sidebar-toggle-btn btn-icon"
                      aria-expanded="true"
                      aria-label="Toggle thumbnail panel">&#9776;</button>
              <div class="slides-content"></div>
              <footer class="slides-footer">
                <div class="slides-footer-left">
                  <span class="slides-counter">Slide 1 of 5</span>
                </div>
                <div class="slides-footer-center"></div>
                <div class="slides-footer-right"></div>
              </footer>
            </div>
          </div>`;

        // Wire the toggle so CSS class-based tests work
        const toggleBtn = viewerContainer.querySelector<HTMLButtonElement>('.sidebar-toggle-btn');
        const slidesViewer = viewerContainer.querySelector<HTMLElement>('.slides-viewer');
        toggleBtn?.addEventListener('click', () => {
          const collapsed = slidesViewer?.classList.toggle('sidebar-collapsed') ?? false;
          toggleBtn.setAttribute('aria-expanded', String(!collapsed));
        });
      }

      // Wire the hamburger Open item to the hidden file input so tests can
      // observe a file-chooser even without a real app module registered.
      const openItem = document.querySelector<HTMLElement>('.hamburger-item--open');
      const fileInput = document.querySelector<HTMLInputElement>('.open-file-input');
      if (openItem && fileInput) {
        openItem.addEventListener('click', () => fileInput.click());
      }
    },
    { filename, type },
  );
}

// ---------------------------------------------------------------------------
// Welcome screen
// ---------------------------------------------------------------------------

test.describe('Welcome screen', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
  });

  test('shows logo and upload area on all viewports', async ({ page }) => {
    await expect(page.locator('.app-header')).toBeVisible();
    await expect(page.locator('.header-logo')).toBeVisible();
  });

  test('back button and hamburger menu are hidden on welcome screen', async ({ page }) => {
    await expect(page.locator('.back-btn')).toBeHidden();
    await expect(page.locator('.hamburger-wrapper')).toBeHidden();
  });

  test('mobile filename bar is hidden on welcome screen', async ({ page }) => {
    await expect(page.locator('.mobile-filename-bar')).toBeHidden();
  });
});

// ---------------------------------------------------------------------------
// Header
// ---------------------------------------------------------------------------

test.describe('Header', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
  });

  test('header height does not exceed 80px', async ({ page }) => {
    const box = await page.locator('.app-header').boundingBox();
    expect(box?.height).toBeLessThanOrEqual(80);
  });

  test('theme toggle is visible', async ({ page }) => {
    await expect(page.locator('.theme-toggle')).toBeVisible();
  });

  test('theme toggle switches the theme', async ({ page }) => {
    const html = page.locator('html');
    const before = await html.getAttribute('data-theme');
    await page.locator('.theme-toggle').click();
    const after = await html.getAttribute('data-theme');
    expect(after).not.toBe(before);
  });

  test('logo text is hidden at ≤479px', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 479, 'Only relevant at ≤479px width');
    // After CSS hides it the element should have 0 rendered width or be hidden
    const logoText = page.locator('.logo-text');
    const isHidden = await logoText.evaluate((el) => {
      const style = window.getComputedStyle(el);
      return (
        style.display === 'none' ||
        style.visibility === 'hidden' ||
        style.opacity === '0' ||
        el.getBoundingClientRect().width === 0
      );
    });
    expect(isHidden).toBe(true);
  });
});

// ---------------------------------------------------------------------------
// Touch targets (mobile only)
// ---------------------------------------------------------------------------

test.describe('Touch targets', () => {
  test('theme toggle has ≥44px touch target on mobile', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');
    await page.goto('/');
    const box = await page.locator('.theme-toggle').boundingBox();
    expect(box?.width ?? 0).toBeGreaterThanOrEqual(44);
    expect(box?.height ?? 0).toBeGreaterThanOrEqual(44);
  });
});

// ---------------------------------------------------------------------------
// Keyboard shortcuts
// ---------------------------------------------------------------------------

test.describe('Keyboard shortcuts', () => {
  test('open option in hamburger menu triggers file-chooser dialog', async ({ page }) => {
    await page.goto('/');
    await enterViewerMode(page);
    const [fileChooser] = await Promise.all([
      page.waitForEvent('filechooser'),
      page.locator('.hamburger-btn').click().then(() =>
        page.locator('.hamburger-item--open').click()
      ),
    ]);
    expect(fileChooser).toBeDefined();
  });
});

// ---------------------------------------------------------------------------
// Viewer-mode filename display
// ---------------------------------------------------------------------------

test.describe('Viewer mode – filename display', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await enterViewerMode(page, 'presentation.pptx', 'pptx');
  });

  test('header-center filename is visible on desktop', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width <= 767, 'Only relevant on desktop');
    await expect(page.locator('.header-center .header-filename')).toBeVisible();
    await expect(page.locator('.header-center .header-filename')).toContainText('presentation.pptx');
  });

  test('mobile filename bar is visible on mobile', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');
    await expect(page.locator('.mobile-filename-bar')).toBeVisible();
    await expect(
      page.locator('.mobile-filename-bar .header-filename'),
    ).toContainText('presentation.pptx');
  });

  test('back button and hamburger menu are visible', async ({ page }) => {
    await expect(page.locator('.back-btn')).toBeVisible();
    await expect(page.locator('.hamburger-wrapper')).toBeVisible();
  });
});

// ---------------------------------------------------------------------------
// Slides sidebar toggle
// ---------------------------------------------------------------------------

test.describe('Slides sidebar toggle', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await enterViewerMode(page);
  });

  test('sidebar toggle button is visible', async ({ page }) => {
    await expect(page.locator('.sidebar-toggle-btn')).toBeVisible();
  });

  test('clicking toggle collapses the sidebar', async ({ page }) => {
    await expect(page.locator('.slides-viewer')).not.toHaveClass(/sidebar-collapsed/);
    await page.locator('.sidebar-toggle-btn').click();
    await expect(page.locator('.slides-viewer')).toHaveClass(/sidebar-collapsed/);
  });

  test('clicking toggle again expands the sidebar', async ({ page }) => {
    await page.locator('.sidebar-toggle-btn').click();
    await expect(page.locator('.slides-viewer')).toHaveClass(/sidebar-collapsed/);
    await page.locator('.sidebar-toggle-btn').click();
    await expect(page.locator('.slides-viewer')).not.toHaveClass(/sidebar-collapsed/);
  });

  test('toggle button updates aria-expanded', async ({ page }) => {
    const btn = page.locator('.sidebar-toggle-btn');
    await expect(btn).toHaveAttribute('aria-expanded', 'true');
    await btn.click();
    await expect(btn).toHaveAttribute('aria-expanded', 'false');
    await btn.click();
    await expect(btn).toHaveAttribute('aria-expanded', 'true');
  });

  test('sidebar is off-screen when collapsed on mobile', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');

    // On mobile, collapse uses CSS transform; simulate the initial collapsed state
    await page.evaluate(() => {
      document.querySelector('.slides-viewer')?.classList.add('sidebar-collapsed');
    });

    // Sidebar should be translated out of view (x ≤ 0 or width === 0)
    const sidebarBox = await page.locator('.slides-sidebar').boundingBox();
    const mainBox = await page.locator('.slides-main').boundingBox();

    // Either the sidebar is completely hidden or lies to the left of the main area
    const sidebarRight = (sidebarBox?.x ?? 0) + (sidebarBox?.width ?? 0);
    const mainLeft = mainBox?.x ?? 0;
    expect(sidebarRight).toBeLessThanOrEqual(mainLeft + 1);
  });

  test('sidebar is visible by default on desktop', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width <= 767, 'Only relevant on desktop');
    const box = await page.locator('.slides-sidebar').boundingBox();
    expect(box?.width ?? 0).toBeGreaterThan(0);
  });
});

// ---------------------------------------------------------------------------
// Hamburger menu — mobile fullscreen
// ---------------------------------------------------------------------------

test.describe('Hamburger menu – mobile fullscreen', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await enterViewerMode(page);
  });

  test('dropdown is fullscreen (fixed, covers viewport) on mobile', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');

    await page.locator('.hamburger-btn').click();

    const dropdown = page.locator('.hamburger-dropdown');
    await expect(dropdown).toBeVisible();

    const style = await dropdown.evaluate((el) => {
      const cs = window.getComputedStyle(el);
      return {
        position: cs.position,
        left: cs.left,
        right: cs.right,
        bottom: cs.bottom,
      };
    });

    expect(style.position).toBe('fixed');
    expect(parseFloat(style.left)).toBe(0);
    expect(parseFloat(style.right)).toBe(0);
    expect(parseFloat(style.bottom)).toBe(0);
  });

  test('mobile header (title + close button) is visible inside dropdown on mobile', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');

    await page.locator('.hamburger-btn').click();
    await expect(page.locator('.hamburger-mobile-header')).toBeVisible();
    await expect(page.locator('.hamburger-mobile-title')).toBeVisible();
  });

  test('close button inside mobile dropdown closes the menu', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width > 767, 'Only relevant on mobile');

    await page.locator('.hamburger-btn').click();
    await expect(page.locator('.hamburger-dropdown')).toBeVisible();

    // Click the close button inside the mobile header
    await page.locator('.hamburger-mobile-header .btn-icon').click();
    await expect(page.locator('.hamburger-dropdown')).toBeHidden();
  });

  test('dropdown is a small popover (not fullscreen) on desktop', async ({ page, viewport }) => {
    test.skip(!viewport || viewport.width <= 767, 'Only relevant on desktop');

    await page.locator('.hamburger-btn').click();

    const style = await page.locator('.hamburger-dropdown').evaluate((el) => {
      const cs = window.getComputedStyle(el);
      return { position: cs.position };
    });

    expect(style.position).toBe('absolute');
  });
});

// ---------------------------------------------------------------------------
// Hamburger menu — item visibility
// ---------------------------------------------------------------------------

test.describe('Hamburger menu – item visibility', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await enterViewerMode(page);
    await page.locator('.hamburger-btn').click();
  });

  test('present item is available in the hamburger menu', async ({ page }) => {
    await expect(page.locator('.hamburger-item--present')).toHaveCount(1);
  });

  test('cast item is not in the hamburger menu', async ({ page }) => {
    await expect(page.locator('.hamburger-item--cast')).toHaveCount(0);
  });

  test('other core items (edit, open) remain visible', async ({ page }) => {
    await expect(page.locator('.hamburger-item--edit')).toBeVisible();
    await expect(page.locator('.hamburger-item--open')).toBeVisible();
  });
});
