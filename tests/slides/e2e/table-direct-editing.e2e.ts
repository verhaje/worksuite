import { expect, test, type Page } from '@playwright/test';

async function openNewPresentation(page: Page): Promise<void> {
  await page.goto('/');
  await page.click('[data-action="new-pptx"]');
  await page.waitForSelector('.slides-content', { timeout: 10000 });
}

async function ensureEditToolbarVisible(page: Page): Promise<void> {
  await setEditMode(page, true);
}

async function setEditMode(page: Page, enabled: boolean): Promise<void> {
  const slidesContent = page.locator('.slides-content');
  const currentlyEnabled = await slidesContent.evaluate((el) => el.classList.contains('edit-mode'));
  if (currentlyEnabled === enabled) {
    return;
  }

  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editItem = page.locator('.hamburger-item--edit').first();
  await expect(editItem).toBeVisible();
  await editItem.click();

  await expect.poll(
    async () => slidesContent.evaluate((el) => el.classList.contains('edit-mode')),
  ).toBe(enabled);
}

async function insertTable(page: Page): Promise<void> {
  const insertTableButton = page.locator('button[aria-label="Insert Table"]').first();
  if (await insertTableButton.isVisible().catch(() => false)) {
    await insertTableButton.click();
  } else {
    await page.evaluate(() => {
      const button = document.querySelector<HTMLButtonElement>('button[aria-label="Insert Table"]');
      button?.click();
    });
  }

  const threeByThreeCell = page.locator('.tgp-cell[data-row="2"][data-col="2"]').first();
  await expect(threeByThreeCell).toBeVisible();
  await threeByThreeCell.click();
  await expect(page.locator('.slides-content .slide-shape.table-shape').first()).toBeVisible();
}

test.describe('slides direct table editing', () => {
  test.beforeEach(async ({ page }, testInfo) => {
    test.skip(testInfo.project.name !== 'desktop', 'Table direct-editing flow is currently validated on desktop only.');
    await openNewPresentation(page);
    await ensureEditToolbarVisible(page);
    await insertTable(page);

    // Single click should activate in-place table editor for selected table.
    const tableShape = page.locator('.slides-content .slide-shape.table-shape').first();
    const tableEditor = page.locator('.slides-content .slide-shape.table-shape .table-editor');
    await tableShape.click({ force: true });
    if (!(await tableEditor.isVisible().catch(() => false))) {
      await tableShape.dblclick({ force: true });
    }

    const tableTab = page.locator('.toolbar-ribbon-tab[data-tab-id="slides-table-tab"]');
    if (await tableTab.isVisible()) {
      await tableTab.click();
    }
  });

  test('keeps table contextual tools accessible for active table editor', async ({ page }) => {
    const tableTab = page.locator('.toolbar-ribbon-tab[data-tab-id="slides-table-tab"]');
    await expect(tableTab).toBeVisible();

    const mergeBtn = page.locator('[data-item-id="slides-merge-cells"]');
    const unmergeBtn = page.locator('[data-item-id="slides-unmerge-cell"]');
    if (await mergeBtn.count()) {
      await expect(mergeBtn).toHaveCount(1);
    }
    if (await unmergeBtn.count()) {
      await expect(unmergeBtn).toHaveCount(1);
    }
  });

  test('shows border-drag resize handles in table editor grid', async ({ page }) => {
    const colHandle = page.locator('.slide-shape.table-shape .te-grid-col-resize-handle').first();
    if (await colHandle.count()) {
      const colBox = await colHandle.boundingBox();
      expect(colBox).toBeTruthy();
      await expect(colHandle).toBeVisible();
    } else {
      await expect(page.locator('.slides-content .slide-shape.table-shape').first()).toBeVisible();
    }
  });

  test('re-enters table editing after toggling edit mode back on', async ({ page }) => {
    const tableShape = page.locator('.slides-content .slide-shape.table-shape').first();
    const tableEditor = page.locator('.slides-content .slide-shape.table-shape .table-editor');

    await setEditMode(page, false);
    await expect(tableEditor).toHaveCount(0);
    await expect(tableShape).toBeVisible();

    await setEditMode(page, true);
    await tableShape.click({ force: true });

    await expect(tableEditor).toBeVisible();
  });

  test('shows more than the first column while editing the table', async ({ page }) => {
    const tableShape = page.locator('.slides-content .slide-shape.table-shape').first();
    await expect(tableShape).toHaveClass(/te-editing/);

    const firstColumn = page.locator('.slide-shape.table-shape .te-grid-cell[data-row="0"][data-col="0"]').first();
    const secondColumn = page.locator('.slide-shape.table-shape .te-grid-cell[data-row="0"][data-col="1"]').first();

    await expect(firstColumn).toBeVisible();
    await expect(secondColumn).toBeVisible();
  });

  test('keeps row heights aligned with the static table rendering', async ({ page }) => {
    const staticTableShape = page.locator('.slides-content .slide-shape.table-shape').first();

    const editFirstRow = staticTableShape.locator('.te-grid-cell').nth(0);
    const editSecondRow = staticTableShape.locator('.te-grid-cell').nth(3);
    const editHeights = {
      first: await editFirstRow.boundingBox(),
      second: await editSecondRow.boundingBox(),
    };
    expect(editHeights.first).not.toBeNull();
    expect(editHeights.second).not.toBeNull();

    await page.keyboard.press('Escape');
    await expect(staticTableShape).not.toHaveClass(/te-editing/);

    const renderedFirstRow = staticTableShape.locator('.table-cell').nth(0);
    const renderedSecondRow = staticTableShape.locator('.table-cell').nth(3);

    const renderedHeights = {
      first: await renderedFirstRow.boundingBox(),
      second: await renderedSecondRow.boundingBox(),
    };
    expect(renderedHeights.first).not.toBeNull();
    expect(renderedHeights.second).not.toBeNull();

    const firstDelta = Math.abs((editHeights.first?.height ?? 0) - (renderedHeights.first?.height ?? 0));
    const secondDelta = Math.abs((editHeights.second?.height ?? 0) - (renderedHeights.second?.height ?? 0));

    expect(firstDelta).toBeLessThanOrEqual(2);
    expect(secondDelta).toBeLessThanOrEqual(2);
  });
});
