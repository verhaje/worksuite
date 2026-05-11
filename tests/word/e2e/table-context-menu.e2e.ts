import { expect, test, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word table interaction coverage targets non-mobile layouts.');
});

/** Opens a new document and inserts a table with the given dimensions via the toolbar grid picker. */
async function insertTable(page: Page, rows: number, cols: number): Promise<void> {
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: `${rows} × ${cols} table` }).click();
}

test('inserts default 3x3 table from toolbar button', async ({ page }) => {
  await page.goto('/');
  await insertTable(page, 3, 3);

  const table = page.locator('[data-doc-path="1"][data-doc-type="table"]');
  await expect(table).toHaveCount(1);

  const rowCount = await page.locator('[data-doc-path^="1."][data-doc-type="tableRow"]').count();
  expect(rowCount).toBe(3);

  const firstRowCellCount = await page.locator('[data-doc-path^="1.0."][data-doc-type="tableCell"]').count();
  expect(firstRowCellCount).toBe(3);
});

test('supports merge and column actions from table context menu', async ({ page }) => {
  await page.goto('/');
  await insertTable(page, 3, 3);

  const cell00 = page.locator('[data-doc-path="1.0.0"]');
  const cell01 = page.locator('[data-doc-path="1.0.1"]');

  await cell00.click({ force: true });
  await cell01.click({ modifiers: ['Control'], force: true });
  await cell01.click({ button: 'right', force: true });
  await page.locator('.table-context-menu__item', { hasText: 'Merge Cells' }).click();

  const mergedColSpan = await page.locator('[data-doc-path="1.0.0"]').evaluate((element) => (element as HTMLTableCellElement).colSpan);
  expect(mergedColSpan).toBe(2);

  await cell00.click({ button: 'right', force: true });
  await page.getByRole('button', { name: 'Insert Column After' }).click();

  const firstRowAfterAdd = await page.locator('[data-doc-path^="1.0."][data-doc-type="tableCell"]').count();
  expect(firstRowAfterAdd).toBe(3);

  await cell00.click({ button: 'right', force: true });
  await page.getByRole('button', { name: 'Delete Column' }).click();

  const firstRowAfterDelete = await page.locator('[data-doc-path^="1.0."][data-doc-type="tableCell"]').count();
  expect(firstRowAfterDelete).toBe(2);
});

test.describe('table cell selection highlight in edit mode', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await insertTable(page, 3, 3);
    await expect(page.locator('[data-doc-path="1"][data-doc-type="table"]')).toBeVisible();
  });

  test('single cell click in edit mode does not highlight the cell', async ({ page }) => {
    const cell = page.locator('[data-doc-path="1.0.0"][data-doc-type="tableCell"]');
    await cell.click({ force: true });
    await expect(cell).not.toHaveClass(/docx-selected-node/);
  });

  test('multi-cell ctrl+click in edit mode highlights all selected cells', async ({ page }) => {
    const cell00 = page.locator('[data-doc-path="1.0.0"][data-doc-type="tableCell"]');
    const cell01 = page.locator('[data-doc-path="1.0.1"][data-doc-type="tableCell"]');

    await cell00.click({ force: true });
    await cell01.click({ modifiers: ['Control'], force: true });

    await expect(cell00).toHaveClass(/docx-selected-node/);
    await expect(cell01).toHaveClass(/docx-selected-node/);
  });
});

test.describe('inserting shape inside a table cell', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await insertTable(page, 2, 2);
    await expect(page.locator('[data-doc-path="1"][data-doc-type="table"]')).toBeVisible();
  });

  test('inserts shape directly into focused table cell', async ({ page }) => {
    const cell = page.locator('[data-doc-path="1.0.0"][data-doc-type="tableCell"]');
    await cell.click({ force: true });

    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();
    await page.getByRole('button', { name: 'Shapes' }).click();
    await page.getByRole('button', { name: 'Rectangle', exact: true }).click();

    await expect(page.locator('[data-doc-type="tableCell"] [data-doc-type="shape"]')).toHaveCount(1);
  });
});

test.describe('text style inside table cell', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
    await insertTable(page, 2, 2);
    await expect(page.locator('[data-doc-path="1"][data-doc-type="table"]')).toBeVisible();
  });

  test('drag multi-cell selection highlights selected range', async ({ page }) => {
    const cell00 = page.locator('[data-doc-path="1.0.0"][data-doc-type="tableCell"]');
    const cell11 = page.locator('[data-doc-path="1.1.1"][data-doc-type="tableCell"]');

    const box00 = await cell00.boundingBox();
    const box11 = await cell11.boundingBox();
    expect(box00).toBeTruthy();
    expect(box11).toBeTruthy();

    if (box00 && box11) {
      await page.mouse.move(box00.x + box00.width / 2, box00.y + box00.height / 2);
      await page.mouse.down();
      await page.mouse.move(box11.x + box11.width / 2, box11.y + box11.height / 2);
      await page.mouse.up();
    }

    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-table-tab"]').click();
    await expect(page.getByRole('button', { name: 'Merge Cells' })).toBeVisible();
  });

  test('multi-cell style command applies bold to all selected cells', async ({ page }) => {
    const cell00 = page.locator('[data-doc-path="1.0.0"][data-doc-type="tableCell"]');
    const cell01 = page.locator('[data-doc-path="1.0.1"][data-doc-type="tableCell"]');

    await cell00.click({ force: true });
    await cell01.click({ modifiers: ['Control'], force: true });

    await page.locator('.toolbar-ribbon-tab[data-tab-id="word-home-tab"]').click();
    await page.getByRole('button', { name: 'B', exact: true }).click();

    const runA1 = page.locator('[data-doc-path="1.0.0.0.0"][data-doc-type="run"]');
    const runA2 = page.locator('[data-doc-path="1.0.1.0.0"][data-doc-type="run"]');
    await expect(runA1).toHaveCSS('font-weight', '700');
    await expect(runA2).toHaveCSS('font-weight', '700');
  });

  test('column and row border handles resize table structure directly', async ({ page }) => {
    const firstColWidthBefore = await page.locator('[data-doc-path="1"][data-doc-type="table"] col').first().evaluate((col) => {
      return (col as HTMLElement).style.width;
    });
    const firstRowHeightBefore = await page.locator('[data-doc-path="1.0"][data-doc-type="tableRow"]').evaluate((row) => {
      return (row as HTMLElement).style.height;
    });

    await page.evaluate(() => {
      const colHandle = document.querySelector('.word-table-col-resize-handle') as HTMLElement | null;
      if (colHandle) {
        colHandle.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 120, clientY: 120 }));
        document.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 148, clientY: 120 }));
        document.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 148, clientY: 120 }));
      }

      const rowHandle = document.querySelector('.word-table-row-resize-handle') as HTMLElement | null;
      if (rowHandle) {
        rowHandle.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 120, clientY: 120 }));
        document.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 120, clientY: 146 }));
        document.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 120, clientY: 146 }));
      }
    });

    const firstColWidthAfter = await page.locator('[data-doc-path="1"][data-doc-type="table"] col').first().evaluate((col) => {
      return (col as HTMLElement).style.width;
    });
    const firstRowHeightAfter = await page.locator('[data-doc-path="1.0"][data-doc-type="tableRow"]').evaluate((row) => {
      return (row as HTMLElement).style.height;
    });

    expect(firstColWidthAfter).not.toBe(firstColWidthBefore);
    expect(firstRowHeightAfter).not.toBe(firstRowHeightBefore);
  });
});

