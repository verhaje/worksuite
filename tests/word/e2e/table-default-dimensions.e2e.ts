import { expect, test } from '@playwright/test';

test('inserting a table applies default width and row height', async ({ page }, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Word table insertion checks rely on non-mobile ribbon layout.');
  await page.goto('/');
  await page.getByRole('button', { name: 'New Document' }).click();
  await page.locator('.toolbar-ribbon-tab[data-tab-id="word-insert-tab"]').click();

  await page.getByRole('button', { name: 'Insert Table' }).click();
  await page.getByRole('button', { name: '2 × 2 table' }).click();

  const dimensions = await page.evaluate(() => {
    const table = document.querySelector('.docx-table-wrapper table') as HTMLTableElement | null;
    const firstRow = table?.querySelector('tr') as HTMLTableRowElement | null;
    const firstCell = firstRow?.querySelector('td') as HTMLTableCellElement | null;

    return {
      tableWidth: table ? window.getComputedStyle(table).width : '0px',
      rowHeight: firstRow ? window.getComputedStyle(firstRow).height : '0px',
      cellWidth: firstCell ? window.getComputedStyle(firstCell).width : '0px',
    };
  });

  expect(Number.parseFloat(dimensions.tableWidth)).toBeGreaterThan(0);
  expect(Number.parseFloat(dimensions.rowHeight)).toBeGreaterThan(0);
  expect(Number.parseFloat(dimensions.cellWidth)).toBeGreaterThan(0);
});
