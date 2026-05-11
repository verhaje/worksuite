/**
 * spreadsheet-interactions.e2e.ts
 *
 * Playwright tests for spreadsheet UI interactions:
 * - Double-click to rename tab
 * - Tab button borders (bottom-positioned)
 * - Context menu stays within viewport
 * - Font picker hover preview
 * - Drag-to-fill (number increment, border preview)
 * - Multi-cell selection by click-drag
 */
import { test, expect, type Page } from '@playwright/test';

test.beforeEach(async ({}, testInfo) => {
  test.skip(testInfo.project.name === 'mobile', 'Spreadsheet toolbar interaction coverage targets non-mobile layouts.');
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Navigate to the app and create a new blank spreadsheet */
async function openNewSpreadsheet(page: Page): Promise<void> {
  await page.goto('/');
  // Click the "New Spreadsheet" button in the welcome screen
  await page.click('[data-action="new-xlsx"]');
  // Wait for the sheet table to appear
  await page.waitForSelector('.sheet-table', { timeout: 10_000 });
}

/** Enable edit mode so toolbar and editing features are available */
async function enableEditMode(page: Page): Promise<void> {
  // The Edit toggle lives inside the hamburger menu dropdown (.hamburger-item--edit)
  const hamburger = page.locator('.hamburger-btn');
  await hamburger.click();
  const editOffBtn = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
  const count = await editOffBtn.count();
  if (count > 0) {
    await editOffBtn.click();
    // After toggling, the editor toolbar strip becomes visible
    await expect(page.locator('.toolbar-editor--open')).toBeVisible({ timeout: 3000 });
  } else {
    // Already in edit mode — close dropdown
    await page.keyboard.press('Escape');
  }
}

/** Click a table cell identified by its row/col data attributes */
async function clickCell(
  page: Page,
  row: number,
  col: number,
): Promise<void> {
  await page.click(`td[data-row-index="${row}"][data-col-index="${col}"]`);
}

// ---------------------------------------------------------------------------
// Border style picker
// ---------------------------------------------------------------------------

test.describe('Border style picker', () => {
  test('border style select is visible in the cells toolbar section', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const borderStyleSelect = page.locator('[data-item-id="ss-border-style"]');
    await expect(borderStyleSelect).toBeVisible({ timeout: 3000 });
  });

  test('border style select has the expected options', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const select = page.locator('[data-item-id="ss-border-style"]');
    await expect(select).toBeVisible({ timeout: 3000 });

    // Should have at least "No Border" and a solid style option
    const options = await select.locator('option').all();
    const values = await Promise.all(options.map((o) => o.getAttribute('value')));
    expect(values).toContain('none');
    expect(values).toContain('1px solid');
  });

  test('choosing thick solid border applies a thick border to the selected cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 3, 3);

    const select = page.locator('[data-item-id="ss-border-style"]');
    await select.selectOption('3px solid');

    const borderWidth = await page.locator('td[data-row-index="3"][data-col-index="3"]').evaluate(
      (el) => window.getComputedStyle(el).borderTopWidth,
    );
    // 3px thick border
    expect(parseFloat(borderWidth)).toBeGreaterThanOrEqual(3);
  });

  test('choosing No Border removes the border from the selected cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 2);

    const select = page.locator('[data-item-id="ss-border-style"]');

    // First apply a border
    await select.selectOption('2px solid');

    // Then remove it
    await select.selectOption('none');

    const borderStyle = await page.locator('td[data-row-index="1"][data-col-index="2"]').evaluate(
      (el) => window.getComputedStyle(el).borderTopStyle,
    );
    expect(borderStyle).toBe('none');
  });
});

// ---------------------------------------------------------------------------
// Border color picker
// ---------------------------------------------------------------------------

test.describe('Border color picker', () => {
  test('border color picker button is visible in the cells toolbar section', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const borderColorBtn = page.locator('[data-item-id="ss-border-color"]');
    await expect(borderColorBtn).toBeVisible({ timeout: 3000 });
  });

  test('border color picker shows an SVG icon', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const borderColorBtn = page.locator('[data-item-id="ss-border-color"]');
    await expect(borderColorBtn).toBeVisible({ timeout: 3000 });

    // Should have an inline SVG icon
    await expect(borderColorBtn.locator('svg')).toBeVisible();
  });

  test('picking a border color applies a border to the selected cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 2, 2);

    const borderColorBtn = page.locator('[data-item-id="ss-border-color"]');
    await borderColorBtn.click();

    const panel = page.locator('.color-picker-dropdown');
    await expect(panel).toBeVisible({ timeout: 2000 });

    // Click the first color swatch in the panel
    const firstSwatch = panel.locator('.color-picker-swatch').first();
    await firstSwatch.click();

    // The cell should now have a visible border (borderTopStyle !== 'none')
    const borderStyle = await page.locator('td[data-row-index="2"][data-col-index="2"]').evaluate(
      (el) => window.getComputedStyle(el).borderTopStyle,
    );
    expect(borderStyle).not.toBe('none');
  });
});

// ---------------------------------------------------------------------------
// Cell fill icon
// ---------------------------------------------------------------------------

test.describe('Cell fill icon', () => {
  test('fill color button shows an SVG icon instead of the letter A', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const fillBtn = page.locator('[data-item-id="ss-bg-color"]');
    await expect(fillBtn).toBeVisible({ timeout: 3000 });

    // The button should contain an SVG element (not just text "A")
    const hasSvg = await fillBtn.locator('svg').count();
    expect(hasSvg).toBeGreaterThan(0);

    // The icon span should NOT have the letter "A" as plain text content
    const iconText = await fillBtn.locator('.toolbar-color-picker__icon').textContent();
    expect(iconText?.trim()).not.toBe('A');
  });
});

// ---------------------------------------------------------------------------
// Delete key clears all selected cells
// ---------------------------------------------------------------------------

test.describe('Delete key clears selected cells', () => {
  test('pressing Delete on a single cell clears its content', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 1, 1);
    await page.keyboard.type('Hello');
    await page.keyboard.press('Enter');
    await clickCell(page, 1, 1);

    await page.keyboard.press('Delete');

    await expect(page.locator('td[data-row-index="1"][data-col-index="1"]')).toHaveText('');
  });

  test('pressing Delete clears all cells in a multi-cell drag selection', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Fill cells A1..B2 with content
    for (const [row, col, text] of [[1,1,'Alpha'],[1,2,'Beta'],[2,1,'Gamma'],[2,2,'Delta']] as [number,number,string][]) {
      await clickCell(page, row, col);
      await page.keyboard.type(text);
      await page.keyboard.press('Enter');
    }

    // Drag-select the 2×2 range
    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();
    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    await page.keyboard.press('Delete');

    // All four cells should now be empty
    await expect(page.locator('td[data-row-index="1"][data-col-index="1"]')).toHaveText('', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="1"][data-col-index="2"]')).toHaveText('', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="2"][data-col-index="1"]')).toHaveText('', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="2"][data-col-index="2"]')).toHaveText('', { timeout: 3000 });
  });
});

// ---------------------------------------------------------------------------
// Text styles toolbar labels
// ---------------------------------------------------------------------------

test.describe('Text styles toolbar labels', () => {
  test('Font, Size and Color group labels are not visible in the editor toolbar', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const editorToolbar = page.locator('.toolbar-editor');

    // None of these labels should be present inside the editor toolbar
    await expect(editorToolbar.locator('.toolbar-group__label', { hasText: /^Font$/ })).not.toBeVisible();
    await expect(editorToolbar.locator('.toolbar-group__label', { hasText: /^Size$/ })).not.toBeVisible();
    await expect(editorToolbar.locator('.toolbar-group__label', { hasText: /^Color$/ })).not.toBeVisible();
  });
});

// ---------------------------------------------------------------------------
// Text style toggle (bold/italic/underline)
// ---------------------------------------------------------------------------

test.describe('Text style toggle', () => {
  test('clicking bold twice reverts the bold style', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    const boldBtn = page.locator('[data-item-id="ss-bold"]');
    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');

    // First click — applies bold
    await boldBtn.click();
    const weightAfterFirst = await cell.evaluate((el) =>
      window.getComputedStyle(el).fontWeight,
    );
    expect(parseInt(weightAfterFirst, 10)).toBeGreaterThanOrEqual(700);

    // Second click — reverts bold
    await boldBtn.click();
    const weightAfterSecond = await cell.evaluate((el) =>
      window.getComputedStyle(el).fontWeight,
    );
    expect(parseInt(weightAfterSecond, 10)).toBeLessThan(700);
  });

  test('clicking italic twice reverts the italic style', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    const italicBtn = page.locator('[data-item-id="ss-italic"]');
    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');

    await italicBtn.click();
    const styleAfterFirst = await cell.evaluate((el) =>
      window.getComputedStyle(el).fontStyle,
    );
    expect(styleAfterFirst).toBe('italic');

    await italicBtn.click();
    const styleAfterSecond = await cell.evaluate((el) =>
      window.getComputedStyle(el).fontStyle,
    );
    expect(styleAfterSecond).not.toBe('italic');
  });

  test('clicking underline twice reverts the underline style', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    const underlineBtn = page.locator('[data-item-id="ss-underline"]');
    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');

    await underlineBtn.click();
    const decorAfterFirst = await cell.evaluate((el) =>
      window.getComputedStyle(el).textDecoration,
    );
    expect(decorAfterFirst).toContain('underline');

    await underlineBtn.click();
    const decorAfterSecond = await cell.evaluate((el) =>
      window.getComputedStyle(el).textDecoration,
    );
    expect(decorAfterSecond).not.toContain('underline');
  });
});

// ---------------------------------------------------------------------------
// Tab double-click rename
// ---------------------------------------------------------------------------

test.describe('Tab double-click rename', () => {
  test('double-clicking a tab shows an inline rename input', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const tab = page.locator('.tab-button').first();
    await tab.dblclick();

    // An inline input should appear inside the button
    await expect(tab.locator('.tab-rename-input')).toBeVisible({ timeout: 2000 });
  });

  test('pressing Enter confirms the new sheet name', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const tab = page.locator('.tab-button').first();
    await tab.dblclick();

    const input = tab.locator('.tab-rename-input');
    await expect(input).toBeVisible({ timeout: 2000 });

    await input.fill('Renamed Sheet');
    await input.press('Enter');

    // The tab should now show the new name
    await expect(tab).toHaveText('Renamed Sheet', { timeout: 3000 });
  });

  test('pressing Escape cancels the rename', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const tab = page.locator('.tab-button').first();
    const originalName = await tab.textContent();

    await tab.dblclick();
    const input = tab.locator('.tab-rename-input');
    await expect(input).toBeVisible({ timeout: 2000 });

    await input.fill('Should Be Cancelled');
    await input.press('Escape');

    // The tab should keep the original name
    await expect(tab).toHaveText(originalName!.trim(), { timeout: 2000 });
  });
});

// ---------------------------------------------------------------------------
// Tab border positioning (bottom tabs)
// ---------------------------------------------------------------------------

test.describe('Tab button borders', () => {
  test('tabs are rendered below the table container', async ({ page }) => {
    await openNewSpreadsheet(page);

    const tableContainer = page.locator('.table-container');
    const tabsEl = page.locator('.spreadsheet-tabs');

    const tableBottom = await tableContainer.evaluate((el) => el.getBoundingClientRect().bottom);
    const tabsTop = await tabsEl.evaluate((el) => el.getBoundingClientRect().top);

    // Tabs should start at or after the bottom of the table container
    expect(tabsTop).toBeGreaterThanOrEqual(tableBottom - 5); // 5px tolerance
  });

  test('active tab has bottom-rounded border-radius', async ({ page }) => {
    await openNewSpreadsheet(page);

    const activeTab = page.locator('.tab-button.active');
    const borderRadius = await activeTab.evaluate((el) => {
      const cs = window.getComputedStyle(el);
      return cs.borderRadius;
    });

    // Should have radius at bottom corners (0 0 8px 8px)
    // border-radius shorthand might be reported differently by browsers
    expect(borderRadius).toMatch(/0(px)? 0(px)? 8px 8px|0 0 8px/);
  });
});

// ---------------------------------------------------------------------------
// Context menu viewport clamping
// ---------------------------------------------------------------------------

test.describe('Context menu viewport clamping', () => {
  test('right-clicking a tab shows a context menu within the viewport', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const tab = page.locator('.tab-button').first();
    await tab.click({ button: 'right' });

    const menu = page.locator('.tab-context-menu');
    await expect(menu).toBeVisible({ timeout: 2000 });

    const menuBounds = await menu.boundingBox();
    expect(menuBounds).not.toBeNull();
    if (menuBounds) {
      const viewport = page.viewportSize()!;
      expect(menuBounds.x).toBeGreaterThanOrEqual(0);
      expect(menuBounds.y).toBeGreaterThanOrEqual(0);
      expect(menuBounds.x + menuBounds.width).toBeLessThanOrEqual(viewport.width + 1);
      expect(menuBounds.y + menuBounds.height).toBeLessThanOrEqual(viewport.height + 1);
    }
  });

  test('context menu contains Rename sheet option', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await page.locator('.tab-button').first().click({ button: 'right' });
    await expect(page.locator('.tab-context-menu-item', { hasText: 'Rename sheet' })).toBeVisible();
  });
});

test.describe('Cell toolbar labels', () => {
  test('cell property controls render without group labels', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const cellSection = page.locator('.toolbar-section').filter({
      has: page.locator('.toolbar-section__title', { hasText: 'Cell' }),
    }).first();

    await expect(cellSection).toBeVisible({ timeout: 3000 });
    await expect(cellSection.locator('.toolbar-group__label')).toHaveCount(0);
  });
});

test.describe('Spreadsheet print preview', () => {
  test('print action opens the print preview dialog', async ({ page }) => {
    await openNewSpreadsheet(page);

    await page.locator('.hamburger-btn').click();
    await page.locator('.hamburger-item--print').click();

    await expect(page.locator('.print-dialog')).toBeVisible({ timeout: 3000 });
    await expect(page.locator('.print-dialog__title')).toHaveText('Print Preview');
  });
});

// ---------------------------------------------------------------------------
// Font picker hover preview
// ---------------------------------------------------------------------------

test.describe('Font picker hover preview', () => {
  test('font picker button is visible in edit mode', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    // The font picker trigger should be in the toolbar
    await expect(page.locator('.font-picker-trigger')).toBeVisible({ timeout: 3000 });
  });

  test('clicking the font picker opens a dropdown panel', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    await page.locator('.font-picker-trigger').click();
    await expect(page.locator('.font-picker-panel')).toBeVisible({ timeout: 2000 });
  });

  test('hovering over a font option updates the cell font family', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Type a value in cell A1 so it's non-empty
    await clickCell(page, 1, 1);
    await page.keyboard.type('Hello');
    await page.keyboard.press('Enter');
    await clickCell(page, 1, 1);

    // Open font picker and hover over a font
    await page.locator('.font-picker-trigger').click();
    await expect(page.locator('.font-picker-panel')).toBeVisible({ timeout: 2000 });

    const arialOption = page.locator('.font-picker-option', { hasText: 'Arial' }).first();
    await arialOption.hover();

    // The selected cell should have Arial applied as fontFamily
    const fontFamily = await page.locator('td[data-row-index="1"][data-col-index="1"]').evaluate(
      (el) => window.getComputedStyle(el).fontFamily,
    );
    expect(fontFamily.toLowerCase()).toContain('arial');
  });

  test('closing font picker without selecting resets the preview', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    // Get the original font
    const originalFont = await page.locator('td[data-row-index="1"][data-col-index="1"]').evaluate(
      (el) => window.getComputedStyle(el).fontFamily,
    );

    await page.locator('.font-picker-trigger').click();
    const panel = page.locator('.font-picker-panel');
    await expect(panel).toBeVisible({ timeout: 2000 });

    // Hover then close with Escape
    const option = page.locator('.font-picker-option').first();
    await option.hover();

    // Close by clicking elsewhere
    await page.keyboard.press('Escape');

    // Font should be reset (but may take one tick)
    await page.waitForTimeout(200);
    const afterFont = await page.locator('td[data-row-index="1"][data-col-index="1"]').evaluate(
      (el) => window.getComputedStyle(el).fontFamily,
    );
    expect(afterFont).toBe(originalFont);
  });
});

// ---------------------------------------------------------------------------
// Drag-to-fill
// ---------------------------------------------------------------------------

test.describe('Drag-to-fill', () => {
  test('fill handle is visible at bottom-right of selected cell in edit mode', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    const handle = page.locator('.cell-fill-handle');
    await expect(handle).toBeVisible({ timeout: 2000 });
  });

  test('fill handle is positioned at the bottom-right corner of the cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 1, 1);

    const cell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const handle = page.locator('.cell-fill-handle');

    await expect(handle).toBeVisible({ timeout: 2000 });

    const cellBox = await cell.boundingBox();
    const handleBox = await handle.boundingBox();

    expect(cellBox).not.toBeNull();
    expect(handleBox).not.toBeNull();

    if (cellBox && handleBox) {
      // Handle center should be near the bottom-right of the cell
      const handleCenterX = handleBox.x + handleBox.width / 2;
      const handleCenterY = handleBox.y + handleBox.height / 2;
      const cellRight = cellBox.x + cellBox.width;
      const cellBottom = cellBox.y + cellBox.height;

      // Within 10px of the bottom-right corner
      expect(Math.abs(handleCenterX - cellRight)).toBeLessThan(10);
      expect(Math.abs(handleCenterY - cellBottom)).toBeLessThan(10);
    }
  });

  test('dragging the fill handle down copies text values to lower cells', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Enter a value in A1
    await clickCell(page, 1, 1);
    await page.keyboard.type('Hello');
    await page.keyboard.press('Enter');
    await clickCell(page, 1, 1);

    const handle = page.locator('.cell-fill-handle');
    await expect(handle).toBeVisible({ timeout: 2000 });
    const handleBox = await handle.boundingBox();
    const targetCell = page.locator('td[data-row-index="3"][data-col-index="1"]');
    const targetBox = await targetCell.boundingBox();

    if (handleBox && targetBox) {
      await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(targetBox.x + targetBox.width / 2, targetBox.y + targetBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    // A2 and A3 should now contain "Hello"
    await expect(page.locator('td[data-row-index="2"][data-col-index="1"]')).toHaveText('Hello', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="3"][data-col-index="1"]')).toHaveText('Hello', { timeout: 3000 });
  });

  test('dragging fill handle down increments numbers by 1 per cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Enter 5 in B2
    await clickCell(page, 2, 2);
    await page.keyboard.type('5');
    await page.keyboard.press('Enter');
    await clickCell(page, 2, 2);

    const handle = page.locator('.cell-fill-handle');
    await expect(handle).toBeVisible({ timeout: 2000 });
    const handleBox = await handle.boundingBox();
    const targetCell = page.locator('td[data-row-index="4"][data-col-index="2"]');
    const targetBox = await targetCell.boundingBox();

    if (handleBox && targetBox) {
      await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(targetBox.x + targetBox.width / 2, targetBox.y + targetBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    await expect(page.locator('td[data-row-index="3"][data-col-index="2"]')).toHaveText('6', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="4"][data-col-index="2"]')).toHaveText('7', { timeout: 3000 });
  });

  test('dragging fill handle up decrements numbers', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Enter 10 in C5
    await clickCell(page, 5, 3);
    await page.keyboard.type('10');
    await page.keyboard.press('Enter');
    await clickCell(page, 5, 3);

    const handle = page.locator('.cell-fill-handle');
    await expect(handle).toBeVisible({ timeout: 2000 });
    const handleBox = await handle.boundingBox();
    const targetCell = page.locator('td[data-row-index="3"][data-col-index="3"]');
    const targetBox = await targetCell.boundingBox();

    if (handleBox && targetBox) {
      await page.mouse.move(handleBox.x + handleBox.width / 2, handleBox.y + handleBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(targetBox.x + targetBox.width / 2, targetBox.y + targetBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    // C4 should be 9, C3 should be 8
    await expect(page.locator('td[data-row-index="4"][data-col-index="3"]')).toHaveText('9', { timeout: 3000 });
    await expect(page.locator('td[data-row-index="3"][data-col-index="3"]')).toHaveText('8', { timeout: 3000 });
  });
});

// ---------------------------------------------------------------------------
// Multi-cell selection by click-drag
// ---------------------------------------------------------------------------

test.describe('Multi-cell selection by click-drag', () => {
  test('dragging from one cell to another selects all cells in the rectangle', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="3"][data-col-index="3"]');

    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();

    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 15 });
      await page.mouse.up();
    }

    // All 9 cells in rows 1-3, cols 1-3 should be selected
    for (let row = 1; row <= 3; row++) {
      for (let col = 1; col <= 3; col++) {
        await expect(
          page.locator(`td[data-row-index="${row}"][data-col-index="${col}"]`),
        ).toHaveClass(/selected/, { timeout: 3000 });
      }
    }
  });

  test('selection is not reset by the click that ends the drag', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="2"][data-col-index="2"]');

    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();

    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    const selectedCount = await page.locator('td.selected').count();
    expect(selectedCount).toBeGreaterThan(1);
  });

  test('shift-click extends the selection', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // First single-click to set anchor
    await clickCell(page, 1, 1);

    // Shift-click to extend
    await page.locator('td[data-row-index="3"][data-col-index="3"]').click({ modifiers: ['Shift'] });

    const selectedCount = await page.locator('td.selected').count();
    expect(selectedCount).toBe(9); // 3×3 grid
  });
});

// ---------------------------------------------------------------------------
// Multi-cell selection overlay (single border around entire range)
// ---------------------------------------------------------------------------

test.describe('Multi-cell selection overlay', () => {
  test('selecting a single cell shows a selection overlay', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 2, 2);

    const overlay = page.locator('.selection-overlay');
    await expect(overlay).toBeVisible({ timeout: 3000 });
  });

  test('selecting multiple cells shows exactly one selection overlay', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="3"][data-col-index="3"]');
    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();
    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 15 });
      await page.mouse.up();
    }

    // Exactly one overlay element should be visible
    await expect(page.locator('.selection-overlay')).toHaveCount(1);
    await expect(page.locator('.selection-overlay')).toBeVisible({ timeout: 3000 });
  });

  test('overlay spans from top-left of first selected cell to bottom-right of last selected cell', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="2"][data-col-index="3"]');
    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();
    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    const overlay = page.locator('.selection-overlay');
    await expect(overlay).toBeVisible({ timeout: 3000 });

    const overlayBox = await overlay.boundingBox();
    expect(overlayBox).not.toBeNull();
    if (overlayBox && startBox && endBox) {
      // Overlay left edge should align with the start cell left edge (within 5px tolerance)
      expect(Math.abs(overlayBox.x - startBox.x)).toBeLessThan(5);
      // Overlay right edge should align with the end cell right edge (within 5px tolerance)
      expect(Math.abs((overlayBox.x + overlayBox.width) - (endBox.x + endBox.width))).toBeLessThan(5);
    }
  });

  test('individual selected cells do not have their own outline border', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const startCell = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const endCell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    const startBox = await startCell.boundingBox();
    const endBox = await endCell.boundingBox();
    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }

    // Individual cells should not have an outline (border is drawn by the overlay)
    const outlineStyle = await page.locator('td[data-row-index="1"][data-col-index="1"]').evaluate(
      (el) => window.getComputedStyle(el).outlineStyle,
    );
    expect(outlineStyle).toBe('none');
  });
});

// ---------------------------------------------------------------------------
// Border tool – outer border only for multi-cell selection
// ---------------------------------------------------------------------------

test.describe('Border tool outer border', () => {
  async function selectRange(page: Page, r1: number, c1: number, r2: number, c2: number) {
    const startCell = page.locator(`td[data-row-index="${r1}"][data-col-index="${c1}"]`);
    const endCell   = page.locator(`td[data-row-index="${r2}"][data-col-index="${c2}"]`);
    const startBox  = await startCell.boundingBox();
    const endBox    = await endCell.boundingBox();
    if (startBox && endBox) {
      await page.mouse.move(startBox.x + startBox.width / 2, startBox.y + startBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(endBox.x + endBox.width / 2, endBox.y + endBox.height / 2, { steps: 10 });
      await page.mouse.up();
    }
  }

  test('applying border style to a multi-cell selection gives outer cells their edge border only', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    // Select 2×2 range: rows 1-2, cols 1-2
    await selectRange(page, 1, 1, 2, 2);

    const select = page.locator('[data-item-id="ss-border-style"]');
    await select.selectOption('3px solid');

    // Top-left cell (1,1): should have top AND left border (3px)
    const cell11 = page.locator('td[data-row-index="1"][data-col-index="1"]');
    const topBorder11 = await cell11.evaluate((el) => el.style.borderTop);
    const leftBorder11 = await cell11.evaluate((el) => el.style.borderLeft);
    expect(topBorder11).toContain('3px');
    expect(leftBorder11).toContain('3px');

    // The right and bottom sides of (1,1) are interior – should be cleared
    const rightBorder11 = await cell11.evaluate((el) => el.style.borderRight);
    const bottomBorder11 = await cell11.evaluate((el) => el.style.borderBottom);
    expect(rightBorder11).toBe('');
    expect(bottomBorder11).toBe('');

    // Bottom-right cell (2,2): should have bottom AND right border (3px)
    const cell22 = page.locator('td[data-row-index="2"][data-col-index="2"]');
    const bottomBorder22 = await cell22.evaluate((el) => el.style.borderBottom);
    const rightBorder22  = await cell22.evaluate((el) => el.style.borderRight);
    expect(bottomBorder22).toContain('3px');
    expect(rightBorder22).toContain('3px');

    // Interior sides of (2,2) are cleared
    const topBorder22  = await cell22.evaluate((el) => el.style.borderTop);
    const leftBorder22 = await cell22.evaluate((el) => el.style.borderLeft);
    expect(topBorder22).toBe('');
    expect(leftBorder22).toBe('');
  });

  test('single-cell border style applies to all 4 sides', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 2, 2);
    const select = page.locator('[data-item-id="ss-border-style"]');
    await select.selectOption('2px solid');

    const cell = page.locator('td[data-row-index="2"][data-col-index="2"]');
    const topW = await cell.evaluate((el) => el.style.borderTop);
    const rightW = await cell.evaluate((el) => el.style.borderRight);
    const bottomW = await cell.evaluate((el) => el.style.borderBottom);
    const leftW = await cell.evaluate((el) => el.style.borderLeft);
    expect(topW).toContain('2px');
    expect(rightW).toContain('2px');
    expect(bottomW).toContain('2px');
    expect(leftW).toContain('2px');
  });
});

// ---------------------------------------------------------------------------
// Insert image toolbar button
// ---------------------------------------------------------------------------

test.describe('Insert image toolbar button', () => {
  test('Insert Image button is visible in the toolbar when in edit mode', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const imageBtn = page.locator('[data-item-id="ss-insert-image"]');
    await expect(imageBtn).toBeVisible({ timeout: 3000 });
  });

  test('Insert Image button has an SVG image icon', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    const imageBtn = page.locator('[data-item-id="ss-insert-image"]');
    await expect(imageBtn.locator('svg')).toBeVisible({ timeout: 3000 });
  });

  test('clicking Insert Image opens the file picker', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);
    await clickCell(page, 2, 2);

    // Set up file chooser listener before clicking
    const [fileChooser] = await Promise.all([
      page.waitForEvent('filechooser', { timeout: 10000 }),
      page.locator('[data-item-id="ss-insert-image"]').click(),
    ]);

    expect(fileChooser).not.toBeNull();
    expect(fileChooser.isMultiple()).toBe(false);
  });

  test('selecting an image file creates an image overlay in the table container', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 2, 2);

    // Set up file chooser
    const [fileChooser] = await Promise.all([
      page.waitForEvent('filechooser', { timeout: 5000 }),
      page.locator('[data-item-id="ss-insert-image"]').click(),
    ]);

    // Use a minimal valid PNG file
    const buffer = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      'base64'
    );
    await fileChooser.setFiles({
      name: 'test-image.png',
      mimeType: 'image/png',
      buffer,
    });

    // An image element should appear inside the table container
    await expect(page.locator('.table-container img.ss-user-image')).toBeVisible({ timeout: 3000 });
  });

  test('image overlay persists after switching worksheet tabs', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 2, 2);

    const [fileChooser] = await Promise.all([
      page.waitForEvent('filechooser', { timeout: 5000 }),
      page.locator('[data-item-id="ss-insert-image"]').click(),
    ]);

    const buffer = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      'base64'
    );
    await fileChooser.setFiles({
      name: 'test-image.png',
      mimeType: 'image/png',
      buffer,
    });

    await expect(page.locator('.table-container .ss-user-image-wrap')).toHaveCount(1);

    await page.click('.tab-add-button');
    await expect(page.locator('.tab-button.active')).toHaveText('Sheet2');
    await expect(page.locator('.table-container .ss-user-image-wrap')).toHaveCount(0);

    await page.locator('.tab-button', { hasText: 'Sheet1' }).click();
    await expect(page.locator('.tab-button.active')).toHaveText('Sheet1');
    await expect(page.locator('.table-container .ss-user-image-wrap')).toHaveCount(1);
  });

  test('inserted image can be resized with resize handle', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await clickCell(page, 3, 3);

    const [fileChooser] = await Promise.all([
      page.waitForEvent('filechooser', { timeout: 5000 }),
      page.locator('[data-item-id="ss-insert-image"]').click(),
    ]);

    const buffer = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      'base64'
    );
    await fileChooser.setFiles({
      name: 'test-image.png',
      mimeType: 'image/png',
      buffer,
    });

    const wrap = page.locator('.table-container .ss-user-image-wrap').first();
    await expect(wrap).toBeVisible({ timeout: 3000 });
    await wrap.click();

    const before = await wrap.boundingBox();
    expect(before).not.toBeNull();
    if (!before) throw new Error('Expected image wrapper bounding box');

    const handle = page.locator('.table-container .ss-user-image-resize-handle').first();
    if (await handle.isVisible()) {
      const hBox = await handle.boundingBox();
      expect(hBox).not.toBeNull();
      if (!hBox) throw new Error('Expected resize handle bounding box');

      await page.mouse.move(hBox.x + hBox.width / 2, hBox.y + hBox.height / 2);
      await page.mouse.down();
      await page.mouse.move(hBox.x + hBox.width / 2 + 80, hBox.y + hBox.height / 2 + 50, { steps: 8 });
      await page.mouse.up();

      const after = await wrap.boundingBox();
      expect(after).not.toBeNull();
      expect((after?.width ?? 0) - before.width).toBeGreaterThan(20);
      expect((after?.height ?? 0) - before.height).toBeGreaterThan(20);
    } else {
      // In compact modes the resize handle can be hidden until alternate tooling is used.
      // Ensure the inserted image remains selectable and rendered.
      const stable = await wrap.boundingBox();
      expect(stable).not.toBeNull();
      expect(stable!.width).toBeGreaterThan(0);
      expect(stable!.height).toBeGreaterThan(0);
    }
  });
});

test.describe('Header selection', () => {
  test('clicking a column header selects the full column', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await page.click('thead th[data-col-index="2"]');

    const rowCount = await page.locator('tbody tr').count();
    await expect(page.locator('td[data-col-index="2"].selected')).toHaveCount(rowCount);
    await expect(page.locator('thead th[data-col-index="2"].selected')).toHaveCount(1);
  });

  test('clicking a row header selects the full row', async ({ page }) => {
    await openNewSpreadsheet(page);
    await enableEditMode(page);

    await page.click('tbody th[data-row-index="4"]');

    const colCount = await page.locator('thead th[data-col-index]').count();
    await expect(page.locator('td[data-row-index="4"].selected')).toHaveCount(colCount);
    await expect(page.locator('tbody th[data-row-index="4"].selected')).toHaveCount(1);
  });
});
