import { chromium } from 'playwright';

const browser = await chromium.launch();
const context = await browser.newContext({
  viewport: { width: 1440, height: 900 },
  acceptDownloads: true,
});
const page = await context.newPage();

page.on('console', (msg) => {
  console.log('CONSOLE', msg.type(), msg.text());
});

await page.goto('http://localhost:5173/');
await page.click('[data-action="new-xlsx"]');
await page.waitForSelector('.sheet-table', { timeout: 10_000 });

await page.click('.hamburger-btn');
const editOff = page.locator('.hamburger-item--edit', { hasText: 'Edit: Off' });
if ((await editOff.count()) > 0) {
  await editOff.click();
}

await page.click('td[data-row-index="1"][data-col-index="1"]');
await page.fill('.formula-input', 'Hello');
await page.keyboard.press('Enter');

const electronInfo = await page.evaluate(() => {
  const api = window.electronAPI;
  return {
    exists: Boolean(api),
    keys: Object.keys(api ?? {}),
  };
});
console.log('electronInfo', JSON.stringify(electronInfo));

await page.click('.hamburger-btn');
const menuItems = await page.evaluate(() => {
  return Array.from(document.querySelectorAll('[role="menuitem"]')).map((el) => ({
    text: (el.textContent ?? '').trim(),
    hidden: el.offsetParent === null || el.hidden,
    cls: el.className,
  }));
});
console.log('menuItems', JSON.stringify(menuItems));
await page.getByRole('menuitem', { name: 'Save' }).click();

const savingVisible = await page
  .locator('text=Saving…')
  .isVisible({ timeout: 5000 })
  .catch(() => false);
console.log('savingVisible', savingVisible);

const dialogVisible = await page
  .locator('.file-name-dialog__input')
  .isVisible({ timeout: 120000 })
  .catch(() => false);
console.log('dialogVisible', dialogVisible);

const dialogInfo = await page.evaluate(() => {
  const dialogs = Array.from(document.querySelectorAll('[role="dialog"]')).map((el) => ({
    label: el.getAttribute('aria-label'),
    className: el.className,
    text: (el.textContent ?? '').slice(0, 120),
  }));
  const overlayCount = document.querySelectorAll('.dialog-overlay, .file-name-dialog-overlay').length;
  return { dialogs, overlayCount };
});
console.log('dialogInfo', JSON.stringify(dialogInfo));

if (dialogVisible) {
  await page.locator('.file-name-dialog__input').fill('debug-save.xlsx');
  const downloadPromise = page.waitForEvent('download', { timeout: 10_000 }).catch(() => null);
  await page.locator('.file-name-dialog__actions .btn--primary').click();
  const download = await downloadPromise;
  console.log('downloadCaptured', Boolean(download));
  if (download) {
    console.log('downloadSuggestedName', download.suggestedFilename());
  }
}

await browser.close();
