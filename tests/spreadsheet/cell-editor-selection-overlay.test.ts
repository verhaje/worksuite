import { describe, it, expect, afterEach } from 'vitest';
import { vi } from 'vitest';
import { CellEditor } from '../../src/spreadsheet/ui/CellEditor';
import { TABLE_RESIZE_END_EVENT, TABLE_RESIZE_START_EVENT } from '../../src/spreadsheet/ui/TableResizer';

function createManagerStub() {
  return {
    activeSheet: 'Sheet1',
    cellStores: new Map([
      ['Sheet1', {
        getCell: () => undefined,
        get: () => undefined,
        getDirtyCells: () => [],
      }],
    ]),
    onCellUpdated: null,
    ensureSheetStore: () => undefined,
    ensureGraphReady: async () => undefined,
    recalcEngine: {
      setCellFormula: async () => undefined,
      setCellValue: async () => undefined,
    },
    graph: {
      clearCell: () => undefined,
    },
  } as any;
}

function dispatchPointerDown(target: HTMLElement): void {
  const event = new Event('pointerdown', { bubbles: true });
  Object.defineProperty(event, 'pointerId', { value: 1 });
  target.dispatchEvent(event);
}

describe('CellEditor selection overlay', () => {
  afterEach(() => {
    vi.useRealTimers();
  });

  it('updates overlay dimensions when selected cell size changes', async () => {
    // Use fake timers so requestAnimationFrame (polyfilled as setTimeout) can be flushed.
    vi.useFakeTimers();

    const tableContainer = document.createElement('div');
    const table = document.createElement('table');
    const row = document.createElement('tr');
    const cell = document.createElement('td');
    cell.dataset.rowIndex = '1';
    cell.dataset.colIndex = '1';
    row.appendChild(cell);
    table.appendChild(row);
    tableContainer.appendChild(table);
    document.body.appendChild(tableContainer);

    const formulaBar = document.createElement('div');
    const formulaInput = document.createElement('input');
    const formulaCellRef = document.createElement('div');
    formulaBar.appendChild(formulaInput);
    formulaBar.appendChild(formulaCellRef);
    document.body.appendChild(formulaBar);

    tableContainer.getBoundingClientRect = () => ({
      top: 0,
      left: 0,
      right: 400,
      bottom: 300,
      width: 400,
      height: 300,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    }) as DOMRect;

    let width = 100;
    let height = 24;
    cell.getBoundingClientRect = () => ({
      top: 10,
      left: 20,
      right: 20 + width,
      bottom: 10 + height,
      width,
      height,
      x: 20,
      y: 10,
      toJSON: () => ({}),
    }) as DOMRect;

    const editor = new CellEditor({
      tableContainer,
      formulaInput,
      formulaCellRef,
      formulaBar,
      workbookManager: createManagerStub(),
    });

    cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));

    // Selection overlay is updated via requestAnimationFrame to avoid forced-synchronous-layout.
    // Advance fake timers to flush the pending rAF callback.
    vi.advanceTimersByTime(50);

    const overlay = tableContainer.querySelector('.selection-overlay') as HTMLDivElement;
    expect(overlay.style.width).toBe('100px');
    expect(overlay.style.height).toBe('24px');

    width = 160;
    height = 36;
    cell.style.width = '160px';
    cell.style.height = '36px';

    // Flush MutationObserver (microtask) then rAF (setTimeout)
    await Promise.resolve();
    vi.advanceTimersByTime(50);

    expect(overlay.style.width).toBe('160px');
    expect(overlay.style.height).toBe('36px');

    editor.dispose();
  });

  it('defers overlay recalculation during resize and refreshes once at resize end', async () => {
    vi.useFakeTimers();

    const tableContainer = document.createElement('div');
    const table = document.createElement('table');
    const row = document.createElement('tr');
    const cell = document.createElement('td');
    cell.dataset.rowIndex = '1';
    cell.dataset.colIndex = '1';
    row.appendChild(cell);
    table.appendChild(row);
    tableContainer.appendChild(table);
    document.body.appendChild(tableContainer);

    const formulaBar = document.createElement('div');
    const formulaInput = document.createElement('input');
    const formulaCellRef = document.createElement('div');
    formulaBar.appendChild(formulaInput);
    formulaBar.appendChild(formulaCellRef);
    document.body.appendChild(formulaBar);

    tableContainer.getBoundingClientRect = () => ({
      top: 0,
      left: 0,
      right: 500,
      bottom: 300,
      width: 500,
      height: 300,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    }) as DOMRect;

    let width = 100;
    let height = 24;
    cell.getBoundingClientRect = () => ({
      top: 10,
      left: 20,
      right: 20 + width,
      bottom: 10 + height,
      width,
      height,
      x: 20,
      y: 10,
      toJSON: () => ({}),
    }) as DOMRect;

    const editor = new CellEditor({
      tableContainer,
      formulaInput,
      formulaCellRef,
      formulaBar,
      workbookManager: createManagerStub(),
    });

    cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    vi.advanceTimersByTime(50);

    const overlay = tableContainer.querySelector('.selection-overlay') as HTMLDivElement;
    expect(overlay.style.width).toBe('100px');
    expect(overlay.style.height).toBe('24px');

    table.dispatchEvent(new CustomEvent(TABLE_RESIZE_START_EVENT, { bubbles: true }));

    width = 180;
    height = 40;
    cell.style.width = '180px';
    cell.style.height = '40px';

    await Promise.resolve();
    vi.advanceTimersByTime(50);

    // Still old dimensions while resize is active.
    expect(overlay.style.width).toBe('100px');
    expect(overlay.style.height).toBe('24px');

    table.dispatchEvent(new CustomEvent(TABLE_RESIZE_END_EVENT, { bubbles: true }));
    await Promise.resolve();
    vi.advanceTimersByTime(50);

    // Single deferred update after resize finishes.
    expect(overlay.style.width).toBe('180px');
    expect(overlay.style.height).toBe('40px');

    editor.dispose();
  });

  it('ignores header cursor-only style mutations so resize hover does not churn overlay updates', async () => {
    vi.useFakeTimers();

    const tableContainer = document.createElement('div');
    const table = document.createElement('table');
    const headRow = document.createElement('tr');
    const header = document.createElement('th');
    header.dataset.colIndex = '1';
    headRow.appendChild(header);
    const thead = document.createElement('thead');
    thead.appendChild(headRow);

    const bodyRow = document.createElement('tr');
    const cell = document.createElement('td');
    cell.dataset.rowIndex = '1';
    cell.dataset.colIndex = '1';
    bodyRow.appendChild(cell);
    const tbody = document.createElement('tbody');
    tbody.appendChild(bodyRow);

    table.appendChild(thead);
    table.appendChild(tbody);
    tableContainer.appendChild(table);
    document.body.appendChild(tableContainer);

    const formulaBar = document.createElement('div');
    const formulaInput = document.createElement('input');
    const formulaCellRef = document.createElement('div');
    formulaBar.appendChild(formulaInput);
    formulaBar.appendChild(formulaCellRef);
    document.body.appendChild(formulaBar);

    tableContainer.getBoundingClientRect = () => ({
      top: 0,
      left: 0,
      right: 500,
      bottom: 300,
      width: 500,
      height: 300,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    }) as DOMRect;

    let rectReadCount = 0;
    cell.getBoundingClientRect = () => {
      rectReadCount += 1;
      return {
        top: 10,
        left: 20,
        right: 120,
        bottom: 34,
        width: 100,
        height: 24,
        x: 20,
        y: 10,
        toJSON: () => ({}),
      } as DOMRect;
    };

    const editor = new CellEditor({
      tableContainer,
      formulaInput,
      formulaCellRef,
      formulaBar,
      workbookManager: createManagerStub(),
    });

    cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    vi.advanceTimersByTime(50);

    const rectReadsAfterSelection = rectReadCount;
    header.style.cursor = 'col-resize';

    await Promise.resolve();
    vi.advanceTimersByTime(50);

    expect(rectReadCount).toBe(rectReadsAfterSelection);

    editor.dispose();
  });

  it('starts inline editing for plain typing after selecting a cell', () => {
    const tableContainer = document.createElement('div');
    const table = document.createElement('table');
    const row = document.createElement('tr');
    const cell = document.createElement('td');
    cell.dataset.rowIndex = '1';
    cell.dataset.colIndex = '1';
    row.appendChild(cell);
    table.appendChild(row);
    tableContainer.appendChild(table);
    document.body.appendChild(tableContainer);

    const formulaBar = document.createElement('div');
    const formulaInput = document.createElement('input');
    const formulaCellRef = document.createElement('div');
    formulaBar.appendChild(formulaInput);
    formulaBar.appendChild(formulaCellRef);
    document.body.appendChild(formulaBar);

    const editor = new CellEditor({
      tableContainer,
      formulaInput,
      formulaCellRef,
      formulaBar,
      workbookManager: createManagerStub(),
    });
    editor.setEditEnabled(true);

    dispatchPointerDown(cell);
    cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'a', bubbles: true }));

    const inlineInput = document.querySelector('.inline-cell-editor') as HTMLInputElement | null;
    expect(inlineInput).not.toBeNull();
    expect(inlineInput?.value).toBe('a');
    expect(document.activeElement).toBe(inlineInput);
    expect(formulaInput.value).toBe('');

    editor.dispose();
  });

  it('routes typing that starts with an equals sign to the formula bar', () => {
    const tableContainer = document.createElement('div');
    const table = document.createElement('table');
    const row = document.createElement('tr');
    const cell = document.createElement('td');
    cell.dataset.rowIndex = '1';
    cell.dataset.colIndex = '1';
    row.appendChild(cell);
    table.appendChild(row);
    tableContainer.appendChild(table);
    document.body.appendChild(tableContainer);

    const formulaBar = document.createElement('div');
    const formulaInput = document.createElement('input');
    const formulaCellRef = document.createElement('div');
    formulaBar.appendChild(formulaInput);
    formulaBar.appendChild(formulaCellRef);
    document.body.appendChild(formulaBar);

    const editor = new CellEditor({
      tableContainer,
      formulaInput,
      formulaCellRef,
      formulaBar,
      workbookManager: createManagerStub(),
    });
    editor.setEditEnabled(true);

    dispatchPointerDown(cell);
    cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    document.dispatchEvent(new KeyboardEvent('keydown', { key: '=', bubbles: true }));

    expect(formulaInput.value).toBe('=');
    expect(document.activeElement).toBe(formulaInput);
    expect(document.querySelector('.inline-cell-editor')).toBeNull();

    editor.dispose();
  });
});
