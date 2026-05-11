/**
 * table-resizer.test.ts
 *
 * Tests for spreadsheet column/row resize behaviour in TableResizer.
 */
import { describe, it, expect, vi, afterEach } from 'vitest';
import { TableResizer, TABLE_RESIZE_END_EVENT, TABLE_RESIZE_START_EVENT } from '../../src/spreadsheet/ui/TableResizer';

// jsdom does not implement PointerEvent — polyfill it so the resizer's event
// listeners can be triggered in unit tests.
if (typeof PointerEvent === 'undefined') {
  // @ts-ignore
  global.PointerEvent = class PointerEvent extends MouseEvent {
    pointerId: number;
    constructor(type: string, init: PointerEventInit & MouseEventInit = {}) {
      super(type, init);
      this.pointerId = (init as PointerEventInit).pointerId ?? 0;
    }
  };
}

if (typeof HTMLElement !== 'undefined') {
  if (!HTMLElement.prototype.setPointerCapture) {
    HTMLElement.prototype.setPointerCapture = function setPointerCapture() {};
  }
  if (!HTMLElement.prototype.releasePointerCapture) {
    HTMLElement.prototype.releasePointerCapture = function releasePointerCapture() {};
  }
  if (!HTMLElement.prototype.hasPointerCapture) {
    HTMLElement.prototype.hasPointerCapture = function hasPointerCapture() { return true; };
  }
}

function buildTable(): HTMLTableElement {
  const table = document.createElement('table');
  table.innerHTML = `
    <colgroup>
      <col style="width: 40px;">
      <col style="width: 80px;">
      <col style="width: 80px;">
    </colgroup>
    <thead>
      <tr>
        <th></th>
        <th>A</th>
        <th>B</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <th>1</th>
        <td>a1</td>
        <td>b1</td>
      </tr>
      <tr>
        <th>2</th>
        <td>a2</td>
        <td>b2</td>
      </tr>
    </tbody>
  `;
  document.body.appendChild(table);
  return table;
}

afterEach(() => {
  vi.useRealTimers();
  document.body.innerHTML = '';
});

describe('TableResizer – column resize', () => {
  it('does not create col-resize-handle elements eagerly', () => {
    const table = buildTable();
    const dispose = TableResizer.attach(table);
    const handles = table.querySelectorAll('.col-resize-handle');
    expect(handles.length).toBe(0);
    dispose();
  });

  it('does NOT mutate col width during drag and applies once on pointerup', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    // With 3 cols and dataColOffset=1, th(A) (cellIndex=1) targets col index 2.
    const col = table.querySelectorAll<HTMLElement>('col')[2];
    const th = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;
    expect(th).toBeTruthy();

    const initialWidth = col.style.width; // '80px'

    th.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));
    // Move pointer on the table; width should not change during drag.
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 150, pointerId: 1 }));

    expect(col.style.width).toBe(initialWidth); // still unchanged before rAF

    // Flush rAF used only for indicator animation; width still should not change.
    vi.advanceTimersByTime(20);
    expect(col.style.width).toBe(initialWidth);

    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 150, pointerId: 1 }));
    expect(col.style.width).toBe(`${Math.max(24, 80 + 50)}px`);
    dispose();
  });

  it('commits width using the latest move value', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    // th(A) (cellIndex=1) targets col index 2 (see targetColIdx formula).
    const col = table.querySelectorAll<HTMLElement>('col')[2];
    const th = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;

    th.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));

    // Fire three moves and release pointer.
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 110, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 120, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 130, pointerId: 1 }));

    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 130, pointerId: 1 }));

    // The committed value must match the LAST move (+30px)
    const expectedWidth = Math.max(24, 80 + 30);
    expect(col.style.width).toBe(`${expectedWidth}px`);

    dispose();
  });

  it('commits width on lostpointercapture to avoid stuck drags', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    // th(A) (cellIndex=1) targets col index 2.
    const col = table.querySelectorAll<HTMLElement>('col')[2];
    const th = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;
    const initialWidth = col.style.width;

    th.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 160, pointerId: 1 }));
    // Do NOT flush rAF — a capture loss should still finish and commit.
    table.dispatchEvent(new PointerEvent('lostpointercapture', { bubbles: true, pointerId: 1 }));

    // Width must be committed even though rAF never fired
    expect(col.style.width).not.toBe(initialWidth);
    expect(col.style.width).toBe(`${Math.max(24, 80 + 60)}px`);

    dispose();
  });

  it('ignores nested column-resize starts while a drag is already active', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    const startSpy = vi.fn();
    const endSpy = vi.fn();
    table.addEventListener(TABLE_RESIZE_START_EVENT, startSpy as EventListener);
    table.addEventListener(TABLE_RESIZE_END_EVENT, endSpy as EventListener);

    const firstHeader = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;
    const secondHeader = table.querySelector<HTMLElement>('thead th:nth-child(3)')!;
    const secondCol = table.querySelectorAll<HTMLElement>('col')[2];
    const initialSecondColWidth = secondCol.style.width;

    firstHeader.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));
    secondHeader.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 200, pointerId: 2 }));

    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 140, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 140, pointerId: 1 }));

    expect(startSpy).toHaveBeenCalledTimes(1);
    expect(endSpy).toHaveBeenCalledTimes(1);
    expect(secondCol.style.width).toBe(`${Math.max(24, 80 + 40)}px`);
    expect(secondCol.style.width).not.toBe(initialSecondColWidth);

    dispose();
  });

  it('keeps col widths unchanged after dispose (delegated listener removed)', () => {
    const table = buildTable();
    const dispose = TableResizer.attach(table);
    expect(table.querySelector('.col-resize-handle')).toBeNull();
    dispose();
    // After dispose, a drag sequence should have no effect on col widths.
    const col = table.querySelectorAll<HTMLElement>('col')[2];
    const widthBefore = col.style.width;
    const th = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;
    th.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientX: 200, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientX: 200, pointerId: 1 }));
    expect(col.style.width).toBe(widthBefore);
  });

  it('does not measure every header cell on pointerdown when col widths are unset', () => {
    const table = document.createElement('table');
    const columnCount = 80;

    const cols = Array.from({ length: columnCount + 1 }, () => '<col>').join('');
    const headers = ['<th></th>', ...Array.from({ length: columnCount }, (_, i) => `<th>C${i + 1}</th>`)].join('');
    const row = ['<th>1</th>', ...Array.from({ length: columnCount }, () => '<td>x</td>')].join('');

    table.innerHTML = `
      <colgroup>${cols}</colgroup>
      <thead><tr>${headers}</tr></thead>
      <tbody><tr>${row}</tr></tbody>
    `;
    document.body.appendChild(table);

    const dispose = TableResizer.attach(table);
    const th = table.querySelector<HTMLElement>('thead th:nth-child(2)')!;

    const originalGetBoundingClientRect = HTMLElement.prototype.getBoundingClientRect;
    let measuredHeaderCount = 0;
    const spy = vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (this: HTMLElement) {
      if (this.tagName === 'TH' && this.closest('thead')) measuredHeaderCount += 1;
      return originalGetBoundingClientRect.call(this);
    });

    th.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientX: 100, pointerId: 1 }));

    // The active header may be measured a couple of times, but we should never scan all headers.
    expect(measuredHeaderCount).toBeLessThan(10);

    spy.mockRestore();
    dispose();
  });
});

describe('TableResizer – row resize', () => {
  it('does not create row-resize-handle elements eagerly', () => {
    const table = buildTable();
    const dispose = TableResizer.attach(table);
    const handles = table.querySelectorAll('.row-resize-handle');
    expect(handles.length).toBe(0);
    dispose();
  });

  it('does NOT mutate row height during delegated drag and applies once on pointerup', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    const firstRow = table.querySelector<HTMLTableRowElement>('tbody tr')!;
    const rowHeader = firstRow.querySelector('th') as HTMLElement;
    expect(rowHeader).toBeTruthy();

    const initialHeight = firstRow.style.height; // ''

    rowHeader.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientY: 50, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientY: 80, pointerId: 1 }));

    expect(firstRow.style.height).toBe(initialHeight); // unchanged before rAF

    vi.advanceTimersByTime(20);
    expect(firstRow.style.height).toBe(''); // still not committed

    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientY: 80, pointerId: 1 }));
    expect(firstRow.style.height).not.toBe('');
    dispose();
  });

  it('commits height on pointercancel with delegated row resize', () => {
    vi.useFakeTimers();
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    const firstRow = table.querySelector<HTMLTableRowElement>('tbody tr')!;
    const rowHeader = firstRow.querySelector('th') as HTMLElement;

    rowHeader.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientY: 50, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientY: 90, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointercancel', { bubbles: true, clientY: 90, pointerId: 1 }));

    expect(firstRow.style.height).not.toBe('');

    dispose();
  });

  it('keeps row heights unchanged after dispose (delegated listener removed)', () => {
    const table = buildTable();
    const dispose = TableResizer.attach(table);

    const firstRow = table.querySelector<HTMLTableRowElement>('tbody tr')!;
    const rowHeader = firstRow.querySelector('th') as HTMLElement;

    dispose();

    rowHeader.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true, clientY: 50, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, clientY: 100, pointerId: 1 }));
    table.dispatchEvent(new PointerEvent('pointerup', { bubbles: true, clientY: 100, pointerId: 1 }));

    expect(firstRow.style.height).toBe('');
  });
});
