import { describe, expect, it, vi } from 'vitest';
import { WordTableResizer } from '../../../src/word/ui/WordTableResizer';

function buildRenderedDocument(): HTMLElement {
  const rendered = document.createElement('div');
  rendered.innerHTML = `
    <div class="docx-table-wrapper" data-doc-path="1">
      <table data-doc-path="1">
        <colgroup>
          <col style="width: 100px;">
          <col style="width: 120px;">
        </colgroup>
        <tbody>
          <tr>
            <td>A</td>
            <td>B</td>
          </tr>
          <tr>
            <td>C</td>
            <td>D</td>
          </tr>
        </tbody>
      </table>
    </div>
  `;
  document.body.appendChild(rendered);
  return rendered;
}

describe('WordTableResizer', () => {
  it('emits resize callbacks when pointer drag ends', () => {
    const rendered = buildRenderedDocument();
    const onColumnResize = vi.fn();
    const onRowResize = vi.fn();

    const detach = WordTableResizer.attach(rendered, true, {
      onColumnResize,
      onRowResize,
    });

    const colHandle = rendered.querySelector<HTMLElement>('.word-table-col-resize-handle');
    const rowHandles = rendered.querySelectorAll<HTMLElement>('.word-table-row-resize-handle');
    expect(colHandle).toBeTruthy();
    expect(rowHandles.length).toBe(2);

    colHandle?.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, clientX: 100 }));
    document.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientX: 120 }));
    document.dispatchEvent(new MouseEvent('pointerup', { bubbles: true, clientX: 120 }));

    rowHandles[1]?.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, clientY: 100 }));
    document.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientY: 130 }));
    document.dispatchEvent(new MouseEvent('pointerup', { bubbles: true, clientY: 130 }));

    expect(onColumnResize).toHaveBeenCalled();
    expect(onColumnResize).toHaveBeenCalledWith(1, 0, expect.any(Number));
    expect(onRowResize).toHaveBeenCalled();
    expect(onRowResize).toHaveBeenCalledWith(1, 1, expect.any(Number));

    detach();
    rendered.remove();
  });

  it('positions the table move anchor at the table top-right and updates during resize', () => {
    const rendered = buildRenderedDocument();
    const wrapper = rendered.querySelector<HTMLElement>('.docx-table-wrapper')!;
    const table = rendered.querySelector<HTMLTableElement>('table')!;

    wrapper.getBoundingClientRect = () => ({
      x: 10,
      y: 10,
      top: 10,
      left: 10,
      right: 210,
      bottom: 210,
      width: 200,
      height: 200,
      toJSON: () => ({}),
    }) as DOMRect;

    table.style.width = '120px';
    table.getBoundingClientRect = () => {
      const width = Number.parseFloat(table.style.width) || 120;
      return {
        x: 40,
        y: 20,
        top: 20,
        left: 40,
        right: 40 + width,
        bottom: 100,
        width,
        height: 80,
        toJSON: () => ({}),
      } as DOMRect;
    };

    const detach = WordTableResizer.attach(rendered, true);

    const moveAnchor = rendered.querySelector<HTMLElement>('.word-table-move-anchor');
    expect(moveAnchor).toBeTruthy();
    expect(moveAnchor?.style.top).toBe('13px');
    expect(moveAnchor?.style.left).toBe('139px');

    const sizeHandle = rendered.querySelector<HTMLElement>('.word-table-size-handle');
    expect(sizeHandle).toBeTruthy();

    sizeHandle?.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, clientX: 100, clientY: 100 }));
    document.dispatchEvent(new MouseEvent('pointermove', { bubbles: true, clientX: 140, clientY: 120 }));

    expect(moveAnchor?.style.left).toBe('179px');

    document.dispatchEvent(new MouseEvent('pointerup', { bubbles: true, clientX: 140, clientY: 120 }));

    detach();
    rendered.remove();
  });
});
