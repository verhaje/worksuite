import { afterEach, describe, it, expect } from 'vitest';
import { TableEditor } from '../../src/shared/ui/table-editor/TableEditor';
import { createEmptyTable } from '../../src/shared/ui/table-editor/TableEditorUtils';

function clickCell(cell: HTMLElement): void {
  cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }));
  cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, button: 0 }));
  cell.dispatchEvent(new MouseEvent('click', { bubbles: true, button: 0 }));
}

function setCaret(editable: HTMLElement, offset: number): void {
  const textNode = editable.firstChild;
  if (!textNode) return;
  const selection = window.getSelection();
  if (!selection) return;

  const range = document.createRange();
  range.setStart(textNode, offset);
  range.collapse(true);
  selection.removeAllRanges();
  selection.addRange(range);
}

afterEach(() => {
  document.body.innerHTML = '';
  window.getSelection()?.removeAllRanges();
});

describe('TableEditor inline edit focus', () => {
  it('focuses the clicked editable cell in edit mode', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);

    const editor = new TableEditor(host, {
      data: createEmptyTable(2, 2),
      editable: true,
      resizable: false,
      showMiniToolbar: false,
    });

    const cell = host.querySelector('.te-grid-cell[data-row="0"][data-col="0"]') as HTMLElement;
    const editable = (cell.querySelector('.te-content-text') ?? cell) as HTMLElement;

    clickCell(cell);

    expect(document.activeElement).toBe(editable);

    editor.destroy();
  });

  it('preserves the caret position when a formatting change rerenders the active cell', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);

    const data = createEmptyTable(2, 2);
    data.rows[0].cells[0].content = 'Hello';

    const editor = new TableEditor(host, {
      data,
      editable: true,
      resizable: false,
      showMiniToolbar: false,
    });

    const cell = host.querySelector('.te-grid-cell[data-row="0"][data-col="0"]') as HTMLElement;
    const editable = (cell.querySelector('.te-content-text') ?? cell) as HTMLElement;

    clickCell(cell);
    setCaret(editable, 2);

    editor.setTextAlignment('center');

    const activeCell = host.querySelector('.te-grid-cell[data-row="0"][data-col="0"]') as HTMLElement;
    const selection = window.getSelection();

    expect(document.activeElement).toBe(activeCell);
    expect(selection?.anchorOffset).toBe(2);

    editor.destroy();
  });

  it('undoes and redoes table changes through document keyboard shortcuts', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);

    const editor = new TableEditor(host, {
      data: createEmptyTable(2, 2),
      editable: true,
      resizable: false,
      showMiniToolbar: false,
    });

    const cell = host.querySelector('.te-grid-cell[data-row="0"][data-col="0"]') as HTMLElement;
    cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }));
    cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, button: 0 }));

    editor.setTextAlignment('center');
    expect(editor.getData().rows[0].cells[0].textAlign).toBe('center');

    document.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'z', ctrlKey: true }));
    expect(editor.getData().rows[0].cells[0].textAlign).toBe('left');

    document.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'y', ctrlKey: true }));
    expect(editor.getData().rows[0].cells[0].textAlign).toBe('center');

    editor.destroy();
  });

  it('places the move indicator on the first-row last cell when configured', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);

    const editor = new TableEditor(host, {
      data: createEmptyTable(2, 2),
      editable: true,
      resizable: false,
      showMiniToolbar: false,
      moveHandlePlacement: 'first-row-last-cell-top',
      onMoveTable: () => undefined,
    });

    const handle = host.querySelector('.te-grid-move-handle') as HTMLElement | null;
    expect(handle).toBeTruthy();

    const hostCell = handle?.closest('.te-grid-cell') as HTMLElement | null;
    expect(hostCell?.dataset['row']).toBe('0');
    expect(hostCell?.dataset['col']).toBe('1');

    editor.destroy();
  });
});
