import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { TableGridPicker } from '@/shared/ui/TableGridPicker';

function makeAnchor(): HTMLElement {
  const btn = document.createElement('button');
  btn.style.position = 'absolute';
  btn.style.top = '100px';
  btn.style.left = '100px';
  btn.style.width = '40px';
  btn.style.height = '30px';
  document.body.appendChild(btn);
  return btn;
}

describe('TableGridPicker', () => {
  let anchor: HTMLElement;
  let onSelect: ReturnType<typeof vi.fn>;

  beforeEach(() => {
    anchor = makeAnchor();
    onSelect = vi.fn();
  });

  afterEach(() => {
    document.querySelectorAll('.tgp-dropdown').forEach((el) => el.remove());
    anchor.remove();
  });

  // ── open / close ──────────────────────────────────────────────────────────

  it('appends a .tgp-dropdown to the body when opened', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();
    expect(document.querySelector('.tgp-dropdown')).not.toBeNull();
    picker.close();
  });

  it('removes the dropdown from the DOM when closed', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();
    picker.close();
    expect(document.querySelector('.tgp-dropdown')).toBeNull();
  });

  it('calling open() twice does not create a second dropdown', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();
    picker.open();
    expect(document.querySelectorAll('.tgp-dropdown').length).toBe(1);
    picker.close();
  });

  // ── grid cells ────────────────────────────────────────────────────────────

  it('renders maxRows × maxCols cells in the grid (default 8×8 = 64 cells)', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();
    const cells = document.querySelectorAll('.tgp-cell');
    expect(cells.length).toBe(64);
    picker.close();
  });

  it('respects custom maxRows / maxCols', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect, maxRows: 4, maxCols: 6 });
    picker.open();
    expect(document.querySelectorAll('.tgp-cell').length).toBe(24);
    picker.close();
  });

  it('each cell carries correct data-row and data-col attributes', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect, maxRows: 2, maxCols: 3 });
    picker.open();
    const cell = document.querySelector<HTMLElement>('[data-row="2"][data-col="3"]');
    expect(cell).not.toBeNull();
    picker.close();
  });

  // ── hover highlighting ────────────────────────────────────────────────────

  it('hovering a cell adds tgp-cell--active to the N×M top-left block', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect, maxRows: 4, maxCols: 4 });
    picker.open();

    // Simulate mouseover on row=2, col=3 cell
    const target = document.querySelector<HTMLElement>('[data-row="2"][data-col="3"]')!;
    target.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));

    // Cells (r <= 2, c <= 3) should be active
    for (let r = 1; r <= 4; r++) {
      for (let c = 1; c <= 4; c++) {
        const cell = document.querySelector<HTMLElement>(`[data-row="${r}"][data-col="${c}"]`)!;
        const shouldBeActive = r <= 2 && c <= 3;
        expect(cell.classList.contains('tgp-cell--active')).toBe(shouldBeActive);
      }
    }
    picker.close();
  });

  it('hovering updates the label to show dimensions', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect, maxRows: 4, maxCols: 4 });
    picker.open();

    const target = document.querySelector<HTMLElement>('[data-row="3"][data-col="2"]')!;
    target.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));

    const label = document.querySelector('.tgp-label')!;
    expect(label.textContent).toBe('3 × 2 Table');
    picker.close();
  });

  // ── selection ─────────────────────────────────────────────────────────────

  it('clicking a cell closes the dropdown and calls onSelect with correct dimensions', () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();

    const target = document.querySelector<HTMLElement>('[data-row="3"][data-col="5"]')!;
    target.click();

    expect(document.querySelector('.tgp-dropdown')).toBeNull();
    expect(onSelect).toHaveBeenCalledOnce();
    expect(onSelect).toHaveBeenCalledWith(3, 5);
  });

  // ── outside click closes ──────────────────────────────────────────────────

  it('a pointerdown outside the dropdown and anchor closes the picker', async () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();

    // Wait for requestAnimationFrame to attach the outside listener.
    await new Promise((resolve) => requestAnimationFrame(resolve));

    const outside = document.createElement('div');
    document.body.appendChild(outside);
    outside.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true }));
    outside.remove();

    expect(document.querySelector('.tgp-dropdown')).toBeNull();
  });

  it('a pointerdown inside the dropdown does NOT close the picker', async () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();

    await new Promise((resolve) => requestAnimationFrame(resolve));

    const dropdown = document.querySelector<HTMLElement>('.tgp-dropdown')!;
    dropdown.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true }));

    expect(document.querySelector('.tgp-dropdown')).not.toBeNull();
    picker.close();
  });

  // ── Escape key closes ─────────────────────────────────────────────────────

  it('pressing Escape closes the picker', async () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();

    await new Promise((resolve) => requestAnimationFrame(resolve));

    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));

    expect(document.querySelector('.tgp-dropdown')).toBeNull();
  });

  it('pressing a key other than Escape does not close the picker', async () => {
    const picker = new TableGridPicker({ anchorEl: anchor, onSelect });
    picker.open();

    await new Promise((resolve) => requestAnimationFrame(resolve));

    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));

    expect(document.querySelector('.tgp-dropdown')).not.toBeNull();
    picker.close();
  });
});
