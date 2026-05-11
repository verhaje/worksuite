// TableGridPicker.ts — PowerPoint-style hover-grid for picking table dimensions.
//
// Opens as an absolutely-positioned dropdown relative to an anchor element.
// Hovering over cells highlights a N×M block from the top-left corner.
// Clicking confirms the chosen size and calls onSelect(rows, cols).
//
// Usage:
//   const picker = new TableGridPicker({
//     anchorEl: toolbarBtn,
//     onSelect: (rows, cols) => insertTable(rows, cols),
//   });
//   picker.open();

export interface TableGridPickerOptions {
  /** Element the dropdown is anchored to (positioned below or above it). */
  anchorEl: HTMLElement;
  /** Maximum rows to show in the grid. Default 8. */
  maxRows?: number;
  /** Maximum columns to show in the grid. Default 8. */
  maxCols?: number;
  /** Called when the user clicks a cell to confirm the selection. */
  onSelect: (rows: number, cols: number) => void;
}

export class TableGridPicker {
  private readonly anchorEl: HTMLElement;
  private readonly maxRows: number;
  private readonly maxCols: number;
  private readonly onSelect: (rows: number, cols: number) => void;

  private dropdownEl: HTMLElement | null = null;
  private labelEl: HTMLElement | null = null;
  private hoverRows = 0;
  private hoverCols = 0;

  private readonly onDocPointerDown: (e: PointerEvent) => void;
  private readonly onDocKeyDown: (e: KeyboardEvent) => void;

  constructor(options: TableGridPickerOptions) {
    this.anchorEl = options.anchorEl;
    this.maxRows = options.maxRows ?? 8;
    this.maxCols = options.maxCols ?? 8;
    this.onSelect = options.onSelect;

    this.onDocPointerDown = this.handleDocPointerDown.bind(this);
    this.onDocKeyDown = this.handleDocKeyDown.bind(this);
  }

  // ── Public API ────────────────────────────────────────────────────────────

  open(): void {
    if (this.dropdownEl) return;
    this.dropdownEl = this.buildDropdown();
    document.body.appendChild(this.dropdownEl);
    this.positionDropdown();

    // Listen after the current event cycle to avoid immediately closing.
    requestAnimationFrame(() => {
      document.addEventListener('pointerdown', this.onDocPointerDown, true);
      document.addEventListener('keydown', this.onDocKeyDown);
    });
  }

  close(): void {
    document.removeEventListener('pointerdown', this.onDocPointerDown, true);
    document.removeEventListener('keydown', this.onDocKeyDown);
    this.dropdownEl?.remove();
    this.dropdownEl = null;
    this.labelEl = null;
    this.hoverRows = 0;
    this.hoverCols = 0;
  }

  // ── Build DOM ─────────────────────────────────────────────────────────────

  private buildDropdown(): HTMLElement {
    const dropdown = document.createElement('div');
    dropdown.className = 'tgp-dropdown';
    dropdown.setAttribute('role', 'dialog');
    dropdown.setAttribute('aria-label', 'Select table size');

    this.labelEl = document.createElement('div');
    this.labelEl.className = 'tgp-label';
    this.labelEl.textContent = 'Insert Table';
    dropdown.appendChild(this.labelEl);

    const grid = document.createElement('div');
    grid.className = 'tgp-grid';
    grid.style.gridTemplateColumns = `repeat(${this.maxCols}, 1fr)`;

    for (let r = 1; r <= this.maxRows; r++) {
      for (let c = 1; c <= this.maxCols; c++) {
        const cell = document.createElement('div');
        cell.className = 'tgp-cell';
        cell.dataset['row'] = String(r);
        cell.dataset['col'] = String(c);
        cell.setAttribute('role', 'button');
        cell.setAttribute('aria-label', `${r} × ${c} table`);

        cell.addEventListener('mouseover', () => this.onCellHover(r, c));
        cell.addEventListener('click', () => this.onCellClick(r, c));
        grid.appendChild(cell);
      }
    }

    dropdown.appendChild(grid);
    return dropdown;
  }

  private positionDropdown(): void {
    const el = this.dropdownEl;
    if (!el) return;

    const anchor = this.anchorEl.getBoundingClientRect();
    const vh = window.innerHeight;
    const vw = window.innerWidth;

    // Prefer below the anchor; fall back to above.
    const estimatedHeight = this.maxRows * 26 + 40;
    const top =
      anchor.bottom + 4 + estimatedHeight <= vh
        ? anchor.bottom + 4
        : anchor.top - estimatedHeight - 4;

    const estimatedWidth = this.maxCols * 26 + 16;
    const left = Math.min(anchor.left, vw - estimatedWidth - 8);

    el.style.top = `${Math.max(4, top)}px`;
    el.style.left = `${Math.max(4, left)}px`;
  }

  // ── Interaction ───────────────────────────────────────────────────────────

  private onCellHover(row: number, col: number): void {
    this.hoverRows = row;
    this.hoverCols = col;
    this.refreshHighlight();
    if (this.labelEl) {
      this.labelEl.textContent = `${row} × ${col} Table`;
    }
  }

  private onCellClick(row: number, col: number): void {
    this.close();
    this.onSelect(row, col);
  }

  private refreshHighlight(): void {
    if (!this.dropdownEl) return;
    for (const cell of this.dropdownEl.querySelectorAll<HTMLElement>('.tgp-cell')) {
      const r = Number(cell.dataset['row']);
      const c = Number(cell.dataset['col']);
      cell.classList.toggle('tgp-cell--active', r <= this.hoverRows && c <= this.hoverCols);
    }
  }

  // ── Outside click / keyboard close ───────────────────────────────────────

  private handleDocPointerDown(e: PointerEvent): void {
    const target = e.target as Node;
    if (
      this.dropdownEl &&
      !this.dropdownEl.contains(target) &&
      !this.anchorEl.contains(target) &&
      this.anchorEl !== target
    ) {
      this.close();
    }
  }

  private handleDocKeyDown(e: KeyboardEvent): void {
    if (e.key === 'Escape') {
      e.stopPropagation();
      this.close();
    }
  }
}
