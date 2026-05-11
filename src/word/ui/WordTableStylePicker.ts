// WordTableStylePicker.ts — Floating popup for picking a table visual theme.
//
// Shows a grid of theme thumbnails (plain HTML mini-tables).
// Clicking a theme calls onSelect(themeClass) where themeClass is the CSS class to apply.
// Clicking "None" removes the theme.

export interface WordTableTheme {
  /** CSS class to apply to .docx-table-wrapper. Empty string means "no theme". */
  className: string;
  label: string;
}

export const WORD_TABLE_THEMES: readonly WordTableTheme[] = [
  { className: '', label: 'None' },
  { className: 'word-table-theme-simple-grid', label: 'Simple Grid' },
  { className: 'word-table-theme-blue', label: 'Blue' },
  { className: 'word-table-theme-green', label: 'Green' },
  { className: 'word-table-theme-red', label: 'Red' },
  { className: 'word-table-theme-dark', label: 'Dark' },
  { className: 'word-table-theme-light-bands', label: 'Light Bands' },
  { className: 'word-table-theme-accent', label: 'Accent' },
];

export interface WordTableStylePickerOptions {
  anchorEl: HTMLElement;
  /** Currently active theme class (to highlight the selected one). */
  activeThemeClass: string;
  onSelect: (themeClass: string) => void;
}

export class WordTableStylePicker {
  private readonly anchorEl: HTMLElement;
  private readonly activeThemeClass: string;
  private readonly onSelect: (themeClass: string) => void;

  private dropdownEl: HTMLElement | null = null;

  private readonly onDocPointerDown: (e: PointerEvent) => void;
  private readonly onDocKeyDown: (e: KeyboardEvent) => void;

  constructor(options: WordTableStylePickerOptions) {
    this.anchorEl = options.anchorEl;
    this.activeThemeClass = options.activeThemeClass;
    this.onSelect = options.onSelect;

    this.onDocPointerDown = this.handleDocPointerDown.bind(this);
    this.onDocKeyDown = this.handleDocKeyDown.bind(this);
  }

  open(): void {
    if (this.dropdownEl) return;
    this.dropdownEl = this.buildDropdown();
    document.body.appendChild(this.dropdownEl);
    this.positionDropdown();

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
  }

  private buildDropdown(): HTMLElement {
    const dropdown = document.createElement('div');
    dropdown.className = 'wtsp-dropdown';
    dropdown.setAttribute('role', 'dialog');
    dropdown.setAttribute('aria-label', 'Table style');

    const title = document.createElement('div');
    title.className = 'wtsp-title';
    title.textContent = 'Table Style';
    dropdown.appendChild(title);

    const grid = document.createElement('div');
    grid.className = 'wtsp-grid';
    dropdown.appendChild(grid);

    for (const theme of WORD_TABLE_THEMES) {
      const item = document.createElement('div');
      item.className = 'wtsp-item';
      if (theme.className === this.activeThemeClass) item.classList.add('wtsp-item--active');
      item.setAttribute('role', 'button');
      item.setAttribute('aria-label', theme.label);
      item.setAttribute('title', theme.label);

      const preview = this.buildPreview(theme);
      item.appendChild(preview);

      const label = document.createElement('div');
      label.className = 'wtsp-item-label';
      label.textContent = theme.label;
      item.appendChild(label);

      item.addEventListener('click', () => {
        this.onSelect(theme.className);
        this.close();
      });

      grid.appendChild(item);
    }

    return dropdown;
  }

  private buildPreview(theme: WordTableTheme): HTMLElement {
    const wrapper = document.createElement('div');
    wrapper.className = `wtsp-preview docx-table-wrapper${theme.className ? ' ' + theme.className : ''}`;

    const table = document.createElement('table');
    table.className = 'wtsp-preview-table';

    for (let r = 0; r < 3; r++) {
      const tr = document.createElement('tr');
      for (let c = 0; c < 3; c++) {
        const td = r === 0 ? document.createElement('th') : document.createElement('td');
        td.textContent = r === 0 ? ['A', 'B', 'C'][c] : String(r * 3 + c - 2);
        tr.appendChild(td);
      }
      table.appendChild(tr);
    }

    wrapper.appendChild(table);
    return wrapper;
  }

  private positionDropdown(): void {
    if (!this.dropdownEl) return;
    const rect = this.anchorEl.getBoundingClientRect();
    const scrollX = window.scrollX;
    const scrollY = window.scrollY;

    this.dropdownEl.style.position = 'absolute';
    this.dropdownEl.style.left = `${rect.left + scrollX}px`;
    this.dropdownEl.style.top = `${rect.bottom + scrollY + 4}px`;
    this.dropdownEl.style.zIndex = '9999';

    // Flip up if near bottom of viewport.
    requestAnimationFrame(() => {
      if (!this.dropdownEl) return;
      const dr = this.dropdownEl.getBoundingClientRect();
      if (dr.bottom > window.innerHeight - 8) {
        this.dropdownEl.style.top = `${rect.top + scrollY - dr.height - 4}px`;
      }
      // Flip left if near right edge.
      if (dr.right > window.innerWidth - 8) {
        this.dropdownEl.style.left = `${rect.right + scrollX - dr.width}px`;
      }
    });
  }

  private handleDocPointerDown(e: PointerEvent): void {
    if (!this.dropdownEl?.contains(e.target as Node)) {
      this.close();
    }
  }

  private handleDocKeyDown(e: KeyboardEvent): void {
    if (e.key === 'Escape') this.close();
  }
}
