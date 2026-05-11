// ColorPickerDropdown.ts — Shared font-color picker used by all apps.
//
// Opens a dropdown panel below its anchor element showing:
//   1. Theme Colors  (only when provided via options)
//   2. Basic Colors  (built-in palette, always shown)
//   3. Recently Used (last ≤10 confirmed picks, shared across all instances)
//   4. Custom Color  (native <input type="color"> at the bottom)
//
// Usage (from Toolbar.ts):
//   const picker = new ColorPickerDropdown(anchorEl, {
//     currentColor: '#ff0000',
//     themeColors: { dk1: '#000', accent1: '#4f81bd', ... },
//     onChange: (hex) => { ... },
//   });
//   picker.open();

export interface ColorPickerOptions {
  /** The element the panel anchors to. */
  anchorEl: HTMLElement;
  /** The currently active hex color (shown as pre-selected in the swatch grid). */
  currentColor: string;
  /** Optional theme colours keyed by OOXML names (dk1, lt1, accent1…6, etc.). */
  themeColors?: Record<string, string> | null;
  /** Called when hovering over a colour swatch for live preview (not confirmed yet). */
  onPreview?: (hex: string) => void;
  /** Called every time the user confirms a color. */
  onChange: (hex: string) => void;
}

// ── Theme color metadata ──────────────────────────────────────────────────────

const THEME_COLOR_LABELS: Record<string, string> = {
  dk1: 'Dark 1',
  lt1: 'Light 1',
  dk2: 'Dark 2',
  lt2: 'Light 2',
  accent1: 'Accent 1',
  accent2: 'Accent 2',
  accent3: 'Accent 3',
  accent4: 'Accent 4',
  accent5: 'Accent 5',
  accent6: 'Accent 6',
  hlink: 'Hyperlink',
  folHlink: 'Followed Link',
};

/** Ordered list of keys to show in the theme section. */
const THEME_COLOR_ORDER = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];

// ── Basic palette ─────────────────────────────────────────────────────────────

/** 40 colours in 5 rows × 8 columns – standard office-like palette. */
const BASIC_COLORS: string[][] = [
  ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#ffffff'],
  ['#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#9900ff', '#ff00ff'],
  ['#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#cfe2f3', '#d9d2e9', '#ead1dc'],
  ['#ea9999', '#f9cb9c', '#ffe599', '#b6d7a8', '#a2c4c9', '#9fc5e8', '#b4a7d6', '#d5a6bd'],
  ['#e06666', '#f6b26b', '#ffd966', '#93c47d', '#76a5af', '#6fa8dc', '#8e7cc3', '#c27ba0'],
];

// ── Shared recently-used list ─────────────────────────────────────────────────

const MAX_RECENT = 10;
/** Module-level list — one shared store across all apps/instances. */
const recentColors: string[] = [];

function addRecentColor(hex: string): void {
  const norm = hex.toLowerCase();
  const idx = recentColors.indexOf(norm);
  if (idx !== -1) recentColors.splice(idx, 1);
  recentColors.unshift(norm);
  if (recentColors.length > MAX_RECENT) recentColors.length = MAX_RECENT;
}

// ── ColorPickerDropdown ───────────────────────────────────────────────────────

export class ColorPickerDropdown {
  private panel: HTMLElement | null = null;
  private opts: ColorPickerOptions;
  private outsideClickHandler: ((e: MouseEvent) => void) | null = null;
  private scrollHandler: (() => void) | null = null;
  /** True once the user confirms a color — prevents restore-on-close from firing. */
  private confirmed = false;

  constructor(opts: ColorPickerOptions) {
    this.opts = opts;
  }

  /** Build and attach the dropdown panel to the document body. */
  open(): void {
    this.close(); // close any previously opened panel
    this.confirmed = false;

    this.panel = this.buildPanel();
    document.body.appendChild(this.panel);
    this.positionPanel();

    // Close on outside click (deferred so the opening click is ignored)
    const handler = (e: MouseEvent) => {
      if (!this.panel?.contains(e.target as Node) && e.target !== this.opts.anchorEl) {
        this.close();
      }
    };
    requestAnimationFrame(() => {
      document.addEventListener('mousedown', handler);
    });
    this.outsideClickHandler = handler;

    // Close when the toolbar scrolls underneath the dropdown
    const scroll = () => this.close();
    window.addEventListener('scroll', scroll, { passive: true });
    this.scrollHandler = scroll;
  }

  /** Remove the panel from the DOM and clean up listeners. */
  close(): void {
    // Restore original color if the picker is dismissed without confirming a selection.
    if (this.panel && !this.confirmed && this.opts.onPreview) {
      this.opts.onPreview(this.opts.currentColor);
    }
    if (this.panel) {
      this.panel.remove();
      this.panel = null;
    }
    if (this.outsideClickHandler) {
      document.removeEventListener('mousedown', this.outsideClickHandler);
      this.outsideClickHandler = null;
    }
    if (this.scrollHandler) {
      window.removeEventListener('scroll', this.scrollHandler);
      this.scrollHandler = null;
    }
  }

  // ── Panel builder ───────────────────────────────────────────────────────────

  private buildPanel(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'color-picker-dropdown';
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', 'Color picker');
    // Prevent mousedown from stealing focus / breaking text selection
    panel.addEventListener('mousedown', (e) => e.preventDefault());

    const themeColors = this.opts.themeColors;
    const visibleThemeColors = themeColors
      ? THEME_COLOR_ORDER.filter((k) => themeColors[k])
      : [];

    // No Fill / Transparent row
    panel.appendChild(
      this.buildSection('No Fill', this.buildSwatchGrid(
        [{ hex: 'transparent', label: 'No Fill (Transparent)' }],
        1,
      )),
    );

    if (visibleThemeColors.length > 0) {
      panel.appendChild(
        this.buildSection('Theme Colors', this.buildSwatchGrid(
          visibleThemeColors.map((k) => ({ hex: themeColors![k]!, label: THEME_COLOR_LABELS[k] ?? k })),
        )),
      );
    }

    panel.appendChild(
      this.buildSection('Basic Colors', this.buildSwatchGrid(
        BASIC_COLORS.flat().map((hex) => ({ hex, label: hex })),
        8,
      )),
    );

    if (recentColors.length > 0) {
      panel.appendChild(
        this.buildSection('Recently Used', this.buildSwatchGrid(
          recentColors.map((hex) => ({ hex, label: hex })),
        )),
      );
    }

    panel.appendChild(this.buildCustomSection());

    return panel;
  }

  private buildSection(title: string, content: HTMLElement): HTMLElement {
    const section = document.createElement('div');
    section.className = 'color-picker-section';

    const heading = document.createElement('div');
    heading.className = 'color-picker-section__title';
    heading.textContent = title;

    section.appendChild(heading);
    section.appendChild(content);
    return section;
  }

  private buildSwatchGrid(
    colors: Array<{ hex: string; label: string }>,
    rowSize?: number,
  ): HTMLElement {
    const grid = document.createElement('div');
    grid.className = 'color-picker-grid';
    if (rowSize) grid.style.setProperty('--cp-row-size', String(rowSize));

    for (const { hex, label } of colors) {
      const swatch = document.createElement('button');
      swatch.type = 'button';
      swatch.className = 'color-picker-swatch';
      swatch.title = label;
      swatch.setAttribute('aria-label', label);

      if (hex === 'transparent') {
        swatch.classList.add('color-picker-swatch--no-fill');
      } else {
        swatch.style.backgroundColor = hex;
      }

      if (hex.toLowerCase() === this.opts.currentColor.toLowerCase()) {
        swatch.classList.add('color-picker-swatch--active');
      }

      if (this.opts.onPreview) {
        swatch.addEventListener('mouseenter', () => this.opts.onPreview!(hex));
      }
      swatch.addEventListener('click', () => this.confirmColor(hex));
      grid.appendChild(swatch);
    }

    // Restore original color when mouse leaves the swatch grid without clicking.
    if (this.opts.onPreview) {
      const currentColor = this.opts.currentColor;
      grid.addEventListener('mouseleave', () => {
        if (!this.confirmed) this.opts.onPreview!(currentColor);
      });
    }

    return grid;
  }

  private buildCustomSection(): HTMLElement {
    const section = document.createElement('div');
    section.className = 'color-picker-section color-picker-section--custom';

    const heading = document.createElement('div');
    heading.className = 'color-picker-section__title';
    heading.textContent = 'Custom Color';

    const row = document.createElement('div');
    row.className = 'color-picker-custom-row';

    const hexInput = document.createElement('input');
    hexInput.type = 'text';
    hexInput.className = 'color-picker-hex-input';
    hexInput.value = this.opts.currentColor;
    hexInput.maxLength = 7;
    hexInput.placeholder = '#000000';
    hexInput.setAttribute('aria-label', 'Hex color value');
    hexInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        const val = normalizeHex(hexInput.value);
        if (val) this.confirmColor(val);
      }
    });

    const colorInput = document.createElement('input');
    colorInput.type = 'color';
    colorInput.className = 'color-picker-native';
    colorInput.value = normalizeHex(this.opts.currentColor) ?? '#000000';
    colorInput.setAttribute('aria-label', 'Open color palette');
    colorInput.addEventListener('input', () => {
      hexInput.value = colorInput.value;
    });
    colorInput.addEventListener('change', () => {
      this.confirmColor(colorInput.value);
    });

    // Keep hex input in sync when native picker changes
    hexInput.addEventListener('input', () => {
      const val = normalizeHex(hexInput.value);
      if (val) colorInput.value = val;
    });

    const applyBtn = document.createElement('button');
    applyBtn.type = 'button';
    applyBtn.className = 'color-picker-apply-btn';
    applyBtn.textContent = 'Apply';
    applyBtn.addEventListener('click', () => {
      const val = normalizeHex(hexInput.value);
      if (val) this.confirmColor(val);
    });

    row.appendChild(hexInput);
    row.appendChild(colorInput);
    row.appendChild(applyBtn);

    section.appendChild(heading);
    section.appendChild(row);
    return section;
  }

  // ── Positioning ─────────────────────────────────────────────────────────────

  private positionPanel(): void {
    if (!this.panel) return;

    const anchor = this.opts.anchorEl;
    const rect = anchor.getBoundingClientRect();
    const panelWidth = 260;

    // Temporarily place off-screen to measure height
    this.panel.style.visibility = 'hidden';
    this.panel.style.left = '0px';
    this.panel.style.top = '0px';

    const panelHeight = this.panel.offsetHeight;
    const vpWidth = window.innerWidth;
    const vpHeight = window.innerHeight;

    let left = rect.left + window.scrollX;
    let top = rect.bottom + window.scrollY + 4;

    // Flip right if overflows viewport
    if (left + panelWidth > vpWidth + window.scrollX) {
      left = rect.right + window.scrollX - panelWidth;
    }
    left = Math.max(window.scrollX + 4, left);

    // Flip above if overflows below
    if (top - window.scrollY + panelHeight > vpHeight) {
      top = rect.top + window.scrollY - panelHeight - 4;
    }

    this.panel.style.left = `${left}px`;
    this.panel.style.top = `${top}px`;
    this.panel.style.visibility = '';
  }

  // ── Confirm ─────────────────────────────────────────────────────────────────

  private confirmColor(hex: string): void {
    const norm = hex === 'transparent' ? 'transparent' : (normalizeHex(hex) ?? hex);
    if (norm !== 'transparent') addRecentColor(norm);
    this.confirmed = true;
    this.opts.onChange(norm);
    this.close();
  }
}

// ── Helpers ───────────────────────────────────────────────────────────────────

/** Normalize a user-entered string to a full lowercase 6-digit hex, or null if invalid. */
function normalizeHex(value: string): string | null {
  const v = value.trim().replace(/^#/, '');
  // Expand 3-digit shorthand
  const expanded = v.length === 3 ? v.split('').map((c) => c + c).join('') : v;
  if (/^[0-9a-f]{6}$/i.test(expanded)) return '#' + expanded.toLowerCase();
  return null;
}
