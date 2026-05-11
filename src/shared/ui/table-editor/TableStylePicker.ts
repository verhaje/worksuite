// TableStylePicker.ts — Dropdown panel that displays table style presets as
// clickable thumbnails with toggle checkboxes for header/footer/banding options.

import type { TableStylePreset, TableEditorTheme } from './types.js';
import { getTableStylePresets, resolvePresetWithThemeColors } from './TableStylePresets.js';
import { createEmptyTable } from './TableEditorUtils.js';
import { TableGridRenderer } from './TableGridRenderer.js';
import { applyPreset } from './TableEditorUtils.js';

// ── Options ───────────────────────────────────────────────────────────────────

export interface TableStylePickerOptions {
  /** Called when the user selects a preset. */
  onSelect: (preset: TableStylePreset) => void;
  /** Called when the user toggles a flag (header row, banding, etc.). */
  onToggle?: (flags: TableStylePickerFlags) => void;
  /** Document theme colors for tinting preset thumbnails. */
  themeColors?: Record<string, string>;
  /** Currently active preset ID (for highlight). */
  activePresetId?: string;
  /** Current table flags (for checkbox state). */
  flags?: TableStylePickerFlags;
}

export interface TableStylePickerFlags {
  hasHeaderRow: boolean;
  hasFooterRow: boolean;
  showBandedRows: boolean;
  showBandedColumns: boolean;
  hasFirstColumn: boolean;
  hasLastColumn: boolean;
}

// ── Component ─────────────────────────────────────────────────────────────────

export class TableStylePicker {
  private readonly root: HTMLElement;
  private options: TableStylePickerOptions;
  private readonly gridRenderer = new TableGridRenderer();

  constructor(container: HTMLElement, options: TableStylePickerOptions) {
    this.options = options;
    this.root = document.createElement('div');
    this.root.className = 'te-style-picker';
    container.appendChild(this.root);
    this.render();
  }

  /** Update options and re-render. */
  update(options: Partial<TableStylePickerOptions>): void {
    this.options = { ...this.options, ...options };
    this.render();
  }

  /** Remove from DOM. */
  destroy(): void {
    this.root.remove();
  }

  // ── Rendering ───────────────────────────────────────────────────────────────

  private render(): void {
    this.root.innerHTML = '';

    // Flags checkboxes
    const flagsBar = this.buildFlagsBar();
    this.root.appendChild(flagsBar);

    // Preset grid
    const grid = document.createElement('div');
    grid.className = 'te-style-picker__grid';

    const presets = getTableStylePresets();
    for (const preset of presets) {
      const resolved = this.options.themeColors
        ? resolvePresetWithThemeColors(preset, this.options.themeColors)
        : preset;
      const thumb = this.buildThumbnail(resolved);
      grid.appendChild(thumb);
    }

    this.root.appendChild(grid);
  }

  private buildFlagsBar(): HTMLElement {
    const bar = document.createElement('div');
    bar.className = 'te-style-picker__flags';

    const flags = this.options.flags ?? {
      hasHeaderRow: true,
      hasFooterRow: false,
      showBandedRows: true,
      showBandedColumns: false,
      hasFirstColumn: false,
      hasLastColumn: false,
    };

    const toggles: Array<{ label: string; key: keyof TableStylePickerFlags }> = [
      { label: 'Header Row', key: 'hasHeaderRow' },
      { label: 'Footer Row', key: 'hasFooterRow' },
      { label: 'Banded Rows', key: 'showBandedRows' },
      { label: 'Banded Columns', key: 'showBandedColumns' },
      { label: 'First Column', key: 'hasFirstColumn' },
      { label: 'Last Column', key: 'hasLastColumn' },
    ];

    for (const toggle of toggles) {
      const label = document.createElement('label');
      label.className = 'te-style-picker__toggle';

      const checkbox = document.createElement('input');
      checkbox.type = 'checkbox';
      checkbox.checked = flags[toggle.key];
      checkbox.addEventListener('change', () => {
        const updated = { ...flags, [toggle.key]: checkbox.checked };
        this.options.onToggle?.(updated);
      });

      const text = document.createElement('span');
      text.textContent = toggle.label;

      label.appendChild(checkbox);
      label.appendChild(text);
      bar.appendChild(label);
    }

    return bar;
  }

  private buildThumbnail(preset: TableStylePreset): HTMLElement {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'te-style-picker__thumb';
    btn.title = preset.name;

    if (this.options.activePresetId === preset.id) {
      btn.classList.add('te-style-picker__thumb--active');
    }

    // Render a 4×3 mini table as preview
    const miniData = applyPreset(createEmptyTable(4, 3), preset);
    // Fill with sample content
    const labels = ['A', 'B', 'C'];
    for (let r = 0; r < miniData.rows.length; r++) {
      for (let c = 0; c < miniData.rows[r].cells.length; c++) {
        miniData.rows[r].cells[c].content = r === 0 ? labels[c] : `${r}`;
      }
    }

    const preview = this.gridRenderer.render(miniData, { mode: 'view', className: 'te-style-preview' });
    btn.appendChild(preview);

    const nameEl = document.createElement('span');
    nameEl.className = 'te-style-picker__name';
    nameEl.textContent = preset.name;
    btn.appendChild(nameEl);

    btn.addEventListener('click', () => {
      this.options.onSelect(preset);
    });

    return btn;
  }
}
