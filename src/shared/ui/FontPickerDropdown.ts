/**
 * FontPickerDropdown — custom font-family picker with live hover preview.
 *
 * Replaces the native <select> for the font-family toolbar item so that
 * hovering over an option fires an immediate preview callback (native selects
 * cannot fire per-option mouseover events cross-browser).
 */

export interface FontPickerOption {
  value: string;
  label: string;
}

export interface FontPickerDropdownOptions {
  /** All available font options. */
  options: FontPickerOption[];
  /** Initial / current selected value. */
  value?: string;
  /** Min-width of the trigger button (CSS string, e.g. "190px"). */
  minWidth?: string;
  /**
   * When true (default), applies font-family styling to the trigger button and each option.
   * Set to false for non-font pickers (e.g., font size picker) where styling per option is not needed.
   */
  showFontStyling?: boolean;
  /** Fired while hovering over an option for live preview. */
  onPreview?: (value: string) => void;
  /** Fired when the dropdown closes without a final selection (resets preview). */
  onBlur?: () => void;
  /** Fired when the user confirms a selection. */
  onChange?: (value: string) => void;
}

export class FontPickerDropdown {
  /** The trigger button — treated as the "select-like" element for layout. */
  readonly triggerEl: HTMLButtonElement;

  private readonly options: FontPickerOption[];
  private readonly onPreview: ((v: string) => void) | undefined;
  private readonly onBlur: (() => void) | undefined;
  private readonly onChange: ((v: string) => void) | undefined;
  private readonly showFontStyling: boolean;

  private panel: HTMLElement | null = null;
  private isOpen = false;
  private currentValue: string;
  /** Value captured at open-time so hover-preview can be reverted on close. */
  private previewOriginalValue = '';

  private readonly outsideClickHandler = (e: MouseEvent) => this.handleOutsideClick(e);
  private readonly docKeydownHandler = (e: KeyboardEvent) => {
    if (e.key === 'Escape') { e.stopPropagation(); this.close(true); }
  };

  constructor(opts: FontPickerDropdownOptions) {
    this.options = opts.options;
    this.onPreview = opts.onPreview;
    this.onBlur = opts.onBlur;
    this.onChange = opts.onChange;
    this.showFontStyling = opts.showFontStyling ?? true;
    this.currentValue = opts.value ?? '';

    this.triggerEl = this.buildTrigger(opts.minWidth ?? '190px');
    this.updateTriggerLabel();
  }

  /** Update the selected value and trigger button label from the outside (toolbar refresh). */
  setValue(value: string): void {
    this.currentValue = value;
    this.updateTriggerLabel();
  }

  private buildTrigger(minWidth: string): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = this.showFontStyling
      ? 'font-picker-trigger toolbar-select'
      : 'font-size-trigger toolbar-select';
    btn.style.minWidth = minWidth;
    btn.style.textAlign = 'left';
    btn.style.cursor = 'pointer';
    btn.setAttribute('aria-haspopup', 'listbox');
    btn.setAttribute('aria-expanded', 'false');

    btn.addEventListener('mousedown', (e) => {
      // Prevent the toolbar from losing focus (which would reset preview)
      e.preventDefault();
    });

    btn.addEventListener('click', () => {
      if (this.isOpen) {
        this.close(true);
      } else {
        this.open();
      }
    });

    btn.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { this.close(true); return; }
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); this.open(); }
    });

    return btn;
  }

  private updateTriggerLabel(): void {
    const opt = this.options.find((o) => o.value === this.currentValue);
    const label = opt?.label ?? this.currentValue ?? 'Font';
    this.triggerEl.textContent = label;
    if (this.showFontStyling) {
      this.triggerEl.style.fontFamily = this.currentValue || 'inherit';
    }
  }

  private open(): void {
    if (this.isOpen) return;
    this.previewOriginalValue = this.currentValue; // capture before any hover-preview
    this.isOpen = true;
    this.triggerEl.setAttribute('aria-expanded', 'true');

    const panel = document.createElement('div');
    panel.className = 'font-picker-panel';
    panel.setAttribute('role', 'listbox');
    panel.style.cssText = [
      'position:fixed',
      'z-index:9999',
      'background:var(--bg-elevated,#fff)',
      'border:1px solid var(--border,#d0d5dd)',
      'border-radius:6px',
      'box-shadow:0 4px 20px rgba(0,0,0,.14)',
      'overflow-y:auto',
      'max-height:280px',
      'min-width:200px',
      'padding:4px 0',
    ].join(';');

    for (const opt of this.options) {
      const item = document.createElement('div');
      item.className = 'font-picker-option';
      item.setAttribute('role', 'option');
      item.setAttribute('aria-selected', String(opt.value === this.currentValue));
      item.dataset.value = opt.value;
      if (opt.value === this.currentValue) item.classList.add('font-picker-option--selected');
      item.textContent = opt.label;
      item.style.cssText = [
        this.showFontStyling ? `font-family:${opt.value || 'inherit'}` : '',
        'padding:6px 14px',
        'cursor:pointer',
        'font-size:14px',
        'white-space:nowrap',
        'overflow:hidden',
        'text-overflow:ellipsis',
        opt.value === this.currentValue ? 'background:var(--color-primary-light,#eff6ff);color:var(--color-primary,#3b82f6);font-weight:600' : 'color:var(--text-primary,#111)',
      ].filter(Boolean).join(';');

      item.addEventListener('mouseenter', () => {
        this.onPreview?.(opt.value);
        panel.querySelectorAll<HTMLElement>('.font-picker-option--hover').forEach((el) => {
          el.classList.remove('font-picker-option--hover');
          el.style.background = el.dataset.value === this.currentValue
            ? 'var(--color-primary-light,#eff6ff)' : '';
        });
        item.classList.add('font-picker-option--hover');
        item.style.background = 'var(--bg-hover,#f3f4f6)';
      });

      item.addEventListener('mouseleave', () => {
        item.classList.remove('font-picker-option--hover');
        item.style.background = opt.value === this.currentValue
          ? 'var(--color-primary-light,#eff6ff)' : '';
      });

      item.addEventListener('mousedown', (e) => {
        e.preventDefault();
        e.stopPropagation();
      });

      item.addEventListener('click', (e) => {
        e.stopPropagation();
        this.currentValue = opt.value;
        this.updateTriggerLabel();
        this.onChange?.(opt.value);
        this.close(false);
      });

      panel.appendChild(item);
    }

    this.panel = panel;
    document.body.appendChild(panel);

    // Position below trigger, clamped to viewport
    this.positionPanel();

    // Scroll selected option into view
    const selectedEl = panel.querySelector('.font-picker-option--selected') as HTMLElement | null;
    if (selectedEl && typeof selectedEl.scrollIntoView === 'function') {
      selectedEl.scrollIntoView({ block: 'nearest' });
    }

    // Close on outside click (deferred so the opening click doesn't immediately close)
    setTimeout(() => document.addEventListener('click', this.outsideClickHandler, true), 0);
    // Close on document Escape
    document.addEventListener('keydown', this.docKeydownHandler, true);
  }

  private positionPanel(): void {
    if (!this.panel) return;
    const triggerRect = this.triggerEl.getBoundingClientRect();
    const panelWidth = Math.max(triggerRect.width, 200);
    this.panel.style.width = `${panelWidth}px`;

    // Prefer opening below; if not enough space below, open above
    const spaceBelow = window.innerHeight - triggerRect.bottom - 8;
    const spaceAbove = triggerRect.top - 8;
    const panelHeight = Math.min(280, this.options.length * 32 + 8);

    let top: number;
    if (spaceBelow >= panelHeight || spaceBelow >= spaceAbove) {
      top = triggerRect.bottom + 2;
    } else {
      top = triggerRect.top - Math.min(panelHeight, spaceAbove) - 2;
    }

    const left = Math.max(4, Math.min(triggerRect.left, window.innerWidth - panelWidth - 4));
    this.panel.style.top = `${top}px`;
    this.panel.style.left = `${left}px`;
  }

  private close(resetPreview: boolean): void {
    if (!this.isOpen) return;
    this.isOpen = false;
    this.triggerEl.setAttribute('aria-expanded', 'false');
    this.panel?.remove();
    this.panel = null;
    document.removeEventListener('click', this.outsideClickHandler, true);
    document.removeEventListener('keydown', this.docKeydownHandler, true);
    if (resetPreview) {
      // Restore the original value before any hover-preview was applied
      if (this.onPreview && this.previewOriginalValue !== this.currentValue) {
        this.onPreview(this.previewOriginalValue);
      }
      this.onBlur?.();
    }
  }

  private handleOutsideClick(e: MouseEvent): void {
    const target = e.target as Node | null;
    if (!target) return;
    if (this.triggerEl.contains(target)) return;
    if (this.panel?.contains(target)) return;
    this.close(true);
  }

  dispose(): void {
    this.close(false);
    document.removeEventListener('click', this.outsideClickHandler, true);
    document.removeEventListener('keydown', this.docKeydownHandler, true);
    this.triggerEl.remove();
  }
}
