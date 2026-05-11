import type { ParsedSlide, SlideTransition, Background, HeaderFooterSettings } from '../types';

export interface SlidesPropertiesValues {
  /** Slide background solid color (hex). Null means no solid-color override. */
  backgroundColor: string | null;
  /** Slide transition settings. */
  transition: SlideTransition;
  /** Header/footer settings. */
  headerFooter: HeaderFooterSettings;
}

export interface SlidesPropertiesCallbacks {
  onApply(values: SlidesPropertiesValues): void;
}

const TRANSITION_TYPES: Array<{ value: SlideTransition['type']; label: string }> = [
  { value: 'none', label: 'None' },
  { value: 'fade', label: 'Fade' },
  { value: 'push', label: 'Push' },
  { value: 'wipe', label: 'Wipe' },
  { value: 'cover', label: 'Cover' },
  { value: 'zoom', label: 'Zoom' },
  { value: 'fly', label: 'Fly' },
];

const TRANSITION_DIRECTIONS: Array<{ value: string; label: string }> = [
  { value: '', label: 'Default' },
  { value: 'l', label: 'Left' },
  { value: 'r', label: 'Right' },
  { value: 'u', label: 'Up' },
  { value: 'd', label: 'Down' },
];

const DEFAULT_TRANSITION: SlideTransition = {
  type: 'none',
  duration: 500,
  advanceOnClick: true,
};

const DEFAULT_HEADER_FOOTER: HeaderFooterSettings = {
  showSlideNumber: false,
  showFooter: false,
  showDate: false,
  footerText: '',
  dateText: '',
};

export class SlidesPropertiesDialog {
  private overlay: HTMLElement | null = null;

  private bgColorInput!: HTMLInputElement;
  private bgNoneCheckbox!: HTMLInputElement;

  private transTypeSelect!: HTMLSelectElement;
  private transDirSelect!: HTMLSelectElement;
  private transDurationInput!: HTMLInputElement;
  private transAdvanceOnClickCheckbox!: HTMLInputElement;
  private transAutoAdvanceCheckbox!: HTMLInputElement;
  private transAutoAdvanceMsInput!: HTMLInputElement;

  private hfShowSlideNumber!: HTMLInputElement;
  private hfShowFooter!: HTMLInputElement;
  private hfFooterText!: HTMLInputElement;
  private hfShowDate!: HTMLInputElement;
  private hfDateText!: HTMLInputElement;

  private working!: SlidesPropertiesValues;
  private callbacks: SlidesPropertiesCallbacks | null = null;

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'slides-props-overlay';
    overlay.hidden = true;

    const dialog = document.createElement('div');
    dialog.className = 'slides-props-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Slide Properties');

    // Header
    const header = document.createElement('div');
    header.className = 'slides-props-header';
    const title = document.createElement('h3');
    title.className = 'slides-props-title';
    title.textContent = 'Slide Properties';
    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'slides-props-close';
    closeBtn.setAttribute('aria-label', 'Close');
    closeBtn.textContent = '✕';
    header.appendChild(title);
    header.appendChild(closeBtn);

    const paneContainer = document.createElement('div');
    paneContainer.className = 'slides-props-panes';

    const bgPane = this.makeSection('Background');
    bgPane.dataset.paneId = 'background';
    const transPane = this.makeSection('Transition');
    transPane.dataset.paneId = 'transition';
    const hfPane = this.makeSection('Header & Footer');
    hfPane.dataset.paneId = 'header-footer';
    paneContainer.appendChild(bgPane);
    paneContainer.appendChild(transPane);
    paneContainer.appendChild(hfPane);

    // ── Background pane ───────────────────────────────────────────────────
    this.bgColorInput = document.createElement('input');
    this.bgColorInput.type = 'color';
    this.bgColorInput.className = 'slides-props-color';

    this.bgNoneCheckbox = document.createElement('input');
    this.bgNoneCheckbox.type = 'checkbox';
    this.bgNoneCheckbox.id = 'slides-props-bg-none';

    const bgNoneLabel = document.createElement('label');
    bgNoneLabel.htmlFor = 'slides-props-bg-none';
    bgNoneLabel.textContent = 'No background override';

    const bgNoneRow = document.createElement('div');
    bgNoneRow.className = 'slides-props-row';
    bgNoneRow.appendChild(this.bgNoneCheckbox);
    bgNoneRow.appendChild(bgNoneLabel);

    bgPane.appendChild(this.makeField('Background color', this.bgColorInput));
    bgPane.appendChild(bgNoneRow);

    this.bgNoneCheckbox.addEventListener('change', () => {
      if (!this.bgNoneCheckbox.checked) {
        this.bgColorInput.focus();
      }
    });
    this.bgColorInput.addEventListener('input', () => {
      this.bgNoneCheckbox.checked = false;
    });

    // ── Transition pane ───────────────────────────────────────────────────
    this.transTypeSelect = this.makeSelect(TRANSITION_TYPES.map((t) => ({ value: t.value, label: t.label })));
    this.transDirSelect = this.makeSelect(TRANSITION_DIRECTIONS);
    this.transDurationInput = this.makeNumberInput(0, 10000, 50);
    this.transAdvanceOnClickCheckbox = this.makeCheckbox('slides-props-adv-click');
    this.transAutoAdvanceCheckbox = this.makeCheckbox('slides-props-auto-adv');
    this.transAutoAdvanceMsInput = this.makeNumberInput(0, 60000, 500);

    transPane.appendChild(this.makeField('Type', this.transTypeSelect));
    transPane.appendChild(this.makeField('Direction', this.transDirSelect));
    transPane.appendChild(this.makeField('Duration (ms)', this.transDurationInput));
    transPane.appendChild(this.makeCheckboxField('Advance on click', this.transAdvanceOnClickCheckbox, 'slides-props-adv-click'));
    transPane.appendChild(this.makeCheckboxField('Auto-advance', this.transAutoAdvanceCheckbox, 'slides-props-auto-adv'));
    transPane.appendChild(this.makeField('Auto-advance after (ms)', this.transAutoAdvanceMsInput));

    this.transAutoAdvanceCheckbox.addEventListener('change', () => {
      this.transAutoAdvanceMsInput.disabled = !this.transAutoAdvanceCheckbox.checked;
    });

    // ── Header & Footer pane ──────────────────────────────────────────────
    this.hfShowSlideNumber = this.makeCheckbox('slides-props-hf-slnum');
    this.hfShowFooter = this.makeCheckbox('slides-props-hf-footer');
    this.hfFooterText = document.createElement('input');
    this.hfFooterText.type = 'text';
    this.hfFooterText.className = 'slides-props-text';
    this.hfFooterText.placeholder = 'Footer text…';
    this.hfShowDate = this.makeCheckbox('slides-props-hf-date');
    this.hfDateText = document.createElement('input');
    this.hfDateText.type = 'text';
    this.hfDateText.className = 'slides-props-text';
    this.hfDateText.placeholder = 'Date text…';

    hfPane.appendChild(this.makeCheckboxField('Show slide number', this.hfShowSlideNumber, 'slides-props-hf-slnum'));
    hfPane.appendChild(this.makeCheckboxField('Show footer', this.hfShowFooter, 'slides-props-hf-footer'));
    hfPane.appendChild(this.makeField('Footer text', this.hfFooterText));
    hfPane.appendChild(this.makeCheckboxField('Show date', this.hfShowDate, 'slides-props-hf-date'));
    hfPane.appendChild(this.makeField('Date text', this.hfDateText));

    this.hfShowFooter.addEventListener('change', () => {
      this.hfFooterText.disabled = !this.hfShowFooter.checked;
    });
    this.hfShowDate.addEventListener('change', () => {
      this.hfDateText.disabled = !this.hfShowDate.checked;
    });

    // Footer
    const footer = document.createElement('div');
    footer.className = 'slides-props-footer';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'btn btn--ghost';
    cancelBtn.textContent = 'Cancel';

    const applyBtn = document.createElement('button');
    applyBtn.type = 'button';
    applyBtn.className = 'btn btn--primary';
    applyBtn.textContent = 'Apply';

    footer.appendChild(cancelBtn);
    footer.appendChild(applyBtn);

    dialog.appendChild(header);
    dialog.appendChild(paneContainer);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);
    container.appendChild(overlay);
    this.overlay = overlay;

    // Events
    closeBtn.addEventListener('click', () => this.hide());
    cancelBtn.addEventListener('click', () => this.hide());
    overlay.addEventListener('pointerdown', (e) => {
      if (e.target === overlay) this.hide();
    });

    applyBtn.addEventListener('click', () => {
      if (!this.callbacks) return;
      this.syncWorkingFromInputs();
      this.callbacks.onApply({ ...this.working });
      this.hide();
    });
  }

  show(slide: ParsedSlide, callbacks: SlidesPropertiesCallbacks): void {
    this.callbacks = callbacks;
    this.working = this.extractValues(slide);
    this.syncInputsFromWorking();
    if (this.overlay) this.overlay.hidden = false;
  }

  hide(): void {
    if (this.overlay) this.overlay.hidden = true;
    this.callbacks = null;
  }

  dispose(): void {
    this.overlay?.remove();
    this.overlay = null;
  }

  private extractValues(slide: ParsedSlide): SlidesPropertiesValues {
    const bg = slide.background;
    const backgroundColor =
      bg?.type === 'solid' && bg.color ? bg.color : null;

    const transition: SlideTransition = slide.transition
      ? { ...DEFAULT_TRANSITION, ...slide.transition }
      : { ...DEFAULT_TRANSITION };

    const headerFooter: HeaderFooterSettings = slide.headerFooter
      ? { ...DEFAULT_HEADER_FOOTER, ...slide.headerFooter }
      : { ...DEFAULT_HEADER_FOOTER };

    return { backgroundColor, transition, headerFooter };
  }

  private syncInputsFromWorking(): void {
    const { backgroundColor, transition, headerFooter } = this.working;

    // Background
    this.bgNoneCheckbox.checked = backgroundColor === null;
    this.bgColorInput.value = backgroundColor ?? '#ffffff';

    // Transition
    this.transTypeSelect.value = transition.type;
    this.transDirSelect.value = transition.direction ?? '';
    this.transDurationInput.value = String(transition.duration);
    this.transAdvanceOnClickCheckbox.checked = transition.advanceOnClick;
    const hasAutoAdv = transition.advanceAfterMs !== undefined;
    this.transAutoAdvanceCheckbox.checked = hasAutoAdv;
    this.transAutoAdvanceMsInput.value = String(transition.advanceAfterMs ?? 3000);
    this.transAutoAdvanceMsInput.disabled = !hasAutoAdv;

    // Header/Footer
    this.hfShowSlideNumber.checked = headerFooter.showSlideNumber;
    this.hfShowFooter.checked = headerFooter.showFooter;
    this.hfFooterText.value = headerFooter.footerText;
    this.hfFooterText.disabled = !headerFooter.showFooter;
    this.hfShowDate.checked = headerFooter.showDate;
    this.hfDateText.value = headerFooter.dateText;
    this.hfDateText.disabled = !headerFooter.showDate;
  }

  private syncWorkingFromInputs(): void {
    // Background
    this.working.backgroundColor = this.bgNoneCheckbox.checked ? null : this.bgColorInput.value;

    // Transition
    const direction = this.transDirSelect.value as SlideTransition['direction'] | '';
    this.working.transition = {
      type: this.transTypeSelect.value as SlideTransition['type'],
      duration: parseInt(this.transDurationInput.value, 10) || 500,
      advanceOnClick: this.transAdvanceOnClickCheckbox.checked,
      ...(direction ? { direction } : {}),
      ...(this.transAutoAdvanceCheckbox.checked
        ? { advanceAfterMs: parseInt(this.transAutoAdvanceMsInput.value, 10) || 3000 }
        : {}),
    };

    // Header/Footer
    this.working.headerFooter = {
      showSlideNumber: this.hfShowSlideNumber.checked,
      showFooter: this.hfShowFooter.checked,
      footerText: this.hfFooterText.value,
      showDate: this.hfShowDate.checked,
      dateText: this.hfDateText.value,
    };
  }

  private makeSelect(options: Array<{ value: string; label: string }>): HTMLSelectElement {
    const select = document.createElement('select');
    select.className = 'slides-props-select';
    for (const opt of options) {
      const option = document.createElement('option');
      option.value = opt.value;
      option.textContent = opt.label;
      select.appendChild(option);
    }
    return select;
  }

  private makeNumberInput(min: number, max: number, step: number): HTMLInputElement {
    const input = document.createElement('input');
    input.type = 'number';
    input.className = 'slides-props-number';
    input.min = String(min);
    input.max = String(max);
    input.step = String(step);
    return input;
  }

  private makeCheckbox(id: string): HTMLInputElement {
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.id = id;
    input.className = 'slides-props-checkbox';
    return input;
  }

  private makeField(labelText: string, control: HTMLElement): HTMLElement {
    const row = document.createElement('div');
    row.className = 'slides-props-field';
    const label = document.createElement('span');
    label.className = 'slides-props-label';
    label.textContent = labelText;
    row.appendChild(label);
    row.appendChild(control);
    return row;
  }

  private makeCheckboxField(labelText: string, checkbox: HTMLInputElement, forId: string): HTMLElement {
    const row = document.createElement('div');
    row.className = 'slides-props-field slides-props-field--checkbox';
    checkbox.id = forId;
    const label = document.createElement('label');
    label.htmlFor = forId;
    label.className = 'slides-props-label';
    label.textContent = labelText;
    row.appendChild(checkbox);
    row.appendChild(label);
    return row;
  }

  private makeSection(titleText: string): HTMLElement {
    const pane = document.createElement('div');
    pane.className = 'slides-props-pane';
    const heading = document.createElement('h4');
    heading.className = 'slides-props-section-title';
    heading.textContent = titleText;
    pane.appendChild(heading);
    return pane;
  }
}
