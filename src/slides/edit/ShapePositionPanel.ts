import type { ShapeBase, ShapeFill, SlideSize } from '../types';

const EMU_PER_INCH = 914400;

type PositionField = 'x' | 'y' | 'w' | 'h' | 'rot';

export interface ShapePositionCallbacks {
  /** Called when an input gains focus — capture before-state for undo. */
  onChanging(): void;
  /** Called when an input is committed (blur / Enter). */
  onChanged(fields: Partial<ShapeBase>): void;
}

/**
 * Shape properties dialog for X, Y, W, H (inches), rotation (degrees),
 * fill color, and stroke (border) color.
 * Editing a value immediately updates the model and DOM; committing fires
 * `onChanged` so the caller can push to the undo stack.
 */
export class ShapePositionPanel {
  private panel: HTMLElement | null = null;
  private inputs = {} as Record<PositionField, HTMLInputElement>;
  private fillColor!: HTMLInputElement;
  private fillNone!: HTMLInputElement;
  private strokeColor!: HTMLInputElement;
  private strokeNone!: HTMLInputElement;
  private strokeWidthInput!: HTMLInputElement;
  private callbacks: ShapePositionCallbacks | null = null;
  private slideSize: SlideSize | null = null;
  private currentShape: ShapeBase | null = null;

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'shape-props-dialog-overlay';
    overlay.hidden = true;

    const dialog = document.createElement('div');
    dialog.className = 'shape-props-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Shape properties');

    const header = document.createElement('div');
    header.className = 'shape-props-dialog__header';
    const title = document.createElement('h3');
    title.className = 'shape-props-dialog__title';
    title.textContent = 'Shape Properties';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'shape-props-dialog__close';
    closeBtn.setAttribute('aria-label', 'Close shape properties');
    closeBtn.textContent = 'Close';

    header.appendChild(title);
    header.appendChild(closeBtn);

    // ── Position / size fields ──────────────────────────────────────────────
    const bar = document.createElement('div');
    bar.className = 'shape-props-dialog__fields';
    bar.setAttribute('role', 'group');
    bar.setAttribute('aria-label', 'Shape position and size fields');

    const fields: Array<{ key: PositionField; label: string; unit: string; step: string; aria: string }> = [
      { key: 'x',   label: 'X', unit: '"', step: '0.01', aria: 'X position (inches)' },
      { key: 'y',   label: 'Y', unit: '"', step: '0.01', aria: 'Y position (inches)' },
      { key: 'w',   label: 'W', unit: '"', step: '0.01', aria: 'Width (inches)' },
      { key: 'h',   label: 'H', unit: '"', step: '0.01', aria: 'Height (inches)' },
      { key: 'rot', label: '↺', unit: '°', step: '1',    aria: 'Rotation (degrees)' },
    ];

    for (const f of fields) {
      const group = document.createElement('div');
      group.className = 'shape-props-group';

      const label = document.createElement('label');
      label.className = 'shape-props-label';
      label.textContent = f.label;
      label.htmlFor = `shape-prop-${f.key}`;

      const input = document.createElement('input');
      input.type = 'number';
      input.id = `shape-prop-${f.key}`;
      input.className = 'shape-props-input';
      input.dataset.field = f.key;
      input.step = f.step;
      input.setAttribute('aria-label', f.aria);

      const unit = document.createElement('span');
      unit.className = 'shape-props-unit';
      unit.textContent = f.unit;
      unit.setAttribute('aria-hidden', 'true');

      group.appendChild(label);
      group.appendChild(input);
      group.appendChild(unit);
      bar.appendChild(group);

      this.inputs[f.key] = input;
    }

    bar.addEventListener('focusin', (e) => {
      if ((e.target as HTMLElement).tagName === 'INPUT') {
        this.callbacks?.onChanging();
      }
    });
    bar.addEventListener('change', (e) => this.onInputChange(e));
    bar.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') (e.target as HTMLElement).blur();
      else if (e.key === 'Escape') {
        if (this.currentShape) this.populateInputs(this.currentShape);
        (e.target as HTMLElement).blur();
      }
    });

    // ── Fill / stroke color fields ──────────────────────────────────────────
    const colorSection = document.createElement('div');
    colorSection.className = 'shape-props-dialog__colors';

    // Fill row
    const fillGroup = document.createElement('div');
    fillGroup.className = 'shape-props-group shape-props-group--color';

    const fillLabel = document.createElement('label');
    fillLabel.className = 'shape-props-label';
    fillLabel.textContent = 'Fill';
    fillLabel.htmlFor = 'shape-prop-fill-color';

    this.fillColor = document.createElement('input');
    this.fillColor.type = 'color';
    this.fillColor.id = 'shape-prop-fill-color';
    this.fillColor.className = 'shape-props-color-input';
    this.fillColor.setAttribute('aria-label', 'Fill color');

    const fillNoneLabel = document.createElement('label');
    fillNoneLabel.className = 'shape-props-none-label';
    this.fillNone = document.createElement('input');
    this.fillNone.type = 'checkbox';
    this.fillNone.className = 'shape-props-none-check';
    this.fillNone.setAttribute('aria-label', 'Transparent fill');
    fillNoneLabel.appendChild(this.fillNone);
    fillNoneLabel.append(' None');

    fillGroup.appendChild(fillLabel);
    fillGroup.appendChild(this.fillColor);
    fillGroup.appendChild(fillNoneLabel);

    // Stroke row
    const strokeGroup = document.createElement('div');
    strokeGroup.className = 'shape-props-group shape-props-group--color';

    const strokeLabel = document.createElement('label');
    strokeLabel.className = 'shape-props-label';
    strokeLabel.textContent = 'Border';
    strokeLabel.htmlFor = 'shape-prop-stroke-color';

    this.strokeColor = document.createElement('input');
    this.strokeColor.type = 'color';
    this.strokeColor.id = 'shape-prop-stroke-color';
    this.strokeColor.className = 'shape-props-color-input';
    this.strokeColor.setAttribute('aria-label', 'Border color');

    const strokeNoneLabel = document.createElement('label');
    strokeNoneLabel.className = 'shape-props-none-label';
    this.strokeNone = document.createElement('input');
    this.strokeNone.type = 'checkbox';
    this.strokeNone.className = 'shape-props-none-check';
    this.strokeNone.setAttribute('aria-label', 'No border');
    strokeNoneLabel.appendChild(this.strokeNone);
    strokeNoneLabel.append(' None');

    // Stroke width row
    const strokeWidthGroup = document.createElement('div');
    strokeWidthGroup.className = 'shape-props-group';

    const strokeWidthLabel = document.createElement('label');
    strokeWidthLabel.className = 'shape-props-label';
    strokeWidthLabel.textContent = 'B.Width';
    strokeWidthLabel.htmlFor = 'shape-prop-stroke-width';

    this.strokeWidthInput = document.createElement('input');
    this.strokeWidthInput.type = 'number';
    this.strokeWidthInput.id = 'shape-prop-stroke-width';
    this.strokeWidthInput.className = 'shape-props-input';
    this.strokeWidthInput.step = '0.5';
    this.strokeWidthInput.min = '0';
    this.strokeWidthInput.setAttribute('aria-label', 'Border width (pt)');

    const strokeWidthUnit = document.createElement('span');
    strokeWidthUnit.className = 'shape-props-unit';
    strokeWidthUnit.textContent = 'pt';
    strokeWidthUnit.setAttribute('aria-hidden', 'true');

    strokeWidthGroup.appendChild(strokeWidthLabel);
    strokeWidthGroup.appendChild(this.strokeWidthInput);
    strokeWidthGroup.appendChild(strokeWidthUnit);

    strokeGroup.appendChild(strokeLabel);
    strokeGroup.appendChild(this.strokeColor);
    strokeGroup.appendChild(strokeNoneLabel);

    colorSection.appendChild(fillGroup);
    colorSection.appendChild(strokeGroup);
    colorSection.appendChild(strokeWidthGroup);

    // Wire color/stroke events
    this.fillNone.addEventListener('change', () => {
      this.fillColor.disabled = this.fillNone.checked;
      if (!this.currentShape || !this.callbacks) return;
      this.callbacks.onChanging();
      const fill: ShapeFill = this.fillNone.checked ? 'none' : this.fillColor.value;
      this.currentShape.fill = fill;
      this.callbacks.onChanged({ fill });
    });
    this.fillColor.addEventListener('change', () => {
      if (!this.currentShape || !this.callbacks) return;
      this.callbacks.onChanging();
      const fill: ShapeFill = this.fillColor.value;
      this.currentShape.fill = fill;
      this.callbacks.onChanged({ fill });
    });
    this.strokeNone.addEventListener('change', () => {
      this.strokeColor.disabled = this.strokeNone.checked;
      this.strokeWidthInput.disabled = this.strokeNone.checked;
      if (!this.currentShape || !this.callbacks) return;
      this.callbacks.onChanging();
      const stroke = this.strokeNone.checked ? 'none' as const : this.strokeColor.value;
      this.currentShape.stroke = stroke;
      this.callbacks.onChanged({ stroke });
    });
    this.strokeColor.addEventListener('change', () => {
      if (!this.currentShape || !this.callbacks) return;
      this.callbacks.onChanging();
      const stroke = this.strokeColor.value;
      this.currentShape.stroke = stroke;
      this.callbacks.onChanged({ stroke });
    });
    this.strokeWidthInput.addEventListener('change', () => {
      if (!this.currentShape || !this.callbacks) return;
      const val = parseFloat(this.strokeWidthInput.value);
      if (isNaN(val)) return;
      this.callbacks.onChanging();
      this.currentShape.strokeWidth = val;
      this.callbacks.onChanged({ strokeWidth: val });
    });

    closeBtn.addEventListener('click', () => this.hide());
    overlay.addEventListener('pointerdown', (e) => {
      if (e.target === overlay) this.hide();
    });

    dialog.appendChild(header);
    dialog.appendChild(bar);
    dialog.appendChild(colorSection);
    overlay.appendChild(dialog);
    container.appendChild(overlay);
    this.panel = overlay;
  }

  show(shape: ShapeBase, slideSize: SlideSize, callbacks: ShapePositionCallbacks): void {
    this.slideSize = slideSize;
    this.callbacks = callbacks;
    this.currentShape = shape;
    this.populateInputs(shape);
    if (this.panel) this.panel.hidden = false;
  }

  /**
   * Sync the displayed values after an external model change (e.g. drag).
   * Will not overwrite a field the user is currently editing.
   */
  update(shape: ShapeBase): void {
    if (!this.panel || this.panel.hidden) return;
    this.currentShape = shape;
    for (const input of Object.values(this.inputs)) {
      if (document.activeElement === input) return;
    }
    this.populateInputs(shape);
  }

  hide(): void {
    if (this.panel) this.panel.hidden = true;
    this.currentShape = null;
    this.callbacks = null;
  }

  dispose(): void {
    this.panel?.remove();
    this.panel = null;
  }

  // ─── Private helpers ────────────────────────────────────────────────────────

  private populateInputs(shape: ShapeBase): void {
    if (!this.slideSize) return;
    const { cx, cy } = this.slideSize;
    this.inputs.x.value   = this.toInches(shape.x     / 100 * cx).toFixed(2);
    this.inputs.y.value   = this.toInches(shape.y     / 100 * cy).toFixed(2);
    this.inputs.w.value   = this.toInches(shape.width  / 100 * cx).toFixed(2);
    this.inputs.h.value   = this.toInches(shape.height / 100 * cy).toFixed(2);
    this.inputs.rot.value = String(Math.round(shape.rotation ?? 0));

    // Fill
    const fill = shape.fill;
    const fillIsNone = fill == null || fill === 'none';
    this.fillNone.checked = fillIsNone;
    this.fillColor.disabled = fillIsNone;
    if (!fillIsNone) {
      const fillHex = typeof fill === 'string' ? fill
        : (fill as { type?: string; color?: string }).color ?? '#3b82f6';
      this.fillColor.value = fillHex.startsWith('#') ? fillHex : `#${fillHex}`;
    }

    // Stroke
    const stroke = shape.stroke;
    const strokeIsNone = stroke == null || stroke === 'none';
    this.strokeNone.checked = strokeIsNone;
    this.strokeColor.disabled = strokeIsNone;
    this.strokeWidthInput.disabled = strokeIsNone;
    if (!strokeIsNone && typeof stroke === 'string') {
      this.strokeColor.value = stroke.startsWith('#') ? stroke : `#${stroke}`;
    }
    this.strokeWidthInput.value = String(shape.strokeWidth ?? 1);
  }

  private onInputChange(e: Event): void {
    const input = e.target as HTMLInputElement;
    const field = input.dataset.field as PositionField | undefined;
    if (!field || !this.slideSize || !this.currentShape || !this.callbacks) return;

    const raw = parseFloat(input.value);
    if (isNaN(raw)) {
      // Revert to last known good value
      this.populateInputs(this.currentShape);
      return;
    }

    const { cx, cy } = this.slideSize;
    let updates: Partial<ShapeBase> = {};

    switch (field) {
      case 'x':   updates = { x: this.fromInches(raw, cx) }; break;
      case 'y':   updates = { y: this.fromInches(raw, cy) }; break;
      case 'w':   updates = { width:  this.fromInches(Math.max(0.01, raw), cx) }; break;
      case 'h':   updates = { height: this.fromInches(Math.max(0.01, raw), cy) }; break;
      case 'rot': updates = { rotation: raw }; break;
    }

    Object.assign(this.currentShape, updates);
    this.callbacks.onChanged(updates);
  }

  private toInches(emu: number): number {
    return emu / EMU_PER_INCH;
  }

  private fromInches(inches: number, slideEmu: number): number {
    return (inches * EMU_PER_INCH / slideEmu) * 100;
  }
}
