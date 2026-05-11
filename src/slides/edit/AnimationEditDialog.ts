import { AnimationPlayer } from '../renderers/AnimationPlayer';
import { SlideRenderer } from '../renderers/slide-renderer';
import type { AnyShape, ParsedSlide, ShapeAnimation } from '../types';

interface ShapeOption {
  shapeId: number;
  label: string;
}

export interface AnimationEditCallbacks {
  onSave(nextAnimations: ShapeAnimation[]): void;
}

const EFFECTS_BY_TYPE: Record<'entrance' | 'exit' | 'emphasis', string[]> = {
  entrance: [
    'appear',
    'fade',
    'dissolve',
    'zoom',
    'spin',
    'bounce',
    'fly-left',
    'fly-right',
    'fly-top',
    'fly-bottom',
    'wipe-right',
    'wipe-left',
    'wipe-down',
    'wipe-up',
    'split-h',
    'split-v',
    'blinds-h',
    'blinds-v',
  ],
  exit: [
    'fade',
    'dissolve',
    'zoom',
    'fly-left',
    'fly-right',
    'fly-top',
    'fly-bottom',
    'wipe-right',
    'wipe-left',
    'wipe-down',
    'wipe-up',
  ],
  emphasis: ['pulse', 'spin', 'bounce', 'fade'],
};

const DEFAULT_ANIMATION: Omit<ShapeAnimation, 'shapeId'> = {
  type: 'entrance',
  effect: 'fade',
  duration: 500,
  delay: 0,
  clickStep: 0,
};

export class AnimationEditDialog {
  private readonly previewRenderer = new SlideRenderer();

  private overlay: HTMLElement | null = null;
  private listEl!: HTMLElement;
  private shapeSelect!: HTMLSelectElement;
  private typeSelect!: HTMLSelectElement;
  private effectSelect!: HTMLSelectElement;
  private durationInput!: HTMLInputElement;
  private delayInput!: HTMLInputElement;
  private clickStepInput!: HTMLInputElement;
  private deleteBtn!: HTMLButtonElement;
  private saveBtn!: HTMLButtonElement;
  private previewHost!: HTMLElement;

  private callbacks: AnimationEditCallbacks | null = null;
  private sourceSlide: ParsedSlide | null = null;
  private shapeOptions: ShapeOption[] = [];
  private draftAnimations: ShapeAnimation[] = [];
  private selectedIndex = -1;
  private preferredShapeId: number | null = null;

  private previewTimers: ReturnType<typeof setTimeout>[] = [];
  private previewToken = 0;

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'anim-edit-overlay';
    overlay.hidden = true;

    const dialog = document.createElement('div');
    dialog.className = 'anim-edit-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Edit slide animations');

    const header = document.createElement('div');
    header.className = 'anim-edit-header';

    const title = document.createElement('h3');
    title.className = 'anim-edit-title';
    title.textContent = 'Animations';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'anim-edit-close';
    closeBtn.textContent = 'Close';

    header.appendChild(title);
    header.appendChild(closeBtn);

    const body = document.createElement('div');
    body.className = 'anim-edit-body';

    const listPane = document.createElement('div');
    listPane.className = 'anim-edit-list-pane';

    this.listEl = document.createElement('div');
    this.listEl.className = 'anim-edit-list';

    const listActions = document.createElement('div');
    listActions.className = 'anim-edit-list-actions';

    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = 'anim-edit-add';
    addBtn.textContent = '+ Add animation';

    this.deleteBtn = document.createElement('button');
    this.deleteBtn.type = 'button';
    this.deleteBtn.className = 'anim-edit-delete';
    this.deleteBtn.textContent = 'Delete selected';

    listActions.appendChild(addBtn);
    listActions.appendChild(this.deleteBtn);
    listPane.appendChild(this.listEl);
    listPane.appendChild(listActions);

    const editorPane = document.createElement('div');
    editorPane.className = 'anim-edit-editor';

    this.shapeSelect = this.makeSelect();
    this.typeSelect = this.makeSelect([
      { value: 'entrance', label: 'Entrance' },
      { value: 'exit', label: 'Exit' },
      { value: 'emphasis', label: 'Emphasis' },
    ]);
    this.effectSelect = this.makeSelect();

    this.durationInput = this.makeNumberInput(80, 10000, 10);
    this.delayInput = this.makeNumberInput(0, 10000, 10);
    this.clickStepInput = this.makeNumberInput(0, 20, 1);

    editorPane.appendChild(this.makeField('Shape', this.shapeSelect));
    editorPane.appendChild(this.makeField('Type', this.typeSelect));
    editorPane.appendChild(this.makeField('Effect', this.effectSelect));
    editorPane.appendChild(this.makeField('Duration (ms)', this.durationInput));
    editorPane.appendChild(this.makeField('Delay (ms)', this.delayInput));
    editorPane.appendChild(this.makeField('Click step', this.clickStepInput));

    const previewPane = document.createElement('div');
    previewPane.className = 'anim-edit-preview-pane';

    const previewHeader = document.createElement('div');
    previewHeader.className = 'anim-edit-preview-header';
    const previewLabel = document.createElement('span');
    previewLabel.textContent = 'Preview';
    const previewBtn = document.createElement('button');
    previewBtn.type = 'button';
    previewBtn.className = 'anim-edit-preview-btn';
    previewBtn.textContent = 'Play';
    previewHeader.appendChild(previewLabel);
    previewHeader.appendChild(previewBtn);

    this.previewHost = document.createElement('div');
    this.previewHost.className = 'anim-edit-preview-host';

    previewPane.appendChild(previewHeader);
    previewPane.appendChild(this.previewHost);

    body.appendChild(listPane);
    body.appendChild(editorPane);
    body.appendChild(previewPane);

    const footer = document.createElement('div');
    footer.className = 'anim-edit-footer';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'anim-edit-cancel';
    cancelBtn.textContent = 'Cancel';

    this.saveBtn = document.createElement('button');
    this.saveBtn.type = 'button';
    this.saveBtn.className = 'anim-edit-save';
    this.saveBtn.textContent = 'Apply';

    footer.appendChild(cancelBtn);
    footer.appendChild(this.saveBtn);

    dialog.appendChild(header);
    dialog.appendChild(body);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);
    container.appendChild(overlay);
    this.overlay = overlay;

    closeBtn.addEventListener('click', () => this.hide());
    cancelBtn.addEventListener('click', () => this.hide());
    overlay.addEventListener('pointerdown', (e) => {
      if (e.target === overlay) this.hide();
    });

    addBtn.addEventListener('click', () => this.addAnimation());
    this.deleteBtn.addEventListener('click', () => this.deleteSelected());
    this.listEl.addEventListener('click', (e) => {
      const row = (e.target as HTMLElement).closest<HTMLElement>('[data-anim-index]');
      if (!row) return;
      const idx = Number(row.dataset.animIndex);
      if (!Number.isFinite(idx)) return;
      this.selectAnimation(idx);
    });

    this.shapeSelect.addEventListener('change', () => this.updateSelectedFromInputs());
    this.typeSelect.addEventListener('change', () => {
      this.rebuildEffectOptions();
      this.updateSelectedFromInputs();
    });
    this.effectSelect.addEventListener('change', () => this.updateSelectedFromInputs());
    this.durationInput.addEventListener('input', () => this.updateSelectedFromInputs());
    this.delayInput.addEventListener('input', () => this.updateSelectedFromInputs());
    this.clickStepInput.addEventListener('input', () => this.updateSelectedFromInputs());

    previewBtn.addEventListener('click', () => this.playPreview());
    this.saveBtn.addEventListener('click', () => {
      if (!this.callbacks) return;
      this.callbacks.onSave(this.cloneAnimations(this.draftAnimations));
      this.hide();
    });
  }

  show(slide: ParsedSlide, callbacks: AnimationEditCallbacks, selectedShapeId?: number): void {
    this.callbacks = callbacks;
    this.sourceSlide = structuredClone(slide);
    this.shapeOptions = this.extractShapeOptions(slide.shapes);
    this.preferredShapeId = typeof selectedShapeId === 'number' ? selectedShapeId : null;
    this.draftAnimations = this.cloneAnimations(slide.animations ?? []);
    this.selectedIndex = this.draftAnimations.length > 0 ? 0 : -1;

    this.rebuildShapeOptions();
    this.renderAnimationList();
    this.syncEditorFromSelection();
    this.renderPreview();

    if (this.overlay) {
      this.overlay.hidden = false;
      this.playPreview();
    }
  }

  hide(): void {
    if (this.overlay) this.overlay.hidden = true;
    this.stopPreview();
    this.callbacks = null;
    this.sourceSlide = null;
    this.draftAnimations = [];
    this.shapeOptions = [];
    this.selectedIndex = -1;
  }

  dispose(): void {
    this.stopPreview();
    this.overlay?.remove();
    this.overlay = null;
  }

  private makeSelect(options: Array<{ value: string; label: string }> = []): HTMLSelectElement {
    const select = document.createElement('select');
    select.className = 'anim-edit-select';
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
    input.className = 'anim-edit-number';
    input.min = String(min);
    input.max = String(max);
    input.step = String(step);
    return input;
  }

  private makeField(labelText: string, control: HTMLElement): HTMLElement {
    const field = document.createElement('label');
    field.className = 'anim-edit-field';

    const label = document.createElement('span');
    label.className = 'anim-edit-label';
    label.textContent = labelText;

    field.appendChild(label);
    field.appendChild(control);
    return field;
  }

  private extractShapeOptions(shapes: AnyShape[]): ShapeOption[] {
    const result: ShapeOption[] = [];
    for (const shape of shapes) {
      const shapeId = (shape as { shapeId?: number }).shapeId;
      if (typeof shapeId !== 'number') continue;
      const type = (shape as { type?: string }).type ?? 'shape';
      result.push({
        shapeId,
        label: `${type} #${shapeId}`,
      });
    }
    return result;
  }

  private cloneAnimations(anims: ShapeAnimation[]): ShapeAnimation[] {
    return anims.map((anim) => ({ ...anim }));
  }

  private rebuildShapeOptions(): void {
    this.shapeSelect.innerHTML = '';
    for (const opt of this.shapeOptions) {
      const option = document.createElement('option');
      option.value = String(opt.shapeId);
      option.textContent = opt.label;
      this.shapeSelect.appendChild(option);
    }
  }

  private rebuildEffectOptions(): void {
    const type = (this.typeSelect.value as ShapeAnimation['type']) || 'entrance';
    const effects = EFFECTS_BY_TYPE[type] ?? EFFECTS_BY_TYPE.entrance;
    const prev = this.effectSelect.value;
    this.effectSelect.innerHTML = '';
    for (const effect of effects) {
      const option = document.createElement('option');
      option.value = effect;
      option.textContent = effect;
      this.effectSelect.appendChild(option);
    }
    if (effects.includes(prev)) {
      this.effectSelect.value = prev;
    } else {
      this.effectSelect.value = effects[0] ?? 'fade';
    }
  }

  private renderAnimationList(): void {
    this.listEl.innerHTML = '';

    if (this.draftAnimations.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'anim-edit-empty';
      empty.textContent = 'No animations on this slide yet.';
      this.listEl.appendChild(empty);
      return;
    }

    for (let i = 0; i < this.draftAnimations.length; i++) {
      const anim = this.draftAnimations[i];
      const row = document.createElement('button');
      row.type = 'button';
      row.className = 'anim-edit-row';
      row.dataset.animIndex = String(i);
      row.classList.toggle('active', i === this.selectedIndex);

      const shapeLabel = this.shapeOptions.find((o) => o.shapeId === anim.shapeId)?.label ?? `shape #${anim.shapeId}`;
      row.innerHTML = `
        <span class="anim-edit-row-main">${anim.type} | ${anim.effect}</span>
        <span class="anim-edit-row-meta">${shapeLabel} | ${anim.duration}ms</span>
      `;
      this.listEl.appendChild(row);
    }
  }

  private syncEditorFromSelection(): void {
    const current = this.selectedIndex >= 0 ? this.draftAnimations[this.selectedIndex] : null;
    const hasSelection = !!current;

    this.shapeSelect.disabled = !hasSelection || this.shapeOptions.length === 0;
    this.typeSelect.disabled = !hasSelection;
    this.effectSelect.disabled = !hasSelection;
    this.durationInput.disabled = !hasSelection;
    this.delayInput.disabled = !hasSelection;
    this.clickStepInput.disabled = !hasSelection;
    this.deleteBtn.disabled = !hasSelection;
    this.saveBtn.disabled = this.shapeOptions.length === 0;

    if (!current) {
      this.durationInput.value = '';
      this.delayInput.value = '';
      this.clickStepInput.value = '';
      return;
    }

    if (this.shapeOptions.length > 0) {
      const hasShape = this.shapeOptions.some((s) => s.shapeId === current.shapeId);
      this.shapeSelect.value = String(hasShape ? current.shapeId : this.shapeOptions[0].shapeId);
    }

    this.typeSelect.value = current.type;
    this.rebuildEffectOptions();
    this.effectSelect.value = current.effect;
    this.durationInput.value = String(current.duration);
    this.delayInput.value = String(current.delay);
    this.clickStepInput.value = String(current.clickStep);
  }

  private selectAnimation(index: number): void {
    if (index < 0 || index >= this.draftAnimations.length) return;
    this.selectedIndex = index;
    this.renderAnimationList();
    this.syncEditorFromSelection();
  }

  private addAnimation(): void {
    if (this.shapeOptions.length === 0) return;

    const shapeId =
      (this.preferredShapeId != null && this.shapeOptions.some((s) => s.shapeId === this.preferredShapeId)
        ? this.preferredShapeId
        : this.shapeOptions[0]?.shapeId) ?? this.shapeOptions[0].shapeId;

    const next: ShapeAnimation = {
      shapeId,
      ...DEFAULT_ANIMATION,
    };

    this.draftAnimations.push(next);
    this.selectedIndex = this.draftAnimations.length - 1;
    this.renderAnimationList();
    this.syncEditorFromSelection();
    this.renderPreview();
    this.playPreview();
  }

  private deleteSelected(): void {
    if (this.selectedIndex < 0 || this.selectedIndex >= this.draftAnimations.length) return;
    this.draftAnimations.splice(this.selectedIndex, 1);

    if (this.draftAnimations.length === 0) {
      this.selectedIndex = -1;
    } else {
      this.selectedIndex = Math.max(0, this.selectedIndex - 1);
    }

    this.renderAnimationList();
    this.syncEditorFromSelection();
    this.renderPreview();
    this.playPreview();
  }

  private updateSelectedFromInputs(): void {
    if (this.selectedIndex < 0 || this.selectedIndex >= this.draftAnimations.length) return;
    const current = this.draftAnimations[this.selectedIndex];

    const shapeId = Number(this.shapeSelect.value);
    const duration = Number(this.durationInput.value);
    const delay = Number(this.delayInput.value);
    const clickStep = Number(this.clickStepInput.value);

    current.shapeId = Number.isFinite(shapeId) ? shapeId : current.shapeId;
    current.type = (this.typeSelect.value as ShapeAnimation['type']) || current.type;
    current.effect = this.effectSelect.value || current.effect;
    current.duration = Math.max(80, Number.isFinite(duration) ? Math.round(duration) : current.duration);
    current.delay = Math.max(0, Number.isFinite(delay) ? Math.round(delay) : current.delay);
    current.clickStep = Math.max(0, Number.isFinite(clickStep) ? Math.round(clickStep) : current.clickStep);

    this.renderAnimationList();
    this.syncEditorFromSelection();
    this.renderPreview();
  }

  private renderPreview(): void {
    if (!this.sourceSlide || !this.previewHost) return;

    const previewSlide = structuredClone(this.sourceSlide);
    previewSlide.animations = this.cloneAnimations(this.draftAnimations);
    this.previewHost.innerHTML = this.previewRenderer.createSlideHTML(previewSlide, false);
  }

  private stopPreview(): void {
    this.previewToken++;
    for (const timer of this.previewTimers) clearTimeout(timer);
    this.previewTimers = [];
  }

  private queue(fn: () => void, delayMs: number): void {
    const token = this.previewToken;
    const timer = setTimeout(() => {
      if (token !== this.previewToken) return;
      fn();
    }, delayMs);
    this.previewTimers.push(timer);
  }

  private playPreview(): void {
    this.stopPreview();
    this.renderPreview();

    const slideEl = this.previewHost.querySelector<HTMLElement>('.slide');
    if (!slideEl) return;

    const anims = this.cloneAnimations(this.draftAnimations);
    if (anims.length === 0) return;

    const player = new AnimationPlayer(anims);
    player.prepare(slideEl);

    let cursor = 80;

    if (player.hasAnimations) {
      const maxStep = player.totalClickSteps;
      for (let step = 0; step <= maxStep; step++) {
        this.queue(() => {
          player.playStep(step);
        }, cursor);
        cursor += 700;
      }
    }

    if (player.hasEmphasisAnimations) {
      const maxStep = player.totalEmphasisSteps;
      for (let step = 0; step <= maxStep; step++) {
        this.queue(() => {
          player.playEmphasis(step);
        }, cursor);
        cursor += 650;
      }
    }

    if (player.hasExitAnimations) {
      this.queue(() => {
        player.playExit();
      }, cursor + 250);
      cursor += 900;
    }

    // Loop preview so users can keep editing while seeing the result repeatedly.
    this.queue(() => this.playPreview(), Math.max(cursor + 400, 1800));
  }
}
