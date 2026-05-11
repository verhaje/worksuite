export type WordShapeStrokeStyle = 'none' | 'solid' | 'dash' | 'dot';

export interface WordShapeSettingsValues {
  width: number;
  height: number;
  rotation: number;
  fillColor: string;
  strokeColor: string;
  strokeStyle: WordShapeStrokeStyle;
}

export interface WordShapeSettingsDialogOptions {
  values: WordShapeSettingsValues;
  onApply: (values: WordShapeSettingsValues) => void;
}

/** Modal dialog for editing Word shape geometry and stroke/fill properties. */
export class WordShapeSettingsDialog {
  open(options: WordShapeSettingsDialogOptions): void {
    const overlay = document.createElement('div');
    overlay.className = 'word-shape-settings-overlay';

    const dialog = document.createElement('div');
    dialog.className = 'word-shape-settings-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Shape settings');

    const title = document.createElement('h3');
    title.className = 'word-shape-settings__title';
    title.textContent = 'Shape Settings';

    const form = document.createElement('div');
    form.className = 'word-shape-settings__form';

    const working: WordShapeSettingsValues = { ...options.values };

    const widthInput = this.numberField('Width (px)', working.width, (value) => {
      working.width = Math.max(8, value);
    });
    const heightInput = this.numberField('Height (px)', working.height, (value) => {
      working.height = Math.max(8, value);
    });
    const rotationInput = this.numberField('Rotation (deg)', working.rotation, (value) => {
      working.rotation = value;
    });

    const fillInput = this.colorField('Fill', working.fillColor, (value) => {
      working.fillColor = value;
    });
    const strokeInput = this.colorField('Border', working.strokeColor, (value) => {
      working.strokeColor = value;
    });

    const strokeStyleRow = document.createElement('label');
    strokeStyleRow.className = 'word-shape-settings__field';
    const strokeStyleLabel = document.createElement('span');
    strokeStyleLabel.className = 'word-shape-settings__label';
    strokeStyleLabel.textContent = 'Border style';
    const strokeStyleSelect = document.createElement('select');
    strokeStyleSelect.className = 'word-shape-settings__select';
    ['none', 'solid', 'dash', 'dot'].forEach((style) => {
      const option = document.createElement('option');
      option.value = style;
      option.textContent = style;
      strokeStyleSelect.appendChild(option);
    });
    strokeStyleSelect.value = working.strokeStyle;
    strokeStyleSelect.addEventListener('change', () => {
      const value = strokeStyleSelect.value;
      if (value === 'none' || value === 'solid' || value === 'dash' || value === 'dot') {
        working.strokeStyle = value;
      }
    });
    strokeStyleRow.append(strokeStyleLabel, strokeStyleSelect);

    form.append(widthInput, heightInput, rotationInput, fillInput, strokeInput, strokeStyleRow);

    const actions = document.createElement('div');
    actions.className = 'word-shape-settings__actions';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'btn btn--ghost';
    cancelBtn.textContent = 'Cancel';

    const applyBtn = document.createElement('button');
    applyBtn.type = 'button';
    applyBtn.className = 'btn btn--primary';
    applyBtn.textContent = 'Apply';

    const close = (): void => {
      overlay.remove();
    };

    cancelBtn.addEventListener('click', close);
    applyBtn.addEventListener('click', () => {
      options.onApply({ ...working });
      close();
    });

    overlay.addEventListener('click', (event) => {
      if (event.target === overlay) {
        close();
      }
    });

    actions.append(cancelBtn, applyBtn);
    dialog.append(title, form, actions);
    overlay.appendChild(dialog);
    document.body.appendChild(overlay);
  }

  private numberField(labelText: string, value: number, onChange: (value: number) => void): HTMLElement {
    const row = document.createElement('label');
    row.className = 'word-shape-settings__field';

    const label = document.createElement('span');
    label.className = 'word-shape-settings__label';
    label.textContent = labelText;

    const input = document.createElement('input');
    input.type = 'number';
    input.className = 'word-shape-settings__input';
    input.value = String(value);
    input.addEventListener('input', () => {
      const parsed = Number.parseFloat(input.value);
      onChange(Number.isFinite(parsed) ? parsed : 0);
    });

    row.append(label, input);
    return row;
  }

  private colorField(labelText: string, value: string, onChange: (value: string) => void): HTMLElement {
    const row = document.createElement('label');
    row.className = 'word-shape-settings__field';

    const label = document.createElement('span');
    label.className = 'word-shape-settings__label';
    label.textContent = labelText;

    const input = document.createElement('input');
    input.type = 'color';
    input.className = 'word-shape-settings__color';
    input.value = /^#[0-9a-f]{6}$/i.test(value) ? value : '#000000';
    input.addEventListener('input', () => {
      onChange(input.value);
    });

    row.append(label, input);
    return row;
  }
}
