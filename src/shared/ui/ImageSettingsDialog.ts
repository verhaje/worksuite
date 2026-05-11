export type ImageSettingsApp = 'word' | 'spreadsheet' | 'slides';

export interface ImageSettingsValues {
  left: number;
  top: number;
  width: number;
  height: number;
  hyperlink: string;
  cropLeft: number;
  cropTop: number;
  cropRight: number;
  cropBottom: number;
  shadow: boolean;
  transparency: number;
}

export interface ImageSettingsFeatures {
  position: boolean;
  hyperlink: boolean;
  crop: boolean;
  shadow: boolean;
  transparency: boolean;
}

export interface ImageSettingsDialogOptions {
  app: ImageSettingsApp;
  title?: string;
  features: ImageSettingsFeatures;
  values: ImageSettingsValues;
  onApply: (next: ImageSettingsValues) => void;
}

export class ImageSettingsDialog {
  open(options: ImageSettingsDialogOptions): void {
    const overlay = document.createElement('div');
    overlay.className = 'image-settings-dialog-overlay';

    const dialog = document.createElement('div');
    dialog.className = 'image-settings-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', options.title ?? 'Image settings');

    const title = document.createElement('h3');
    title.className = 'image-settings-dialog__title';
    title.textContent = options.title ?? 'Image settings';

    const tabRow = document.createElement('div');
    tabRow.className = 'image-settings-dialog__tabs';

    const body = document.createElement('div');
    body.className = 'image-settings-dialog__body';

    const footer = document.createElement('div');
    footer.className = 'image-settings-dialog__actions';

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

    const working: ImageSettingsValues = { ...options.values };

    const panes: Array<{ id: string; label: string; feature: keyof ImageSettingsFeatures }> = [
      { id: 'position', label: 'Position', feature: 'position' },
      { id: 'hyperlink', label: 'Hyperlink', feature: 'hyperlink' },
      { id: 'crop', label: 'Crop', feature: 'crop' },
      { id: 'shadow', label: 'Shadow', feature: 'shadow' },
      { id: 'transparency', label: 'Transparency', feature: 'transparency' },
    ];

    const renderTab = (tabId: string): void => {
      body.replaceChildren();
      const pane = document.createElement('div');
      pane.className = 'image-settings-dialog__pane';
      const selected = panes.find((p) => p.id === tabId) ?? panes[0];
      const supported = options.features[selected.feature];

      if (!supported) {
        const note = document.createElement('div');
        note.className = 'image-settings-dialog__note';
        note.textContent = `${selected.label} is not supported in ${options.app} yet.`;
        pane.appendChild(note);
      }

      if (selected.id === 'position') {
        pane.appendChild(this.numberField('Left', working.left, (v) => {
          working.left = v;
        }, !supported));
        pane.appendChild(this.numberField('Top', working.top, (v) => {
          working.top = v;
        }, !supported));
        pane.appendChild(this.numberField('Width', working.width, (v) => {
          working.width = Math.max(1, v);
        }, !supported));
        pane.appendChild(this.numberField('Height', working.height, (v) => {
          working.height = Math.max(1, v);
        }, !supported));
      }

      if (selected.id === 'hyperlink') {
        const row = document.createElement('label');
        row.className = 'image-settings-dialog__field';
        const label = document.createElement('span');
        label.className = 'image-settings-dialog__label';
        label.textContent = 'URL';
        const input = document.createElement('input');
        input.type = 'url';
        input.value = working.hyperlink;
        input.className = 'image-settings-dialog__input';
        input.disabled = !supported;
        input.addEventListener('input', () => {
          working.hyperlink = input.value;
        });
        row.appendChild(label);
        row.appendChild(input);
        pane.appendChild(row);
      }

      if (selected.id === 'crop') {
        pane.appendChild(this.numberField('Left (%)', working.cropLeft, (v) => {
          working.cropLeft = this.clamp(v, 0, 100);
        }, !supported));
        pane.appendChild(this.numberField('Top (%)', working.cropTop, (v) => {
          working.cropTop = this.clamp(v, 0, 100);
        }, !supported));
        pane.appendChild(this.numberField('Right (%)', working.cropRight, (v) => {
          working.cropRight = this.clamp(v, 0, 100);
        }, !supported));
        pane.appendChild(this.numberField('Bottom (%)', working.cropBottom, (v) => {
          working.cropBottom = this.clamp(v, 0, 100);
        }, !supported));
      }

      if (selected.id === 'shadow') {
        const row = document.createElement('label');
        row.className = 'image-settings-dialog__field image-settings-dialog__checkbox-row';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.checked = working.shadow;
        cb.disabled = !supported;
        cb.addEventListener('change', () => {
          working.shadow = cb.checked;
        });
        const label = document.createElement('span');
        label.className = 'image-settings-dialog__label';
        label.textContent = 'Enable shadow';
        row.appendChild(cb);
        row.appendChild(label);
        pane.appendChild(row);
      }

      if (selected.id === 'transparency') {
        const row = document.createElement('label');
        row.className = 'image-settings-dialog__field';
        const label = document.createElement('span');
        label.className = 'image-settings-dialog__label';
        label.textContent = 'Transparency (%)';
        const input = document.createElement('input');
        input.type = 'range';
        input.min = '0';
        input.max = '100';
        input.value = String(working.transparency);
        input.disabled = !supported;

        const value = document.createElement('span');
        value.className = 'image-settings-dialog__value';
        value.textContent = `${working.transparency}%`;

        input.addEventListener('input', () => {
          const next = this.clamp(parseInt(input.value, 10) || 0, 0, 100);
          working.transparency = next;
          value.textContent = `${next}%`;
        });

        row.appendChild(label);
        row.appendChild(input);
        row.appendChild(value);
        pane.appendChild(row);
      }

      body.appendChild(pane);
    };

    let activeTab = panes[0].id;
    for (const pane of panes) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'image-settings-dialog__tab';
      button.textContent = pane.label;
      if (pane.id === activeTab) button.classList.add('is-active');
      button.addEventListener('click', () => {
        activeTab = pane.id;
        tabRow.querySelectorAll('.image-settings-dialog__tab').forEach((tab) => {
          tab.classList.toggle('is-active', tab === button);
        });
        renderTab(activeTab);
      });
      tabRow.appendChild(button);
    }

    const close = (): void => {
      overlay.remove();
    };

    cancelBtn.addEventListener('click', close);
    applyBtn.addEventListener('click', () => {
      options.onApply({ ...working });
      close();
    });
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) close();
    });

    dialog.appendChild(title);
    dialog.appendChild(tabRow);
    dialog.appendChild(body);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);
    document.body.appendChild(overlay);

    renderTab(activeTab);
  }

  private numberField(labelText: string, initial: number, onChange: (value: number) => void, disabled: boolean): HTMLElement {
    const row = document.createElement('label');
    row.className = 'image-settings-dialog__field';

    const label = document.createElement('span');
    label.className = 'image-settings-dialog__label';
    label.textContent = labelText;

    const input = document.createElement('input');
    input.type = 'number';
    input.className = 'image-settings-dialog__input';
    input.value = String(initial);
    input.disabled = disabled;
    input.addEventListener('input', () => {
      onChange(parseFloat(input.value) || 0);
    });

    row.appendChild(label);
    row.appendChild(input);
    return row;
  }

  private clamp(value: number, min: number, max: number): number {
    return Math.min(max, Math.max(min, value));
  }
}
