// StyleEditorDialog.ts — Modal dialog for viewing, editing, and creating named paragraph styles.

import type { INamedStyle } from '../interfaces/INamedStyle';

export interface StyleEditorCallbacks {
  /** Called when the user saves changes to an existing style. */
  onUpdateStyle: (styleId: string, name: string) => void;
  /** Called when the user creates a new style. */
  onCreateStyle: (id: string, name: string, basedOn?: string) => void;
}

/**
 * Modal dialog listing all named paragraph styles from the document.
 * Allows renaming existing styles and creating new ones.
 */
export class StyleEditorDialog {
  open(styles: INamedStyle[], callbacks: StyleEditorCallbacks): void {
    const overlay = document.createElement('div');
    overlay.className = 'style-editor-overlay';

    const modal = document.createElement('div');
    modal.className = 'style-editor-modal';
    modal.setAttribute('role', 'dialog');
    modal.setAttribute('aria-modal', 'true');
    modal.setAttribute('aria-label', 'Style Editor');

    modal.appendChild(this.buildHeader());

    const body = document.createElement('div');
    body.className = 'style-editor-body';

    const listPanel = this.buildStyleList(styles);
    const editPanel = this.buildEditPanel(styles, callbacks, overlay);

    body.appendChild(listPanel);
    body.appendChild(editPanel);
    modal.appendChild(body);

    const footer = this.buildFooter(styles, callbacks, editPanel, overlay);
    modal.appendChild(footer);

    overlay.appendChild(modal);
    document.body.appendChild(overlay);

    const close = (): void => overlay.remove();

    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) close();
    });
    window.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') close();
    }, { once: true });

    // Select first style
    const firstItem = listPanel.querySelector<HTMLElement>('.style-editor-list__item');
    if (firstItem) firstItem.click();
  }

  private buildHeader(): HTMLElement {
    const header = document.createElement('div');
    header.className = 'style-editor-header';

    const title = document.createElement('h3');
    title.className = 'style-editor-header__title';
    title.textContent = 'Style Editor';

    header.appendChild(title);
    return header;
  }

  private buildStyleList(styles: INamedStyle[]): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'style-editor-list';

    const label = document.createElement('div');
    label.className = 'style-editor-list__label';
    label.textContent = 'Named styles';
    panel.appendChild(label);

    const list = document.createElement('ul');
    list.className = 'style-editor-list__items';
    list.setAttribute('data-testid', 'style-editor-list');

    for (const style of styles) {
      const item = document.createElement('li');
      item.className = 'style-editor-list__item';
      item.dataset.styleId = style.id;
      item.textContent = style.name;
      item.setAttribute('role', 'button');
      item.setAttribute('tabindex', '0');
      list.appendChild(item);
    }

    panel.appendChild(list);
    return panel;
  }

  private buildEditPanel(
    styles: INamedStyle[],
    callbacks: StyleEditorCallbacks,
    overlay: HTMLElement,
  ): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'style-editor-edit';
    panel.setAttribute('data-testid', 'style-editor-edit');

    const modeLabel = document.createElement('div');
    modeLabel.className = 'style-editor-edit__mode';
    modeLabel.setAttribute('data-testid', 'style-editor-mode-label');
    modeLabel.textContent = 'Update style';

    // Name field
    const nameGroup = document.createElement('div');
    nameGroup.className = 'style-editor-edit__group';

    const nameLabel = document.createElement('label');
    nameLabel.className = 'style-editor-edit__label';
    nameLabel.textContent = 'Style name';
    nameLabel.htmlFor = 'style-editor-name';

    const nameInput = document.createElement('input');
    nameInput.type = 'text';
    nameInput.id = 'style-editor-name';
    nameInput.className = 'style-editor-edit__input';
    nameInput.setAttribute('data-testid', 'style-editor-name-input');

    nameGroup.appendChild(nameLabel);
    nameGroup.appendChild(nameInput);

    // Based-on field
    const basedOnGroup = document.createElement('div');
    basedOnGroup.className = 'style-editor-edit__group';

    const basedOnLabel = document.createElement('label');
    basedOnLabel.className = 'style-editor-edit__label';
    basedOnLabel.textContent = 'Based on';
    basedOnLabel.htmlFor = 'style-editor-basedon';

    const basedOnSelect = document.createElement('select');
    basedOnSelect.id = 'style-editor-basedon';
    basedOnSelect.className = 'style-editor-edit__select';
    basedOnSelect.setAttribute('data-testid', 'style-editor-basedon-select');

    const noneOpt = document.createElement('option');
    noneOpt.value = '';
    noneOpt.textContent = '(none)';
    basedOnSelect.appendChild(noneOpt);

    for (const style of styles) {
      const opt = document.createElement('option');
      opt.value = style.id;
      opt.textContent = style.name;
      basedOnSelect.appendChild(opt);
    }

    basedOnGroup.appendChild(basedOnLabel);
    basedOnGroup.appendChild(basedOnSelect);

    // Save button
    const saveBtn = document.createElement('button');
    saveBtn.type = 'button';
    saveBtn.className = 'btn btn--primary';
    saveBtn.textContent = 'Update Style';
    saveBtn.setAttribute('data-testid', 'style-editor-save-btn');
    saveBtn.disabled = true;

    panel.appendChild(modeLabel);
    panel.appendChild(nameGroup);
    panel.appendChild(basedOnGroup);
    panel.appendChild(saveBtn);

    // Wire list selection → populate edit panel
    const listItems = () =>
      document.querySelectorAll<HTMLElement>('.style-editor-list__item');

    const activate = (item: HTMLElement): void => {
      listItems().forEach((el) => el.classList.remove('style-editor-list__item--active'));
      item.classList.add('style-editor-list__item--active');
      const styleId = item.dataset.styleId ?? '';
      const style = styles.find((s) => s.id === styleId);
      if (!style) return;

      nameInput.value = style.name;
      basedOnSelect.value = style.basedOn ?? '';
      panel.dataset.activeStyleId = styleId;
      panel.dataset.mode = 'edit';
      modeLabel.textContent = 'Update style';
      saveBtn.textContent = 'Update Style';
      saveBtn.disabled = false;
    };

    // Hook list items after they're in the DOM — use delegated events on overlay
    overlay.addEventListener('click', (e) => {
      const item = (e.target as HTMLElement).closest<HTMLElement>('.style-editor-list__item');
      if (item) activate(item);
    });
    overlay.addEventListener('keydown', (e) => {
      const item = (e.target as HTMLElement).closest<HTMLElement>('.style-editor-list__item');
      if (item && (e.key === 'Enter' || e.key === ' ')) {
        e.preventDefault();
        activate(item);
      }
    });

    saveBtn.addEventListener('click', () => {
      const mode = panel.dataset.mode;
      const newName = nameInput.value.trim();
      if (!newName) return;

      if (mode === 'edit') {
        const styleId = panel.dataset.activeStyleId ?? '';
        if (!styleId) return;
        callbacks.onUpdateStyle(styleId, newName);
        // Update list item text
        const item = document.querySelector<HTMLElement>(
          `.style-editor-list__item[data-style-id="${styleId}"]`,
        );
        if (item) item.textContent = newName;
      } else if (mode === 'create') {
        const id = this.slugify(newName);
        const basedOn = basedOnSelect.value || undefined;
        callbacks.onCreateStyle(id, newName, basedOn);
        // Add new item to list
        const list = document.querySelector<HTMLElement>('.style-editor-list__items');
        if (list) {
          const item = document.createElement('li');
          item.className = 'style-editor-list__item';
          item.dataset.styleId = id;
          item.textContent = newName;
          item.setAttribute('role', 'button');
          item.setAttribute('tabindex', '0');
          list.appendChild(item);
        }
        panel.dataset.mode = 'edit';
        panel.dataset.activeStyleId = id;
        modeLabel.textContent = 'Update style';
        saveBtn.textContent = 'Update Style';
      }
    });

    return panel;
  }

  private buildFooter(
    styles: INamedStyle[],
    callbacks: StyleEditorCallbacks,
    editPanel: HTMLElement,
    overlay: HTMLElement,
  ): HTMLElement {
    const footer = document.createElement('div');
    footer.className = 'style-editor-footer';

    const newBtn = document.createElement('button');
    newBtn.type = 'button';
    newBtn.className = 'btn btn--ghost';
    newBtn.textContent = 'New style';
    newBtn.setAttribute('data-testid', 'style-editor-new-btn');

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'btn btn--ghost';
    closeBtn.textContent = 'Close';
    closeBtn.setAttribute('data-testid', 'style-editor-close-btn');

    footer.appendChild(newBtn);
    footer.appendChild(closeBtn);

    const nameInput = editPanel.querySelector<HTMLInputElement>('#style-editor-name')!;
    const basedOnSelect = editPanel.querySelector<HTMLSelectElement>('#style-editor-basedon')!;
    const saveBtn = editPanel.querySelector<HTMLButtonElement>('[data-testid="style-editor-save-btn"]')!;

    newBtn.addEventListener('click', () => {
      // Deselect list items
      document.querySelectorAll('.style-editor-list__item').forEach((el) =>
        el.classList.remove('style-editor-list__item--active'),
      );
      nameInput.value = '';
      basedOnSelect.value = '';
      editPanel.dataset.mode = 'create';
      delete editPanel.dataset.activeStyleId;
      const modeLabel = editPanel.querySelector<HTMLElement>('[data-testid="style-editor-mode-label"]');
      if (modeLabel) {
        modeLabel.textContent = 'Create new style';
      }
      saveBtn.textContent = 'Create Style';
      saveBtn.disabled = false;
      nameInput.focus();
    });

    closeBtn.addEventListener('click', () => overlay.remove());

    return footer;
  }

  private slugify(name: string): string {
    return name
      .toLowerCase()
      .replace(/\s+/g, '')
      .replace(/[^a-z0-9]/g, '');
  }
}
