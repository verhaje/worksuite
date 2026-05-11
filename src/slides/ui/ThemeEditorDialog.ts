import type { ThemeColors, ThemeFonts } from '../types';
import { TOOLBAR_FONT_OPTIONS } from '@/shared/fonts';

export interface ThemeData {
  colors: ThemeColors;
  fonts: ThemeFonts;
}

export interface ThemeEditorCallbacks {
  onApply(theme: ThemeData): void;
  onClose(): void;
}

/**
 * ThemeEditorDialog — Dialog for editing presentation theme (colors and fonts)
 */
export class ThemeEditorDialog {
  private overlay: HTMLElement | null = null;
  private callbacks: ThemeEditorCallbacks | null = null;
  private currentTheme: ThemeData | null = null;

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'theme-editor-overlay';
    overlay.hidden = true;

    const dialog = document.createElement('div');
    dialog.className = 'theme-editor-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-labelledby', 'theme-editor-title');

    const header = document.createElement('div');
    header.className = 'theme-editor-dialog__header';

    const title = document.createElement('h2');
    title.id = 'theme-editor-title';
    title.className = 'theme-editor-dialog__title';
    title.textContent = 'Edit Theme';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'theme-editor-dialog__close';
    closeBtn.setAttribute('aria-label', 'Close theme editor');
    closeBtn.textContent = '✕';
    closeBtn.addEventListener('click', () => this.close());

    header.appendChild(title);
    header.appendChild(closeBtn);

    const content = document.createElement('div');
    content.className = 'theme-editor-dialog__content';

    // Color scheme section
    const colorsSection = document.createElement('div');
    colorsSection.className = 'theme-editor-section';
    
    const colorsTitle = document.createElement('h3');
    colorsTitle.className = 'theme-editor-section__title';
    colorsTitle.textContent = 'Color Scheme';
    colorsSection.appendChild(colorsTitle);

    const colorGrid = document.createElement('div');
    colorGrid.className = 'theme-editor-color-grid';
    colorGrid.setAttribute('data-section', 'colors');

    const colorLabels: Record<string, string> = {
      dk1: 'Text/Dark 1',
      lt1: 'Background/Light 1',
      dk2: 'Text/Dark 2',
      lt2: 'Background/Light 2',
      accent1: 'Accent 1',
      accent2: 'Accent 2',
      accent3: 'Accent 3',
      accent4: 'Accent 4',
      accent5: 'Accent 5',
      accent6: 'Accent 6',
      hlink: 'Hyperlink',
      folHlink: 'Followed Hyperlink',
    };

    for (const [key, label] of Object.entries(colorLabels)) {
      const item = document.createElement('div');
      item.className = 'theme-editor-color-item';

      const itemLabel = document.createElement('label');
      itemLabel.className = 'theme-editor-color-item__label';
      itemLabel.textContent = label;
      itemLabel.htmlFor = `theme-color-${key}`;

      const inputWrapper = document.createElement('div');
      inputWrapper.className = 'theme-editor-color-item__input-wrapper';

      const input = document.createElement('input');
      input.type = 'color';
      input.id = `theme-color-${key}`;
      input.className = 'theme-editor-color-item__input';
      input.dataset.colorKey = key;

      const textInput = document.createElement('input');
      textInput.type = 'text';
      textInput.className = 'theme-editor-color-item__text';
      textInput.placeholder = '#000000';
      textInput.maxLength = 7;
      textInput.dataset.colorKey = key;

      input.addEventListener('input', (e) => {
        const target = e.target as HTMLInputElement;
        textInput.value = target.value.toUpperCase();
      });

      textInput.addEventListener('input', (e) => {
        const target = e.target as HTMLInputElement;
        const value = target.value.trim();
        if (/^#[0-9A-Fa-f]{6}$/.test(value)) {
          input.value = value;
        }
      });

      inputWrapper.appendChild(input);
      inputWrapper.appendChild(textInput);

      item.appendChild(itemLabel);
      item.appendChild(inputWrapper);
      colorGrid.appendChild(item);
    }

    colorsSection.appendChild(colorGrid);

    // Font scheme section
    const fontsSection = document.createElement('div');
    fontsSection.className = 'theme-editor-section';

    const fontsTitle = document.createElement('h3');
    fontsTitle.className = 'theme-editor-section__title';
    fontsTitle.textContent = 'Font Scheme';
    fontsSection.appendChild(fontsTitle);

    const fontGrid = document.createElement('div');
    fontGrid.className = 'theme-editor-font-grid';
    fontGrid.setAttribute('data-section', 'fonts');

    // Major font (headings)
    const majorFontItem = document.createElement('div');
    majorFontItem.className = 'theme-editor-font-item';

    const majorLabel = document.createElement('label');
    majorLabel.className = 'theme-editor-font-item__label';
    majorLabel.textContent = 'Heading Font';
    majorLabel.htmlFor = 'theme-font-major';

    const majorSelect = document.createElement('select');
    majorSelect.id = 'theme-font-major';
    majorSelect.className = 'theme-editor-font-item__select';
    majorSelect.dataset.fontType = 'major';

    for (const font of TOOLBAR_FONT_OPTIONS) {
      const option = document.createElement('option');
      option.value = font.value;
      option.textContent = font.label;
      option.style.fontFamily = font.value;
      majorSelect.appendChild(option);
    }

    majorFontItem.appendChild(majorLabel);
    majorFontItem.appendChild(majorSelect);

    // Minor font (body)
    const minorFontItem = document.createElement('div');
    minorFontItem.className = 'theme-editor-font-item';

    const minorLabel = document.createElement('label');
    minorLabel.className = 'theme-editor-font-item__label';
    minorLabel.textContent = 'Body Font';
    minorLabel.htmlFor = 'theme-font-minor';

    const minorSelect = document.createElement('select');
    minorSelect.id = 'theme-font-minor';
    minorSelect.className = 'theme-editor-font-item__select';
    minorSelect.dataset.fontType = 'minor';

    for (const font of TOOLBAR_FONT_OPTIONS) {
      const option = document.createElement('option');
      option.value = font.value;
      option.textContent = font.label;
      option.style.fontFamily = font.value;
      minorSelect.appendChild(option);
    }

    minorFontItem.appendChild(minorLabel);
    minorFontItem.appendChild(minorSelect);

    fontGrid.appendChild(majorFontItem);
    fontGrid.appendChild(minorFontItem);
    fontsSection.appendChild(fontGrid);

    content.appendChild(colorsSection);
    content.appendChild(fontsSection);

    // Footer with action buttons
    const footer = document.createElement('div');
    footer.className = 'theme-editor-dialog__footer';

    const applyBtn = document.createElement('button');
    applyBtn.type = 'button';
    applyBtn.className = 'theme-editor-dialog__btn theme-editor-dialog__btn--primary';
    applyBtn.textContent = 'Apply to Presentation';
    applyBtn.addEventListener('click', () => this.apply());

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'theme-editor-dialog__btn';
    cancelBtn.textContent = 'Cancel';
    cancelBtn.addEventListener('click', () => this.close());

    const resetBtn = document.createElement('button');
    resetBtn.type = 'button';
    resetBtn.className = 'theme-editor-dialog__btn theme-editor-dialog__btn--secondary';
    resetBtn.textContent = 'Reset to Default';
    resetBtn.addEventListener('click', () => this.resetToDefault());

    footer.appendChild(resetBtn);
    footer.appendChild(cancelBtn);
    footer.appendChild(applyBtn);

    dialog.appendChild(header);
    dialog.appendChild(content);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);
    container.appendChild(overlay);

    this.overlay = overlay;

    // Close on overlay click
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) this.close();
    });
  }

  open(theme: ThemeData, callbacks: ThemeEditorCallbacks): void {
    if (!this.overlay) return;

    this.currentTheme = structuredClone(theme);
    this.callbacks = callbacks;

    this.populateForm(theme);
    this.overlay.hidden = false;
  }

  close(): void {
    if (!this.overlay) return;
    this.overlay.hidden = true;
    this.callbacks?.onClose();
  }

  dispose(): void {
    this.overlay?.remove();
    this.overlay = null;
    this.callbacks = null;
    this.currentTheme = null;
  }

  private populateForm(theme: ThemeData): void {
    if (!this.overlay) return;

    // Populate color inputs
    const colorInputs = this.overlay.querySelectorAll<HTMLInputElement>('.theme-editor-color-item__input');
    const colorTextInputs = this.overlay.querySelectorAll<HTMLInputElement>('.theme-editor-color-item__text');

    colorInputs.forEach((input) => {
      const key = input.dataset.colorKey;
      if (key && theme.colors[key]) {
        input.value = theme.colors[key];
      }
    });

    colorTextInputs.forEach((input) => {
      const key = input.dataset.colorKey;
      if (key && theme.colors[key]) {
        input.value = theme.colors[key];
      }
    });

    // Populate font selects
    const majorFontSelect = this.overlay.querySelector<HTMLSelectElement>('#theme-font-major');
    const minorFontSelect = this.overlay.querySelector<HTMLSelectElement>('#theme-font-minor');

    if (majorFontSelect) majorFontSelect.value = theme.fonts.majorFont;
    if (minorFontSelect) minorFontSelect.value = theme.fonts.minorFont;
  }

  private apply(): void {
    if (!this.overlay || !this.callbacks) return;

    const theme: ThemeData = {
      colors: {},
      fonts: {
        majorFont: 'Calibri Light',
        minorFont: 'Calibri',
      },
    };

    // Collect color values
    const colorInputs = this.overlay.querySelectorAll<HTMLInputElement>('.theme-editor-color-item__input');
    colorInputs.forEach((input) => {
      const key = input.dataset.colorKey;
      if (key) {
        theme.colors[key] = input.value.toUpperCase();
      }
    });

    // Collect font values
    const majorFontSelect = this.overlay.querySelector<HTMLSelectElement>('#theme-font-major');
    const minorFontSelect = this.overlay.querySelector<HTMLSelectElement>('#theme-font-minor');

    if (majorFontSelect) theme.fonts.majorFont = majorFontSelect.value;
    if (minorFontSelect) theme.fonts.minorFont = minorFontSelect.value;

    this.callbacks.onApply(theme);
    this.close();
  }

  private resetToDefault(): void {
    const defaultTheme: ThemeData = {
      colors: {
        dk1: '#000000',
        lt1: '#FFFFFF',
        dk2: '#1F497D',
        lt2: '#EEECE1',
        accent1: '#5B9BD5',
        accent2: '#ED7D31',
        accent3: '#A5A5A5',
        accent4: '#FFC000',
        accent5: '#4472C4',
        accent6: '#70AD47',
        hlink: '#0563C1',
        folHlink: '#954F72',
      },
      fonts: {
        majorFont: 'Calibri Light',
        minorFont: 'Calibri',
      },
    };

    this.populateForm(defaultTheme);
  }
}
