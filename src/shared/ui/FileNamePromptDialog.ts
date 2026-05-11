import { BaseDialog } from './BaseDialog';

export interface FileNamePromptDialogOptions {
  title?: string;
  message?: string;
  defaultValue: string;
  confirmText?: string;
}

/** Modal filename prompt used by web saves where native save dialogs are unavailable. */
export class FileNamePromptDialog extends BaseDialog {
  private readonly options: FileNamePromptDialogOptions;
  private inputEl: HTMLInputElement | null = null;
  private resolver: ((value: string | null) => void) | null = null;

  private constructor(options: FileNamePromptDialogOptions) {
    super(options.title ?? 'Save File');
    this.options = options;
    this.overlay.classList.add('file-name-dialog-overlay');
    this.container.classList.add('file-name-dialog');
  }

  static prompt(options: FileNamePromptDialogOptions): Promise<string | null> {
    const dialog = new FileNamePromptDialog(options);
    return dialog.openAndWait();
  }

  private openAndWait(): Promise<string | null> {
    return new Promise<string | null>((resolve) => {
      this.resolver = resolve;
      this.open();
    });
  }

  protected buildContent(container: HTMLElement): void {
    container.innerHTML = '';

    const heading = document.createElement('h3');
    heading.className = 'file-name-dialog__title';
    heading.textContent = this.options.title ?? 'Save File';

    const message = document.createElement('p');
    message.className = 'file-name-dialog__message';
    message.textContent = this.options.message ?? 'Enter a file name.';

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'file-name-dialog__input';
    input.value = this.options.defaultValue;
    input.setAttribute('aria-label', 'File name');
    this.inputEl = input;

    const actions = document.createElement('div');
    actions.className = 'file-name-dialog__actions';

    const cancelBtn = document.createElement('button');
    cancelBtn.type = 'button';
    cancelBtn.className = 'btn btn--ghost';
    cancelBtn.textContent = 'Cancel';
    cancelBtn.addEventListener('click', () => {
      this.finish(null);
      this.close();
    });

    const saveBtn = document.createElement('button');
    saveBtn.type = 'button';
    saveBtn.className = 'btn btn--primary';
    saveBtn.textContent = this.options.confirmText ?? 'Save';
    saveBtn.addEventListener('click', () => {
      const value = this.inputEl?.value.trim() ?? '';
      if (!value) {
        this.inputEl?.focus();
        return;
      }
      this.finish(value);
      this.close();
    });

    input.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') {
        event.preventDefault();
        saveBtn.click();
      }
    });

    actions.append(cancelBtn, saveBtn);
    container.append(heading, message, input, actions);
  }

  protected onOpen(): void {
    this.inputEl?.focus();
    this.inputEl?.select();
  }

  protected onClose(): void {
    // Resolve canceled dialogs (escape/backdrop close) exactly once.
    this.finish(null);
  }

  private finish(value: string | null): void {
    if (!this.resolver) {
      return;
    }
    const resolve = this.resolver;
    this.resolver = null;
    resolve(value);
  }
}
