import { BaseDialog } from './BaseDialog';

export interface WindowsMlTextDialogOptions {
  title: string;
  sourceText: string;
  sourceReadOnly?: boolean;
  generateLabel: string;
  loadingLabel: string;
  onGenerate: (sourceText: string) => Promise<string>;
  applyLabel?: string;
  onApply?: (text: string) => void;
}

/** Modal dialog used for Windows ML summary/rewrite actions. */
export class WindowsMlTextDialog extends BaseDialog {
  private readonly options: WindowsMlTextDialogOptions;
  private sourceArea: HTMLTextAreaElement | null = null;
  private resultArea: HTMLTextAreaElement | null = null;
  private statusEl: HTMLElement | null = null;
  private generateButton: HTMLButtonElement | null = null;
  private applyButton: HTMLButtonElement | null = null;
  private generatedText = '';

  private constructor(options: WindowsMlTextDialogOptions) {
    super(options.title);
    this.options = options;
    this.overlay.classList.add('windows-ml-dialog-overlay');
    this.container.classList.add('windows-ml-dialog');
  }

  static open(options: WindowsMlTextDialogOptions): void {
    const dialog = new WindowsMlTextDialog(options);
    dialog.open();
  }

  protected buildContent(container: HTMLElement): void {
    container.innerHTML = '';

    const title = document.createElement('h2');
    title.className = 'windows-ml-dialog__title';
    title.textContent = this.options.title;

    const sourceLabel = document.createElement('p');
    sourceLabel.className = 'windows-ml-dialog__label';
    sourceLabel.textContent = 'Selected text';

    this.sourceArea = document.createElement('textarea');
    this.sourceArea.className = 'windows-ml-dialog__source';
    this.sourceArea.readOnly = this.options.sourceReadOnly ?? true;
    this.sourceArea.value = this.options.sourceText;

    const resultLabel = document.createElement('p');
    resultLabel.className = 'windows-ml-dialog__label';
    resultLabel.textContent = this.options.generateLabel;

    this.resultArea = document.createElement('textarea');
    this.resultArea.className = 'windows-ml-dialog__result';
    this.resultArea.readOnly = true;

    this.statusEl = document.createElement('p');
    this.statusEl.className = 'windows-ml-dialog__status';
    this.statusEl.textContent = this.options.loadingLabel;

    const actions = document.createElement('div');
    actions.className = 'windows-ml-dialog__actions';

    this.generateButton = document.createElement('button');
    this.generateButton.type = 'button';
    this.generateButton.className = 'btn btn-primary';
    this.generateButton.textContent = 'Generate';
    this.generateButton.addEventListener('click', () => {
      void this.generateText();
    });
    actions.appendChild(this.generateButton);

    if (this.options.onApply) {
      this.applyButton = document.createElement('button');
      this.applyButton.type = 'button';
      this.applyButton.className = 'btn btn-primary';
      this.applyButton.textContent = this.options.applyLabel ?? 'Apply';
      this.applyButton.disabled = true;
      this.applyButton.addEventListener('click', () => {
        if (!this.generatedText) return;
        this.options.onApply?.(this.generatedText);
        this.close();
      });
      actions.appendChild(this.applyButton);
    }

    const closeButton = document.createElement('button');
    closeButton.type = 'button';
    closeButton.className = 'btn';
    closeButton.textContent = 'Exit';
    closeButton.addEventListener('click', () => this.close());
    actions.appendChild(closeButton);

    container.append(title, sourceLabel, this.sourceArea, resultLabel, this.resultArea, this.statusEl, actions);
  }

  protected onOpen(): void {
    void this.generateText();
  }

  private async generateText(): Promise<void> {
    if (!this.statusEl || !this.resultArea || !this.sourceArea) return;

    this.statusEl.textContent = this.options.loadingLabel;
    this.resultArea.value = '';
    if (this.generateButton) this.generateButton.disabled = true;
    this.applyButton && (this.applyButton.disabled = true);

    try {
      const text = await this.options.onGenerate(this.sourceArea.value);
      this.generatedText = text.trim();
      this.resultArea.value = this.generatedText;
      this.statusEl.textContent = this.generatedText ? 'Done' : 'No result returned';
      if (this.applyButton) {
        this.applyButton.disabled = this.generatedText.length === 0;
      }
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Failed to generate text';
      this.generatedText = '';
      this.resultArea.value = '';
      this.statusEl.textContent = message;
      if (this.applyButton) {
        this.applyButton.disabled = true;
      }
    } finally {
      if (this.generateButton) this.generateButton.disabled = false;
    }
  }
}
