import { BaseDialog } from '@/shared/ui/BaseDialog';

export interface HyperlinkDialogOptions {
  initialHref: string;
  initialText: string;
  canDelete: boolean;
  onAdd: (href: string, text: string) => void;
  onUpdate: (href: string, text: string) => void;
  onDelete: () => void;
}

export class HyperlinkDialog extends BaseDialog {
  private readonly options: HyperlinkDialogOptions;

  private constructor(options: HyperlinkDialogOptions) {
    super('Insert link');
    this.options = options;
    this.container.classList.add('word-hyperlink-dialog');
  }

  static open(options: HyperlinkDialogOptions): void {
    const dialog = new HyperlinkDialog(options);
    dialog.open();
  }

  protected buildContent(container: HTMLElement): void {
    container.innerHTML = '';

    const title = document.createElement('h2');
    title.className = 'word-hyperlink-dialog__title';
    title.textContent = 'Insert Link';

    const hrefRow = document.createElement('label');
    hrefRow.className = 'word-hyperlink-dialog__field';
    const hrefLabel = document.createElement('span');
    hrefLabel.className = 'word-hyperlink-dialog__label';
    hrefLabel.textContent = 'URL';
    const hrefInput = document.createElement('input');
    hrefInput.type = 'url';
    hrefInput.className = 'word-hyperlink-dialog__input';
    hrefInput.placeholder = 'https://';
    hrefInput.value = this.options.initialHref;
    hrefRow.append(hrefLabel, hrefInput);

    const textRow = document.createElement('label');
    textRow.className = 'word-hyperlink-dialog__field';
    const textLabel = document.createElement('span');
    textLabel.className = 'word-hyperlink-dialog__label';
    textLabel.textContent = 'Display text';
    const textInput = document.createElement('input');
    textInput.type = 'text';
    textInput.className = 'word-hyperlink-dialog__input';
    textInput.value = this.options.initialText;
    textRow.append(textLabel, textInput);

    const footer = document.createElement('div');
    footer.className = 'word-hyperlink-dialog__actions';

    const cancelButton = document.createElement('button');
    cancelButton.type = 'button';
    cancelButton.className = 'btn';
    cancelButton.textContent = 'Cancel';
    cancelButton.addEventListener('click', () => this.close());

    const deleteButton = document.createElement('button');
    deleteButton.type = 'button';
    deleteButton.className = 'btn';
    deleteButton.textContent = 'Delete';
    deleteButton.disabled = !this.options.canDelete;
    deleteButton.addEventListener('click', () => {
      this.options.onDelete();
      this.close();
    });

    const saveButton = document.createElement('button');
    saveButton.type = 'button';
    saveButton.className = 'btn btn-primary';
    saveButton.textContent = this.options.canDelete ? 'Update' : 'Add';
    saveButton.addEventListener('click', () => {
      const href = hrefInput.value.trim();
      const text = textInput.value;
      if (!href) return;
      if (this.options.canDelete) {
        this.options.onUpdate(href, text);
      } else {
        this.options.onAdd(href, text);
      }
      this.close();
    });

    footer.append(cancelButton, deleteButton, saveButton);
    container.append(title, hrefRow, textRow, footer);
  }
}
