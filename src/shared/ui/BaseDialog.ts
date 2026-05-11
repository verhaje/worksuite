/**
 * BaseDialog — shared modal foundation for all WorkSuite dialog boxes.
 *
 * Responsibilities:
 *  - Creates a fixed overlay backdrop (.dialog-overlay)
 *  - Creates the dialog container (.dialog) with correct ARIA attributes
 *  - Handles Escape-to-close and backdrop-click-to-close
 *  - On mobile (≤767 px) the dialog becomes fullscreen via CSS
 *
 * Subclasses implement `buildContent(container)` to populate the dialog body.
 * Override `onKeyDown(e)` to extend keyboard handling (super calls Escape→close).
 */
export abstract class BaseDialog {
  protected readonly overlay: HTMLElement;
  protected readonly container: HTMLElement;

  private readonly boundKeyHandler: (e: KeyboardEvent) => void;
  private _isOpen = false;

  constructor(ariaLabel: string) {
    this.overlay = document.createElement('div');
    this.overlay.className = 'dialog-overlay';

    this.container = document.createElement('div');
    this.container.className = 'dialog';
    this.container.setAttribute('role', 'dialog');
    this.container.setAttribute('aria-modal', 'true');
    this.container.setAttribute('aria-label', ariaLabel);

    this.overlay.appendChild(this.container);

    // Backdrop click (outside the container) closes the dialog
    this.overlay.addEventListener('click', (e) => {
      if (e.target === this.overlay) this.close();
    });

    this.boundKeyHandler = (e: KeyboardEvent) => this.onKeyDown(e);
  }

  get isOpen(): boolean {
    return this._isOpen;
  }

  open(): void {
    if (this._isOpen) return;
    this._isOpen = true;
    this.buildContent(this.container);
    document.body.appendChild(this.overlay);
    document.addEventListener('keydown', this.boundKeyHandler);
    this.onOpen();
  }

  close(): void {
    if (!this._isOpen) return;
    this._isOpen = false;
    document.removeEventListener('keydown', this.boundKeyHandler);
    this.overlay.remove();
    this.onClose();
  }

  /** Subclasses populate the dialog container here. Called once per `open()`. */
  protected abstract buildContent(container: HTMLElement): void;

  /** Override to extend keyboard handling. Default: Escape closes the dialog. */
  protected onKeyDown(e: KeyboardEvent): void {
    if (e.key === 'Escape') this.close();
  }

  /** Called after the dialog is appended to the DOM. */
  protected onOpen(): void {}

  /** Called after the dialog is removed from the DOM. */
  protected onClose(): void {}
}
