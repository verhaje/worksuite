/**
 * HamburgerMenu — app-header dropdown menu for Edit, Save, and Open actions.
 *
 * Replaces the per-app toolbar primary-strip buttons (save / edit toggle / back)
 * with a single consistent control anchored to the app header.
 *
 * The menu is always hidden while the welcome screen is shown.
 * Once a viewer mounts it is configured via `configure()` and revealed.
 */

export interface HamburgerMenuConfig {
  hasEdit: boolean;
  hasSave: boolean;
  hasPrint?: boolean;
  hasPresent?: boolean;
  onEditToggle: () => void;
  onSave: () => void;
  onOpen: () => void;
  onPrint?: () => void;
  onPresent?: () => void;
}

export class HamburgerMenu {
  readonly element: HTMLElement;

  private readonly button: HTMLButtonElement;
  private readonly dropdown: HTMLElement;
  private readonly editItem: HTMLButtonElement;
  private readonly saveItem: HTMLButtonElement;
  private readonly printItem: HTMLButtonElement;

  private editMode = false;
  private hasSave = false;
  private config: HamburgerMenuConfig | null = null;
  private readonly presentItem: HTMLButtonElement;

  private readonly docClickHandler: (e: MouseEvent) => void;

  constructor() {
    // Wrapper keeps button + dropdown in the same stacking context
    this.element = document.createElement('div');
    this.element.className = 'hamburger-wrapper hidden';

    this.button = document.createElement('button');
    this.button.type = 'button';
    this.button.className = 'btn-icon hamburger-btn';
    this.button.setAttribute('aria-label', 'Menu');
    this.button.setAttribute('aria-haspopup', 'true');
    this.button.setAttribute('aria-expanded', 'false');
    this.button.innerHTML = `
      <svg width="20" height="20" viewBox="0 0 24 24" fill="none"
           stroke="currentColor" stroke-width="2.5"
           stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <line x1="3" y1="6"  x2="21" y2="6"/>
        <line x1="3" y1="12" x2="21" y2="12"/>
        <line x1="3" y1="18" x2="21" y2="18"/>
      </svg>`;

    this.dropdown = document.createElement('div');
    this.dropdown.className = 'hamburger-dropdown';
    this.dropdown.setAttribute('role', 'menu');
    this.dropdown.hidden = true;

    // ── Mobile header (fullscreen panel title + close button) ─────────────────
    const mobileHeader = document.createElement('div');
    mobileHeader.className = 'hamburger-mobile-header';

    const mobileTitle = document.createElement('span');
    mobileTitle.className = 'hamburger-mobile-title';
    mobileTitle.textContent = 'Menu';

    const mobileClose = document.createElement('button');
    mobileClose.type = 'button';
    mobileClose.className = 'btn-icon';
    mobileClose.setAttribute('aria-label', 'Close menu');
    mobileClose.innerHTML = `
      <svg width="18" height="18" viewBox="0 0 24 24" fill="none"
           stroke="currentColor" stroke-width="2.5"
           stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
        <line x1="18" y1="6" x2="6" y2="18"/>
        <line x1="6" y1="6" x2="18" y2="18"/>
      </svg>`;
    mobileClose.addEventListener('click', () => this.close());

    mobileHeader.appendChild(mobileTitle);
    mobileHeader.appendChild(mobileClose);
    this.dropdown.appendChild(mobileHeader);

    // ── Menu items ────────────────────────────────────────────────────────────

    this.editItem = this.createItem('Edit: Off', 'edit');
    this.saveItem = this.createItem('Save', 'save');
    this.saveItem.hidden = true;
    this.printItem = this.createItem('Print…', 'print');
    this.printItem.hidden = true;
    this.presentItem = this.createItem('Present', 'present');
    this.presentItem.hidden = true;

    const sep = document.createElement('div');
    sep.className = 'hamburger-separator';
    sep.setAttribute('role', 'separator');

    const openItem = this.createItem('Open…', 'open');

    this.dropdown.appendChild(this.editItem);
    this.dropdown.appendChild(this.saveItem);
    this.dropdown.appendChild(this.printItem);
    this.dropdown.appendChild(this.presentItem);
    this.dropdown.appendChild(sep);
    this.dropdown.appendChild(openItem);

    this.element.appendChild(this.button);
    this.element.appendChild(this.dropdown);

    // ── Event wiring ──────────────────────────────────────────────────────────

    this.button.addEventListener('click', (e) => {
      e.stopPropagation();
      this.toggleOpen();
    });

    this.editItem.addEventListener('click', () => {
      this.config?.onEditToggle();
      this.close();
    });

    this.saveItem.addEventListener('click', () => {
      this.config?.onSave();
      this.close();
    });

    this.printItem.addEventListener('click', () => {
      this.config?.onPrint?.();
      this.close();
    });

    this.presentItem.addEventListener('click', () => {
      this.config?.onPresent?.();
      this.close();
    });

    openItem.addEventListener('click', () => {
      this.config?.onOpen();
      this.close();
    });

    this.docClickHandler = (e: MouseEvent) => {
      if (!this.element.contains(e.target as Node)) this.close();
    };
    document.addEventListener('click', this.docClickHandler, { capture: true });
  }

  // ── Public API ────────────────────────────────────────────────────────────

  /** Show and configure the menu for the active viewer. */
  configure(cfg: HamburgerMenuConfig): void {
    this.config = cfg;
    this.hasSave = cfg.hasSave;
    this.editItem.hidden = !cfg.hasEdit;
    this.printItem.hidden = !cfg.hasPrint;
    this.presentItem.hidden = !cfg.hasPresent;
    this.setEditMode(false);
    this.element.classList.remove('hidden');
  }

  /** Hide and reset the menu (called on navigate home). */
  clearConfig(): void {
    this.config = null;
    this.hasSave = false;
    this.editItem.hidden = true;
    this.saveItem.hidden = true;
    this.printItem.hidden = true;
    this.presentItem.hidden = true;
    this.setEditMode(false);
    this.close();
    this.element.classList.add('hidden');
  }

  /** Sync the edit indicator and save visibility from the viewer. */
  setEditMode(enabled: boolean): void {
    this.editMode = enabled;
    this.editItem.textContent = enabled ? 'Edit: On' : 'Edit: Off';
    this.editItem.classList.toggle('hamburger-item--active', enabled);
    this.saveItem.hidden = !(enabled && this.hasSave);
  }

  dispose(): void {
    document.removeEventListener('click', this.docClickHandler, { capture: true });
    this.element.remove();
  }

  // ── Private ───────────────────────────────────────────────────────────────

  private createItem(label: string, variant: string): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `hamburger-item hamburger-item--${variant}`;
    btn.setAttribute('role', 'menuitem');
    btn.textContent = label;
    return btn;
  }

  private toggleOpen(): void {
    this.dropdown.hidden ? this.open() : this.close();
  }

  private open(): void {
    this.dropdown.hidden = false;
    this.button.setAttribute('aria-expanded', 'true');
  }

  private close(): void {
    this.dropdown.hidden = true;
    this.button.setAttribute('aria-expanded', 'false');
  }
}
