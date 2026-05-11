/**
 * CastOverlay — sender-side floating bar displayed while a cast session is active.
 *
 * Shows:
 *  - "Casting to <device>" label
 *  - Previous / Next navigation buttons
 *  - Current position indicator (e.g. "Slide 2 / 12")
 *  - Stop-casting button
 *
 * Mount by appending `overlay.element` to any container element.
 */
export class CastOverlay {
  readonly element: HTMLElement;

  private readonly deviceLabel: HTMLElement;
  private readonly currentLabel: HTMLElement;
  private readonly prevBtn: HTMLButtonElement;
  private readonly nextBtn: HTMLButtonElement;
  private readonly disconnectBtn: HTMLButtonElement;

  constructor(private readonly opts: {
    onPrev: () => void;
    onNext: () => void;
    onDisconnect: () => void;
  }) {
    this.element = document.createElement('div');
    this.element.className = 'cast-overlay hidden';
    this.element.setAttribute('aria-live', 'polite');
    this.element.setAttribute('role', 'toolbar');
    this.element.setAttribute('aria-label', 'Cast controls');

    this.deviceLabel = document.createElement('span');
    this.deviceLabel.className = 'cast-overlay__device';

    this.prevBtn = this.createNavBtn('Previous', '←', () => opts.onPrev());
    this.nextBtn = this.createNavBtn('Next', '→', () => opts.onNext());

    this.currentLabel = document.createElement('span');
    this.currentLabel.className = 'cast-overlay__current';

    this.disconnectBtn = document.createElement('button');
    this.disconnectBtn.type = 'button';
    this.disconnectBtn.className = 'cast-overlay__disconnect btn-icon';
    this.disconnectBtn.title = 'Stop casting';
    this.disconnectBtn.setAttribute('aria-label', 'Stop casting');
    this.disconnectBtn.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="16" height="16"
        fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
    </svg>`;
    this.disconnectBtn.addEventListener('click', () => opts.onDisconnect());

    // Cast icon
    const castIcon = document.createElement('span');
    castIcon.className = 'cast-overlay__icon';
    castIcon.setAttribute('aria-hidden', 'true');
    castIcon.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="16" height="16"
        fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      <path d="M2 8.5A12.5 12.5 0 0 1 14.5 21"/><path d="M2 13.5A7.5 7.5 0 0 1 9.5 21"/>
      <circle cx="2" cy="20" r="1" fill="currentColor" stroke="none"/>
      <rect x="10" y="3" width="12" height="9" rx="1"/>
    </svg>`;

    const controls = document.createElement('div');
    controls.className = 'cast-overlay__controls';
    controls.appendChild(castIcon);
    controls.appendChild(this.deviceLabel);
    controls.appendChild(this.prevBtn);
    controls.appendChild(this.currentLabel);
    controls.appendChild(this.nextBtn);
    controls.appendChild(this.disconnectBtn);

    this.element.appendChild(controls);
  }

  /**
   * Shows the overlay and sets the initial casting state.
   */
  show(deviceName: string, current: number, total: number, label: string): void {
    this.deviceLabel.textContent = `Casting to ${deviceName}`;
    this.updatePosition(current, total, label);
    this.element.classList.remove('hidden');
  }

  /**
   * Updates the position counter and enables/disables nav buttons accordingly.
   */
  updatePosition(current: number, total: number, label: string): void {
    this.currentLabel.textContent = `${label} ${current} / ${total}`;
    this.prevBtn.disabled = current <= 1;
    this.nextBtn.disabled = current >= total;
  }

  /** Hides the overlay without removing it from the DOM. */
  hide(): void {
    this.element.classList.add('hidden');
  }

  /** Removes the overlay from the DOM permanently. */
  dispose(): void {
    this.element.remove();
  }

  // ── Private ─────────────────────────────────────────────────────────────────

  private createNavBtn(label: string, symbol: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'cast-overlay__nav btn-icon';
    btn.title = label;
    btn.setAttribute('aria-label', label);
    btn.textContent = symbol;
    btn.addEventListener('click', onClick);
    return btn;
  }
}
