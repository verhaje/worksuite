/**
 * Shows loading / error overlays.
 * On desktop (≥768px): fullscreen overlay.
 * On mobile (<768px): slide-in toast at bottom of screen.
 */
export class StatusOverlay {
  private overlay: HTMLElement;
  private textEl: HTMLElement;
  private toast: HTMLElement | null = null;
  private toastTimer: ReturnType<typeof setTimeout> | null = null;

  private static readonly MOBILE_BREAKPOINT = 768;

  constructor() {
    this.overlay = document.createElement('div');
    this.overlay.className = 'loading-overlay hidden';

    const spinner = document.createElement('div');
    spinner.className = 'loading-spinner';

    this.textEl = document.createElement('div');
    this.textEl.className = 'loading-text';

    this.overlay.appendChild(spinner);
    this.overlay.appendChild(this.textEl);
    document.body.appendChild(this.overlay);

    this.ensureToastStyles();
  }

  private get isMobile(): boolean {
    return window.innerWidth < StatusOverlay.MOBILE_BREAKPOINT;
  }

  show(message: string = 'Loading...'): void {
    if (this.isMobile) {
      this.showToast(message, 'info', false);
    } else {
      this.hideToast();
      this.textEl.textContent = message;
      this.overlay.classList.remove('hidden');
    }
  }

  showLoading(message: string = 'Loading...'): void {
    if (this.isMobile) {
      this.showToast(message, 'loading', false);
    } else {
      this.hideToast();
      this.textEl.textContent = message;
      this.overlay.classList.remove('hidden');
    }
  }

  showError(message: string): void {
    if (this.isMobile) {
      this.showToast(message, 'error', true);
    } else {
      this.hideToast();
      this.textEl.textContent = message;
      this.overlay.classList.remove('hidden');
    }
  }

  showSuccess(message: string): void {
    if (this.isMobile) {
      this.showToast(message, 'success', true);
    } else {
      this.hideToast();
      this.textEl.textContent = message;
      this.overlay.classList.remove('hidden');
    }
  }

  hide(): void {
    this.overlay.classList.add('hidden');
    this.hideToast();
  }

  destroy(): void {
    this.overlay.remove();
    this.hideToast();
  }

  private showToast(message: string, type: 'info' | 'loading' | 'error' | 'success', autoDismiss: boolean): void {
    this.hideToast();

    this.toast = document.createElement('div');
    this.toast.className = `status-toast status-toast--${type}`;
    this.toast.setAttribute('role', 'status');
    this.toast.setAttribute('aria-live', 'polite');

    if (type === 'loading') {
      const spinner = document.createElement('span');
      spinner.className = 'status-toast__spinner';
      this.toast.appendChild(spinner);
    } else if (type === 'error') {
      const icon = document.createElement('span');
      icon.textContent = '⚠';
      icon.className = 'status-toast__icon';
      this.toast.appendChild(icon);
    } else if (type === 'success') {
      const icon = document.createElement('span');
      icon.textContent = '✓';
      icon.className = 'status-toast__icon';
      this.toast.appendChild(icon);
    }

    const text = document.createElement('span');
    text.textContent = message;
    this.toast.appendChild(text);

    document.body.appendChild(this.toast);

    // Trigger enter animation
    requestAnimationFrame(() => {
      this.toast?.classList.add('status-toast--visible');
    });

    if (autoDismiss) {
      this.toastTimer = setTimeout(() => this.hideToast(), 4000);
    }
  }

  private hideToast(): void {
    if (this.toastTimer !== null) {
      clearTimeout(this.toastTimer);
      this.toastTimer = null;
    }
    if (this.toast) {
      this.toast.classList.remove('status-toast--visible');
      // Remove from DOM after transition
      const el = this.toast;
      this.toast = null;
      setTimeout(() => el.remove(), 300);
    }
  }

  private ensureToastStyles(): void {
    if (document.getElementById('ws-toast-styles')) return;
    const style = document.createElement('style');
    style.id = 'ws-toast-styles';
    style.textContent = `
      .status-toast {
        position: fixed;
        bottom: 1.5rem;
        right: 1rem;
        left: 1rem;
        z-index: 2000;
        display: flex;
        align-items: center;
        gap: 0.5rem;
        padding: 0.75rem 1rem;
        border-radius: 10px;
        font-size: 0.875rem;
        font-weight: 500;
        color: #f8fafc;
        box-shadow: 0 8px 24px rgba(0,0,0,0.35);
        transform: translateY(120%);
        opacity: 0;
        transition: transform 0.25s ease, opacity 0.25s ease;
        pointer-events: none;
      }
      .status-toast--visible {
        transform: translateY(0);
      .status-toast--success { background: #064e3b; border: 1px solid #10b981; }
        opacity: 1;
      }
      .status-toast--info    { background: #1e293b; border: 1px solid #334155; }
      .status-toast--loading { background: #1e3a5f; border: 1px solid #3b82f6; }
      .status-toast--error   { background: #450a0a; border: 1px solid #ef4444; }
      .status-toast__spinner {
        display: inline-block;
        width: 14px;
        height: 14px;
        border: 2px solid rgba(255,255,255,0.3);
        border-top-color: #fff;
        border-radius: 50%;
        animation: ws-toast-spin 0.7s linear infinite;
        flex-shrink: 0;
      }
      .status-toast__icon { flex-shrink: 0; }
      @keyframes ws-toast-spin { to { transform: rotate(360deg); } }
    `;
    document.head.appendChild(style);
  }
}
