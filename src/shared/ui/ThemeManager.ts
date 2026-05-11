export type Theme = 'dark' | 'light';

const STORAGE_KEY = 'worksuite-theme';

/**
 * Manages dark/light theme with localStorage persistence and system preference detection.
 */
export class ThemeManager {
  private toggleButton: HTMLElement | null = null;

  initialize(toggleButton?: HTMLElement): void {
    this.toggleButton = toggleButton ?? null;

    const stored = localStorage.getItem(STORAGE_KEY) as Theme | null;
    if (stored) {
      this.setTheme(stored);
    } else {
      const prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
      this.setTheme(prefersDark ? 'dark' : 'light');
    }

    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', (e) => {
      if (!localStorage.getItem(STORAGE_KEY)) {
        this.setTheme(e.matches ? 'dark' : 'light');
      }
    });

    this.toggleButton?.addEventListener('click', () => this.toggle());
  }

  toggle(): void {
    const current = this.getTheme();
    const next: Theme = current === 'dark' ? 'light' : 'dark';
    this.setTheme(next);
    localStorage.setItem(STORAGE_KEY, next);
  }

  getTheme(): Theme {
    return (document.documentElement.getAttribute('data-theme') as Theme) || 'dark';
  }

  private setTheme(theme: Theme): void {
    document.documentElement.setAttribute('data-theme', theme);
    this.updateToggleIcon(theme);
  }

  private updateToggleIcon(theme: Theme): void {
    if (this.toggleButton) {
      this.toggleButton.textContent = theme === 'dark' ? '🌙' : '☀️';
      this.toggleButton.title = `Switch to ${theme === 'dark' ? 'light' : 'dark'} mode`;
    }
  }
}
