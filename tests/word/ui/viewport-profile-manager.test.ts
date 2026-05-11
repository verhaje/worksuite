import { beforeEach, describe, expect, it, vi } from 'vitest';
import { ViewportProfileManager } from '../../../src/shared/ui/ViewportProfileManager';

type MatchMediaMap = Record<string, boolean>;

describe('ViewportProfileManager', () => {
  let appRoot: HTMLElement;
  let matchMediaState: MatchMediaMap;

  beforeEach(() => {
    document.body.innerHTML = '<div id="app"></div>';
    appRoot = document.getElementById('app') as HTMLElement;

    matchMediaState = {
      '(pointer: coarse)': false,
      '(hover: none)': false,
      '(any-pointer: coarse)': false,
      '(any-hover: none)': false,
    };

    vi.stubGlobal('matchMedia', (query: string): MediaQueryList => {
      const listeners = new Set<(event: MediaQueryListEvent) => void>();

      return {
        media: query,
        matches: Boolean(matchMediaState[query]),
        onchange: null,
        addListener: () => undefined,
        removeListener: () => undefined,
        addEventListener: (_type: string, handler: (event: MediaQueryListEvent) => void) => {
          listeners.add(handler);
        },
        removeEventListener: (_type: string, handler: (event: MediaQueryListEvent) => void) => {
          listeners.delete(handler);
        },
        dispatchEvent: () => {
          listeners.forEach((listener) => listener({ matches: Boolean(matchMediaState[query]) } as MediaQueryListEvent));
          return true;
        },
      } as MediaQueryList;
    });
  });

  it('applies mobile profile for narrow widths', () => {
    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      value: 640,
    });

    const manager = new ViewportProfileManager(appRoot);
    manager.start();

    expect(appRoot.dataset.deviceView).toBe('mobile');
    expect(document.body.dataset.deviceView).toBe('mobile');
    expect(appRoot.dataset.inputMode).toBe('precise');

    manager.stop();
  });

  it('applies tablet profile for medium widths', () => {
    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      value: 900,
    });

    const manager = new ViewportProfileManager(appRoot);
    manager.start();

    expect(appRoot.dataset.deviceView).toBe('tablet');
    expect(document.body.dataset.deviceView).toBe('tablet');

    manager.stop();
  });

  it('detects touch input mode from capability media query', () => {
    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      value: 1280,
    });
    matchMediaState['(pointer: coarse)'] = true;

    const manager = new ViewportProfileManager(appRoot);
    manager.start();

    expect(appRoot.dataset.deviceView).toBe('desktop');
    expect(appRoot.dataset.inputMode).toBe('touch');
    expect(document.body.dataset.inputMode).toBe('touch');

    manager.stop();
  });

  it('updates profile after a resize event', () => {
    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      value: 1200,
      writable: true,
    });

    const manager = new ViewportProfileManager(appRoot);
    manager.start();

    expect(appRoot.dataset.deviceView).toBe('desktop');

    Object.defineProperty(window, 'innerWidth', {
      configurable: true,
      value: 740,
      writable: true,
    });
    window.dispatchEvent(new Event('resize'));

    expect(appRoot.dataset.deviceView).toBe('mobile');

    manager.stop();
  });
});
