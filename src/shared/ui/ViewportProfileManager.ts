export type DeviceView = 'mobile' | 'tablet' | 'desktop';

const MOBILE_MAX_WIDTH = 767;
const TABLET_MAX_WIDTH = 1023;

/**
 * Applies a device profile to the root element using screen size and input capability.
 */
export class ViewportProfileManager {
  private readonly resizeHandler: () => void;
  private readonly capabilityChangeHandler: () => void;
  private capabilityMediaQueries: MediaQueryList[] = [];

  constructor(private readonly rootElement: HTMLElement) {
    this.resizeHandler = () => this.applyProfile();
    this.capabilityChangeHandler = () => this.applyProfile();
  }

  start(): void {
    this.cacheCapabilityQueries();
    this.applyProfile();

    window.addEventListener('resize', this.resizeHandler, { passive: true });
    window.addEventListener('orientationchange', this.resizeHandler, { passive: true });
    for (const query of this.capabilityMediaQueries) {
      query.addEventListener('change', this.capabilityChangeHandler);
    }
  }

  stop(): void {
    window.removeEventListener('resize', this.resizeHandler);
    window.removeEventListener('orientationchange', this.resizeHandler);
    for (const query of this.capabilityMediaQueries) {
      query.removeEventListener('change', this.capabilityChangeHandler);
    }
  }

  private cacheCapabilityQueries(): void {
    this.capabilityMediaQueries = [
      window.matchMedia('(pointer: coarse)'),
      window.matchMedia('(hover: none)'),
      window.matchMedia('(any-pointer: coarse)'),
      window.matchMedia('(any-hover: none)'),
    ];
  }

  private applyProfile(): void {
    const width = window.innerWidth;
    const view = this.resolveDeviceView(width);
    const input = this.hasCoarsePointer() ? 'touch' : 'precise';

    this.rootElement.dataset.deviceView = view;
    this.rootElement.dataset.inputMode = input;

    document.body.dataset.deviceView = view;
    document.body.dataset.inputMode = input;
  }

  private resolveDeviceView(width: number): DeviceView {
    if (width <= MOBILE_MAX_WIDTH) return 'mobile';
    if (width <= TABLET_MAX_WIDTH) return 'tablet';
    return 'desktop';
  }

  private hasCoarsePointer(): boolean {
    return this.capabilityMediaQueries.some((query) => query.matches);
  }
}
