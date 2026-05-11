/**
 * Tests for the shared Cast infrastructure:
 *  - CastMessage namespace constant
 *  - CastOverlay DOM construction and state management
 *  - SlidesCastSession navigation logic
 *  - WordCastSession navigation logic
 */

import { CAST_NAMESPACE } from '../../src/shared/cast/CastMessage';
import { CastOverlay } from '../../src/shared/cast/CastOverlay';

// ── Mocks ─────────────────────────────────────────────────────────────────────

/**
 * Minimal CastManager mock that records calls and simulates an active session.
 */
class MockCastManager {
  isConnected = true;
  deviceName = 'Living Room TV';
  sentMessages: object[] = [];
  addedListeners: Array<(msg: object) => void> = [];
  onStateChange: ((connected: boolean, deviceName: string) => void) | null = null;

  initialize() {}
  sendMessage(msg: object) { this.sentMessages.push(msg); }
  addMessageListener(handler: (msg: object) => void) {
    this.addedListeners.push(handler);
    return () => {
      const idx = this.addedListeners.indexOf(handler);
      if (idx !== -1) this.addedListeners.splice(idx, 1);
    };
  }
  endSession() { this.onStateChange?.(false, ''); }

  /** Helper: simulate receiver sending a NAVIGATE message back. */
  simulateNavigate(direction: 'next' | 'prev') {
    for (const fn of this.addedListeners) {
      fn({ type: 'NAVIGATE', direction });
    }
  }
}

// We patch the CastManager module so SlidesCastSession / WordCastSession use
// our mock instead of the real singleton.
vi.mock('../../src/shared/cast/CastManager', () => ({
  CastManager: {
    getInstance: () => mockManager,
  },
}));

let mockManager: MockCastManager;

beforeEach(() => {
  mockManager = new MockCastManager();
});

// ── CAST_NAMESPACE ────────────────────────────────────────────────────────────

describe('CAST_NAMESPACE', () => {
  it('has the expected URN value', () => {
    expect(CAST_NAMESPACE).toBe('urn:x-cast:com.worksuite.cast');
  });
});

// ── CastOverlay ───────────────────────────────────────────────────────────────

describe('CastOverlay', () => {
  let onPrev: ReturnType<typeof vi.fn>;
  let onNext: ReturnType<typeof vi.fn>;
  let onDisconnect: ReturnType<typeof vi.fn>;
  let overlay: CastOverlay;
  let container: HTMLElement;

  beforeEach(() => {
    onPrev = vi.fn();
    onNext = vi.fn();
    onDisconnect = vi.fn();
    overlay = new CastOverlay({ onPrev, onNext, onDisconnect });
    container = document.createElement('div');
    container.appendChild(overlay.element);
    document.body.appendChild(container);
  });

  afterEach(() => {
    container.remove();
  });

  it('starts hidden', () => {
    expect(overlay.element.classList.contains('hidden')).toBe(true);
  });

  it('becomes visible after show()', () => {
    overlay.show('TV', 1, 5, 'Slide');
    expect(overlay.element.classList.contains('hidden')).toBe(false);
  });

  it('displays device name after show()', () => {
    overlay.show('Bedroom TV', 2, 10, 'Page');
    expect(overlay.element.textContent).toContain('Bedroom TV');
  });

  it('displays position after show()', () => {
    overlay.show('TV', 3, 8, 'Slide');
    expect(overlay.element.textContent).toContain('Slide 3 / 8');
  });

  it('hides again after hide()', () => {
    overlay.show('TV', 1, 1, 'Slide');
    overlay.hide();
    expect(overlay.element.classList.contains('hidden')).toBe(true);
  });

  it('disables prev button on first item', () => {
    overlay.show('TV', 1, 5, 'Slide');
    const prevBtn = overlay.element.querySelector<HTMLButtonElement>('.cast-overlay__nav');
    expect(prevBtn?.disabled).toBe(true);
  });

  it('disables next button on last item', () => {
    overlay.show('TV', 5, 5, 'Slide');
    const btns = overlay.element.querySelectorAll<HTMLButtonElement>('.cast-overlay__nav');
    const nextBtn = btns[1];
    expect(nextBtn?.disabled).toBe(true);
  });

  it('enables both buttons on a middle item', () => {
    overlay.show('TV', 3, 5, 'Slide');
    const btns = overlay.element.querySelectorAll<HTMLButtonElement>('.cast-overlay__nav');
    expect(btns[0].disabled).toBe(false);
    expect(btns[1].disabled).toBe(false);
  });

  it('fires onPrev when prev button clicked', () => {
    overlay.show('TV', 2, 5, 'Slide');
    overlay.element.querySelector<HTMLButtonElement>('.cast-overlay__nav')!.click();
    expect(onPrev).toHaveBeenCalledOnce();
  });

  it('fires onNext when next button clicked', () => {
    overlay.show('TV', 1, 5, 'Slide');
    const btns = overlay.element.querySelectorAll<HTMLButtonElement>('.cast-overlay__nav');
    btns[1].click();
    expect(onNext).toHaveBeenCalledOnce();
  });

  it('fires onDisconnect when disconnect button clicked', () => {
    overlay.show('TV', 1, 5, 'Slide');
    overlay.element.querySelector<HTMLButtonElement>('.cast-overlay__disconnect')!.click();
    expect(onDisconnect).toHaveBeenCalledOnce();
  });

  it('removes from DOM after dispose()', () => {
    overlay.show('TV', 1, 5, 'Slide');
    overlay.dispose();
    expect(container.contains(overlay.element)).toBe(false);
  });

  it('updates position label via updatePosition()', () => {
    overlay.show('TV', 1, 5, 'Slide');
    overlay.updatePosition(4, 5, 'Page');
    expect(overlay.element.textContent).toContain('Page 4 / 5');
  });
});

// ── SlidesCastSession ─────────────────────────────────────────────────────────

describe('SlidesCastSession', () => {
  // Dynamic import so the vi.mock above takes effect
  let SlidesCastSession: typeof import('../../src/slides/cast/SlidesCastSession').SlidesCastSession;

  beforeAll(async () => {
    ({ SlidesCastSession } = await import('../../src/slides/cast/SlidesCastSession'));
  });

  function makeSlides(count: number): any[] {
    return Array.from({ length: count }, (_, i) => ({ index: i }));
  }

  function makeRenderer() {
    return {
      createSlideHTML: (slide: any, _edit: boolean) => `<div class="slide">${slide.index}</div>`,
    } as any;
  }

  it('sends CONTENT message for start index on start()', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(5), makeRenderer(), 2, container);
    session.start('TV');

    const msg = mockManager.sentMessages[0] as any;
    expect(msg.type).toBe('CONTENT');
    expect(msg.current).toBe(3);   // 1-based
    expect(msg.total).toBe(5);
    expect(msg.label).toBe('Slide');

    session.stop();
  });

  it('navigates forward via NAVIGATE next', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(5), makeRenderer(), 0, container);
    session.start('TV');
    mockManager.simulateNavigate('next');

    const msgs = mockManager.sentMessages;
    const lastMsg = msgs[msgs.length - 1] as any;
    expect(lastMsg.current).toBe(2);

    session.stop();
  });

  it('navigates backward via NAVIGATE prev', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(5), makeRenderer(), 2, container);
    session.start('TV');
    mockManager.simulateNavigate('prev');

    const msgs = mockManager.sentMessages;
    const lastMsg = msgs[msgs.length - 1] as any;
    expect(lastMsg.current).toBe(2);  // moved from 3 → 2

    session.stop();
  });

  it('clamps navigation to first slide', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(3), makeRenderer(), 0, container);
    session.start('TV');
    const countBefore = mockManager.sentMessages.length;
    mockManager.simulateNavigate('prev');  // already at first — should not send
    expect(mockManager.sentMessages.length).toBe(countBefore);

    session.stop();
  });

  it('clamps navigation to last slide', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(3), makeRenderer(), 2, container);
    session.start('TV');
    const countBefore = mockManager.sentMessages.length;
    mockManager.simulateNavigate('next');  // already at last — should not send
    expect(mockManager.sentMessages.length).toBe(countBefore);

    session.stop();
  });

  it('removes message listener on stop()', () => {
    const container = document.createElement('div');
    const session = new SlidesCastSession(makeSlides(3), makeRenderer(), 0, container);
    session.start('TV');
    expect(mockManager.addedListeners.length).toBe(1);
    session.stop();
    expect(mockManager.addedListeners.length).toBe(0);
  });
});

// ── WordCastSession ───────────────────────────────────────────────────────────

describe('WordCastSession', () => {
  let WordCastSession: typeof import('../../src/word/cast/WordCastSession').WordCastSession;

  beforeAll(async () => {
    ({ WordCastSession } = await import('../../src/word/cast/WordCastSession'));
  });

  function makePages(count: number): HTMLElement[] {
    return Array.from({ length: count }, (_, i) => {
      const el = document.createElement('div');
      el.className = 'docx-document';
      el.textContent = `Page ${i + 1}`;
      return el;
    });
  }

  it('sends CONTENT message for page 1 on start()', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(4), container);
    session.start('TV');

    const msg = mockManager.sentMessages[0] as any;
    expect(msg.type).toBe('CONTENT');
    expect(msg.current).toBe(1);
    expect(msg.total).toBe(4);
    expect(msg.label).toBe('Page');

    session.stop();
  });

  it('HTML contains docx-document class', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(2), container);
    session.start('TV');

    const msg = mockManager.sentMessages[0] as any;
    expect(msg.html).toContain('docx-document');

    session.stop();
  });

  it('navigates forward via NAVIGATE next', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(4), container);
    session.start('TV');
    mockManager.simulateNavigate('next');

    const msgs = mockManager.sentMessages;
    const lastMsg = msgs[msgs.length - 1] as any;
    expect(lastMsg.current).toBe(2);

    session.stop();
  });

  it('navigates backward via NAVIGATE prev', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(4), container);
    session.start('TV');
    mockManager.simulateNavigate('next');
    mockManager.simulateNavigate('prev');

    const msgs = mockManager.sentMessages;
    const lastMsg = msgs[msgs.length - 1] as any;
    expect(lastMsg.current).toBe(1);

    session.stop();
  });

  it('clamps navigation to first page', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(3), container);
    session.start('TV');
    const countBefore = mockManager.sentMessages.length;
    mockManager.simulateNavigate('prev');
    expect(mockManager.sentMessages.length).toBe(countBefore);

    session.stop();
  });

  it('clamps navigation to last page', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(2), container);
    session.start('TV');
    mockManager.simulateNavigate('next'); // page 2
    const countBefore = mockManager.sentMessages.length;
    mockManager.simulateNavigate('next'); // already last — no send
    expect(mockManager.sentMessages.length).toBe(countBefore);

    session.stop();
  });

  it('removes message listener on stop()', () => {
    const container = document.createElement('div');
    const session = new WordCastSession(makePages(2), container);
    session.start('TV');
    expect(mockManager.addedListeners.length).toBe(1);
    session.stop();
    expect(mockManager.addedListeners.length).toBe(0);
  });
});
