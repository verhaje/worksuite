import { describe, expect, it, beforeEach, afterEach, vi } from 'vitest';
import { VirtualPageManager } from '../../../src/word/ui/VirtualPageManager';

// jsdom does not implement IntersectionObserver; stub it so the constructor doesn't throw
const mockObserver = {
  observe: vi.fn(),
  disconnect: vi.fn(),
  unobserve: vi.fn(),
};
(globalThis as unknown as { IntersectionObserver: unknown }).IntersectionObserver = vi.fn(() => mockObserver);

function createPage(height = 1122): HTMLElement {
  const page = document.createElement('div');
  page.className = 'docx-document';
  // jsdom doesn't do layout — mock offsetHeight via a getter
  Object.defineProperty(page, 'offsetHeight', { get: () => height, configurable: true });
  Object.defineProperty(page, 'offsetWidth', { get: () => 816, configurable: true });
  return page;
}

function createPagesContainer(count: number, pageHeight = 1122): HTMLElement {
  const container = document.createElement('div');
  container.className = 'docx-pages';
  for (let i = 0; i < count; i++) {
    container.appendChild(createPage(pageHeight));
  }
  return container;
}

describe('VirtualPageManager', () => {
  let scrollContainer: HTMLElement;

  beforeEach(() => {
    scrollContainer = document.createElement('div');
    scrollContainer.className = 'viewer-content';
    document.body.appendChild(scrollContainer);
    mockObserver.observe.mockClear();
    mockObserver.unobserve.mockClear();
    mockObserver.disconnect.mockClear();
  });

  afterEach(() => {
    scrollContainer.remove();
  });

  it('does not virtualize when pages <= INITIAL_VISIBLE', () => {
    const pagesContainer = createPagesContainer(3);
    scrollContainer.appendChild(pagesContainer);

    const mgr = new VirtualPageManager(pagesContainer, scrollContainer);
    const pages = pagesContainer.querySelectorAll('.docx-document');
    expect(pages.length).toBe(3);
    mgr.dispose();
  });

  it('keeps exactly INITIAL_VISIBLE pages live after init with many pages', () => {
    const pagesContainer = createPagesContainer(10);
    scrollContainer.appendChild(pagesContainer);

    new VirtualPageManager(pagesContainer, scrollContainer);

    const livePages = pagesContainer.querySelectorAll('.docx-document');
    const spacers = pagesContainer.querySelectorAll('.docx-page-spacer');
    expect(livePages.length).toBe(VirtualPageManager.INITIAL_VISIBLE);
    expect(spacers.length).toBe(10 - VirtualPageManager.INITIAL_VISIBLE);
  });

  it('spacers have correct height matching page offsetHeight', () => {
    const pageHeight = 900;
    const pagesContainer = createPagesContainer(10, pageHeight);
    scrollContainer.appendChild(pagesContainer);

    new VirtualPageManager(pagesContainer, scrollContainer);

    const spacers = Array.from(
      pagesContainer.querySelectorAll<HTMLElement>('.docx-page-spacer'),
    );
    for (const spacer of spacers) {
      expect(spacer.style.height).toBe(`${pageHeight}px`);
    }
  });

  it('dispose restores all pages to live state and removes spacers', () => {
    const pagesContainer = createPagesContainer(10);
    scrollContainer.appendChild(pagesContainer);

    const mgr = new VirtualPageManager(pagesContainer, scrollContainer);

    // Before dispose: some pages are virtualized
    expect(pagesContainer.querySelectorAll('.docx-page-spacer').length).toBeGreaterThan(0);

    mgr.dispose();

    const livePages = pagesContainer.querySelectorAll('.docx-document');
    const spacers = pagesContainer.querySelectorAll('.docx-page-spacer');
    expect(livePages.length).toBe(10);
    expect(spacers.length).toBe(0);
  });

  it('first INITIAL_VISIBLE pages remain live and not replaced with spacers', () => {
    const pagesContainer = createPagesContainer(8);
    scrollContainer.appendChild(pagesContainer);

    new VirtualPageManager(pagesContainer, scrollContainer);

    // The first INITIAL_VISIBLE children should be docx-document (live)
    const children = Array.from(pagesContainer.children);
    for (let i = 0; i < VirtualPageManager.INITIAL_VISIBLE; i++) {
      expect(children[i].className).toBe('docx-document');
    }
  });

  it('observer observes live page elements for first INITIAL_VISIBLE pages', () => {
    const pagesContainer = createPagesContainer(8);
    scrollContainer.appendChild(pagesContainer);
    const livePages = Array.from(pagesContainer.querySelectorAll('.docx-document'));

    new VirtualPageManager(pagesContainer, scrollContainer);

    // Live pages (indices 0..INITIAL_VISIBLE-1) should have their element observed
    for (let i = 0; i < VirtualPageManager.INITIAL_VISIBLE; i++) {
      expect(mockObserver.observe).toHaveBeenCalledWith(livePages[i]);
    }
  });

  it('observer observes spacers for collapsed pages (not their off-DOM elements)', () => {
    const pagesContainer = createPagesContainer(8);
    scrollContainer.appendChild(pagesContainer);

    // Capture all page element references BEFORE construction removes some from DOM
    const allPagesBefore: HTMLElement[] = [];
    pagesContainer.querySelectorAll<HTMLElement>('.docx-document').forEach((el) => allPagesBefore.push(el));

    new VirtualPageManager(pagesContainer, scrollContainer);

    // Get the observed arguments from this test only (mock was cleared in beforeEach)
    const observedArgs = mockObserver.observe.mock.calls.map((call) => call[0] as HTMLElement);

    // Live pages should be observed via their element
    for (let i = 0; i < VirtualPageManager.INITIAL_VISIBLE; i++) {
      expect(observedArgs).toContain(allPagesBefore[i]);
    }

    // Collapsed pages (indices INITIAL_VISIBLE..7) must NOT have their element observed
    for (let i = VirtualPageManager.INITIAL_VISIBLE; i < allPagesBefore.length; i++) {
      expect(observedArgs).not.toContain(allPagesBefore[i]);
    }

    // Instead, their spacer divs should be observed so they become visible on scroll
    const spacers = pagesContainer.querySelectorAll('.docx-page-spacer');
    expect(spacers.length).toBe(8 - VirtualPageManager.INITIAL_VISIBLE);
    for (const spacer of Array.from(spacers)) {
      expect(observedArgs).toContain(spacer);
    }
  });
});
