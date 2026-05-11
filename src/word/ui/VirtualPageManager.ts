/**
 * VirtualPageManager — reduces live DOM complexity for large documents by keeping
 * only pages near the visible viewport in the DOM. Pages outside the scroll buffer
 * are replaced with height-preserving spacer divs so scroll position remains stable.
 *
 * Usage:
 *   const mgr = new VirtualPageManager(pagesContainer, scrollContainer);
 *   // Later, when the viewer is torn down:
 *   mgr.dispose();
 */
export class VirtualPageManager {
  /** Number of pages kept live in the DOM on initial load. */
  static readonly INITIAL_VISIBLE = 5;

  /** Pixels above and below the visible viewport to keep pages live. */
  static readonly SCROLL_BUFFER_PX = 2000;

  private readonly entries: Array<{
    element: HTMLElement;
    spacer: HTMLElement;
    live: boolean;
  }> = [];

  private observer: IntersectionObserver | null = null;

  constructor(pagesContainer: HTMLElement, scrollContainer: HTMLElement) {
    const pages = Array.from(
      pagesContainer.querySelectorAll<HTMLElement>('.docx-document'),
    );

    if (pages.length <= VirtualPageManager.INITIAL_VISIBLE) {
      // Not enough pages to warrant virtualization — skip setup entirely.
      return;
    }

    for (const el of pages) {
      const height = el.offsetHeight || 1122; // ~A4 at 96 dpi as fallback
      const spacer = document.createElement('div');
      spacer.className = 'docx-page-spacer';
      spacer.style.height = `${height}px`;
      spacer.style.width = `${el.offsetWidth || 816}px`;
      // Spacer starts detached; it will be inserted into the DOM only when the page is collapsed.
      this.entries.push({ element: el, spacer, live: true });
    }

    // Collapse all pages beyond the initial visible count
    for (let i = VirtualPageManager.INITIAL_VISIBLE; i < this.entries.length; i++) {
      this._collapse(i);
    }

    this._attachObserver(scrollContainer);
  }

  private _collapse(index: number): void {
    const entry = this.entries[index];
    if (!entry || !entry.live) return;
    // Replace the page element with the spacer in-place
    entry.element.parentElement?.insertBefore(entry.spacer, entry.element);
    entry.element.remove();
    entry.live = false;
    // Swap observer from element to spacer so we detect when it scrolls back
    this.observer?.unobserve(entry.element);
    this.observer?.observe(entry.spacer);
  }

  private _restore(index: number): void {
    const entry = this.entries[index];
    if (!entry || entry.live) return;
    // Replace spacer with page element in-place
    entry.spacer.parentElement?.insertBefore(entry.element, entry.spacer);
    entry.spacer.remove();
    entry.live = true;
    // Swap observer from spacer back to element
    this.observer?.unobserve(entry.spacer);
    this.observer?.observe(entry.element);
  }

  private _attachObserver(scrollContainer: HTMLElement): void {
    const rootMargin = `${VirtualPageManager.SCROLL_BUFFER_PX}px 0px`;

    this.observer = new IntersectionObserver(
      (observerEntries) => {
        for (const obs of observerEntries) {
          const idx = this.entries.findIndex(
            (e) => e.spacer === obs.target || e.element === obs.target,
          );
          if (idx < 0) continue;

          if (obs.isIntersecting) {
            this._restore(idx);
          } else if (idx >= VirtualPageManager.INITIAL_VISIBLE) {
            this._collapse(idx);
          }
        }
      },
      { root: scrollContainer, rootMargin },
    );

    for (const entry of this.entries) {
      // Observe the correct target: live pages use their element,
      // already-collapsed pages use their spacer (element is not in the DOM).
      this.observer.observe(entry.live ? entry.element : entry.spacer);
    }
  }

  /** Restores all pages to live DOM state and disconnects the observer. */
  dispose(): void {
    this.observer?.disconnect();
    this.observer = null;
    for (let i = 0; i < this.entries.length; i++) {
      this._restore(i);
    }
    this.entries.length = 0;
  }
}
