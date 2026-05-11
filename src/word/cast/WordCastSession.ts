/**
 * WordCastSession — manages casting a Word document's pages to Chromecast.
 *
 * Responsibilities:
 *  - Sends each page's outerHTML to the receiver as a CONTENT message.
 *  - Shows a CastOverlay on the sender device with prev/next controls.
 *  - Listens for NAVIGATE messages sent back from the receiver when the
 *    Chromecast remote's navigation buttons are pressed.
 */

import { CastManager } from '@/shared/cast/CastManager';
import { CastOverlay } from '@/shared/cast/CastOverlay';
import type { CastContentMessage, CastNavigateMessage } from '@/shared/cast/CastMessage';

export class WordCastSession {
  private currentIndex: number;
  private readonly overlay: CastOverlay;
  private removeMessageListener: (() => void) | null = null;

  /**
   * @param pages            DOM elements representing individual document pages
   *                         (`.docx-document` elements produced by HtmlDocumentRenderer).
   * @param overlayContainer Element into which the sender control overlay is appended.
   */
  constructor(
    private readonly pages: HTMLElement[],
    overlayContainer: HTMLElement,
  ) {
    this.currentIndex = 0;

    this.overlay = new CastOverlay({
      onPrev: () => this.navigate(this.currentIndex - 1),
      onNext: () => this.navigate(this.currentIndex + 1),
      onDisconnect: () => CastManager.getInstance().endSession(),
    });
    overlayContainer.appendChild(this.overlay.element);
  }

  /**
   * Starts the session: registers the inbound message listener, sends the
   * first page, and reveals the sender-side overlay.
   */
  start(deviceName: string): void {
    this.removeMessageListener = CastManager.getInstance().addMessageListener(
      (msg) => this.handleInboundMessage(msg as CastNavigateMessage),
    );
    this.sendCurrentPage();
    this.overlay.show(deviceName, this.currentIndex + 1, this.pages.length, 'Page');
  }

  /**
   * Stops the session: removes the inbound listener and disposes the overlay.
   * Does NOT end the Cast session itself.
   */
  stop(): void {
    this.removeMessageListener?.();
    this.removeMessageListener = null;
    this.overlay.dispose();
  }

  // ── Private ─────────────────────────────────────────────────────────────────

  private handleInboundMessage(msg: CastNavigateMessage): void {
    if (msg.type !== 'NAVIGATE') return;
    this.navigate(
      msg.direction === 'next' ? this.currentIndex + 1 : this.currentIndex - 1,
    );
  }

  private navigate(index: number): void {
    const clamped = Math.max(0, Math.min(this.pages.length - 1, index));
    if (clamped === this.currentIndex) return;
    this.currentIndex = clamped;
    this.sendCurrentPage();
    this.overlay.updatePosition(this.currentIndex + 1, this.pages.length, 'Page');
  }

  private sendCurrentPage(): void {
    const page = this.pages[this.currentIndex];
    if (!page) return;

    const msg: CastContentMessage = {
      type: 'CONTENT',
      html: page.outerHTML,
      current: this.currentIndex + 1,
      total: this.pages.length,
      label: 'Page',
    };
    CastManager.getInstance().sendMessage(msg);
  }
}
