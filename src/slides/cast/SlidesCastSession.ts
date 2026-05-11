/**
 * SlidesCastSession — manages casting a PowerPoint presentation to Chromecast.
 *
 * Responsibilities:
 *  - Sends the current slide's HTML to the receiver as a CONTENT message.
 *  - Shows a CastOverlay on the sender device with prev/next controls.
 *  - Listens for NAVIGATE messages from the receiver (Chromecast remote d-pad)
 *    and advances/retreats accordingly.
 */

import { CastManager } from '@/shared/cast/CastManager';
import { CastOverlay } from '@/shared/cast/CastOverlay';
import type { CastContentMessage, CastNavigateMessage } from '@/shared/cast/CastMessage';
import type { ParsedSlide } from '../types';
import type { SlideRenderer } from '../renderers/slide-renderer';

export class SlidesCastSession {
  private currentIndex: number;
  private readonly overlay: CastOverlay;
  private removeMessageListener: (() => void) | null = null;

  constructor(
    private readonly slides: ParsedSlide[],
    private readonly renderer: SlideRenderer,
    startIndex: number,
    overlayContainer: HTMLElement,
  ) {
    this.currentIndex = Math.max(0, Math.min(startIndex, slides.length - 1));

    this.overlay = new CastOverlay({
      onPrev: () => this.navigate(this.currentIndex - 1),
      onNext: () => this.navigate(this.currentIndex + 1),
      onDisconnect: () => CastManager.getInstance().endSession(),
    });
    overlayContainer.appendChild(this.overlay.element);
  }

  /**
   * Starts the session: registers the inbound message listener, sends the
   * initial slide, and reveals the sender-side overlay.
   */
  start(deviceName: string): void {
    this.removeMessageListener = CastManager.getInstance().addMessageListener(
      (msg) => this.handleInboundMessage(msg as CastNavigateMessage),
    );
    this.sendCurrentSlide();
    this.overlay.show(deviceName, this.currentIndex + 1, this.slides.length, 'Slide');
  }

  /**
   * Stops the session: removes the message listener and hides the overlay.
   * Does NOT end the Cast session itself — call CastManager.endSession() for that.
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
    const clamped = Math.max(0, Math.min(this.slides.length - 1, index));
    if (clamped === this.currentIndex) return;
    this.currentIndex = clamped;
    this.sendCurrentSlide();
    this.overlay.updatePosition(this.currentIndex + 1, this.slides.length, 'Slide');
  }

  private sendCurrentSlide(): void {
    const slide = this.slides[this.currentIndex];
    if (!slide) return;

    const html = this.renderer.createSlideHTML(slide, false);
    const msg: CastContentMessage = {
      type: 'CONTENT',
      html,
      current: this.currentIndex + 1,
      total: this.slides.length,
      label: 'Slide',
    };
    CastManager.getInstance().sendMessage(msg);
  }
}
