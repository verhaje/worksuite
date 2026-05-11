/**
 * CastMessage — type definitions for messages exchanged between the WorkSuite
 * sender app and the Cast receiver over the custom namespace.
 *
 * Namespace: urn:x-cast:com.worksuite.cast
 */

export const CAST_NAMESPACE = 'urn:x-cast:com.worksuite.cast';

/**
 * Sent by the sender to display a slide or document page on the receiver.
 * The receiver renders `html` fullscreen and shows the position counter.
 */
export interface CastContentMessage {
  type: 'CONTENT';
  /** Rendered HTML string for the current item. */
  html: string;
  /** 1-based index of the currently shown item. */
  current: number;
  /** Total number of items in the presentation/document. */
  total: number;
  /** Human-readable label, e.g. "Slide" or "Page". */
  label: string;
}

/**
 * Sent by the receiver to the sender when the Chromecast remote's navigation
 * buttons are pressed.  The sender responds by advancing/retreating one item
 * and pushing a fresh CONTENT message back.
 */
export interface CastNavigateMessage {
  type: 'NAVIGATE';
  direction: 'next' | 'prev';
}

export type CastMessage = CastContentMessage | CastNavigateMessage;
