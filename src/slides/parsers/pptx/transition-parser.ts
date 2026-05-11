import type { SlideTransition, TransitionDirection } from '../../types';

/**
 * Parses the &lt;p:transition&gt; element from a slide XML document.
 *
 * Supported transition types: fade, dissolve, push, cover, wipe, zoom, fly, cut, rand.
 * Unknown transition types fall back to 'fade'.
 */
export class TransitionParser {
    parse(slideDoc: Document): SlideTransition | null {
        const transEl = slideDoc.getElementsByTagName('p:transition')[0];
        if (!transEl) return null;

        const advClick = transEl.getAttribute('advClick') !== '0';
        const advTm = transEl.getAttribute('advTm');
        const advanceAfterMs = advTm && advTm !== '0' ? parseInt(advTm, 10) : undefined;

        // Duration: newer OOXML uses dur (ms), older uses spd keyword
        const durAttr = transEl.getAttribute('dur');
        const spd = transEl.getAttribute('spd');
        const duration = durAttr
            ? parseInt(durAttr, 10)
            : spd === 'slow' ? 1200 : spd === 'fast' ? 200 : 600;

        const children = Array.from(transEl.children);

        if (children.some(c => c.tagName === 'p:fade' || c.tagName === 'p:dissolve')) {
            return { type: 'fade', duration, advanceOnClick: advClick, advanceAfterMs };
        }

        const push = children.find(c => c.tagName === 'p:push');
        if (push) {
            return {
                type: 'push',
                direction: (push.getAttribute('dir') ?? 'l') as TransitionDirection,
                duration, advanceOnClick: advClick, advanceAfterMs,
            };
        }

        const cover = children.find(c => c.tagName === 'p:cover');
        if (cover) {
            return {
                type: 'cover',
                direction: (cover.getAttribute('dir') ?? 'l') as TransitionDirection,
                duration, advanceOnClick: advClick, advanceAfterMs,
            };
        }

        const wipe = children.find(c => c.tagName === 'p:wipe');
        if (wipe) {
            return {
                type: 'wipe',
                direction: (wipe.getAttribute('dir') ?? 'r') as TransitionDirection,
                duration, advanceOnClick: advClick, advanceAfterMs,
            };
        }

        if (children.some(c => c.tagName === 'p:zoom')) {
            return { type: 'zoom', duration, advanceOnClick: advClick, advanceAfterMs };
        }

        const fly = children.find(c => c.tagName === 'p:fly');
        if (fly) {
            return {
                type: 'fly',
                direction: (fly.getAttribute('dir') ?? 'r') as TransitionDirection,
                duration, advanceOnClick: advClick, advanceAfterMs,
            };
        }

        if (children.some(c => c.tagName === 'p:cut')) {
            return { type: 'none', duration: 0, advanceOnClick: advClick, advanceAfterMs };
        }

        // Unknown or random — default to fade
        if (children.length > 0) {
            return { type: 'fade', duration, advanceOnClick: advClick, advanceAfterMs };
        }

        return null;
    }
}
