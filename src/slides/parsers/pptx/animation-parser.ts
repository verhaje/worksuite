import type { ShapeAnimation, AnimationType } from '../../types';

/**
 * Maps entrance presetID values (from &lt;p:cTn presetID="N" presetClass="entr"&gt;)
 * to CSS-friendly effect names.
 */
const PRESET_ID_TO_EFFECT: Record<number, string> = {
    1: 'appear',
    2: 'fly-bottom',   // Fly In — direction refined by subtype
    3: 'blinds-v',
    4: 'zoom',         // Box
    5: 'blinds-h',     // Checkerboard
    6: 'wipe-right',   // Circle
    7: 'fly-left',     // Crawl In (creep from left)
    8: 'wipe-right',   // Diamond
    9: 'dissolve',
    10: 'fade',
    11: 'fade',        // Flash
    12: 'fly-bottom',  // Fly (same as preset 2)
    13: 'wipe-right',  // Plus
    14: 'fade',        // Random bars
    15: 'blinds-h',    // Random bars h
    16: 'split-v',
    17: 'blinds-v',    // Strips
    18: 'spin',        // Swivel
    19: 'wipe-right',  // Wedge
    20: 'wipe-right',  // Wheel
    21: 'wipe-right',  // Wipe
    22: 'zoom',
    23: 'bounce',
    24: 'fly-top',     // Float Down
    25: 'fly-bottom',  // Float Up
};

/**
 * Maps presetSubtype to a fly-in direction for presetID=2 (Fly In).
 * Encoding: bits represent top/bottom/left/right quadrant.
 */
const FLY_SUBTYPE_TO_EFFECT: Record<number, string> = {
    0: 'fly-bottom',
    1: 'fly-bottom',   // bottom-right
    2: 'fly-right',
    3: 'fly-right',    // top-right
    4: 'fly-top',
    5: 'fly-left',     // top-left
    6: 'fly-left',
    7: 'fly-bottom',   // bottom-left
    8: 'fly-bottom',   // center
};

/**
 * Parses the &lt;p:timing&gt; element from a slide XML document, extracting shape animations.
 *
 * Returns an ordered array of ShapeAnimation descriptors. Each describes:
 * - which shape (by shapeId) is animated
 * - what type (entrance/exit/emphasis)
 * - what CSS-friendly effect to use
 * - when it plays (clickStep 0 = auto on slide entry, ≥1 = user click N)
 */
export class AnimationParser {
    parse(slideDoc: Document): ShapeAnimation[] {
        const result: ShapeAnimation[] = [];
        const timingEl = slideDoc.getElementsByTagName('p:timing')[0];
        if (!timingEl) return result;

        const mainSeq = this.findMainSequence(timingEl);
        if (!mainSeq) return result;

        const mainCTn = this.directChildByTag(mainSeq, 'p:cTn');
        if (!mainCTn) return result;

        const childTnLst = this.directChildByTag(mainCTn, 'p:childTnLst');
        if (!childTnLst) return result;

        const clickGroups = this.directChildrenByTag(childTnLst, 'p:par');

        // clickStep 0 = auto-plays on slide entry, 1+ = triggered by click N
        for (let step = 0; step < clickGroups.length; step++) {
            this.extractFromClickGroup(clickGroups[step], step, result);
        }

        return result;
    }

    // ── Private helpers ──────────────────────────────────────────────────────

    private findMainSequence(timingEl: Element): Element | null {
        const seqEls = timingEl.getElementsByTagName('p:seq');
        for (let i = 0; i < seqEls.length; i++) {
            const cTn = seqEls[i].getElementsByTagName('p:cTn')[0];
            if (cTn?.getAttribute('nodeType') === 'mainSeq') return seqEls[i];
        }
        return null;
    }

    private directChildByTag(el: Element, tag: string): Element | null {
        for (const child of el.childNodes) {
            if ((child as Element).tagName === tag) return child as Element;
        }
        return null;
    }

    private directChildrenByTag(el: Element, tag: string): Element[] {
        return Array.from(el.childNodes).filter(
            n => n.nodeType === Node.ELEMENT_NODE && (n as Element).tagName === tag,
        ) as Element[];
    }

    private extractFromClickGroup(parEl: Element, clickStep: number, result: ShapeAnimation[]): void {
        // All p:cTn elements with presetClass attribute are actual effect nodes
        const cTnEls = parEl.getElementsByTagName('p:cTn');
        for (let i = 0; i < cTnEls.length; i++) {
            const cTn = cTnEls[i];
            const presetClass = cTn.getAttribute('presetClass');
            if (!presetClass) continue;

            const animType = this.toAnimType(presetClass);
            if (!animType) continue;

            const spTgt = cTn.getElementsByTagName('p:spTgt')[0];
            if (!spTgt) continue;
            const spid = spTgt.getAttribute('spid');
            if (!spid) continue;
            const shapeId = parseInt(spid, 10);
            if (isNaN(shapeId)) continue;

            // Skip duplicate entries (same shape, same step, same type)
            if (result.some(r => r.shapeId === shapeId && r.clickStep === clickStep && r.type === animType)) {
                continue;
            }

            const dur = cTn.getAttribute('dur');
            const duration = dur && dur !== 'indefin' && dur !== 'inf' ? parseInt(dur, 10) : 500;

            // Delay inside the click group
            let delay = 0;
            const cond = cTn.getElementsByTagName('p:cond')[0];
            if (cond) {
                const d = cond.getAttribute('delay');
                if (d && d !== 'indefin') delay = Math.max(0, parseInt(d, 10));
            }

            const effect = this.resolveEffect(cTn);
            result.push({ shapeId, type: animType, effect, duration, delay, clickStep });
        }
    }

    private toAnimType(presetClass: string): AnimationType | null {
        if (presetClass === 'entr') return 'entrance';
        if (presetClass === 'exit') return 'exit';
        if (presetClass === 'emph') return 'emphasis';
        return null;
    }

    private resolveEffect(cTn: Element): string {
        // Priority: p:animEffect[filter] > presetID + presetSubtype
        const animEffect = cTn.getElementsByTagName('p:animEffect')[0];
        if (animEffect) {
            const filter = animEffect.getAttribute('filter') ?? '';
            if (filter) return this.filterToEffect(filter);
        }

        const presetId = parseInt(cTn.getAttribute('presetID') ?? '0', 10);
        const presetSubtype = parseInt(cTn.getAttribute('presetSubtype') ?? '0', 10);

        // Fly In — use subtype for direction
        if (presetId === 2 || presetId === 12) {
            return FLY_SUBTYPE_TO_EFFECT[presetSubtype] ?? 'fly-bottom';
        }

        return PRESET_ID_TO_EFFECT[presetId] ?? 'fade';
    }

    private filterToEffect(filter: string): string {
        const f = filter.toLowerCase().replace(/\s+/g, '');
        if (!f || f === 'none') return 'appear';
        if (f === 'fade') return 'fade';
        if (f === 'dissolve') return 'dissolve';
        if (f === 'appear') return 'appear';

        // Fly In variants — note 'fly(left)' means flying FROM the left
        if (f.includes('fly(left)') || f.includes('fromleft') || f === 'fly-left') return 'fly-left';
        if (f.includes('fly(right)') || f.includes('fromright')) return 'fly-right';
        if (f.includes('fly(top)') || f.includes('fromtop')) return 'fly-top';
        if (f.includes('fly(bottom)') || f.includes('frombottom')) return 'fly-bottom';
        if (f.startsWith('fly')) return 'fly-bottom';

        // Wipe — 'wipe(left)' = reveal sweeps rightward (clip uncovers from left)
        if (f.includes('wipe(left)')) return 'wipe-right';
        if (f.includes('wipe(right)')) return 'wipe-left';
        if (f.includes('wipe(up)')) return 'wipe-down';
        if (f.includes('wipe(down)')) return 'wipe-up';
        if (f.startsWith('wipe')) return 'wipe-right';

        if (f.startsWith('zoom')) return 'zoom';
        if (f.startsWith('spin')) return 'spin';
        if (f.startsWith('bounce')) return 'bounce';
        if (f.includes('blinds(horz)') || f.includes('blinds(horizontal)')) return 'blinds-h';
        if (f.includes('blinds(vert)') || f.includes('blinds(vertical)')) return 'blinds-v';
        if (f.startsWith('blinds')) return 'blinds-v';
        if (f.includes('split') && (f.includes('horz') || f.includes('horizontal'))) return 'split-h';
        if (f.includes('split') && (f.includes('vert') || f.includes('vertical'))) return 'split-v';
        if (f.startsWith('split')) return 'split-h';
        if (f.startsWith('random')) return 'fade';
        if (f.startsWith('strips')) return 'blinds-v';

        return 'fade'; // safe default
    }
}
