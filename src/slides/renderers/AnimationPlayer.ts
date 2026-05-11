import type { ShapeAnimation } from '../types';

/**
 * Movement-based entrance effects: applied to a wrapper div positioned over the shape.
 * The wrapper starts off-screen and animates to its final position while the shape
 * inside retains its own rotation/transform.
 */
const WRAPPER_ANIM: Record<string, string> = {
    'fly-left':   'ppt-shape-fly-left',
    'fly-right':  'ppt-shape-fly-right',
    'fly-top':    'ppt-shape-fly-top',
    'fly-bottom': 'ppt-shape-fly-bottom',
    'zoom':       'ppt-shape-zoom',
    'bounce':     'ppt-shape-bounce',
    'spin':       'ppt-shape-spin',
};

/**
 * Opacity/clip-path effects: applied directly on the shape element.
 */
const DIRECT_ANIM: Record<string, string> = {
    'fade':     'ppt-shape-fade',
    'dissolve': 'ppt-shape-fade',
    'wipe-right': 'ppt-shape-wipe-right',
    'wipe-left':  'ppt-shape-wipe-left',
    'wipe-up':    'ppt-shape-wipe-up',
    'wipe-down':  'ppt-shape-wipe-down',
    'split-h':    'ppt-shape-split-h',
    'split-v':    'ppt-shape-split-v',
    'blinds-h':   'ppt-shape-blinds-h',
    'blinds-v':   'ppt-shape-blinds-v',
};

/**
 * Exit effects: reverse variants of entrance CSS animations.
 * Applied directly on the shape element and set visibility:hidden on completion.
 */
const EXIT_ANIM: Record<string, string> = {
    'fly-left':   'ppt-shape-exit-fly-left',
    'fly-right':  'ppt-shape-exit-fly-right',
    'fly-top':    'ppt-shape-exit-fly-top',
    'fly-bottom': 'ppt-shape-exit-fly-bottom',
    'zoom':       'ppt-shape-exit-zoom',
    'fade':       'ppt-shape-exit-fade',
    'dissolve':   'ppt-shape-exit-fade',
    'wipe-right': 'ppt-shape-exit-wipe-right',
    'wipe-left':  'ppt-shape-exit-wipe-left',
    'wipe-up':    'ppt-shape-exit-wipe-up',
    'wipe-down':  'ppt-shape-exit-wipe-down',
    'appear':     'ppt-shape-exit-fade',
};

/**
 * Emphasis effects: applied without hiding the shape first.
 */
const EMPHASIS_ANIM: Record<string, string> = {
    'spin':   'ppt-shape-emphasis-spin',
    'pulse':  'ppt-shape-emphasis-pulse',
    'bounce': 'ppt-shape-emphasis-bounce',
    'fade':   'ppt-shape-emphasis-fade',
};

interface AnimState {
    shapeEl: HTMLElement;
    wrapper: HTMLElement | null;
    anim: ShapeAnimation;
    played: boolean;
}

/**
 * AnimationPlayer — drives shape entrance/exit/emphasis animations in a rendered slide.
 *
 * Usage:
 * 1. Construct with the slide's animation list.
 * 2. Call `prepare(slideEl)` immediately after the slide HTML is inserted into the DOM.
 *    This hides all entrance-animated shapes.
 * 3. In PresentationMode: call `playStep(N)` on each user-click (step 0 plays on entry).
 *    In viewer mode: call `playAll()` to auto-play everything sequentially.
 */
export class AnimationPlayer {
    private states: AnimState[] = [];
    private readonly stepGroups = new Map<number, ShapeAnimation[]>();
    private readonly emphasisGroups = new Map<number, ShapeAnimation[]>();
    private readonly exitAnims: ShapeAnimation[] = [];
    private _totalClickSteps = 0;
    private _totalEmphasisSteps = 0;

    constructor(private readonly anims: ShapeAnimation[]) {
        for (const a of anims) {
            if (a.type === 'entrance') {
                const group = this.stepGroups.get(a.clickStep) ?? [];
                group.push(a);
                this.stepGroups.set(a.clickStep, group);
                this._totalClickSteps = Math.max(this._totalClickSteps, a.clickStep);
            } else if (a.type === 'emphasis') {
                const group = this.emphasisGroups.get(a.clickStep) ?? [];
                group.push(a);
                this.emphasisGroups.set(a.clickStep, group);
                this._totalEmphasisSteps = Math.max(this._totalEmphasisSteps, a.clickStep);
            } else if (a.type === 'exit') {
                this.exitAnims.push(a);
            }
        }
    }

    /** Total number of user-click steps required to exhaust all entrance animations. */
    get totalClickSteps(): number { return this._totalClickSteps; }

    /** Total number of click steps for emphasis animations. */
    get totalEmphasisSteps(): number { return this._totalEmphasisSteps; }

    /** True if this slide has any entrance animations to play. */
    get hasAnimations(): boolean { return this.stepGroups.size > 0; }

    /** True if this slide has exit animations to play before leaving. */
    get hasExitAnimations(): boolean { return this.exitAnims.length > 0; }

    /** True if this slide has emphasis animations. */
    get hasEmphasisAnimations(): boolean { return this.emphasisGroups.size > 0; }

    /**
     * Hides all entrance-animated shapes. Must be called right after the slide HTML
     * is inserted into the DOM so shapes start invisible before animating in.
     */
    prepare(slideEl: HTMLElement): void {
        this.states = [];
        for (const anim of this.anims) {
            const shapeEl = slideEl.querySelector<HTMLElement>(`[data-shape-id="${anim.shapeId}"]`);
            if (!shapeEl) continue;
            if (anim.type === 'entrance') {
                shapeEl.style.opacity = '0';
                shapeEl.style.visibility = 'hidden';
            }
            this.states.push({ shapeEl, wrapper: null, anim, played: false });
        }
    }

    /**
     * Triggers all entrance animations for the given click step.
     * Returns the approximate ms until all animations in this step complete.
     */
    playStep(step: number): number {
        const group = this.stepGroups.get(step) ?? [];
        let maxEnd = 0;
        for (const anim of group) {
            const state = this.states.find(s => s.anim === anim && !s.played);
            if (!state) continue;
            state.played = true;
            const end = anim.delay + anim.duration;
            if (end > maxEnd) maxEnd = end;
            if (anim.delay > 0) {
                setTimeout(() => this.triggerAnim(state), anim.delay);
            } else {
                this.triggerAnim(state);
            }
        }
        return maxEnd;
    }

    /**
     * Triggers all emphasis animations for the given click step.
     * Returns the approximate ms until all animations in this step complete.
     */
    playEmphasis(step: number): number {
        const group = this.emphasisGroups.get(step) ?? [];
        let maxEnd = 0;
        for (const anim of group) {
            const state = this.states.find(s => s.anim === anim && !s.played);
            if (!state) continue;
            state.played = true;
            const end = anim.delay + anim.duration;
            if (end > maxEnd) maxEnd = end;
            const trigger = () => this.triggerEmphasisAnim(state);
            if (anim.delay > 0) {
                setTimeout(trigger, anim.delay);
            } else {
                trigger();
            }
        }
        return maxEnd;
    }

    /**
     * Plays all exit animations and returns the total duration (ms) so callers can
     * wait before navigating away from the slide.
     */
    playExit(): number {
        let maxEnd = 0;
        for (const anim of this.exitAnims) {
            const state = this.states.find(s => s.anim === anim && !s.played);
            if (!state) continue;
            state.played = true;
            const end = anim.delay + anim.duration;
            if (end > maxEnd) maxEnd = end;
            const trigger = () => this.triggerExitAnim(state);
            if (anim.delay > 0) {
                setTimeout(trigger, anim.delay);
            } else {
                trigger();
            }
        }
        return maxEnd;
    }

    /**
     * Auto-plays ALL click steps in sequence with a gap between steps.
     * Suitable for the regular viewer (non-presentation) mode.
     */
    playAll(): void {
        const sortedSteps = [...this.stepGroups.keys()].sort((a, b) => a - b);
        let cursor = 0;
        for (const step of sortedSteps) {
            const baseDelay = cursor;
            const group = this.stepGroups.get(step) ?? [];
            let stepDur = 0;
            for (const anim of group) {
                const state = this.states.find(s => s.anim === anim && !s.played);
                if (!state) continue;
                state.played = true;
                const totalDelay = baseDelay + anim.delay;
                stepDur = Math.max(stepDur, anim.delay + anim.duration);
                setTimeout(() => this.triggerAnim(state), totalDelay);
            }
            cursor += stepDur + 350; // 350 ms gap between click steps in auto-play
        }
    }

    // ── Private helpers ──────────────────────────────────────────────────────

    private triggerAnim(state: AnimState): void {
        const { shapeEl, anim } = state;
        shapeEl.style.visibility = 'visible';

        if (anim.effect === 'appear') {
            shapeEl.style.opacity = '1';
            return;
        }

        const wrapperAnimName = WRAPPER_ANIM[anim.effect];
        if (wrapperAnimName) {
            this.applyWrapperAnim(state, wrapperAnimName, anim.duration);
            return;
        }

        const directAnimName = DIRECT_ANIM[anim.effect] ?? 'ppt-shape-fade';
        shapeEl.style.opacity = '';
        shapeEl.style.animation = `${directAnimName} ${anim.duration}ms ease-out both`;
    }

    private triggerEmphasisAnim(state: AnimState): void {
        const { shapeEl, anim } = state;
        const animName = EMPHASIS_ANIM[anim.effect] ?? 'ppt-shape-emphasis-pulse';
        // Remove and reapply so repeated clicks re-trigger the animation
        shapeEl.style.animation = '';
        void shapeEl.offsetWidth; // reflow
        shapeEl.style.animation = `${animName} ${anim.duration}ms ease-in-out`;
    }

    private triggerExitAnim(state: AnimState): void {
        const { shapeEl, anim } = state;
        const animName = EXIT_ANIM[anim.effect] ?? 'ppt-shape-exit-fade';
        shapeEl.style.animation = `${animName} ${anim.duration}ms ease-in both`;
        shapeEl.addEventListener('animationend', () => {
            shapeEl.style.visibility = 'hidden';
        }, { once: true });
    }

    /**
     * Wraps the shape in an absolutely positioned host element and applies the
     * movement animation to the host. The shape's own transform (rotation etc.)
     * is preserved because it sits inside the host.
     */
    private applyWrapperAnim(state: AnimState, animName: string, dur: number): void {
        const { shapeEl } = state;
        const parent = shapeEl.parentElement;
        if (!parent) {
            // Fallback: can't wrap — just fade in
            shapeEl.style.opacity = '';
            shapeEl.style.animation = `ppt-shape-fade ${dur}ms ease-out both`;
            return;
        }

        const host = document.createElement('div');
        host.className = 'shape-anim-host';
        // Mirror the shape's absolute position onto the wrapper
        host.style.cssText = [
            'position:absolute',
            `left:${shapeEl.style.left}`,
            `top:${shapeEl.style.top}`,
            `width:${shapeEl.style.width}`,
            `height:${shapeEl.style.height}`,
            'overflow:visible',
            'pointer-events:none',
        ].join(';');
        if (shapeEl.style.zIndex) host.style.zIndex = shapeEl.style.zIndex;

        parent.insertBefore(host, shapeEl);
        host.appendChild(shapeEl);
        state.wrapper = host;

        // Shape now fills the wrapper, keeping its own rotation
        shapeEl.style.left = '0';
        shapeEl.style.top = '0';
        shapeEl.style.width = '100%';
        shapeEl.style.height = '100%';
        shapeEl.style.zIndex = '';
        shapeEl.style.opacity = '1';

        host.style.animation = `${animName} ${dur}ms ease-out both`;
    }
}
