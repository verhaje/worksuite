/**
 * Tests for slide transitions (TransitionParser), shape animations (AnimationParser),
 * and the AnimationPlayer.
 */
import { describe, it, expect, beforeEach, vi } from 'vitest';
import { TransitionParser } from '../../src/slides/parsers/pptx/transition-parser';
import { AnimationParser } from '../../src/slides/parsers/pptx/animation-parser';
import { AnimationPlayer } from '../../src/slides/renderers/AnimationPlayer';
import type { ShapeAnimation } from '../../src/slides/types';

// ── Helpers ────────────────────────────────────────────────────────────────

function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

function makeTransitionXml(body: string, attrs = ''): string {
  return `<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
    <p:transition ${attrs}>${body}</p:transition>
  </root>`;
}

function makeAnim(overrides: Partial<ShapeAnimation> = {}): ShapeAnimation {
  return {
    shapeId: 1,
    type: 'entrance',
    effect: 'fade',
    duration: 500,
    delay: 0,
    clickStep: 0,
    ...overrides,
  };
}

// ── TransitionParser ────────────────────────────────────────────────────────

describe('TransitionParser', () => {
  const parser = new TransitionParser();

  it('returns null when no <p:transition> element', () => {
    const doc = parseXml('<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sp/></root>');
    expect(parser.parse(doc)).toBeNull();
  });

  it('parses a fade transition', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>', 'dur="700"'));
    const t = parser.parse(doc);
    expect(t).not.toBeNull();
    expect(t!.type).toBe('fade');
    expect(t!.duration).toBe(700);
    expect(t!.advanceOnClick).toBe(true);
    expect(t!.advanceAfterMs).toBeUndefined();
  });

  it('parses a push transition with direction', () => {
    const doc = parseXml(makeTransitionXml('<p:push dir="r"/>', 'dur="600"'));
    const t = parser.parse(doc);
    expect(t!.type).toBe('push');
    expect(t!.direction).toBe('r');
  });

  it('parses a cover transition with direction', () => {
    const doc = parseXml(makeTransitionXml('<p:cover dir="l"/>', 'dur="800"'));
    const t = parser.parse(doc);
    expect(t!.type).toBe('cover');
    expect(t!.direction).toBe('l');
  });

  it('parses a wipe transition', () => {
    const doc = parseXml(makeTransitionXml('<p:wipe dir="r"/>'));
    const t = parser.parse(doc);
    expect(t!.type).toBe('wipe');
    expect(t!.direction).toBe('r');
  });

  it('parses a zoom transition', () => {
    const doc = parseXml(makeTransitionXml('<p:zoom/>'));
    expect(parser.parse(doc)!.type).toBe('zoom');
  });

  it('parses a fly transition', () => {
    const doc = parseXml(makeTransitionXml('<p:fly dir="l"/>'));
    const t = parser.parse(doc);
    expect(t!.type).toBe('fly');
    expect(t!.direction).toBe('l');
  });

  it('parses a cut transition as type=none', () => {
    const doc = parseXml(makeTransitionXml('<p:cut/>'));
    const t = parser.parse(doc);
    expect(t!.type).toBe('none');
    expect(t!.duration).toBe(0);
  });

  it('falls back to fade for unknown transition type', () => {
    const doc = parseXml(makeTransitionXml('<p:unknownEffect/>', 'dur="500"'));
    expect(parser.parse(doc)!.type).toBe('fade');
  });

  it('respects advClick="0" — advanceOnClick should be false', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>', 'dur="500" advClick="0"'));
    expect(parser.parse(doc)!.advanceOnClick).toBe(false);
  });

  it('parses advTm for auto-advance', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>', 'dur="600" advTm="3000"'));
    expect(parser.parse(doc)!.advanceAfterMs).toBe(3000);
  });

  it('maps spd="slow" to 1200 ms', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>', 'spd="slow"'));
    expect(parser.parse(doc)!.duration).toBe(1200);
  });

  it('maps spd="fast" to 200 ms', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>', 'spd="fast"'));
    expect(parser.parse(doc)!.duration).toBe(200);
  });

  it('defaults spd to 600 ms when no speed/duration attribute', () => {
    const doc = parseXml(makeTransitionXml('<p:fade/>'));
    expect(parser.parse(doc)!.duration).toBe(600);
  });
});

// ── AnimationParser ─────────────────────────────────────────────────────────

describe('AnimationParser', () => {
  const parser = new AnimationParser();

  function makeTimingXml(clickGroups: string[]): string {
    const groups = clickGroups
      .map(g => `<p:par>${g}</p:par>`)
      .join('\n');
    return `<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:timing>
        <p:tnLst>
          <p:par>
            <p:cTn>
              <p:childTnLst>
                <p:seq>
                  <p:cTn nodeType="mainSeq">
                    <p:childTnLst>
                      ${groups}
                    </p:childTnLst>
                  </p:cTn>
                </p:seq>
              </p:childTnLst>
            </p:cTn>
          </p:par>
        </p:tnLst>
      </p:timing>
    </root>`;
  }

  function animGroup(shapeId: number, effect: string, dur = '500', delay = '0', presetClass = 'entr'): string {
    return `
      <p:par>
        <p:cTn presetClass="${presetClass}" presetID="10" dur="${dur}">
          <p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>
          <p:childTnLst>
            <p:par>
              <p:cTn>
                <p:childTnLst>
                  <p:animEffect filter="${effect}"/>
                  <p:set>
                    <p:cBhvr><p:tgtEl><p:spTgt spid="${shapeId}"/></p:tgtEl></p:cBhvr>
                  </p:set>
                </p:childTnLst>
              </p:cTn>
            </p:par>
          </p:childTnLst>
        </p:cTn>
      </p:par>`;
  }

  it('returns empty array when no <p:timing>', () => {
    const doc = parseXml('<root xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sp/></root>');
    expect(parser.parse(doc)).toEqual([]);
  });

  it('parses a single fade entrance on click step 0', () => {
    const doc = parseXml(makeTimingXml([animGroup(5, 'fade')]));
    const anims = parser.parse(doc);
    const fade = anims.find(a => a.shapeId === 5);
    expect(fade).toBeDefined();
    expect(fade!.type).toBe('entrance');
    expect(fade!.effect).toBe('fade');
    expect(fade!.clickStep).toBe(0);
    expect(fade!.duration).toBe(500);
  });

  it('assigns correct clickStep when multiple click groups', () => {
    const doc = parseXml(makeTimingXml([
      animGroup(1, 'fade'),
      animGroup(2, 'dissolve'),
      animGroup(3, 'zoom'),
    ]));
    const anims = parser.parse(doc);
    expect(anims.find(a => a.shapeId === 1)!.clickStep).toBe(0);
    expect(anims.find(a => a.shapeId === 2)!.clickStep).toBe(1);
    expect(anims.find(a => a.shapeId === 3)!.clickStep).toBe(2);
  });

  it('parses delay correctly', () => {
    const doc = parseXml(makeTimingXml([animGroup(7, 'fade', '800', '300')]));
    const a = parser.parse(doc)[0];
    expect(a.delay).toBe(300);
    expect(a.duration).toBe(800);
  });

  it('resolves fly-left from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(9, 'fly(left)')]));
    const a = parser.parse(doc).find(x => x.shapeId === 9);
    expect(a!.effect).toBe('fly-left');
  });

  it('resolves fly-right from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(10, 'fly(right)')]));
    expect(parser.parse(doc).find(x => x.shapeId === 10)!.effect).toBe('fly-right');
  });

  it('resolves fly-top from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(11, 'fly(top)')]));
    expect(parser.parse(doc).find(x => x.shapeId === 11)!.effect).toBe('fly-top');
  });

  it('resolves fly-bottom from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(12, 'fly(bottom)')]));
    expect(parser.parse(doc).find(x => x.shapeId === 12)!.effect).toBe('fly-bottom');
  });

  it('resolves zoom from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(13, 'zoom')]));
    expect(parser.parse(doc).find(x => x.shapeId === 13)!.effect).toBe('zoom');
  });

  it('resolves wipe(left) from filter string', () => {
    const doc = parseXml(makeTimingXml([animGroup(14, 'wipe(left)')]));
    // wipe going left = reveals from left = wipe-right in our system
    expect(parser.parse(doc).find(x => x.shapeId === 14)!.effect).toBe('wipe-right');
  });
});

// ── AnimationPlayer ─────────────────────────────────────────────────────────

function makeSlideEl(shapeIds: number[]): HTMLElement {
  const div = document.createElement('div');
  div.className = 'slide-wrapper';
  for (const id of shapeIds) {
    const shape = document.createElement('div');
    shape.className = 'slide-shape';
    shape.setAttribute('data-shape-id', String(id));
    shape.style.cssText = `position:absolute;left:10%;top:20%;width:30%;height:10%;`;
    div.appendChild(shape);
  }
  return div;
}

describe('AnimationPlayer', () => {
  // jsdom doesn't animate CSS, so we test the DOM state before/after prepare() and playStep()

  it('hasAnimations is false when no animations', () => {
    const player = new AnimationPlayer([]);
    expect(player.hasAnimations).toBe(false);
  });

  it('hasAnimations is true when entrance animations exist', () => {
    const player = new AnimationPlayer([makeAnim({ type: 'entrance' })]);
    expect(player.hasAnimations).toBe(true);
  });

  it('totalClickSteps is 0 when only step-0 animations', () => {
    const player = new AnimationPlayer([makeAnim({ clickStep: 0 })]);
    expect(player.totalClickSteps).toBe(0);
  });

  it('totalClickSteps reflects the highest clickStep', () => {
    const player = new AnimationPlayer([
      makeAnim({ clickStep: 0 }),
      makeAnim({ shapeId: 2, clickStep: 1 }),
      makeAnim({ shapeId: 3, clickStep: 3 }),
    ]);
    expect(player.totalClickSteps).toBe(3);
  });

  it('prepare() hides entrance-animated shapes', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 42 })]);
    const slide = makeSlideEl([42, 99]);
    player.prepare(slide);

    const animated = slide.querySelector<HTMLElement>('[data-shape-id="42"]')!;
    const other = slide.querySelector<HTMLElement>('[data-shape-id="99"]')!;

    expect(animated.style.opacity).toBe('0');
    expect(animated.style.visibility).toBe('hidden');
    // Non-animated shape should be unchanged
    expect(other.style.opacity).toBe('');
    expect(other.style.visibility).toBe('');
  });

  it('playStep() makes appear-effect shapes visible immediately', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 5, effect: 'appear', clickStep: 0 })]);
    const slide = makeSlideEl([5]);
    player.prepare(slide);
    player.playStep(0);

    const el = slide.querySelector<HTMLElement>('[data-shape-id="5"]')!;
    expect(el.style.visibility).toBe('visible');
    expect(el.style.opacity).toBe('1');
  });

  it('playStep() sets CSS animation for fade effect', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 6, effect: 'fade', clickStep: 0, duration: 300 })]);
    const slide = makeSlideEl([6]);
    player.prepare(slide);
    player.playStep(0);

    const el = slide.querySelector<HTMLElement>('[data-shape-id="6"]')!;
    expect(el.style.visibility).toBe('visible');
    expect(el.style.animation).toContain('ppt-shape-fade');
    expect(el.style.animation).toContain('300ms');
  });

  it('playStep() wraps shape for fly-left effect', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 7, effect: 'fly-left', clickStep: 0, duration: 400 })]);
    const slide = makeSlideEl([7]);
    player.prepare(slide);
    player.playStep(0);

    const host = slide.querySelector<HTMLElement>('.shape-anim-host');
    expect(host).not.toBeNull();
    expect(host!.style.animation).toContain('ppt-shape-fly-left');
    expect(host!.style.animation).toContain('400ms');
  });

  it('playStep() only plays the given step', async () => {
    const anims = [
      makeAnim({ shapeId: 1, effect: 'appear', clickStep: 0 }),
      makeAnim({ shapeId: 2, effect: 'appear', clickStep: 1 }),
    ];
    const player = new AnimationPlayer(anims);
    const slide = makeSlideEl([1, 2]);
    player.prepare(slide);
    player.playStep(0);

    const el1 = slide.querySelector<HTMLElement>('[data-shape-id="1"]')!;
    const el2 = slide.querySelector<HTMLElement>('[data-shape-id="2"]')!;
    // step 0 → shape 1 visible
    expect(el1.style.visibility).toBe('visible');
    // step 1 → shape 2 still hidden
    expect(el2.style.visibility).toBe('hidden');
  });

  it('playStep() does not re-trigger an already-played animation', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 10, effect: 'appear', clickStep: 0 })]);
    const slide = makeSlideEl([10]);
    player.prepare(slide);
    player.playStep(0);
    // Call again — should not throw and should be a no-op
    expect(() => player.playStep(0)).not.toThrow();
  });

  it('playStep() returns approximate end time (delay + duration)', () => {
    const player = new AnimationPlayer([
      makeAnim({ shapeId: 1, effect: 'fade', clickStep: 0, delay: 100, duration: 400 }),
    ]);
    const slide = makeSlideEl([1]);
    player.prepare(slide);
    const endMs = player.playStep(0);
    expect(endMs).toBe(500); // 100 + 400
  });

  it('playAll() auto-plays all steps without throwing', () => {
    vi.useFakeTimers();
    const anims = [
      makeAnim({ shapeId: 1, effect: 'appear', clickStep: 0 }),
      makeAnim({ shapeId: 2, effect: 'fade',   clickStep: 1 }),
    ];
    const player = new AnimationPlayer(anims);
    const slide = makeSlideEl([1, 2]);
    player.prepare(slide);
    expect(() => player.playAll()).not.toThrow();
    vi.useRealTimers();
  });

  it('gracefully handles a shapeId not found in DOM', () => {
    const player = new AnimationPlayer([makeAnim({ shapeId: 999, effect: 'fade' })]);
    const slide = makeSlideEl([]); // no shapes
    // prepare should not throw even if shape is missing
    expect(() => player.prepare(slide)).not.toThrow();
    expect(() => player.playStep(0)).not.toThrow();
  });
});

// ── Exit animations ─────────────────────────────────────────────────────────

describe('AnimationPlayer — exit animations', () => {
  function makeExitAnim(overrides: Partial<ShapeAnimation> = {}): ShapeAnimation {
    return {
      shapeId: 1,
      type: 'exit',
      effect: 'fade',
      duration: 500,
      delay: 0,
      clickStep: 0,
      ...overrides,
    };
  }

  it('hasExitAnimations is true when slide has exit animations', () => {
    const player = new AnimationPlayer([makeExitAnim()]);
    expect(player.hasExitAnimations).toBe(true);
  });

  it('hasExitAnimations is false when no exit animations', () => {
    const player = new AnimationPlayer([makeAnim()]);
    expect(player.hasExitAnimations).toBe(false);
  });

  it('exit-animated shapes are NOT hidden by prepare()', () => {
    const player = new AnimationPlayer([makeExitAnim({ shapeId: 20 })]);
    const slide = makeSlideEl([20]);
    player.prepare(slide);
    const el = slide.querySelector<HTMLElement>('[data-shape-id="20"]')!;
    // Exit shapes should remain visible — only entrance shapes get hidden
    expect(el.style.visibility).not.toBe('hidden');
  });

  it('playExit() applies exit animation CSS on the shape', () => {
    const player = new AnimationPlayer([makeExitAnim({ shapeId: 21, effect: 'fade', duration: 400 })]);
    const slide = makeSlideEl([21]);
    player.prepare(slide);
    player.playExit();
    const el = slide.querySelector<HTMLElement>('[data-shape-id="21"]')!;
    expect(el.style.animation).toContain('ppt-shape-exit-fade');
    expect(el.style.animation).toContain('400ms');
  });

  it('playExit() returns total animation duration', () => {
    const player = new AnimationPlayer([
      makeExitAnim({ shapeId: 22, effect: 'fade', duration: 300, delay: 100 }),
    ]);
    const slide = makeSlideEl([22]);
    player.prepare(slide);
    const dur = player.playExit();
    expect(dur).toBe(400); // 100 + 300
  });

  it('playExit() returns 0 when there are no exit animations', () => {
    const player = new AnimationPlayer([makeAnim()]);
    const slide = makeSlideEl([1]);
    player.prepare(slide);
    const dur = player.playExit();
    expect(dur).toBe(0);
  });
});

// ── Emphasis animations ──────────────────────────────────────────────────────

describe('AnimationPlayer — emphasis animations', () => {
  function makeEmphasis(overrides: Partial<ShapeAnimation> = {}): ShapeAnimation {
    return {
      shapeId: 1,
      type: 'emphasis',
      effect: 'pulse',
      duration: 600,
      delay: 0,
      clickStep: 1,
      ...overrides,
    };
  }

  it('hasEmphasisAnimations is true when slide has emphasis animations', () => {
    const player = new AnimationPlayer([makeEmphasis()]);
    expect(player.hasEmphasisAnimations).toBe(true);
  });

  it('hasEmphasisAnimations is false when no emphasis animations', () => {
    const player = new AnimationPlayer([makeAnim()]);
    expect(player.hasEmphasisAnimations).toBe(false);
  });

  it('totalEmphasisSteps reflects max clickStep of emphasis animations', () => {
    const player = new AnimationPlayer([
      makeEmphasis({ clickStep: 1 }),
      makeEmphasis({ shapeId: 2, clickStep: 3 }),
    ]);
    expect(player.totalEmphasisSteps).toBe(3);
  });

  it('emphasis shapes are NOT hidden by prepare()', () => {
    const player = new AnimationPlayer([makeEmphasis({ shapeId: 30 })]);
    const slide = makeSlideEl([30]);
    player.prepare(slide);
    const el = slide.querySelector<HTMLElement>('[data-shape-id="30"]')!;
    expect(el.style.visibility).not.toBe('hidden');
  });

  it('playEmphasis() applies emphasis animation CSS on the shape', () => {
    const player = new AnimationPlayer([makeEmphasis({ shapeId: 31, effect: 'pulse', clickStep: 1, duration: 600 })]);
    const slide = makeSlideEl([31]);
    player.prepare(slide);
    player.playEmphasis(1);
    const el = slide.querySelector<HTMLElement>('[data-shape-id="31"]')!;
    expect(el.style.animation).toContain('ppt-shape-emphasis-pulse');
    expect(el.style.animation).toContain('600ms');
  });

  it('playEmphasis() returns total animation duration', () => {
    const player = new AnimationPlayer([
      makeEmphasis({ shapeId: 32, effect: 'spin', clickStep: 1, duration: 800, delay: 200 }),
    ]);
    const slide = makeSlideEl([32]);
    player.prepare(slide);
    const dur = player.playEmphasis(1);
    expect(dur).toBe(1000); // 200 + 800
  });

  it('playEmphasis() returns 0 when step has no emphasis animations', () => {
    const player = new AnimationPlayer([makeEmphasis({ clickStep: 2 })]);
    const slide = makeSlideEl([1]);
    player.prepare(slide);
    const dur = player.playEmphasis(99);
    expect(dur).toBe(0);
  });
});
