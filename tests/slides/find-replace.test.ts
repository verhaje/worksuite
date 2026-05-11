// find-replace.test.ts — Tests for SlidesFindReplaceDialog

import { describe, it, expect, beforeEach } from 'vitest';
import { SlidesFindReplaceDialog, applyStringReplace } from '../../src/slides/ui/SlidesFindReplaceDialog';
import type { SlidesFindReplaceCallbacks } from '../../src/slides/ui/SlidesFindReplaceDialog';

// ─── Helpers ────────────────────────────────────────────────────────────────

type RunStore = Record<string, string>; // "slideIdx.shapeIdx.paraIdx.runIdx" → text

function makeCallbacks(
  runStore: RunStore,
  slideCount: number,
  editMode = true,
): SlidesFindReplaceCallbacks & {
  replaced: Array<{ slideIdx: number; shapeIdx: number; paraIdx: number; runIdx: number; newText: string }>;
  navigated: number[];
} {
  const replaced: Array<{ slideIdx: number; shapeIdx: number; paraIdx: number; runIdx: number; newText: string }> = [];
  const navigated: number[] = [];
  const store = { ...runStore };

  const key = (si: number, sh: number, p: number, r: number) => `${si}.${sh}.${p}.${r}`;

  const cb: SlidesFindReplaceCallbacks = {
    getSlideCount: () => slideCount,

    iterateSlideRuns: (slideIdx, callback) => {
      for (const k of Object.keys(store)) {
        const [si, sh, p, r] = k.split('.').map(Number);
        if (si === slideIdx && store[k]) callback(sh, p, r, store[k]);
      }
    },

    getRunText: (slideIdx, shapeIdx, paraIdx, runIdx) =>
      store[key(slideIdx, shapeIdx, paraIdx, runIdx)] ?? '',

    onReplace: (slideIdx, shapeIdx, paraIdx, runIdx, newText) => {
      replaced.push({ slideIdx, shapeIdx, paraIdx, runIdx, newText });
      store[key(slideIdx, shapeIdx, paraIdx, runIdx)] = newText;
    },

    onNavigate: (slideIdx) => navigated.push(slideIdx),

    isEditMode: () => editMode,
  };

  return Object.assign(cb, { replaced, navigated });
}

function openDialog(
  dlg: SlidesFindReplaceDialog,
  runStore: RunStore,
  slideCount: number,
  mode: 'find' | 'replace' = 'find',
  editMode = true,
) {
  const cb = makeCallbacks(runStore, slideCount, editMode);
  dlg.open(mode, cb);
  return { cb };
}

function typeSearch(query: string): void {
  const input = document.querySelector('.fr-search-input') as HTMLInputElement;
  input.value = query;
  input.dispatchEvent(new Event('input'));
}

function clickNext(): void {
  (document.querySelector('.fr-next-btn') as HTMLButtonElement).click();
}

function clickPrev(): void {
  (document.querySelector('.fr-prev-btn') as HTMLButtonElement).click();
}

function clickReplaceOne(): void {
  (document.querySelector('.fr-rep-one-btn') as HTMLButtonElement).click();
}

function clickReplaceAll(): void {
  (document.querySelector('.fr-rep-all-btn') as HTMLButtonElement).click();
}

function getCountText(): string {
  return (document.querySelector('.fr-count') as HTMLElement).textContent ?? '';
}

// ─── Test suite ───────────────────────────────────────────────────────────────

describe('SlidesFindReplaceDialog', () => {
  let dlg: SlidesFindReplaceDialog;

  beforeEach(() => {
    document.body.innerHTML = '';
    dlg = new SlidesFindReplaceDialog();
  });

  // ────────────── Lifecycle ────────────────────────────────────────────────

  it('appends panel to body on open', () => {
    openDialog(dlg, {}, 1);
    expect(document.querySelector('.fr-panel')).not.toBeNull();
    expect(dlg.isOpen()).toBe(true);
  });

  it('removes panel on close', () => {
    openDialog(dlg, {}, 1);
    dlg.close();
    expect(document.querySelector('.fr-panel')).toBeNull();
    expect(dlg.isOpen()).toBe(false);
  });

  it('does not duplicate panel when opened twice', () => {
    openDialog(dlg, {}, 1);
    openDialog(dlg, {}, 1);
    expect(document.querySelectorAll('.fr-panel').length).toBe(1);
  });

  it('× button closes dialog', () => {
    openDialog(dlg, {}, 1);
    (document.querySelector('.fr-close-btn') as HTMLButtonElement).click();
    expect(dlg.isOpen()).toBe(false);
  });

  it('Escape closes dialog', () => {
    openDialog(dlg, {}, 1);
    document.querySelector('.fr-panel')!.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }),
    );
    expect(dlg.isOpen()).toBe(false);
  });

  it('hides replace row in find mode', () => {
    openDialog(dlg, {}, 1, 'find');
    expect((document.querySelector('.fr-replace-row') as HTMLElement).hidden).toBe(true);
  });

  it('shows replace row in replace mode', () => {
    openDialog(dlg, {}, 1, 'replace');
    expect((document.querySelector('.fr-replace-row') as HTMLElement).hidden).toBe(false);
  });

  // ────────────── Cross-slide search ──────────────────────────────────────

  it('finds runs across multiple slides', () => {
    openDialog(dlg, {
      '0.0.0.0': 'Hello',
      '1.0.0.0': 'Hello',
      '2.0.0.0': 'World',
    }, 3);
    typeSearch('hello');
    expect(getCountText()).toContain('of 2');
  });

  it('shows No results when nothing matches', () => {
    openDialog(dlg, { '0.0.0.0': 'Hello' }, 1);
    typeSearch('xyz');
    expect(getCountText()).toBe('No results');
  });

  it('case-sensitive search respects Match case checkbox', () => {
    openDialog(dlg, { '0.0.0.0': 'Hello', '1.0.0.0': 'hello' }, 2);
    typeSearch('hello');
    (document.querySelector('.fr-case-cb') as HTMLInputElement).click();
    expect(getCountText()).toContain('of 1');
  });

  it('whole-run match doesn\'t match partial', () => {
    openDialog(dlg, { '0.0.0.0': 'Hello World', '1.0.0.0': 'Hello' }, 2);
    typeSearch('Hello');
    (document.querySelector('.fr-whole-cb') as HTMLInputElement).click();
    expect(getCountText()).toContain('of 1');
  });

  // ────────────── Navigation ───────────────────────────────────────────────

  it('navigates to the correct slide on next', () => {
    const { cb } = openDialog(dlg, {
      '0.0.0.0': 'test',
      '2.0.0.0': 'test',
    }, 3);
    typeSearch('test');
    clickNext(); // already at index 0, move to 1 (slide 2)
    expect(cb.navigated).toContain(2);
  });

  it('wraps forward through all matches', () => {
    openDialog(dlg, { '0.0.0.0': 'a', '1.0.0.0': 'a' }, 2);
    typeSearch('a');
    clickNext(); // → index 1
    clickNext(); // → wraps to index 0
    expect(getCountText()).toContain('1 of 2');
  });

  it('wraps backward', () => {
    openDialog(dlg, { '0.0.0.0': 'a', '1.0.0.0': 'a' }, 2);
    typeSearch('a');
    clickPrev(); // wraps to last (index 1 = slide 1)
    expect(getCountText()).toContain('2 of 2');
  });

  // ────────────── Replace ───────────────────────────────────────────────────

  it('replace one mutates the correct run text', () => {
    const { cb } = openDialog(dlg, { '0.0.0.0': 'hello world' }, 1, 'replace');
    typeSearch('hello');
    (document.querySelector('.fr-replace-input') as HTMLInputElement).value = 'hi';
    clickReplaceOne();
    expect(cb.replaced).toHaveLength(1);
    expect(cb.replaced[0]).toMatchObject({ slideIdx: 0, shapeIdx: 0, paraIdx: 0, runIdx: 0, newText: 'hi world' });
  });

  it('replace all replaces every match across slides', () => {
    const { cb } = openDialog(dlg, {
      '0.0.0.0': 'foo',
      '1.0.0.0': 'foo baz',
    }, 2, 'replace');
    typeSearch('foo');
    (document.querySelector('.fr-replace-input') as HTMLInputElement).value = 'bar';
    clickReplaceAll();
    expect(cb.replaced).toHaveLength(2);
  });

  it('does not replace in read-only mode', () => {
    const { cb } = openDialog(dlg, { '0.0.0.0': 'hello' }, 1, 'replace', false);
    typeSearch('hello');
    (document.querySelector('.fr-replace-input') as HTMLInputElement).value = 'world';
    clickReplaceOne();
    expect(cb.replaced).toHaveLength(0);
  });

  it('replace all does nothing in read-only mode', () => {
    const { cb } = openDialog(dlg, { '0.0.0.0': 'hello' }, 1, 'replace', false);
    typeSearch('hello');
    (document.querySelector('.fr-replace-input') as HTMLInputElement).value = 'world';
    clickReplaceAll();
    expect(cb.replaced).toHaveLength(0);
  });

  it('onNavigate is called with the slide index of the active match', () => {
    const { cb } = openDialog(dlg, {
      '0.0.0.0': 'text',
      '2.0.0.0': 'text',
    }, 3);
    typeSearch('text');
    clickNext(); // move from match at slide 0 to next (slide 2)
    expect(cb.navigated).toContain(2);
  });
});

// ─── applyStringReplace unit tests ──────────────────────────────────────────

describe('applyStringReplace (slides)', () => {
  it('case-insensitive replace', () => {
    expect(applyStringReplace('Hello', 'hello', 'Hi', false, false)).toBe('Hi');
  });

  it('case-sensitive replace no-op', () => {
    expect(applyStringReplace('Hello', 'hello', 'Hi', true, false)).toBe('Hello');
  });

  it('whole-run exact match', () => {
    expect(applyStringReplace('foo', 'foo', 'bar', false, true)).toBe('bar');
    expect(applyStringReplace('foobar', 'foo', 'bar', false, true)).toBe('foobar');
  });

  it('empty search returns original', () => {
    expect(applyStringReplace('hello', '', 'x', false, false)).toBe('hello');
  });
});
