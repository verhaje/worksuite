// find-replace.test.ts — Tests for WordFindReplaceDialog

import { describe, it, expect, beforeEach } from 'vitest';
import { WordFindReplaceDialog, applyStringReplace } from '../../src/word/ui/WordFindReplaceDialog';
import type { WordFindReplaceCallbacks } from '../../src/word/ui/WordFindReplaceDialog';

// ─── Helpers ────────────────────────────────────────────────────────────────

/**
 * Build callbacks from a simple run map:
 *   { "0.0": "Hello", "1.0": "World" }
 */
function makeCallbacks(
  runs: Record<string, string>,
  editMode = true,
): WordFindReplaceCallbacks & {
  replaced: Array<{ path: readonly number[]; newText: string }>;
  navigated: Array<readonly number[]>;
} {
  const replaced: Array<{ path: readonly number[]; newText: string }> = [];
  const navigated: Array<readonly number[]> = [];
  // Mutable copy so onReplace updates take effect
  const store = { ...runs };

  const cb: WordFindReplaceCallbacks = {
    iterateRuns(callback) {
      for (const key of Object.keys(store)) {
        const path = key.split('.').map(Number);
        if (store[key]) callback(path, store[key]);
      }
    },
    getRunText: (path) => store[path.join('.')] ?? '',
    onReplace: (path, newText) => {
      replaced.push({ path, newText });
      store[path.join('.')] = newText;
    },
    onNavigate: (path) => navigated.push(path),
    isEditMode: () => editMode,
  };

  return Object.assign(cb, { replaced, navigated });
}

/** Open dialog with callbacks and a container, return the panel element. */
function openDialog(
  dlg: WordFindReplaceDialog,
  runs: Record<string, string>,
  mode: 'find' | 'replace' = 'find',
  editMode = true,
) {
  const cb = makeCallbacks(runs, editMode);
  const container = document.createElement('div');
  dlg.open(mode, cb, container);
  return { cb, container };
}

function typeSearch(dlg: WordFindReplaceDialog, query: string): void {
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

// ─── Test suite ──────────────────────────────────────────────────────────────

describe('WordFindReplaceDialog', () => {
  let dlg: WordFindReplaceDialog;

  beforeEach(() => {
    document.body.innerHTML = '';
    dlg = new WordFindReplaceDialog();
  });

  // ────────────────────────── Lifecycle ────────────────────────────────────

  it('appends panel to body on open', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    expect(document.querySelector('.fr-panel')).not.toBeNull();
    expect(dlg.isOpen()).toBe(true);
  });

  it('removes panel from body on close', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    dlg.close();
    expect(document.querySelector('.fr-panel')).toBeNull();
    expect(dlg.isOpen()).toBe(false);
  });

  it('does not add a second panel when opened twice', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    openDialog(dlg, { '0.0': 'Hello' });
    expect(document.querySelectorAll('.fr-panel').length).toBe(1);
  });

  it('closes when × button is clicked', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    (document.querySelector('.fr-close-btn') as HTMLButtonElement).click();
    expect(dlg.isOpen()).toBe(false);
  });

  it('closes when Escape is pressed inside the panel', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    document.querySelector('.fr-panel')!.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }),
    );
    expect(dlg.isOpen()).toBe(false);
  });

  it('hides replace row in find mode', () => {
    openDialog(dlg, {}, 'find');
    const row = document.querySelector('.fr-replace-row') as HTMLElement;
    expect(row.hidden).toBe(true);
  });

  it('shows replace row in replace mode', () => {
    openDialog(dlg, {}, 'replace');
    const row = document.querySelector('.fr-replace-row') as HTMLElement;
    expect(row.hidden).toBe(false);
  });

  // ────────────────────────── Search / count ──────────────────────────────

  it('shows correct match count', () => {
    openDialog(dlg, { '0.0': 'Hello', '1.0': 'hello', '2.0': 'World' });
    typeSearch(dlg, 'hello');
    expect(getCountText()).toContain('of 2');
  });

  it('is case-insensitive by default', () => {
    openDialog(dlg, { '0.0': 'Hello', '1.0': 'HELLO', '2.0': 'world' });
    typeSearch(dlg, 'hello');
    expect(getCountText()).toContain('of 2');
  });

  it('is case-sensitive when Match case is checked', () => {
    openDialog(dlg, { '0.0': 'Hello', '1.0': 'HELLO', '2.0': 'hello' });
    typeSearch(dlg, 'hello');
    (document.querySelector('.fr-case-cb') as HTMLInputElement).click();
    expect(getCountText()).toContain('of 1');
  });

  it('shows "No results" when nothing matches', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    typeSearch(dlg, 'xyz');
    expect(getCountText()).toBe('No results');
  });

  it('whole-run mode only matches full run text', () => {
    openDialog(dlg, { '0.0': 'Hello World', '1.0': 'Hello' });
    typeSearch(dlg, 'Hello');
    (document.querySelector('.fr-whole-cb') as HTMLInputElement).click();
    expect(getCountText()).toContain('of 1');
  });

  it('clears count when search text is empty', () => {
    openDialog(dlg, { '0.0': 'Hello' });
    typeSearch(dlg, 'Hello');
    typeSearch(dlg, '');
    expect(getCountText()).toBe('');
  });

  // ────────────────────────── Navigation ──────────────────────────────────

  it('calls onNavigate when next is clicked', () => {
    const { cb } = openDialog(dlg, { '0.0': 'test', '1.0': 'test' });
    typeSearch(dlg, 'test');
    clickNext();
    expect(cb.navigated.length).toBeGreaterThan(0);
  });

  it('wraps around forward', () => {
    openDialog(dlg, { '0.0': 'test', '1.0': 'test' });
    typeSearch(dlg, 'test');
    clickNext(); // → index 1
    clickNext(); // → wraps to index 0
    expect(getCountText()).toContain('1 of 2');
  });

  it('wraps around backward', () => {
    openDialog(dlg, { '0.0': 'test', '1.0': 'test' });
    typeSearch(dlg, 'test');
    // active is at index 0 (set by runSearch), go prev → wraps to last
    clickPrev();
    expect(getCountText()).toContain('2 of 2');
  });

  it('Enter key navigates to next', () => {
    const { cb } = openDialog(dlg, { '0.0': 'test', '1.0': 'test' });
    typeSearch(dlg, 'test');
    const input = document.querySelector('.fr-search-input') as HTMLInputElement;
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    expect(cb.navigated.length).toBeGreaterThan(0);
  });

  it('Shift+Enter navigates to prev', () => {
    const { cb } = openDialog(dlg, { '0.0': 'test', '1.0': 'test' });
    typeSearch(dlg, 'test');
    clickNext(); // move to index 1 first
    const navCountBefore = cb.navigated.length;
    const input = document.querySelector('.fr-search-input') as HTMLInputElement;
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', shiftKey: true, bubbles: true }));
    expect(cb.navigated.length).toBeGreaterThan(navCountBefore);
  });

  // ────────────────────────── Replace ─────────────────────────────────────

  it('replace one calls onReplace with correct new text', () => {
    const { cb } = openDialog(dlg, { '0.0': 'hello world' }, 'replace');
    typeSearch(dlg, 'hello');
    const replaceInput = document.querySelector('.fr-replace-input') as HTMLInputElement;
    replaceInput.value = 'hi';
    clickReplaceOne();
    expect(cb.replaced).toHaveLength(1);
    expect(cb.replaced[0].newText).toBe('hi world');
  });

  it('replace all replaces all matches', () => {
    const { cb } = openDialog(
      dlg,
      { '0.0': 'foo bar', '1.0': 'foo baz' },
      'replace',
    );
    typeSearch(dlg, 'foo');
    const replaceInput = document.querySelector('.fr-replace-input') as HTMLInputElement;
    replaceInput.value = 'qux';
    clickReplaceAll();
    expect(cb.replaced).toHaveLength(2);
    expect(cb.replaced.every((r) => r.newText.startsWith('qux'))).toBe(true);
  });

  it('does not replace when not in edit mode', () => {
    const { cb } = openDialog(dlg, { '0.0': 'hello' }, 'replace', false);
    typeSearch(dlg, 'hello');
    const replaceInput = document.querySelector('.fr-replace-input') as HTMLInputElement;
    replaceInput.value = 'world';
    clickReplaceOne();
    expect(cb.replaced).toHaveLength(0);
  });

  it('replace all does nothing in read-only mode', () => {
    const { cb } = openDialog(dlg, { '0.0': 'hello', '1.0': 'hello' }, 'replace', false);
    typeSearch(dlg, 'hello');
    const replaceInput = document.querySelector('.fr-replace-input') as HTMLInputElement;
    replaceInput.value = 'world';
    clickReplaceAll();
    expect(cb.replaced).toHaveLength(0);
  });

  it('replace whole run', () => {
    const { cb } = openDialog(dlg, { '0.0': 'hello', '1.0': 'hello world' }, 'replace');
    typeSearch(dlg, 'hello');
    (document.querySelector('.fr-whole-cb') as HTMLInputElement).click();
    const replaceInput = document.querySelector('.fr-replace-input') as HTMLInputElement;
    replaceInput.value = 'hi';
    clickReplaceAll();
    // Only exact match should be replaced
    expect(cb.replaced).toHaveLength(1);
    expect(cb.replaced[0].newText).toBe('hi');
  });
});

// ─── applyStringReplace unit tests ──────────────────────────────────────────

describe('applyStringReplace', () => {
  it('case-insensitive substring replace', () => {
    expect(applyStringReplace('Hello World', 'hello', 'Hi', false, false)).toBe('Hi World');
  });

  it('case-sensitive substring replace', () => {
    expect(applyStringReplace('Hello World', 'Hello', 'Hi', true, false)).toBe('Hi World');
    expect(applyStringReplace('Hello World', 'hello', 'Hi', true, false)).toBe('Hello World');
  });

  it('whole-run exact match', () => {
    expect(applyStringReplace('hello', 'hello', 'world', false, true)).toBe('world');
    expect(applyStringReplace('hello world', 'hello', 'world', false, true)).toBe('hello world');
  });

  it('returns original when search is empty', () => {
    expect(applyStringReplace('hello', '', 'x', false, false)).toBe('hello');
  });

  it('replaces all occurrences', () => {
    expect(applyStringReplace('aaa', 'a', 'b', true, false)).toBe('bbb');
  });
});
