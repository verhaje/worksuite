// find-replace.test.ts — Tests for FindReplaceDialog search & replace logic

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { FindReplaceDialog } from '../../src/spreadsheet/ui/FindReplaceDialog';
import type { FindReplaceCallbacks } from '../../src/spreadsheet/ui/FindReplaceDialog';

// ─── Minimal DOM helpers ────────────────────────────────────────────────────

/** Build a FindReplaceCallbacks from a simple cell map. */
function makeCallbacks(
  cells: Record<string, Record<string, string>>, // { sheetName → { "row-col" → raw } }
  activeSheet: string,
  editMode = true,
  opts: Partial<FindReplaceCallbacks> = {},
): FindReplaceCallbacks {
  const sheetNames = Object.keys(cells);
  const replaced: Array<{ sheetName: string; row: number; col: number; newRaw: string }> = [];
  const navigated: Array<{ sheetName: string; row: number; col: number }> = [];

  const cb: FindReplaceCallbacks = {
    getSheetNames: () => sheetNames,
    getActiveSheetName: () => activeSheet,
    isEditMode: () => editMode,
    iterateCells: (sheetName, callback) => {
      const store = cells[sheetName] ?? {};
      for (const key of Object.keys(store)) {
        const [rStr, cStr] = key.split('-');
        callback(Number(rStr), Number(cStr), store[key]);
      }
    },
    getCellRaw: (sheetName, row, col) => {
      return cells[sheetName]?.[`${row}-${col}`] ?? '';
    },
    onNavigate: async (sheetName, row, col) => {
      navigated.push({ sheetName, row, col });
    },
    onReplace: (sheetName, row, col, newRaw) => {
      replaced.push({ sheetName, row, col, newRaw });
      // Update the in-memory cell so re-searches see the new value
      if (cells[sheetName]) cells[sheetName][`${row}-${col}`] = newRaw;
    },
    ...opts,
  };

  // Attach replacements/navigated arrays to cb for assertions
  (cb as any)._replaced = replaced;
  (cb as any)._navigated = navigated;
  return cb;
}

function makeTableContainer(): HTMLElement {
  const el = document.createElement('div');
  el.className = 'table-container';
  return el;
}

// ─── Helpers to drive the dialog ────────────────────────────────────────────

function searchInput(dlg: FindReplaceDialog): HTMLInputElement {
  return (dlg as any).panel.querySelector('.fr-search-input') as HTMLInputElement;
}
function replaceInput(dlg: FindReplaceDialog): HTMLInputElement {
  return (dlg as any).panel.querySelector('.fr-replace-input') as HTMLInputElement;
}
function countEl(dlg: FindReplaceDialog): HTMLElement {
  return (dlg as any).panel.querySelector('.fr-count') as HTMLElement;
}
function caseCheck(dlg: FindReplaceDialog): HTMLInputElement {
  return (dlg as any).panel.querySelector('.fr-case-cb') as HTMLInputElement;
}
function wholeCheck(dlg: FindReplaceDialog): HTMLInputElement {
  return (dlg as any).panel.querySelector('.fr-whole-cb') as HTMLInputElement;
}
function nextBtn(dlg: FindReplaceDialog): HTMLButtonElement {
  return (dlg as any).panel.querySelector('.fr-next-btn') as HTMLButtonElement;
}
function prevBtn(dlg: FindReplaceDialog): HTMLButtonElement {
  return (dlg as any).panel.querySelector('.fr-prev-btn') as HTMLButtonElement;
}
function closeBtn(dlg: FindReplaceDialog): HTMLButtonElement {
  return (dlg as any).panel.querySelector('.fr-close-btn') as HTMLButtonElement;
}
function repOneBtn(dlg: FindReplaceDialog): HTMLButtonElement {
  return (dlg as any).panel.querySelector('.fr-rep-one-btn') as HTMLButtonElement;
}
function repAllBtn(dlg: FindReplaceDialog): HTMLButtonElement {
  return (dlg as any).panel.querySelector('.fr-rep-all-btn') as HTMLButtonElement;
}

function typeSearch(dlg: FindReplaceDialog, text: string): void {
  const inp = searchInput(dlg);
  inp.value = text;
  inp.dispatchEvent(new Event('input'));
}

// ─── Tests ──────────────────────────────────────────────────────────────────

describe('FindReplaceDialog – lifecycle', () => {
  it('opens and closes', () => {
    const dlg = new FindReplaceDialog();
    const cb = makeCallbacks({}, 'Sheet1');
    const tc = makeTableContainer();
    expect(dlg.isOpen()).toBe(false);
    dlg.open('find', cb, tc);
    expect(dlg.isOpen()).toBe(true);
    dlg.close();
    expect(dlg.isOpen()).toBe(false);
  });

  it('panel appears in document.body when open', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    expect(document.body.querySelector('.fr-panel')).not.toBeNull();
    dlg.close();
    expect(document.body.querySelector('.fr-panel')).toBeNull();
  });

  it('re-open focuses search input without duplicating panel', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    expect(document.body.querySelectorAll('.fr-panel')).toHaveLength(1);
    dlg.close();
  });

  it('Escape key closes the panel', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    const panel = (dlg as any).panel as HTMLElement;
    panel.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    expect(dlg.isOpen()).toBe(false);
  });

  it('close button closes the panel', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    closeBtn(dlg).click();
    expect(dlg.isOpen()).toBe(false);
  });

  it('replace row is hidden in find mode', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    const row = (dlg as any).panel.querySelector('.fr-replace-row') as HTMLElement;
    expect(row.hidden).toBe(true);
    dlg.close();
  });

  it('replace row is visible in replace mode', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('replace', makeCallbacks({}, 'Sheet1'), makeTableContainer());
    const row = (dlg as any).panel.querySelector('.fr-replace-row') as HTMLElement;
    expect(row.hidden).toBe(false);
    dlg.close();
  });
});

// ─── Search: basic matching ──────────────────────────────────────────────────

describe('FindReplaceDialog – search', () => {
  const cells = {
    Sheet1: {
      '1-1': 'apple',
      '1-2': 'banana',
      '2-1': 'Apple Cider',
      '2-2': '100',
      '3-1': '=SUM(A1:A2)',
    },
    Sheet2: {
      '1-1': 'pear',
      '1-2': 'apple juice',
    },
  };

  it('finds matches across all sheets', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'apple');
    const matches: FindMatch[] = (dlg as any).matches;
    // "apple" (Sheet1, 1-1), "Apple Cider" (Sheet1, 2-1 - case insensitive by default), "apple juice" (Sheet2, 1-2)
    expect(matches.length).toBe(3);
    dlg.close();
  });

  it('shows "No results" when nothing matches', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'zzz_not_found');
    expect(countEl(dlg).textContent).toBe('No results');
    dlg.close();
  });

  it('shows count when matches found', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'apple');
    // Count shows "N of M"
    expect(countEl(dlg).textContent).toMatch(/\d+ of \d+/);
    dlg.close();
  });

  it('case-sensitive mode excludes different-case matches', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    caseCheck(dlg).checked = true;
    caseCheck(dlg).dispatchEvent(new Event('change'));
    typeSearch(dlg, 'apple');
    const matches: FindMatch[] = (dlg as any).matches;
    // Only lowercase 'apple' in Sheet1-1-1 and Sheet2-1-2 match (not 'Apple Cider')
    expect(matches.every(m => {
      const raw = cells[m.sheetName as keyof typeof cells]?.[`${m.row}-${m.col}`] ?? '';
      return raw.includes('apple'); // must contain exact-case 'apple'
    })).toBe(true);
    dlg.close();
  });

  it('whole-cell mode only matches exact cell content', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    wholeCheck(dlg).checked = true;
    wholeCheck(dlg).dispatchEvent(new Event('change'));
    typeSearch(dlg, 'apple');
    const matches: FindMatch[] = (dlg as any).matches;
    // Only Sheet1 row1 col1 "apple" matches exactly; "Apple Cider" and "apple juice" do not
    expect(matches.length).toBe(1);
    expect(matches[0]).toMatchObject({ sheetName: 'Sheet1', row: 1, col: 1 });
    dlg.close();
  });

  it('whole-cell + case-sensitive are combined', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    caseCheck(dlg).checked = true;
    wholeCheck(dlg).checked = true;
    caseCheck(dlg).dispatchEvent(new Event('change'));
    typeSearch(dlg, 'apple');
    const matches: FindMatch[] = (dlg as any).matches;
    expect(matches.length).toBe(1);
    dlg.close();
  });

  it('empty search clears matches', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'apple');
    typeSearch(dlg, '');
    expect((dlg as any).matches.length).toBe(0);
    dlg.close();
  });

  it('searches formula text for formula cells', () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'SUM');
    const matches: FindMatch[] = (dlg as any).matches;
    expect(matches.some(m => m.sheetName === 'Sheet1' && m.row === 3 && m.col === 1)).toBe(true);
    dlg.close();
  });
});

// ─── Navigation ──────────────────────────────────────────────────────────────

describe('FindReplaceDialog – navigation', () => {
  const cells = {
    Sheet1: {
      '1-1': 'foo',
      '2-1': 'foo',
      '3-1': 'foo',
    },
  };

  it('next button advances through matches', async () => {
    const dlg = new FindReplaceDialog();
    const cb = makeCallbacks(structuredClone(cells), 'Sheet1');
    dlg.open('find', cb, makeTableContainer());
    typeSearch(dlg, 'foo');
    expect((dlg as any).activeIndex).toBe(0);
    nextBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 1);
    nextBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 2);
    dlg.close();
  });

  it('next wraps around to first match', async () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'foo');
    // Advance to end
    nextBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 1);
    nextBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 2);
    // Wrap around
    nextBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 0);
    dlg.close();
  });

  it('prev button goes backwards', async () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'foo');
    // Start at 0, go prev → wraps to last (2)
    prevBtn(dlg).click();
    await vi.waitFor(() => (dlg as any).activeIndex === 2);
    dlg.close();
  });

  it('navigated callback is called with correct coordinates', async () => {
    const cb = makeCallbacks(structuredClone(cells), 'Sheet1');
    const dlg = new FindReplaceDialog();
    dlg.open('find', cb, makeTableContainer());
    typeSearch(dlg, 'foo');
    nextBtn(dlg).click();
    await vi.waitFor(() => (cb as any)._navigated.length > 0);
    const nav = (cb as any)._navigated[0];
    expect(nav).toHaveProperty('sheetName', 'Sheet1');
    expect(nav).toHaveProperty('row');
    expect(nav).toHaveProperty('col');
    dlg.close();
  });

  it('Enter key on search input advances to next', async () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'foo');
    const inp = searchInput(dlg);
    inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
    await vi.waitFor(() => (dlg as any).activeIndex === 1);
    dlg.close();
  });

  it('Shift+Enter on search input goes to previous', async () => {
    const dlg = new FindReplaceDialog();
    dlg.open('find', makeCallbacks(structuredClone(cells), 'Sheet1'), makeTableContainer());
    typeSearch(dlg, 'foo');
    const inp = searchInput(dlg);
    inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', shiftKey: true, bubbles: true }));
    await vi.waitFor(() => (dlg as any).activeIndex === 2);
    dlg.close();
  });
});

// ─── Replace ─────────────────────────────────────────────────────────────────

// Helper type to avoid TS errors when accessing dynamic properties
type CbWithLog = FindReplaceCallbacks & { _replaced: any[]; _navigated: any[] };

describe('FindReplaceDialog – replace', () => {
  it('Replace All replaces all matches', async () => {
    const data = {
      Sheet1: { '1-1': 'cat', '2-1': 'cat', '3-1': 'dog' },
    };
    const cb = makeCallbacks(data, 'Sheet1') as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    typeSearch(dlg, 'cat');
    replaceInput(dlg).value = 'fish';
    repAllBtn(dlg).click();
    // Wait for the async setTimeout in doReplaceAll
    await vi.waitFor(() => (cb as any)._replaced.length >= 2);
    const replaced = cb._replaced;
    expect(replaced.filter((r) => r.newRaw === 'fish')).toHaveLength(2);
    dlg.close();
  });

  it('Replace All does not replace non-matching cells', async () => {
    const data = {
      Sheet1: { '1-1': 'cat', '2-1': 'cat', '3-1': 'dog' },
    };
    const cb = makeCallbacks(data, 'Sheet1') as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    typeSearch(dlg, 'cat');
    replaceInput(dlg).value = 'fish';
    repAllBtn(dlg).click();
    await vi.waitFor(() => cb._replaced.length >= 2);
    expect(cb._replaced.every((r) => r.newRaw === 'fish')).toBe(true);
    expect(cb._replaced.some((r) => r.row === 3 && r.col === 1)).toBe(false);
    dlg.close();
  });

  it('replace performs substring replacement', async () => {
    const data = { Sheet1: { '1-1': 'hello world' } };
    const cb = makeCallbacks(data, 'Sheet1') as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    typeSearch(dlg, 'world');
    replaceInput(dlg).value = 'planet';
    repAllBtn(dlg).click();
    await vi.waitFor(() => cb._replaced.length > 0);
    expect(cb._replaced[0].newRaw).toBe('hello planet');
    dlg.close();
  });

  it('replace is no-op when not in edit mode', async () => {
    const data = { Sheet1: { '1-1': 'cat' } };
    const cb = makeCallbacks(data, 'Sheet1', false /* editMode=false */) as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    typeSearch(dlg, 'cat');
    replaceInput(dlg).value = 'fish';
    repAllBtn(dlg).click();
    // Give the async callback time to fire (it shouldn't)
    await new Promise((r) => setTimeout(r, 60));
    expect(cb._replaced).toHaveLength(0);
    dlg.close();
  });

  it('formula cell replaces within formula text', async () => {
    const data = { Sheet1: { '1-1': '=SUM(Sheet1!A1:A10)' } };
    const cb = makeCallbacks(data, 'Sheet1') as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    typeSearch(dlg, 'Sheet1');
    replaceInput(dlg).value = 'Sheet2';
    repAllBtn(dlg).click();
    await vi.waitFor(() => cb._replaced.length > 0);
    expect(cb._replaced[0].newRaw).toBe('=SUM(Sheet2!A1:A10)');
    dlg.close();
  });

  it('whole-cell replace replaces entire cell content only', async () => {
    const data = { Sheet1: { '1-1': 'apple', '2-1': 'green apple' } };
    const cb = makeCallbacks(data, 'Sheet1') as CbWithLog;
    const dlg = new FindReplaceDialog();
    dlg.open('replace', cb, makeTableContainer());
    wholeCheck(dlg).checked = true;
    wholeCheck(dlg).dispatchEvent(new Event('change'));
    typeSearch(dlg, 'apple');
    replaceInput(dlg).value = 'cherry';
    repAllBtn(dlg).click();
    await vi.waitFor(() => cb._replaced.length > 0);
    // Only the exact-match cell should be replaced
    expect(cb._replaced.length).toBe(1);
    expect(cb._replaced[0]).toMatchObject({ row: 1, col: 1, newRaw: 'cherry' });
    dlg.close();
  });
});

// ─── Private helper – applyStringReplace ────────────────────────────────────

describe('FindReplaceDialog – applyStringReplace (internal)', () => {
  let dlg: FindReplaceDialog;
  beforeEach(() => { dlg = new FindReplaceDialog(); });

  const apply = (raw: string, search: string, rep: string, mc = false, wc = false): string =>
    (dlg as any).applyStringReplace(raw, search, rep, mc, wc);

  it('basic substring replace (case-insensitive)', () => {
    expect(apply('Hello World', 'world', 'Earth')).toBe('Hello Earth');
  });

  it('case-sensitive replace', () => {
    expect(apply('Hello World', 'world', 'Earth', true)).toBe('Hello World');
    expect(apply('Hello world', 'world', 'Earth', true)).toBe('Hello Earth');
  });

  it('replaces all occurrences (not just first)', () => {
    expect(apply('cat cat cat', 'cat', 'dog')).toBe('dog dog dog');
  });

  it('whole-cell match', () => {
    expect(apply('apple', 'apple', 'cherry', false, true)).toBe('cherry');
    expect(apply('green apple', 'apple', 'cherry', false, true)).toBe('green apple');
  });

  it('returns raw unchanged when no match', () => {
    expect(apply('banana', 'xyz', 'abc')).toBe('banana');
  });

  it('empty search returns raw unchanged', () => {
    expect(apply('banana', '', 'abc')).toBe('banana');
  });
});

// ─── Types workaround ────────────────────────────────────────────────────────
interface FindMatch {
  sheetName: string;
  row: number;
  col: number;
}
