// note-store.test.ts — Tests for NoteStore and CellNotePopup helpers

import { describe, it, expect, beforeEach } from 'vitest';
import { NoteStore } from '../../src/spreadsheet/data/NoteStore';

describe('NoteStore', () => {
  let store: NoteStore;

  beforeEach(() => {
    store = new NoteStore();
  });

  // ─── Basic operations ──────────────────────────────────────────────────

  it('starts empty', () => {
    expect(store.size).toBe(0);
  });

  it('sets and gets a note', () => {
    store.set(1, 1, 'Hello note');
    expect(store.get(1, 1)).toBe('Hello note');
  });

  it('has() returns true for existing note', () => {
    store.set(2, 3, 'some text');
    expect(store.has(2, 3)).toBe(true);
  });

  it('has() returns false for missing cell', () => {
    expect(store.has(99, 99)).toBe(false);
  });

  it('notes are independent across cells', () => {
    store.set(1, 1, 'A');
    store.set(1, 2, 'B');
    store.set(2, 1, 'C');
    expect(store.get(1, 1)).toBe('A');
    expect(store.get(1, 2)).toBe('B');
    expect(store.get(2, 1)).toBe('C');
    expect(store.size).toBe(3);
  });

  it('overwrites an existing note', () => {
    store.set(1, 1, 'original');
    const prev = store.set(1, 1, 'updated');
    expect(store.get(1, 1)).toBe('updated');
    expect(prev).toBe('original');
  });

  it('setting empty text deletes the note', () => {
    store.set(1, 1, 'hello');
    store.set(1, 1, '');
    expect(store.has(1, 1)).toBe(false);
    expect(store.size).toBe(0);
  });

  it('setting whitespace-only text deletes the note', () => {
    store.set(1, 1, 'hello');
    store.set(1, 1, '   ');
    expect(store.has(1, 1)).toBe(false);
  });

  it('set returns undefined for a brand-new note', () => {
    const prev = store.set(5, 5, 'new');
    expect(prev).toBeUndefined();
  });

  // ─── Delete ───────────────────────────────────────────────────────────

  it('delete removes a note and returns its text', () => {
    store.set(3, 3, 'to delete');
    const prev = store.delete(3, 3);
    expect(store.has(3, 3)).toBe(false);
    expect(prev).toBe('to delete');
  });

  it('delete of missing cell returns undefined', () => {
    expect(store.delete(99, 99)).toBeUndefined();
  });

  it('delete decrements size', () => {
    store.set(1, 1, 'a');
    store.set(1, 2, 'b');
    store.delete(1, 1);
    expect(store.size).toBe(1);
  });

  // ─── forEach ──────────────────────────────────────────────────────────

  it('forEach iterates all notes', () => {
    store.set(1, 1, 'n1');
    store.set(2, 3, 'n2');
    const collected: [number, number, string][] = [];
    store.forEach((row, col, text) => collected.push([row, col, text]));
    expect(collected).toHaveLength(2);
    const sorted = collected.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    expect(sorted[0]).toEqual([1, 1, 'n1']);
    expect(sorted[1]).toEqual([2, 3, 'n2']);
  });

  it('forEach calls nothing on empty store', () => {
    let calls = 0;
    store.forEach(() => calls++);
    expect(calls).toBe(0);
  });

  // ─── clear ────────────────────────────────────────────────────────────

  it('clear removes all notes', () => {
    store.set(1, 1, 'a');
    store.set(2, 2, 'b');
    store.clear();
    expect(store.size).toBe(0);
    expect(store.has(1, 1)).toBe(false);
  });

  // ─── getAll ───────────────────────────────────────────────────────────

  it('getAll returns a read-only map with all notes', () => {
    store.set(4, 5, 'hello');
    const all = store.getAll();
    expect(all.size).toBe(1);
    expect(all.get('4-5')).toBe('hello');
  });

  // ─── Snapshot / restore (undo support) ───────────────────────────────

  it('snapshot captures current state', () => {
    store.set(1, 1, 'original');
    const snap = store.snapshot();
    store.set(1, 1, 'modified');
    expect(snap.get('1-1')).toBe('original');
  });

  it('restore reverts to snapshotted state', () => {
    store.set(1, 1, 'a');
    store.set(2, 2, 'b');
    const snap = store.snapshot();
    store.delete(1, 1);
    store.set(3, 3, 'c');
    store.restore(snap);
    expect(store.get(1, 1)).toBe('a');
    expect(store.get(2, 2)).toBe('b');
    expect(store.has(3, 3)).toBe(false);
    expect(store.size).toBe(2);
  });

  it('restore to empty snapshot clears the store', () => {
    store.set(1, 1, 'x');
    store.restore(new Map());
    expect(store.size).toBe(0);
  });

  // ─── Key helpers ──────────────────────────────────────────────────────

  it('key() creates correct row-col string', () => {
    expect(NoteStore.key(1, 1)).toBe('1-1');
    expect(NoteStore.key(10, 26)).toBe('10-26');
  });

  it('parseKey() round-trips key()', () => {
    const { row, col } = NoteStore.parseKey(NoteStore.key(7, 12));
    expect(row).toBe(7);
    expect(col).toBe(12);
  });

  // ─── Multi-row, multi-col stress ──────────────────────────────────────

  it('handles high row/col values without collision', () => {
    store.set(100, 1, 'row100-col1');
    store.set(10, 1, 'row10-col1');
    store.set(1,  100, 'row1-col100');
    // 100-1 and 10-1 and 1-100 are all distinct keys
    expect(store.size).toBe(3);
    expect(store.get(100, 1)).toBe('row100-col1');
    expect(store.get(10, 1)).toBe('row10-col1');
    expect(store.get(1, 100)).toBe('row1-col100');
  });

  // ─── Undo pattern ─────────────────────────────────────────────────────

  it('supports undo of a set operation via prev return value', () => {
    // Step 1: add note
    const prevAdd = store.set(1, 1, 'first note');
    expect(prevAdd).toBeUndefined();

    // Step 2: edit note
    const prevEdit = store.set(1, 1, 'second note');
    expect(prevEdit).toBe('first note');

    // Undo step 2
    store.set(1, 1, prevEdit!);
    expect(store.get(1, 1)).toBe('first note');

    // Undo step 1: prevAdd was undefined → delete
    store.delete(1, 1);
    expect(store.has(1, 1)).toBe(false);
  });
});
