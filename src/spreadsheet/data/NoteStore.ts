// NoteStore.ts — Per-sheet storage for cell notes (annotations).
//
// Notes are separate from CellData to keep the hot data path lean.
// Keys follow the same `"${row}-${col}"` convention as CellStore.

/** Serialisable snapshot of all notes (for undo/redo). */
export type NoteSnapshot = Map<string, string>; // "row-col" → text

export class NoteStore {
  private notes: Map<string, string> = new Map();

  // ─── Key helpers ─────────────────────────────────────────────────────────

  static key(row: number, col: number): string {
    return `${row}-${col}`;
  }

  static parseKey(key: string): { row: number; col: number } {
    const dash = key.indexOf('-');
    return {
      row: parseInt(key.slice(0, dash), 10),
      col: parseInt(key.slice(dash + 1), 10),
    };
  }

  // ─── Accessors ───────────────────────────────────────────────────────────

  get(row: number, col: number): string | undefined {
    return this.notes.get(NoteStore.key(row, col));
  }

  has(row: number, col: number): boolean {
    return this.notes.has(NoteStore.key(row, col));
  }

  get size(): number {
    return this.notes.size;
  }

  /** Iterate all notes. */
  forEach(callback: (row: number, col: number, text: string) => void): void {
    this.notes.forEach((text, key) => {
      const { row, col } = NoteStore.parseKey(key);
      callback(row, col, text);
    });
  }

  /** Read-only access to the underlying map (for serialisation). */
  getAll(): ReadonlyMap<string, string> {
    return this.notes;
  }

  // ─── Mutators ────────────────────────────────────────────────────────────

  /**
   * Set a note. Blank text is treated as a deletion.
   * Returns the previous text (or undefined) for undo support.
   */
  set(row: number, col: number, text: string): string | undefined {
    const key = NoteStore.key(row, col);
    const prev = this.notes.get(key);
    if (text.trim() === '') {
      this.notes.delete(key);
    } else {
      this.notes.set(key, text);
    }
    return prev;
  }

  /**
   * Delete a note. Returns the previous text for undo support.
   */
  delete(row: number, col: number): string | undefined {
    const key = NoteStore.key(row, col);
    const prev = this.notes.get(key);
    this.notes.delete(key);
    return prev;
  }

  clear(): void {
    this.notes.clear();
  }

  // ─── Snapshot / restore (undo support) ──────────────────────────────────

  snapshot(): NoteSnapshot {
    return new Map(this.notes);
  }

  restore(snap: NoteSnapshot): void {
    this.notes.clear();
    snap.forEach((text, key) => this.notes.set(key, text));
  }
}
