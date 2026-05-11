// NamedRangeManager.ts - CRUD and resolution for workbook named ranges

import type { NamedRange } from '../types';

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Manages named ranges (Excel "Defined Names") for a workbook.
 *
 * Supports both workbook-scoped and sheet-scoped names.
 * Sheet-scoped names take priority over workbook-scoped names with the same name.
 */
export class NamedRangeManager {
  /** Internal storage: key = uppercase name, value = NamedRange */
  private ranges: Map<string, NamedRange> = new Map();

  // ---- Validation ----

  /**
   * Validate a proposed named range name.
   * Returns null if valid, or an error message string if invalid.
   */
  static validateName(name: string): string | null {
    if (!name || name.trim() === '') return 'Name cannot be empty.';
    const t = name.trim();
    if (t.length > 255) return 'Name cannot exceed 255 characters.';
    if (/\s/.test(t)) return 'Name cannot contain spaces.';
    if (/^[0-9]/.test(t)) return 'Name cannot start with a digit.';
    if (/^[RC]$/i.test(t)) return 'Name "R" and "C" are reserved.';
    if (/[!$@#%^&*()\[\]{}|\\;:'"<>,\/?+\-=]/.test(t)) return 'Name contains invalid characters.';
    // Reject anything that looks like a plain cell reference (A1, B12, $A$1, etc.)
    if (/^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(t)) return 'Name cannot be a cell reference.';
    return null;
  }

  // ---- CRUD ----

  /**
   * Add or update a named range.
   * `scope` is shader sheet name for sheet-scoped names (undefined = workbook-scoped).
   */
  set(name: string, refersTo: string, scope?: string, comment?: string): void {
    const key = NamedRangeManager.toKey(name, scope);
    this.ranges.set(key, {
      name: name.trim(),
      refersTo: refersTo.trim().replace(/^=/, ''),
      scope,
      comment,
    });
  }

  /** Remove a named range by name (and optional scope). */
  remove(name: string, scope?: string): void {
    this.ranges.delete(NamedRangeManager.toKey(name, scope));
  }

  /** Get a named range definition. */
  get(name: string, scope?: string): NamedRange | undefined {
    return this.ranges.get(NamedRangeManager.toKey(name, scope));
  }

  /** Returns true if the name is defined (workbook-scoped or sheet-scoped). */
  has(name: string, scope?: string): boolean {
    return this.ranges.has(NamedRangeManager.toKey(name, scope));
  }

  /** Return all named ranges in definition order. */
  getAll(): NamedRange[] {
    return Array.from(this.ranges.values());
  }

  /** Remove all named ranges. */
  clear(): void {
    this.ranges.clear();
  }

  // ---- Resolution ----

  /**
   * Resolve a name to its `refersTo` string for formula evaluation.
   *
   * Lookup order:
   * 1. Sheet-scoped name matching `activeSheet`
   * 2. Workbook-scoped name
   *
   * Returns undefined if no match is found.
   */
  resolve(name: string, activeSheet?: string): string | undefined {
    if (activeSheet) {
      const scoped = this.ranges.get(NamedRangeManager.toKey(name, activeSheet));
      if (scoped) return scoped.refersTo;
    }
    const global = this.ranges.get(name.trim().toUpperCase());
    return global?.refersTo;
  }

  // ---- XLSX parsing ----

  /**
   * Parse `<definedName>` elements from a parsed workbook.xml document
   * and populate this manager. Sheet names array is needed to resolve
   * localSheetId attributes (0-based index) to sheet names.
   */
  loadFromWorkbookXml(workbookDoc: Document, sheetNames: string[] = []): void {
    this.ranges.clear();
    const container = workbookDoc.getElementsByTagName('definedNames')[0];
    if (!container) return;

    const elements = Array.from(container.getElementsByTagName('definedName'));
    for (const el of elements) {
      const name = (el.getAttribute('name') || '').trim();
      const rawRef = (el.textContent || '').trim();
      if (!name || !rawRef) continue;

      // Skip Excel built-in names like _xlnm.Print_Area, _xlnm.Print_Titles
      if (name.startsWith('_xlnm.') || name.startsWith('_xlnm_')) continue;

      // Validate the name before storing it
      if (NamedRangeManager.validateName(name) !== null) continue;

      const cleanRef = rawRef.replace(/^=/, '');
      const localSheetIdAttr = el.getAttribute('localSheetId');
      let scope: string | undefined;
      if (localSheetIdAttr !== null) {
        const idx = parseInt(localSheetIdAttr, 10);
        scope = sheetNames[idx];
      }
      const comment = el.getAttribute('comment') || undefined;
      this.set(name, cleanRef, scope, comment);
    }
  }

  // ---- XLSX serialization ----

  /**
   * Serialize all named ranges to an XML `<definedNames>` fragment
   * suitable for inserting into workbook.xml.
   * Returns an empty string when there are no named ranges.
   */
  toXml(sheetNames: string[] = []): string {
    const all = this.getAll();
    if (all.length === 0) return '';

    const items = all.map((r) => {
      const nameAttr = escapeXml(r.name);
      const refContent = escapeXml(r.refersTo);
      const commentAttr = r.comment ? ` comment="${escapeXml(r.comment)}"` : '';

      let localSheetIdAttr = '';
      if (r.scope !== undefined) {
        const idx = sheetNames.indexOf(r.scope);
        if (idx >= 0) localSheetIdAttr = ` localSheetId="${idx}"`;
      }

      return `<definedName name="${nameAttr}"${localSheetIdAttr}${commentAttr}>${refContent}</definedName>`;
    });

    return `<definedNames>${items.join('')}</definedNames>`;
  }

  // ---- Private helpers ----

  private static toKey(name: string, scope?: string): string {
    const upper = name.trim().toUpperCase();
    return scope ? `${scope.toUpperCase()}::${upper}` : upper;
  }
}
