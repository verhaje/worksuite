// FormulaShifter.ts - Shift A1 cell references in formulas (for shared formulas)

import { CellReference } from '../core/CellReference';

/**
 * Shifts cell references within formula strings to support shared formulas.
 * Respects absolute ($) references.
 */
export class FormulaShifter {
  /**
   * Shift a single A1-style reference by row/col offset, respecting $ absolute markers.
   */
  static shiftA1Ref(ref: string, rowOffset: number, colOffset: number): string {
    const match = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/.exec(ref);
    if (!match) return ref;
    const colAbs = match[1] === '$';
    const colLetters = match[2];
    const rowAbs = match[3] === '$';
    const rowNum = parseInt(match[4], 10);
    let colIndex = CellReference.parse(`${colLetters}1`).col;
    let rowIndex = rowNum;
    if (!colAbs) colIndex += colOffset;
    if (!rowAbs) rowIndex += rowOffset;
    if (colIndex < 1 || rowIndex < 1) return '#REF!';
    const colName = CellReference.columnIndexToName(colIndex);
    return `${colAbs ? '$' : ''}${colName}${rowAbs ? '$' : ''}${rowIndex}`;
  }

  /**
   * Shift all cell references in a formula string.
   */
  static shiftFormulaRefs(formula: string, rowOffset: number, colOffset: number): string {
    if (!rowOffset && !colOffset) return formula;
    const refRegex = /((?:'[^']+'|[A-Za-z0-9_]+)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?/g;

    const adjustChunk = (chunk: string): string =>
      chunk.replace(refRegex, (match, sheetPrefix: string | undefined, startRef: string, endRef?: string) => {
        const shiftedStart = FormulaShifter.shiftA1Ref(startRef, rowOffset, colOffset);
        const shiftedEnd = endRef ? FormulaShifter.shiftA1Ref(endRef, rowOffset, colOffset) : null;
        return `${sheetPrefix || ''}${shiftedStart}${shiftedEnd ? `:${shiftedEnd}` : ''}`;
      });

    let output = '';
    let buffer = '';
    let inString = false;

    for (let i = 0; i < formula.length; i += 1) {
      const ch = formula[i];
      if (ch === '"') {
        if (inString && formula[i + 1] === '"') {
          output += '""';
          i += 1;
          continue;
        }
        if (!inString) {
          output += adjustChunk(buffer);
          buffer = '';
          inString = true;
          output += '"';
        } else {
          output += '"';
          inString = false;
        }
        continue;
      }
      if (inString) output += ch;
      else buffer += ch;
    }

    if (buffer) output += adjustChunk(buffer);
    return output;
  }

  // ---- Structural shift methods (insert / delete row or column) ----

  /** Shift formula refs for a row-insert at `atRow`: non-absolute rows >= atRow increment by 1. */
  static shiftFormulaRowInsert(formula: string, atRow: number): string {
    return FormulaShifter._rewriteRefs(formula, (row, col, rowAbs, colAbs) => ({
      row: !rowAbs && row >= atRow ? row + 1 : row,
      col,
      rowAbs,
      colAbs,
    }));
  }

  /** Shift formula refs for a row-delete at `atRow`: refs on that row → #REF!; below shift up. */
  static shiftFormulaRowDelete(formula: string, atRow: number): string {
    return FormulaShifter._rewriteRefs(formula, (row, col, rowAbs, colAbs) => {
      if (!rowAbs && row === atRow) return null;
      return { row: !rowAbs && row > atRow ? row - 1 : row, col, rowAbs, colAbs };
    });
  }

  /** Shift formula refs for a column-insert at `atCol`: non-absolute cols >= atCol increment by 1. */
  static shiftFormulaColInsert(formula: string, atCol: number): string {
    return FormulaShifter._rewriteRefs(formula, (row, col, rowAbs, colAbs) => ({
      row,
      col: !colAbs && col >= atCol ? col + 1 : col,
      rowAbs,
      colAbs,
    }));
  }

  /** Shift formula refs for a column-delete at `atCol`: refs on that col → #REF!; right shift left. */
  static shiftFormulaColDelete(formula: string, atCol: number): string {
    return FormulaShifter._rewriteRefs(formula, (row, col, rowAbs, colAbs) => {
      if (!colAbs && col === atCol) return null;
      return { row, col: !colAbs && col > atCol ? col - 1 : col, rowAbs, colAbs };
    });
  }

  /**
   * Walk `formula` (respecting string literals) and rewrite each A1 reference via `transform`.
   * Returning null from transform replaces the ref (or the whole range endpoint) with #REF!.
   */
  private static _rewriteRefs(
    formula: string,
    transform: (
      row: number, col: number, rowAbs: boolean, colAbs: boolean,
    ) => { row: number; col: number; rowAbs: boolean; colAbs: boolean } | null,
  ): string {
    const refRegex = /((?:'[^']+'|[A-Za-z0-9_]+)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?/g;

    const rewriteSingle = (ref: string): string => {
      const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/.exec(ref);
      if (!m) return ref;
      const colAbs = m[1] === '$';
      const rowAbs = m[3] === '$';
      const col = CellReference.parse(`${m[2]}1`).col;
      const row = parseInt(m[4], 10);
      const result = transform(row, col, rowAbs, colAbs);
      if (!result || result.row < 1 || result.col < 1) return '#REF!';
      return `${result.colAbs ? '$' : ''}${CellReference.columnIndexToName(result.col)}${result.rowAbs ? '$' : ''}${result.row}`;
    };

    const adjustChunk = (chunk: string): string =>
      chunk.replace(refRegex, (_m, prefix: string | undefined, start: string, end?: string) => {
        const newStart = rewriteSingle(start);
        const newEnd = end ? rewriteSingle(end) : undefined;
        if (newStart === '#REF!' || newEnd === '#REF!') return `${prefix || ''}#REF!`;
        return `${prefix || ''}${newStart}${newEnd ? `:${newEnd}` : ''}`;
      });

    let output = '';
    let buffer = '';
    let inString = false;

    for (let i = 0; i < formula.length; i += 1) {
      const ch = formula[i];
      if (ch === '"') {
        if (inString && formula[i + 1] === '"') { output += '""'; i += 1; continue; }
        if (!inString) { output += adjustChunk(buffer); buffer = ''; inString = true; output += '"'; }
        else { output += '"'; inString = false; }
        continue;
      }
      if (inString) output += ch;
      else buffer += ch;
    }
    if (buffer) output += adjustChunk(buffer);
    return output;
  }

  /**
   * Derive a shared formula for a target cell from an anchor cell's formula.
   */
  static deriveSharedFormula(baseFormula: string, anchorRef: string, targetRef: string): string {
    if (!baseFormula || !anchorRef || !targetRef) return baseFormula || '';
    const anchor = CellReference.parse(anchorRef);
    const target = CellReference.parse(targetRef);
    if (!anchor.row || !anchor.col || !target.row || !target.col) return baseFormula;
    const rowOffset = target.row - anchor.row;
    const colOffset = target.col - anchor.col;
    return FormulaShifter.shiftFormulaRefs(baseFormula, rowOffset, colOffset);
  }
}
