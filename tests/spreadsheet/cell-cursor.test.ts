/**
 * cell-cursor.test.ts
 *
 * Tests that spreadsheet cells use the text cursor (cursor: text).
 */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'fs';
import { resolve } from 'path';

const CSS_PATH = resolve(__dirname, '../../src/shared/css/apps/spreadsheet.css');
const cssContent = readFileSync(CSS_PATH, 'utf-8');

describe('Spreadsheet cell cursor', () => {
  it('spreadsheet.css contains cursor: text rule for sheet-table td', () => {
    // The rule must exist so that data cells show the text cursor
    expect(cssContent).toContain('cursor: text');
  });

  it('cursor: text rule is scoped to td (not th header cells)', () => {
    // Extract the relevant CSS block — it must target td, not th
    const textCursorIndex = cssContent.indexOf('cursor: text');
    expect(textCursorIndex).toBeGreaterThan(-1);

    // The selector before this declaration should be .sheet-table td (not th)
    const beforeDecl = cssContent.slice(0, textCursorIndex);
    const lastOpenBrace = beforeDecl.lastIndexOf('{');
    const selectorText = beforeDecl.slice(beforeDecl.lastIndexOf('\n', lastOpenBrace), lastOpenBrace).trim();
    expect(selectorText).toContain('td');
    expect(selectorText).not.toContain('th');
  });

  it('col-resize handle retains cursor: col-resize', () => {
    expect(cssContent).toContain('cursor: col-resize');
  });

  it('row-resize handle retains cursor: row-resize', () => {
    expect(cssContent).toContain('cursor: row-resize');
  });
});
