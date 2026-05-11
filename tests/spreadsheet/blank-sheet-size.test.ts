/**
 * blank-sheet-size.test.ts
 *
 * Tests that new spreadsheet tabs/files start with 200×200 cells.
 */
import { describe, it, expect } from 'vitest';
import { readFileSync } from 'fs';
import { resolve } from 'path';

const SOURCE_PATH = resolve(__dirname, '../../src/spreadsheet/SpreadsheetApp.ts');
const source = readFileSync(SOURCE_PATH, 'utf-8');

describe('Default blank sheet size', () => {
  it('createBlankSheetTable defaults to 200 rows', () => {
    // The function signature must have maxRow = 200
    expect(source).toMatch(/createBlankSheetTable\s*\(\s*maxRow\s*=\s*200/);
  });

  it('createBlankSheetTable defaults to 200 columns', () => {
    // The function signature must have maxCol = 200
    expect(source).toMatch(/maxCol\s*=\s*200/);
  });

  it('default is not the old 50-row value', () => {
    // Ensure we did not leave the old default in the function signature
    expect(source).not.toMatch(/createBlankSheetTable\s*\(\s*maxRow\s*=\s*50/);
  });

  it('default is not the old 26-column value', () => {
    // Ensure we did not leave the old default 26 columns in the function signature
    const signatureMatch = source.match(/createBlankSheetTable\s*\([^)]+\)/);
    expect(signatureMatch).toBeTruthy();
    expect(signatureMatch![0]).not.toContain('= 26');
  });
});
