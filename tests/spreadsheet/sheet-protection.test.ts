// @vitest-environment jsdom
/**
 * sheet-protection.test.ts
 *
 * Tests for XLSX sheet and workbook protection detection:
 * - SheetParser.parseSheetProtection()  — detects <sheetProtection> in sheet XML
 * - SheetParser.buildSheetModel()       — propagates isProtected into SheetModel
 * - WorkbookLoader.loadWorkbookProtection() — detects <workbookProtection> in workbook.xml
 */
import { describe, it, expect } from 'vitest';
import { XmlParser } from '../../src/spreadsheet/core/XmlParser';
import { SheetParser } from '../../src/spreadsheet/workbook/SheetParser';
import { WorkbookLoader } from '../../src/spreadsheet/workbook/WorkbookLoader';

// ── XML helpers ──────────────────────────────────────────────────────────────

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function makeSheetDoc(extraXml: string): Document {
  return XmlParser.parseXml(
    `<worksheet xmlns="${NS}"><sheetData/>${extraXml}</worksheet>`,
  );
}

function makeWorkbookZip(workbookXml: string): any {
  return {
    file: (path: string) => {
      if (path === 'xl/workbook.xml') {
        return { async: (_enc: string) => Promise.resolve(workbookXml) };
      }
      if (path === 'xl/sharedStrings.xml') return null;
      return null;
    },
  };
}

// ── SheetParser.parseSheetProtection ─────────────────────────────────────────

describe('SheetParser.parseSheetProtection', () => {
  it('returns false when no sheetProtection element', () => {
    const doc = makeSheetDoc('');
    expect(SheetParser.parseSheetProtection(doc)).toBe(false);
  });

  it('returns true when sheetProtection has sheet="1"', () => {
    const doc = makeSheetDoc('<sheetProtection sheet="1"/>');
    expect(SheetParser.parseSheetProtection(doc)).toBe(true);
  });

  it('returns true when sheetProtection element is present without sheet attribute', () => {
    const doc = makeSheetDoc('<sheetProtection/>');
    expect(SheetParser.parseSheetProtection(doc)).toBe(true);
  });

  it('returns true when sheetProtection has additional attributes (password hash)', () => {
    const doc = makeSheetDoc(
      '<sheetProtection algorithmName="SHA-512" hashValue="abc==" sheet="1" objects="1" scenarios="1"/>',
    );
    expect(SheetParser.parseSheetProtection(doc)).toBe(true);
  });

  it('returns false when sheetProtection has sheet="0" (protection disabled)', () => {
    const doc = makeSheetDoc('<sheetProtection sheet="0"/>');
    expect(SheetParser.parseSheetProtection(doc)).toBe(false);
  });
});

// ── SheetParser.buildSheetModel ───────────────────────────────────────────────

describe('SheetParser.buildSheetModel – isProtected', () => {
  it('sets isProtected=false for a plain unprotected sheet', () => {
    const doc = makeSheetDoc('');
    const model = SheetParser.buildSheetModel(doc);
    expect(model.isProtected).toBe(false);
  });

  it('sets isProtected=true when sheetProtection sheet="1" is present', () => {
    const doc = makeSheetDoc('<sheetProtection sheet="1"/>');
    const model = SheetParser.buildSheetModel(doc);
    expect(model.isProtected).toBe(true);
  });

  it('includes standard SheetModel fields alongside isProtected', () => {
    const doc = makeSheetDoc('<sheetProtection sheet="1"/>');
    const model = SheetParser.buildSheetModel(doc);
    expect(model).toHaveProperty('mergedRanges');
    expect(model).toHaveProperty('anchorMap');
    expect(model).toHaveProperty('coveredMap');
    expect(model).toHaveProperty('sharedFormulas');
    expect(model).toHaveProperty('sharedCells');
    expect(model.isProtected).toBe(true);
  });
});

// ── WorkbookLoader.loadWorkbookProtection ─────────────────────────────────────

const minimalWorkbookXml = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets>
</workbook>`;

const protectedWorkbookXml = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <workbookProtection workbookPassword="ABCD" lockStructure="1"/>
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets>
</workbook>`;

describe('WorkbookLoader.loadWorkbookProtection', () => {
  it('returns false for a workbook without workbookProtection', async () => {
    const zip = makeWorkbookZip(minimalWorkbookXml);
    const loader = new WorkbookLoader(zip);
    expect(await loader.loadWorkbookProtection()).toBe(false);
  });

  it('returns true when workbookProtection element is present', async () => {
    const zip = makeWorkbookZip(protectedWorkbookXml);
    const loader = new WorkbookLoader(zip);
    expect(await loader.loadWorkbookProtection()).toBe(true);
  });

  it('returns false when workbook.xml is not present in the zip', async () => {
    const emptyZip: any = { file: () => null };
    const loader = new WorkbookLoader(emptyZip);
    expect(await loader.loadWorkbookProtection()).toBe(false);
  });
});
