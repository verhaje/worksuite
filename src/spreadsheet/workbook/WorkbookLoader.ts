// WorkbookLoader.ts - Loads workbook structure from a ZIP archive

import type JSZip from 'jszip';
import type { SheetInfo, SharedStringItem, RichTextRun } from '../types';
import { XmlParser } from '../core/XmlParser';
import type { NamedRangeManager } from '../data/NamedRangeManager';

/**
 * Loads workbook metadata: relationships, sheets, and shared strings.
 */
export class WorkbookLoader {
  private zip: JSZip;
  private sharedStringItemsPromise: Promise<SharedStringItem[]> | null = null;

  constructor(zip: JSZip) {
    this.zip = zip;
  }

  /**
   * Load the workbook relationship map.
   */
  async loadRelationshipMap(): Promise<Map<string, string>> {
    const relsDoc = await XmlParser.readZipXml(this.zip, 'xl/_rels/workbook.xml.rels');
    const result = XmlParser.buildRelationshipMap(relsDoc);
    XmlParser.evictDocCache('xl/_rels/workbook.xml.rels');
    return result;
  }

  /**
   * Load the list of sheets from the workbook.
   */
  async loadSheets(relMap: Map<string, string>): Promise<SheetInfo[]> {
    const workbookDoc = await XmlParser.readZipXml(this.zip, 'xl/workbook.xml');
    const sheets = Array.from(workbookDoc.getElementsByTagName('sheet'))
      .map((sheet) => {
        const name = sheet.getAttribute('name') || 'Sheet';
        const relId = sheet.getAttribute('r:id') || '';
        const target = relMap.get(relId);
        return {
          name,
          relId,
          target: target ? XmlParser.normalizeTargetPath(target) : null,
        };
      })
      .filter((s): s is SheetInfo & { target: string } => s.target !== null);
    XmlParser.evictDocCache('xl/workbook.xml');
    return sheets;
  }

  /**
   * Load shared strings from the workbook.
   */
  async loadSharedStrings(): Promise<string[]> {
    const items = await this.loadSharedStringItems();
    return items.map((item) => item.text);
  }

  /**
   * Load shared string items from the workbook, preserving rich-text run info.
   * Plain-text items have only `text`; items with multiple `<r>` elements
   * include a `runs` array with per-run formatting.
   */
  async loadSharedStringItems(): Promise<SharedStringItem[]> {
    if (this.sharedStringItemsPromise) return this.sharedStringItemsPromise;

    this.sharedStringItemsPromise = (async () => {
    const shared = this.zip.file('xl/sharedStrings.xml');
    if (!shared) return [];
    const sharedXml = await shared.async('text');
    const sharedDoc = XmlParser.parseXml(sharedXml);
    const siNodes = Array.from(sharedDoc.getElementsByTagName('si'));

    return siNodes.map((si): SharedStringItem => {
      const rNodes = Array.from(si.getElementsByTagName('r'));
      if (rNodes.length > 0) {
        const runs: RichTextRun[] = rNodes.map((r) => {
          const textNode = r.getElementsByTagName('t')[0];
          const text = textNode?.textContent || '';
          const rPr = r.getElementsByTagName('rPr')[0];
          if (!rPr) return { text };
          return WorkbookLoader.parseRichRun(text, rPr);
        });
        return { text: runs.map((r) => r.text).join(''), runs };
      }
      // Plain text (possibly split across multiple <t> elements with xml:space)
      const texts = Array.from(si.getElementsByTagName('t'));
      return { text: texts.map((t) => t.textContent || '').join('') };
    });
    })();

    return this.sharedStringItemsPromise;
  }

  // ---- Private helpers ----

  /**
   * Parse a `<rPr>` element into a RichTextRun (without text field).
   */
  private static parseRichRun(text: string, rPr: Element): RichTextRun {
    const run: RichTextRun = { text };

    const bEl = rPr.getElementsByTagName('b')[0];
    if (bEl) run.bold = bEl.getAttribute('val') !== '0';

    const iEl = rPr.getElementsByTagName('i')[0];
    if (iEl) run.italic = iEl.getAttribute('val') !== '0';

    const uEl = rPr.getElementsByTagName('u')[0];
    if (uEl) run.underline = uEl.getAttribute('val') !== 'none';

    const strikeEl = rPr.getElementsByTagName('strike')[0];
    if (strikeEl) run.strike = strikeEl.getAttribute('val') !== '0';

    const szEl = rPr.getElementsByTagName('sz')[0];
    if (szEl) {
      const halfPts = parseFloat(szEl.getAttribute('val') || '0');
      if (halfPts > 0) run.fontSize = halfPts / 2;
    }

    const fontEl = rPr.getElementsByTagName('rFont')[0];
    if (fontEl) {
      const name = fontEl.getAttribute('val');
      if (name) run.fontName = name;
    }

    const colorEl = rPr.getElementsByTagName('color')[0];
    if (colorEl) {
      const rgb = colorEl.getAttribute('rgb');
      if (rgb) run.color = rgb; // keep ARGB as-is; renderer strips alpha
    }

    return run;
  }

  /**
   * Load named ranges (definedNames) from workbook.xml into the given manager.
   * Call after loadSheets() so the sheet names are available.
   */
  async loadDefinedNames(manager: NamedRangeManager, sheetNames: string[]): Promise<void> {
    if (!this.zip.file('xl/workbook.xml')) return;
    const wbDoc = await XmlParser.readZipXml(this.zip, 'xl/workbook.xml');
    manager.loadFromWorkbookXml(wbDoc, sheetNames);
  }

  /**
   * Returns true when `xl/workbook.xml` contains a `<workbookProtection>` element.
   * Workbook-level protection restricts structural changes (sheet add/delete/rename).
   */
  async loadWorkbookProtection(): Promise<boolean> {
    try {
      const entry = this.zip.file('xl/workbook.xml');
      if (!entry) return false;
      // Read directly (no shared cache) since this is a standalone public method
      // that may be called with a different zip than the one used by loadFile().
      const text = await entry.async('text');
      const wbDoc = XmlParser.parseXml(text);
      return wbDoc.getElementsByTagName('workbookProtection').length > 0;
    } catch {
      return false;
    }
  }
}
