// @vitest-environment jsdom
/**
 * document-protection.test.ts
 *
 * Tests for DOCX document protection detection:
 * - DocumentParser correctly reads <w:documentProtection w:enforcement="1"/> from word/settings.xml
 * - Unprotected documents have isProtected = false
 * - Protected documents have isProtected = true
 * - Missing settings.xml does not crash the parser
 */
import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { DocumentParser, XmlParser, ZipExtractor } from '../../../src/word/parsers';

const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const MINIMAL_BODY = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}">
<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>`;

async function buildDocx(settingsXml?: string): Promise<File> {
  const zip = new JSZip();
  zip.file('word/document.xml', MINIMAL_BODY);
  if (settingsXml !== undefined) {
    zip.file('word/settings.xml', settingsXml);
  }
  const buffer = await zip.generateAsync({ type: 'arraybuffer' });
  return new File([buffer], 'test.docx', { type: DOCX_MIME });
}

function makeSettings(protectionElement: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${W_NS}">${protectionElement}</w:settings>`;
}

// ─────────────────────────────────────────────────────────────────────────────

describe('DocumentParser – document protection detection', () => {
  it('sets isProtected=false when settings.xml has no documentProtection element', async () => {
    const file = await buildDocx(makeSettings(''));
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(false);
  });

  it('sets isProtected=true when documentProtection has enforcement="1"', async () => {
    const file = await buildDocx(
      makeSettings('<w:documentProtection w:edit="readOnly" w:enforcement="1"/>'),
    );
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(true);
  });

  it('sets isProtected=false when enforcement="0"', async () => {
    const file = await buildDocx(
      makeSettings('<w:documentProtection w:edit="readOnly" w:enforcement="0"/>'),
    );
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(false);
  });

  it('sets isProtected=false when documentProtection element is absent', async () => {
    const file = await buildDocx(
      makeSettings('<w:evenAndOddHeaders/>'),
    );
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(false);
  });

  it('sets isProtected=false when settings.xml is missing from the DOCX', async () => {
    const file = await buildDocx(/* no settings.xml */ undefined);
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(false);
  });

  it('sets isProtected=true for trackedChanges enforcement', async () => {
    const file = await buildDocx(
      makeSettings('<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>'),
    );
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(true);
  });

  it('sets isProtected=true for comments-only enforcement', async () => {
    const file = await buildDocx(
      makeSettings('<w:documentProtection w:edit="comments" w:enforcement="1"/>'),
    );
    const parser = new DocumentParser(new ZipExtractor(), new XmlParser());
    const model = await parser.parse(file);
    expect(model.isProtected).toBe(true);
  });
});
