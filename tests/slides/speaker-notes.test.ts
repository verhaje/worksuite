import { describe, it, expect } from 'vitest';
import { NotesParser } from '../../src/slides/parsers/pptx/notes-parser';
import { PPTXSerializer } from '../../src/slides/export/PPTXSerializer';
import type { ParsedSlide } from '../../src/slides/types';

// ── NotesParser ─────────────────────────────────────────────────────────────

const xmlParser = new DOMParser();

function parseXML(xml: string): Document {
    return xmlParser.parseFromString(xml, 'text/xml');
}

function makeNotesXML(bodyText: string | null): string {
    const bodyContent = bodyText === null
        ? ''
        : `<p:sp>
            <p:nvSpPr>
              <p:cNvPr id="3" name="Notes Placeholder 2"/>
              <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
              <p:nvPr><p:ph type="body" sz="quarter" idx="1"/></p:nvPr>
            </p:nvSpPr>
            <p:spPr/>
            <p:txBody>
              <a:bodyPr/>
              <a:lstStyle/>
              ${bodyText}
            </p:txBody>
          </p:sp>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
         xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Slide Image Placeholder 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="sldImg"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
      </p:sp>
      ${bodyContent}
    </p:spTree>
  </p:cSld>
</p:notes>`;
}

describe('NotesParser', () => {
    const parser = new NotesParser();

    it('returns null when no body placeholder exists', () => {
        const doc = parseXML(makeNotesXML(null));
        expect(parser.parse(doc)).toBeNull();
    });

    it('returns null when body placeholder is empty', () => {
        const doc = parseXML(makeNotesXML('<a:p><a:endParaRPr/></a:p>'));
        expect(parser.parse(doc)).toBeNull();
    });

    it('extracts single-line notes text', () => {
        const doc = parseXML(makeNotesXML('<a:p><a:r><a:t>Hello world</a:t></a:r></a:p>'));
        expect(parser.parse(doc)).toBe('Hello world');
    });

    it('joins multiple paragraphs with newlines', () => {
        const doc = parseXML(makeNotesXML(`
          <a:p><a:r><a:t>Line one</a:t></a:r></a:p>
          <a:p><a:r><a:t>Line two</a:t></a:r></a:p>
        `));
        expect(parser.parse(doc)).toBe('Line one\nLine two');
    });

    it('concatenates runs within a paragraph', () => {
        const doc = parseXML(makeNotesXML(`
          <a:p>
            <a:r><a:t>Hello </a:t></a:r>
            <a:r><a:t>world</a:t></a:r>
          </a:p>
        `));
        expect(parser.parse(doc)).toBe('Hello world');
    });

    it('ignores sldImg placeholder and reads body placeholder', () => {
        const doc = parseXML(makeNotesXML('<a:p><a:r><a:t>My note</a:t></a:r></a:p>'));
        expect(parser.parse(doc)).toBe('My note');
    });

    it('trims leading/trailing whitespace', () => {
        const doc = parseXML(makeNotesXML(`
          <a:p><a:r><a:t>  trimmed  </a:t></a:r></a:p>
        `));
        expect(parser.parse(doc)).toBe('trimmed');
    });
});

// ── PPTXSerializer notes output ─────────────────────────────────────────────

describe('PPTXSerializer notes serialization', () => {
    const baseSlide: ParsedSlide = {
        shapes: [],
        background: { type: 'solid', color: '#ffffff' },
        slideWidth: 9144000,
        slideHeight: 5143500,
        masterTheme: null,
    };

    it('includes notesSlide content-type override for slides with notes', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide, speakerNotes: 'Intro note' },
            { ...baseSlide },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        const contentTypes = await zip.file('[Content_Types].xml')?.async('string') ?? '';
        expect(contentTypes).toContain('notesSlide');
        expect(contentTypes).toContain('notesSlides/notesSlide1.xml');
        // Slide 2 has no notes, so it should not appear
        expect(contentTypes).not.toContain('notesSlides/notesSlide2.xml');
    });

    it('writes notesSlide XML file for slides with notes', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide, speakerNotes: 'Remember to demo live' },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        const notesFile = await zip.file('ppt/notesSlides/notesSlide1.xml')?.async('string');
        expect(notesFile).toBeDefined();
        expect(notesFile).toContain('Remember to demo live');
        expect(notesFile).toContain('p:notes');
    });

    it('writes notesSlide rels file for slides with notes', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide, speakerNotes: 'Some note' },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        const relsFile = await zip.file('ppt/notesSlides/_rels/notesSlide1.xml.rels')?.async('string');
        expect(relsFile).toBeDefined();
        // The rels file should reference back to the slide (OOXML: type="slide")
        expect(relsFile).toContain('../slides/slide1.xml');
    });

    it('adds notesSlide relationship to slide rels when notes present', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide, speakerNotes: 'Check timing' },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        const slideRels = await zip.file('ppt/slides/_rels/slide1.xml.rels')?.async('string');
        expect(slideRels).toContain('notesSlide');
        expect(slideRels).toContain('notesSlides/notesSlide1.xml');
    });

    it('does not write notes files for slides without notes', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        expect(zip.file('ppt/notesSlides/notesSlide1.xml')).toBeNull();
    });

    it('preserves multi-line notes across paragraphs', async () => {
        const slides: ParsedSlide[] = [
            { ...baseSlide, speakerNotes: 'First line\nSecond line' },
        ];
        const serializer = new PPTXSerializer();
        const blob = await serializer.serialize(slides);
        const { default: JSZip } = await import('jszip');
        const zip = await JSZip.loadAsync(blob);

        const notesFile = await zip.file('ppt/notesSlides/notesSlide1.xml')?.async('string') ?? '';
        expect(notesFile).toContain('First line');
        expect(notesFile).toContain('Second line');
        // Two separate <a:p> elements for two lines
        const paraCount = (notesFile.match(/<a:p>/g) ?? []).length;
        expect(paraCount).toBeGreaterThanOrEqual(2);
    });
});
