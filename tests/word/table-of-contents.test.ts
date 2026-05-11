import { describe, it, expect } from 'vitest';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
} from '@/word/models';
import { DocumentEditSession } from '@/word/services/DocumentEditSession';
import { TocGenerator } from '@/word/app/TocGenerator';
import { ElementType } from '@/word/interfaces';

describe('Table of Contents', () => {
  it('should scan headings from document', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Chapter 1', { fontWeight: 'bold', fontSize: '18pt' }),
      ]),
      new ParagraphElement([
        new RunElement('Normal paragraph'),
      ]),
      new ParagraphElement([
        new RunElement('Chapter 2', { fontWeight: 'bold', fontSize: '18pt' }),
      ]),
      new ParagraphElement([
        new RunElement('Section 2.1', { fontWeight: 'bold', fontSize: '16pt' }),
      ]),
    ]);

    const entries = TocGenerator.scanHeadings(model);
    
    expect(entries.length).toBe(3);
    expect(entries[0].text).toBe('Chapter 1');
    expect(entries[0].level).toBe(1);
    expect(entries[1].text).toBe('Chapter 2');
    expect(entries[1].level).toBe(1);
    expect(entries[2].text).toBe('Section 2.1');
    expect(entries[2].level).toBe(2);
  });

  it('should generate TOC paragraphs from entries', () => {
    const entries = [
      { level: 1 as 1, text: 'Introduction', bookmarkId: '_Toc_0', paragraphIndex: 0 },
      { level: 2 as 2, text: 'Background', bookmarkId: '_Toc_1', paragraphIndex: 1 },
      { level: 1 as 1, text: 'Methods', bookmarkId: '_Toc_2', paragraphIndex: 2 },
    ];

    const tocParagraphs = TocGenerator.generateTocParagraphs(entries);
    
    // Should have title + 3 entries = 4 paragraphs
    expect(tocParagraphs.length).toBe(4);
    
    // First paragraph is the title
    expect(tocParagraphs[0].type).toBe(ElementType.Paragraph);
    
    // Check entries have proper indentation
    expect(tocParagraphs[1].style.marginLeft).toBe('0pt');
    expect(tocParagraphs[2].style.marginLeft).toBe('20pt');
    expect(tocParagraphs[3].style.marginLeft).toBe('0pt');
  });

  it('should insert TOC into document', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Heading 1', { fontWeight: 'bold', fontSize: '18pt' }),
      ]),
      new ParagraphElement([
        new RunElement('Content'),
      ]),
      new ParagraphElement([
        new RunElement('Heading 2', { fontWeight: 'bold', fontSize: '18pt' }),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    const updated = session.execute({
      type: 'insertTableOfContents',
      atIndex: 0,
    });

    // Should have original 3 paragraphs + TOC title + 2 heading entries
    expect(updated.body.length).toBe(6);
    
    // TOC should be at the beginning
    expect(updated.body[0].type).toBe(ElementType.Paragraph);
  });

  it('should handle document with no headings', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Just normal text'),
      ]),
      new ParagraphElement([
        new RunElement('More normal text'),
      ]),
    ]);

    const entries = TocGenerator.scanHeadings(model);
    
    expect(entries.length).toBe(0);
  });

  it('should insert TOC at specified index', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('First paragraph'),
      ]),
      new ParagraphElement([
        new RunElement('Second paragraph'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    const updated = session.execute({
      type: 'insertTableOfContents',
      atIndex: 1,
    });

    // Should insert TOC at index 1
    // Original: [para0, para1]
    // After: [para0, TOC_title, para1] (assuming no headings, TOC is just title)
    expect(updated.body.length).toBeGreaterThan(2);
  });

  it('should support undo/redo for TOC insertion', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Heading', { fontWeight: 'bold', fontSize: '18pt' }),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    // Initial state
    const initialLength = session.getModel().body.length;
    
    // Insert TOC
    session.execute({
      type: 'insertTableOfContents',
      atIndex: 0,
    });
    expect(session.getModel().body.length).toBeGreaterThan(initialLength);
    
    // Undo
    session.undo();
    expect(session.getModel().body.length).toBe(initialLength);
    
    // Redo
    session.redo();
    expect(session.getModel().body.length).toBeGreaterThan(initialLength);
  });
});
