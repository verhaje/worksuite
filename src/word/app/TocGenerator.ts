import type { IDocumentModel, IDocumentElement, HeaderStyleLevel } from '../interfaces';
import { ElementType } from '../interfaces';
import { ParagraphElement, RunElement, HyperlinkElement } from '../models';

export interface ITocEntry {
  level: 1 | 2 | 3;
  text: string;
  bookmarkId: string;
  paragraphIndex: number;
}

/**
 * Scans a document for heading paragraphs and builds a Table of Contents structure.
 */
export class TocGenerator {
  /**
   * Scans the document body for heading paragraphs (heading1, heading2, heading3).
   * Returns an array of TOC entries with heading level, text content, and paragraph index.
   */
  public static scanHeadings(model: IDocumentModel): ITocEntry[] {
    const entries: ITocEntry[] = [];
    
    model.body.forEach((element, index) => {
      if (element.type === ElementType.Paragraph) {
        const paragraph = element as ParagraphElement;
        const level = this.getHeadingLevel(paragraph);
        
        if (level) {
          const text = this.extractParagraphText(paragraph);
          const bookmarkId = `_Toc_${index}`;
          
          entries.push({
            level,
            text: text || `Heading ${level}`,
            bookmarkId,
            paragraphIndex: index,
          });
        }
      }
    });
    
    return entries;
  }

  /**
   * Generates TOC paragraphs from scanned heading entries.
   * Each entry is a hyperlinked paragraph with appropriate indentation.
   */
  public static generateTocParagraphs(entries: ITocEntry[]): ParagraphElement[] {
    const tocParagraphs: ParagraphElement[] = [];
    
    // Title paragraph
    const titlePara = new ParagraphElement(
      [new RunElement('Table of Contents', { fontWeight: 'bold', fontSize: '16pt' })],
      { marginBottom: '12pt' },
    );
    tocParagraphs.push(titlePara);
    
    // TOC entries
    entries.forEach((entry, index) => {
      const indent = (entry.level - 1) * 20; // 20pt per level
      
      // Create hyperlink to bookmark
      const link = new HyperlinkElement(
        [new RunElement(entry.text, { color: '#0563c1', textDecoration: 'underline' })],
        `#${entry.bookmarkId}`,
        '',
      );
      
      const para = new ParagraphElement(
        [link],
        {
          marginLeft: `${indent}pt`,
          marginBottom: '6pt',
        },
      );
      
      tocParagraphs.push(para);
    });
    
    return tocParagraphs;
  }

  /**
   * Extracts plain text content from a paragraph (for TOC display).
   */
  private static extractParagraphText(paragraph: ParagraphElement): string {
    const textParts: string[] = [];
    
    const extractFromElement = (element: IDocumentElement): void => {
      if (element.type === ElementType.Run) {
        const run = element as RunElement;
        // RunElement has a text property directly
        if (run.text) {
          textParts.push(run.text);
        }
      } else if (element.children && element.children.length > 0) {
        element.children.forEach(extractFromElement);
      }
    };
    
    paragraph.children.forEach(extractFromElement);
    
    return textParts.join('').trim();
  }

  /**
   * Determines if a paragraph is a heading and returns its level (1-3).
   */
  private static getHeadingLevel(paragraph: ParagraphElement): 1 | 2 | 3 | null {
    // Check for heading styles in paragraph or first run
    const paraStyle = paragraph.style;
    
    // Check paragraph-level header style
    if (paraStyle?.fontWeight === 'bold' || paraStyle?.fontSize) {
      // Heuristic: fontSize >= 14pt = heading
      const size = paraStyle.fontSize ? parseFloat(paraStyle.fontSize) : 0;
      if (size >= 18) return 1;
      if (size >= 16) return 2;
      if (size >= 14) return 3;
    }
    
    // Check first run for heading style
    if (paragraph.children.length > 0) {
      const firstElement = paragraph.children[0];
      if (firstElement.type === ElementType.Run) {
        const run = firstElement as RunElement;
        const runStyle = run.style;
        
        if (runStyle?.fontWeight === 'bold' || runStyle?.fontSize) {
          const size = runStyle.fontSize ? parseFloat(runStyle.fontSize) : 0;
          if (size >= 18) return 1;
          if (size >= 16) return 2;
          if (size >= 14) return 3;
        }
      }
    }
    
    // Check for heading style name (from DOCX named styles)
    const styleName = (paragraph as any).styleName || '';
    if (styleName.toLowerCase().includes('heading 1') || styleName.toLowerCase().includes('heading1')) {
      return 1;
    }
    if (styleName.toLowerCase().includes('heading 2') || styleName.toLowerCase().includes('heading2')) {
      return 2;
    }
    if (styleName.toLowerCase().includes('heading 3') || styleName.toLowerCase().includes('heading3')) {
      return 3;
    }
    
    return null;
  }
}
