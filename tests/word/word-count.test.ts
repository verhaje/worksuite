import { describe, it, expect } from 'vitest';
import { countDocumentWords } from '../../src/word/app/WordCountUtils';
import { DocumentModel } from '../../src/word/models/DocumentModel';
import { ParagraphElement } from '../../src/word/models/ParagraphElement';
import { RunElement } from '../../src/word/models/RunElement';
import { TableElement, TableRowElement, TableCellElement } from '../../src/word/models';

describe('Word Count Utilities', () => {
  describe('countDocumentWords', () => {
    it('should count words in a simple document', () => {
      const run = new RunElement('Hello world');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(2);
      expect(stats.characters).toBe(11);
      expect(stats.charactersNoSpaces).toBe(10);
    });

    it('should count words in multiple paragraphs', () => {
      const p1 = new ParagraphElement([new RunElement('First paragraph here')]);
      const p2 = new ParagraphElement([new RunElement('Second paragraph there')]);
      const model = new DocumentModel([p1, p2]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(6); // 3 + 3
      expect(stats.characters).toBe(42); // "First paragraph here" + "Second paragraph there"
    });

    it('should handle multiple runs in a paragraph', () => {
      const run1 = new RunElement('Hello ');
      const run2 = new RunElement('bold ');
      const run3 = new RunElement('world');
      const paragraph = new ParagraphElement([run1, run2, run3]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(3);
      expect(stats.characters).toBe(16);
    });

    it('should handle empty paragraphs', () => {
      const p1 = new ParagraphElement([new RunElement('')]);
      const p2 = new ParagraphElement([new RunElement('Hello')]);
      const model = new DocumentModel([p1, p2]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(1);
      expect(stats.characters).toBe(5);
    });

    it('should count words with punctuation correctly', () => {
      const run = new RunElement("Hello, world! How's everything?");
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(4); // "Hello,", "world!", "How's", "everything?"
      expect(stats.characters).toBe(31);
    });

    it('should handle multiple spaces and tabs', () => {
      const run = new RunElement('Hello    world\t\tthere');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(3);
      expect(stats.charactersNoSpaces).toBe(15); // "Helloworldthere"
    });

    it('should count words in tables', () => {
      const cell1 = new TableCellElement([
        new ParagraphElement([new RunElement('Cell one')]),
      ]);
      const cell2 = new TableCellElement([
        new ParagraphElement([new RunElement('Cell two')]),
      ]);
      const row = new TableRowElement([cell1, cell2]);
      const table = new TableElement([row]);
      const model = new DocumentModel([table]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(4); // "Cell", "one", "Cell", "two"
      expect(stats.characters).toBe(16);
    });

    it('should count words in complex nested tables', () => {
      const cell1 = new TableCellElement([
        new ParagraphElement([new RunElement('First')]),
        new ParagraphElement([new RunElement('Second')]),
      ]);
      const cell2 = new TableCellElement([
        new ParagraphElement([new RunElement('Third paragraph')]),
      ]);
      const row = new TableRowElement([cell1, cell2]);
      const table = new TableElement([row]);
      
      const regularParagraph = new ParagraphElement([new RunElement('Before table')]);
      const afterParagraph = new ParagraphElement([new RunElement('After table')]);
      
      const model = new DocumentModel([regularParagraph, table, afterParagraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(8); // "Before", "table", "First", "Second", "Third", "paragraph", "After", "table"
      expect(stats.characters).toBe(49); // Total characters including spaces
    });

    it('should handle newlines and whitespace', () => {
      const run = new RunElement('Line one\nLine two\r\nLine three');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(6);
      expect(stats.charactersNoSpaces).toBe(23); // "LineonLineLinethree"
    });

    it('should handle documents with only whitespace', () => {
      const run = new RunElement('   \t\n   ');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(0);
      expect(stats.charactersNoSpaces).toBe(0);
      expect(stats.characters).toBeGreaterThan(0);
    });

    it('should handle special characters and symbols', () => {
      const run = new RunElement('Email: test@example.com | Price: $99.99');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(5); // "Email:", "test@example.com", "|", "Price:", "$99.99"
      expect(stats.characters).toBe(39);
    });

    it('should return zero for completely empty document', () => {
      const model = new DocumentModel([]);

      const stats = countDocumentWords(model);
      
      expect(stats.words).toBe(0);
      expect(stats.characters).toBe(0);
      expect(stats.charactersNoSpaces).toBe(0);
    });

    it('should count hyphenated words as multiple words', () => {
      const run = new RunElement('state-of-the-art technology');
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);

      const stats = countDocumentWords(model);
      
      // "state-of-the-art" is one token, "technology" is another
      expect(stats.words).toBe(2);
    });
  });
});
