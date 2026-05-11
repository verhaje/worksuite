import { describe, it, expect } from 'vitest';
import { DocumentEditSession } from '../../src/word/services/DocumentEditSession';
import { DocumentModel } from '../../src/word/models/DocumentModel';
import { ParagraphElement } from '../../src/word/models/ParagraphElement';
import { RunElement } from '../../src/word/models/RunElement';
import type { IStyleProperties } from '../../src/word/interfaces';

describe('Inline Style Commands', () => {
  describe('strikethrough', () => {
    it('should toggle strikethrough on a run', () => {
      const run = new RunElement('Hello', {});
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Toggle strikethrough on
      const result1 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'strikethrough',
        enabled: true,
      });

      const updatedRun1 = result1.body[0].children[0] as RunElement;
      expect(updatedRun1.style.textDecoration).toContain('line-through');

      // Toggle strikethrough off
      const result2 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'strikethrough',
        enabled: false,
      });

      const updatedRun2 = result2.body[0].children[0] as RunElement;
      expect(updatedRun2.style.textDecoration).toBeUndefined();
    });

    it('should preserve underline when toggling strikethrough', () => {
      const run = new RunElement('Hello', { textDecoration: 'underline' });
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Add strikethrough while underline is present
      const result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'strikethrough',
        enabled: true,
      });

      const updatedRun = result.body[0].children[0] as RunElement;
      expect(updatedRun.style.textDecoration).toContain('underline');
      expect(updatedRun.style.textDecoration).toContain('line-through');
    });

    it('should preserve strikethrough when toggling underline', () => {
      const run = new RunElement('Hello', { textDecoration: 'line-through' });
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Add underline while strikethrough is present
      const result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'underline',
        enabled: true,
      });

      const updatedRun = result.body[0].children[0] as RunElement;
      expect(updatedRun.style.textDecoration).toContain('underline');
      expect(updatedRun.style.textDecoration).toContain('line-through');
    });
  });

  describe('subscript and superscript', () => {
    it('should toggle subscript on a run', () => {
      const run = new RunElement('H2O', {});
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Toggle subscript on
      const result1 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'subscript',
        enabled: true,
      });

      const updatedRun1 = result1.body[0].children[0] as RunElement;
      expect(updatedRun1.style.verticalAlign).toBe('sub');

      // Toggle subscript off
      const result2 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'subscript',
        enabled: false,
      });

      const updatedRun2 = result2.body[0].children[0] as RunElement;
      expect(updatedRun2.style.verticalAlign).toBeUndefined();
    });

    it('should toggle superscript on a run', () => {
      const run = new RunElement('x2', {});
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Toggle superscript on
      const result1 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'superscript',
        enabled: true,
      });

      const updatedRun1 = result1.body[0].children[0] as RunElement;
      expect(updatedRun1.style.verticalAlign).toBe('super');

      // Toggle superscript off
      const result2 = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'superscript',
        enabled: false,
      });

      const updatedRun2 = result2.body[0].children[0] as RunElement;
      expect(updatedRun2.style.verticalAlign).toBeUndefined();
    });

    it('should replace subscript with superscript', () => {
      const run = new RunElement('x', { verticalAlign: 'sub' });
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Enable superscript (should replace subscript)
      const result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'superscript',
        enabled: true,
      });

      const updatedRun = result.body[0].children[0] as RunElement;
      expect(updatedRun.style.verticalAlign).toBe('super');
    });

    it('should replace superscript with subscript', () => {
      const run = new RunElement('x', { verticalAlign: 'super' });
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Enable subscript (should replace superscript)
      const result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'subscript',
        enabled: true,
      });

      const updatedRun = result.body[0].children[0] as RunElement;
      expect(updatedRun.style.verticalAlign).toBe('sub');
    });
  });

  describe('combined styles', () => {
    it('should handle bold, underline, and strikethrough together', () => {
      const run = new RunElement('Important', { fontWeight: 'bold' });
      const paragraph = new ParagraphElement([run]);
      const model = new DocumentModel([paragraph]);
      const session = new DocumentEditSession(model);

      // Add underline
      let result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'underline',
        enabled: true,
      });

      // Add strikethrough
      result = session.execute({
        type: 'toggleInlineStyle',
        path: [0, 0],
        style: 'strikethrough',
        enabled: true,
      });

      const updatedRun = result.body[0].children[0] as RunElement;
      expect(updatedRun.style.fontWeight).toBe('bold');
      expect(updatedRun.style.textDecoration).toContain('underline');
      expect(updatedRun.style.textDecoration).toContain('line-through');
    });
  });
});
