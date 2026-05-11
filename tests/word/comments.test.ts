import { describe, it, expect } from 'vitest';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
} from '@/word/models';
import { DocumentEditSession } from '@/word/services/DocumentEditSession';
import { ElementType } from '@/word/interfaces';

describe('Comments', () => {
  it('should insert comment at run path', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Hello '),
        new RunElement('world'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    const updated = session.execute({
      type: 'insertComment',
      path: [0, 0],
      commentText: 'This is a test comment',
      author: 'Test User',
    });

    const para = updated.body[0];
    
    expect(para.type).toBe(ElementType.Paragraph);
    if (para.type !== ElementType.Paragraph) return;
    
    // Should have 3 elements: run, comment, run
    expect(para.children.length).toBe(3);
    
    const commentElement = para.children[1];
    expect(commentElement.type).toBe(ElementType.CommentRef);
  });

  it('should add comment to comments map', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Text'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    const updated = session.execute({
      type: 'insertComment',
      path: [0, 0],
      commentText: 'Important note',
      author: 'Reviewer',
    });

    expect(updated.comments).toBeDefined();
    expect(updated.comments!.size).toBe(1);
  });

  it('should support multiple comments', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('First '),
        new RunElement('Second'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    // Add first comment
    let updated = session.execute({
      type: 'insertComment',
      path: [0, 0],
      commentText: 'Comment 1',
    });
    
    // Create new session with updated model
    const session2 = new DocumentEditSession(updated);
    
    // Add second comment (path changes after first insertion)
    updated = session2.execute({
      type: 'insertComment',
      path: [0, 2], // After first comment
      commentText: 'Comment 2',
    });

    expect(updated.comments!.size).toBe(2);
  });

  it('should support undo/redo for comment insertion', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Text'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    // Initial state
    expect(session.getModel().body[0].children.length).toBe(1);
    expect(session.getModel().comments?.size || 0).toBe(0);
    
    // Insert comment
    session.execute({
      type: 'insertComment',
      path: [0, 0],
      commentText: 'Test comment',
    });
    expect(session.getModel().body[0].children.length).toBe(2);
    expect(session.getModel().comments!.size).toBe(1);
    
    // Undo
    session.undo();
    expect(session.getModel().body[0].children.length).toBe(1);
    expect(session.getModel().comments?.size || 0).toBe(0);
    
    // Redo
    session.redo();
    expect(session.getModel().body[0].children.length).toBe(2);
    expect(session.getModel().comments!.size).toBe(1);
  });

  it('should generate unique comment IDs', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('First '),
        new RunElement('Second '),
        new RunElement('Third'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    const updated1 = session.execute({
      type: 'insertComment',
      path: [0, 0],
      commentText: 'Comment 1',
    });
    
    // After first insert: [Run("First "), CommentRef, Run("Second "), Run("Third")]
    // So index 2 is now the "Second" run
    const session2 = new DocumentEditSession(updated1);
    const updated2 = session2.execute({
      type: 'insertComment',
      path: [0, 2],
      commentText: 'Comment 2',
    });

    const commentIds = Array.from(updated2.comments!.keys());
    expect(commentIds.length).toBe(2);
    expect(commentIds[0]).not.toBe(commentIds[1]);
  });
});
