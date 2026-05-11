import { describe, it, expect } from 'vitest';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
  PageNumberElement,
} from '@/word/models';
import { DocumentEditSession } from '@/word/services/DocumentEditSession';
import { ElementType } from '@/word/interfaces';

describe('Page Numbers', () => {
  it('should insert current page number at run path', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Hello '),
        new RunElement('world'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'insertPageNumber',
      path: [0, 0],
      numberType: 'current',
    });

    const updated = session.getModel();
    const para = updated.body[0];
    
    expect(para.type).toBe(ElementType.Paragraph);
    if (para.type !== ElementType.Paragraph) return;
    
    expect(para.children.length).toBe(3);
    
    const pageNumElement = para.children[1];
    expect(pageNumElement.type).toBe(ElementType.PageNumber);
    if (pageNumElement.type !== ElementType.PageNumber) return;
    
    expect(pageNumElement.numberType).toBe('current');
  });

  it('should insert total pages number at run path', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Page '),
        new RunElement(' of total'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'insertPageNumber',
      path: [0, 0],
      numberType: 'total',
    });

    const updated = session.getModel();
    const para = updated.body[0];
    
    expect(para.type).toBe(ElementType.Paragraph);
    if (para.type !== ElementType.Paragraph) return;
    
    expect(para.children.length).toBe(3);
    
    const pageNumElement = para.children[1];
    expect(pageNumElement.type).toBe(ElementType.PageNumber);
    if (pageNumElement.type !== ElementType.PageNumber) return;
    
    expect(pageNumElement.numberType).toBe('total');
  });

  it('should insert page number at correct position', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('First'),
        new RunElement('Second'),
        new RunElement('Third'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    session.execute({
      type: 'insertPageNumber',
      path: [0, 1], // Insert after second run
      numberType: 'current',
    });

    const updated = session.getModel();
    const para = updated.body[0];
    
    expect(para.type).toBe(ElementType.Paragraph);
    if (para.type !== ElementType.Paragraph) return;
    
    expect(para.children.length).toBe(4);
    
    // Check order: First, Second, PageNumber, Third
    expect(para.children[0].type).toBe(ElementType.Run);
    expect(para.children[1].type).toBe(ElementType.Run);
    expect(para.children[2].type).toBe(ElementType.PageNumber);
    expect(para.children[3].type).toBe(ElementType.Run);
  });

  it('should support undo/redo for page number insertion', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Text'),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    // Initial state
    expect(session.getModel().body[0].children.length).toBe(1);
    
    // Insert page number
    session.execute({
      type: 'insertPageNumber',
      path: [0, 0],
      numberType: 'current',
    });
    expect(session.getModel().body[0].children.length).toBe(2);
    expect(session.getModel().body[0].children[1].type).toBe(ElementType.PageNumber);
    
    // Undo
    session.undo();
    expect(session.getModel().body[0].children.length).toBe(1);
    expect(session.getModel().body[0].children[0].type).toBe(ElementType.Run);
    
    // Redo
    session.redo();
    expect(session.getModel().body[0].children.length).toBe(2);
    expect(session.getModel().body[0].children[1].type).toBe(ElementType.PageNumber);
  });

  it('should insert multiple page numbers', () => {
    const model = new DocumentModel([
      new ParagraphElement([
        new RunElement('Page '),
        new RunElement(' of '),
      ]),
    ]);

    const session = new DocumentEditSession(model);
    
    // Insert current page number
    session.execute({
      type: 'insertPageNumber',
      path: [0, 0],
      numberType: 'current',
    });
    
    // Insert total pages (need to recalculate path after first insertion)
    session.execute({
      type: 'insertPageNumber',
      path: [0, 2], // After "of" run (which is now at index 2)
      numberType: 'total',
    });

    const updated = session.getModel();
    const para = updated.body[0];
    
    expect(para.type).toBe(ElementType.Paragraph);
    if (para.type !== ElementType.Paragraph) return;
    
    expect(para.children.length).toBe(4);
    
    // Check: "Page ", current#, " of ", total#
    expect(para.children[0].type).toBe(ElementType.Run);
    expect(para.children[1].type).toBe(ElementType.PageNumber);
    if (para.children[1].type === ElementType.PageNumber) {
      expect(para.children[1].numberType).toBe('current');
    }
    expect(para.children[2].type).toBe(ElementType.Run);
    expect(para.children[3].type).toBe(ElementType.PageNumber);
    if (para.children[3].type === ElementType.PageNumber) {
      expect(para.children[3].numberType).toBe('total');
    }
  });
});
