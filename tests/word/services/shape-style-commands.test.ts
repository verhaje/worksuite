import { describe, expect, it } from 'vitest';
import { DocumentEditSession } from '../../../src/word/services/DocumentEditSession';
import { DocumentModel, ParagraphElement, RunElement, ShapeElement } from '../../../src/word/models';

function makeSessionWithShape(): DocumentEditSession {
  const paragraph = new ParagraphElement([
    new RunElement('before'),
    new ShapeElement([], {
      width: '120px',
      height: '80px',
      backgroundColor: '#3b82f6',
      borderTop: '2px solid #1e40af',
      borderRight: '2px solid #1e40af',
      borderBottom: '2px solid #1e40af',
      borderLeft: '2px solid #1e40af',
    }, 'rect'),
  ]);
  return new DocumentEditSession(new DocumentModel([paragraph]));
}

describe('shape style commands', () => {
  it('updates shape fill and border style', () => {
    const session = makeSessionWithShape();

    session.execute({ type: 'setShapeFillColor', path: [0, 1], color: '#00aa00' });
    session.execute({ type: 'setShapeStrokeStyle', path: [0, 1], style: 'dash' });

    const paragraph = session.getModel().body[0] as ParagraphElement;
    const shape = paragraph.children[1] as ShapeElement;

    expect(shape.style.backgroundColor).toBe('#00aa00');
    expect(shape.style.borderTop).toContain('dashed');
    expect(shape.style.borderDash).toBe('dash');
  });
});
