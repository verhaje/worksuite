import { describe, expect, it } from 'vitest';
import { TextEditor } from '../../src/slides/edit/TextEditor';
import type { ShapeBase, TextContent } from '../../src/slides/types';

describe('TextEditor paragraph alignment', () => {
  it('persists paragraph text alignment from editable DOM back to model text runs', () => {
    const host = document.createElement('div');
    document.body.appendChild(host);

    const textBox = document.createElement('div');
    textBox.className = 'shape-text-box';
    textBox.innerHTML = '<div class="pptx-paragraph" style="text-align: center;"><span>Hello</span></div>';
    host.appendChild(textBox);

    const shape = {
      text: {
        paragraphs: [[{ text: 'Hello', align: 'left' }]],
      },
    } as ShapeBase;

    const editor = new TextEditor();
    let committed: Partial<ShapeBase> | null = null;

    editor.activate(textBox, shape, (updatedShape) => {
      committed = updatedShape;
    });
    editor.deactivate();

    const text = committed?.text as TextContent;
    const firstRun = text.paragraphs[0][0];
    expect(firstRun.align).toBe('center');
  });
});
