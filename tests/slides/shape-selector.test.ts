import { describe, it, expect } from 'vitest';
import { ShapeSelector } from '../../src/slides/edit/ShapeSelector';
import type { ShapeBase } from '../../src/slides/types';

describe('ShapeSelector transform sync', () => {
  it('applies rotation and flip transforms to selection overlay', () => {
    const selector = new ShapeSelector();
    const slideEl = document.createElement('div');
    document.body.appendChild(slideEl);

    const shape = {
      x: 10,
      y: 10,
      width: 20,
      height: 20,
      rotation: 35,
      flipH: true,
      flipV: false,
    } as ShapeBase;

    selector.show(shape, slideEl);

    const overlay = selector.element as HTMLElement;
    expect(overlay).not.toBeNull();
    expect(overlay.style.transform).toContain('rotate(35deg)');
    expect(overlay.style.transform).toContain('scale(-1, 1)');

    selector.hide();
  });
});
