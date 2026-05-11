import { describe, it, expect, beforeEach, vi } from 'vitest';
import { ShapePositionPanel } from '../../src/slides/edit/ShapePositionPanel';
import type { ShapeBase, SlideSize } from '../../src/slides/types';

describe('ShapePositionPanel dialog behavior', () => {
  let container: HTMLElement;

  beforeEach(() => {
    container = document.createElement('div');
    document.body.appendChild(container);
  });

  it('opens as a dialog and closes with close button', () => {
    const panel = new ShapePositionPanel();
    panel.mount(container);

    const shape = {
      x: 10,
      y: 10,
      width: 20,
      height: 20,
      rotation: 0,
    } as ShapeBase;
    const slideSize = { cx: 9144000, cy: 5143500 } as SlideSize;

    panel.show(shape, slideSize, {
      onChanging: vi.fn(),
      onChanged: vi.fn(),
    });

    const overlay = container.querySelector('.shape-props-dialog-overlay') as HTMLElement;
    expect(overlay).not.toBeNull();
    expect(overlay.hidden).toBe(false);

    const close = container.querySelector('.shape-props-dialog__close') as HTMLButtonElement;
    close.click();

    expect(overlay.hidden).toBe(true);
  });
});
