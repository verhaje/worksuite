import type { ShapeBase } from '../types';

export type HandleType =
  | 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'
  | 'rotate';

/**
 * Renders a floating selection overlay with resize and rotate handles
 * over the currently selected shape on the slide.
 */
export class ShapeSelector {
  private overlay: HTMLElement | null = null;

  private buildTransform(shape: ShapeBase): string {
    const rotation = shape.rotation ?? 0;
    const hasFlip = Boolean(shape.flipH || shape.flipV);
    if (!hasFlip) {
      return `rotate(${rotation}deg)`;
    }
    const scaleX = shape.flipH ? -1 : 1;
    const scaleY = shape.flipV ? -1 : 1;
    return `rotate(${rotation}deg) scale(${scaleX}, ${scaleY})`;
  }

  /** Attach the overlay DOM inside the slide element (position:relative). */
  show(shape: ShapeBase, slideEl: HTMLElement): void {
    this.hide();

    const overlay = document.createElement('div');
    overlay.className = 'shape-selection-overlay';
    overlay.dataset.selectorOverlay = '1';

    const x = shape.x;
    const y = shape.y;
    const w = shape.width;
    const h = shape.height;
    overlay.style.cssText = [
      `position: absolute`,
      `left: ${x}%`,
      `top: ${y}%`,
      `width: ${w}%`,
      `height: ${h}%`,
      `transform: ${this.buildTransform(shape)}`,
      `transform-origin: center center`,
      `box-sizing: border-box`,
      `pointer-events: none`,    // children handle events
      `z-index: 9999`,
    ].join('; ');

    // Eight resize handles
    const HANDLES: HandleType[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
    for (const pos of HANDLES) {
      const handle = this.createHandle(pos);
      overlay.appendChild(handle);
    }

    // Rotate handle (above top-center)
    const rotateHandle = this.createHandle('rotate');
    overlay.appendChild(rotateHandle);

    slideEl.appendChild(overlay);
    this.overlay = overlay;
  }

  hide(): void {
    this.overlay?.remove();
    this.overlay = null;
  }

  /** Update overlay position from a (possibly changed) shape object. */
  update(shape: ShapeBase): void {
    if (!this.overlay) return;
    this.overlay.style.left = `${shape.x}%`;
    this.overlay.style.top = `${shape.y}%`;
    this.overlay.style.width = `${shape.width}%`;
    this.overlay.style.height = `${shape.height}%`;
    this.overlay.style.transform = this.buildTransform(shape);
  }

  get element(): HTMLElement | null {
    return this.overlay;
  }

  private createHandle(pos: HandleType): HTMLElement {
    const el = document.createElement('div');
    el.className = `shape-handle shape-handle-${pos}`;
    el.dataset.handle = pos;
    el.style.pointerEvents = 'all';
    return el;
  }
}
