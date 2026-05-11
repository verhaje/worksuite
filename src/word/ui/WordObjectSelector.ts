export type WordObjectHandleType =
  | 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'
  | 'rotate';

export interface WordObjectSelectorCallbacks {
  /** Called when a resize drag finishes. Provides new pixel dimensions. */
  onResizeEnd(widthPx: number, heightPx: number): void;
  /** Called when a rotate drag finishes. Provides the new absolute rotation in degrees. */
  onRotateEnd(degrees: number): void;
}

interface DragState {
  mode: WordObjectHandleType;
  startClientX: number;
  startClientY: number;
  startWidth: number;
  startHeight: number;
  startRotation: number;
  hostRect: DOMRect;
}

/**
 * Renders a selection overlay with 8 resize handles and 1 rotate handle
 * over a positioned word document element (image or shape).
 * Uses pointer events for smooth drag interactions.
 */
export class WordObjectSelector {
  private overlay: HTMLElement | null = null;
  private host: HTMLElement | null = null;
  private callbacks: WordObjectSelectorCallbacks | null = null;
  private dragState: DragState | null = null;

  private boundPointerMove: (e: PointerEvent) => void;
  private boundPointerUp: (e: PointerEvent) => void;

  constructor() {
    this.boundPointerMove = (e) => this.onPointerMove(e);
    this.boundPointerUp = (e) => this.onPointerUp(e);
  }

  /**
   * Show the selection overlay attached inside `host`.
   * The host element must be position:relative.
   */
  show(
    host: HTMLElement,
    initialRotation: number,
    callbacks: WordObjectSelectorCallbacks,
  ): void {
    this.hide();

    this.host = host;
    this.callbacks = callbacks;

    host.style.position = host.style.position || 'relative';

    const overlay = document.createElement('div');
    overlay.className = 'word-object-selector';
    overlay.dataset.wordSelector = '1';

    const handles: WordObjectHandleType[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
    for (const pos of handles) {
      overlay.appendChild(this.createHandle(pos));
    }
    overlay.appendChild(this.createHandle('rotate'));

    overlay.addEventListener('pointerdown', (e) => this.onPointerDown(e));

    host.appendChild(overlay);
    this.overlay = overlay;
  }

  hide(): void {
    document.removeEventListener('pointermove', this.boundPointerMove);
    document.removeEventListener('pointerup', this.boundPointerUp);
    this.overlay?.remove();
    this.overlay = null;
    this.host = null;
    this.callbacks = null;
    this.dragState = null;
  }

  private updateRotation(degrees: number): void {
    if (this.overlay) {
      this.overlay.style.transform = `rotate(${degrees}deg)`;
    }
  }

  private createHandle(pos: WordObjectHandleType): HTMLElement {
    const el = document.createElement('div');
    el.className = `word-object-handle word-object-handle-${pos}`;
    if (pos === 'se') {
      el.classList.add('docx-image-resize-handle');
    }
    el.dataset.wordHandle = pos;
    return el;
  }

  private onPointerDown(e: PointerEvent): void {
    const target = e.target as HTMLElement;
    const handleEl = target.closest<HTMLElement>('[data-word-handle]');
    if (!handleEl || !this.host) return;

    const mode = handleEl.dataset.wordHandle as WordObjectHandleType;
    e.preventDefault();
    e.stopPropagation();

    const rect = this.host.getBoundingClientRect();
    const style = window.getComputedStyle(this.host);
    const startWidth = parseFloat(style.width) || rect.width;
    const startHeight = parseFloat(style.height) || rect.height;

    const innerImg = this.host.querySelector<HTMLImageElement>('img');
    const innerWidth = innerImg ? (parseFloat(window.getComputedStyle(innerImg).width) || startWidth) : startWidth;
    const innerHeight = innerImg ? (parseFloat(window.getComputedStyle(innerImg).height) || startHeight) : startHeight;

    // Parse current rotation from host transform (overlay inherits it via CSS)
    const hostTransform = this.host?.style.transform ?? '';
    const rotMatch = hostTransform.match(/rotate\(([^d]+)deg\)/);
    const startRotation = rotMatch ? parseFloat(rotMatch[1]) : 0;

    this.dragState = {
      mode,
      startClientX: e.clientX,
      startClientY: e.clientY,
      startWidth: Math.max(8, Math.round(innerWidth)),
      startHeight: Math.max(8, Math.round(innerHeight)),
      startRotation,
      hostRect: rect,
    };

    (e.target as HTMLElement).setPointerCapture(e.pointerId);

    document.addEventListener('pointermove', this.boundPointerMove);
    document.addEventListener('pointerup', this.boundPointerUp);
  }

  private onPointerMove(e: PointerEvent): void {
    if (!this.dragState || !this.host) return;

    const { mode, startClientX, startClientY, startWidth, startHeight, hostRect } = this.dragState;

    if (mode === 'rotate') {
      const centerX = hostRect.left + hostRect.width / 2;
      const centerY = hostRect.top + hostRect.height / 2;
      const angle = Math.atan2(e.clientY - centerY, e.clientX - centerX) * 180 / Math.PI + 90;
      if (this.host) {
        this.host.style.transform = `rotate(${Math.round(angle)}deg)`;
      }
      return;
    }

    // Resize
    const dx = e.clientX - startClientX;
    const dy = e.clientY - startClientY;
    const { w, h } = this.computeResize(mode, dx, dy, startWidth, startHeight);

    this.host.style.width = `${w}px`;
    const innerImg = this.host.querySelector<HTMLImageElement>('img');
    const innerCanvas = this.host.querySelector<HTMLCanvasElement>('canvas');
    if (innerImg) {
      innerImg.style.width = '100%';
      innerImg.style.height = `${h}px`;
    } else if (innerCanvas) {
      innerCanvas.style.width = '100%';
      innerCanvas.style.height = `${h}px`;
      this.host.style.height = `${h}px`;
    } else {
      this.host.style.height = `${h}px`;
    }
  }

  private onPointerUp(e: PointerEvent): void {
    if (!this.dragState || !this.callbacks || !this.host) return;

    const { mode, startClientX, startClientY, startWidth, startHeight } = this.dragState;

    document.removeEventListener('pointermove', this.boundPointerMove);
    document.removeEventListener('pointerup', this.boundPointerUp);

    if (mode === 'rotate') {
      const { hostRect } = this.dragState;
      const centerX = hostRect.left + hostRect.width / 2;
      const centerY = hostRect.top + hostRect.height / 2;
      const angle = Math.atan2(e.clientY - centerY, e.clientX - centerX) * 180 / Math.PI + 90;
      const finalDeg = ((Math.round(angle) % 360) + 360) % 360;
      if (this.host) {
        this.host.style.transform = `rotate(${finalDeg}deg)`;
      }
      this.callbacks.onRotateEnd(finalDeg);
    } else {
      const dx = e.clientX - startClientX;
      const dy = e.clientY - startClientY;
      const { w, h } = this.computeResize(mode, dx, dy, startWidth, startHeight);
      this.callbacks.onResizeEnd(w, h);
    }

    this.dragState = null;
  }

  private computeResize(
    mode: WordObjectHandleType,
    dx: number,
    dy: number,
    startWidth: number,
    startHeight: number,
  ): { w: number; h: number } {
    let w = startWidth;
    let h = startHeight;

    if (mode === 'e' || mode === 'ne' || mode === 'se') {
      w = Math.max(8, Math.round(startWidth + dx));
    } else if (mode === 'w' || mode === 'nw' || mode === 'sw') {
      w = Math.max(8, Math.round(startWidth - dx));
    }

    if (mode === 's' || mode === 'se' || mode === 'sw') {
      h = Math.max(8, Math.round(startHeight + dy));
    } else if (mode === 'n' || mode === 'ne' || mode === 'nw') {
      h = Math.max(8, Math.round(startHeight - dy));
    }

    return { w, h };
  }
}
