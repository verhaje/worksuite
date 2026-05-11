import type { AnyShape, ShapeBase } from '../types';
import { ShapeSelector, type HandleType } from './ShapeSelector';
import { TextEditor } from './TextEditor';

export interface EditManagerCallbacks {
  /** A shape's position/size was changed — caller should update model & re-render thumbnails. */
  onShapeChanged(shapeIdx: number, updatedFields: Partial<ShapeBase>): void;
  /** Called at the START of a drag with the shape's state before any movement. */
  onShapeChanging?(shapeIdx: number, beforeShape: Partial<ShapeBase>): void;
  /** Called at the START of a multi-shape move drag. */
  onShapesChanging?(beforeShapes: Array<{ shapeIdx: number; beforeShape: Partial<ShapeBase> }>): void;
  /** Called at the END of a multi-shape move drag. */
  onShapesChanged?(updatedShapes: Array<{ shapeIdx: number; updatedFields: Partial<ShapeBase> }>): void;
  /** Caller should delete the shape from the model and re-render. */
  onShapeDeleted(shapeIdx: number): void;
  /** Caller should delete all selected shapes from the model and re-render. */
  onShapesDeleted?(shapeIndices: number[]): void;
  /** User double-clicked a non-text shape — insert text if desired. */
  onAddText(shapeIdx: number): void;
  /** Selection changed */
  onSelectionChanged(shapeIdx: number | null, selectedShapeIndices: number[]): void;
}

type DragMode =
  | 'move'
  | 'resize-nw' | 'resize-n' | 'resize-ne' | 'resize-e'
  | 'resize-se' | 'resize-s' | 'resize-sw' | 'resize-w'
  | 'rotate';

/**
 * EditManager wires pointer-event interactions to shape manipulation.
 * It lives for one "session" of displayed slide and must be re-activated
 * when the slide changes.
 */
export class EditManager {
  private slideEl: HTMLElement | null = null;
  private shapes: AnyShape[] = [];
  private zoomScale = 1;
  private callbacks: EditManagerCallbacks | null = null;

  private selectedIdx: number | null = null;
  private selectedIndices: Set<number> = new Set();
  private selector = new ShapeSelector();
  private textEditor = new TextEditor();

  // drag state
  private isDragging = false;
  private dragMode: DragMode | null = null;
  private dragStartX = 0;
  private dragStartY = 0;
  private dragStartShape: Partial<ShapeBase> = {};
  private dragStartShapes: Map<number, Partial<ShapeBase>> = new Map();
  private slideRect: DOMRect | null = null;

  // bound listeners (to detach later)
  private boundPointerDown: (e: PointerEvent) => void;
  private boundPointerMove: (e: PointerEvent) => void;
  private boundPointerUp: (e: PointerEvent) => void;
  private boundKeyDown: (e: KeyboardEvent) => void;

  constructor() {
    this.boundPointerDown = (e) => this.onPointerDown(e);
    this.boundPointerMove = (e) => this.onPointerMove(e);
    this.boundPointerUp = (e) => this.onPointerUp(e);
    this.boundKeyDown = (e) => this.onKeyDown(e);
  }

  /**
   * Attach to a newly rendered slide element.
   * Call deactivate() before calling activate() again.
   */
  activate(
    slideEl: HTMLElement,
    shapes: AnyShape[],
    zoomScale: number,
    callbacks: EditManagerCallbacks,
  ): void {
    this.slideEl = slideEl;
    this.shapes = shapes;
    this.zoomScale = zoomScale;
    this.callbacks = callbacks;
    this.selectedIdx = null;
    this.selectedIndices.clear();

    slideEl.addEventListener('pointerdown', this.boundPointerDown);
    document.addEventListener('pointermove', this.boundPointerMove);
    document.addEventListener('pointerup', this.boundPointerUp);
    document.addEventListener('keydown', this.boundKeyDown);
  }

  deactivate(): void {
    this.selector.hide();
    this.textEditor.deactivate();
    this.slideEl?.removeEventListener('pointerdown', this.boundPointerDown);
    document.removeEventListener('pointermove', this.boundPointerMove);
    document.removeEventListener('pointerup', this.boundPointerUp);
    document.removeEventListener('keydown', this.boundKeyDown);
    this.slideEl = null;
    this.shapes = [];
    this.selectedIdx = null;
    this.selectedIndices.clear();
    this.isDragging = false;
    this.dragMode = null;
    this.dragStartShapes.clear();
  }

  /** Update zoom without re-activating. */
  setZoom(zoomScale: number): void {
    this.zoomScale = zoomScale;
  }

  /**
   * Re-apply CSS position/size/rotation styles for the currently selected shape
   * directly from the model, and refresh the selection overlay to match.
   * Call this after externally modifying the selected shape's geometry (e.g. from
   * the position/size panel inputs) without going through a full slide re-render.
   */
  refreshSelectedShape(): void {
    if (this.selectedIdx === null) return;
    const shape = this.shapes[this.selectedIdx] as ShapeBase;
    if (!shape) return;
    this.applyShapeStyle(this.selectedIdx, shape);
    this.selector.update(shape);
  }

  /** True when the text editor is active (user is editing text in a shape). */
  get isEditingText(): boolean {
    return this.textEditor.isActive;
  }

  /** Re-sync shapes array after external model changes. */
  updateShapes(shapes: AnyShape[]): void {
    this.shapes = shapes;
    if (this.selectedIdx !== null && this.slideEl && this.selectedIndices.size === 1) {
      const shape = this.shapes[this.selectedIdx];
      if (shape) this.selector.update(shape as ShapeBase);
    }
    this.refreshSelectionDecoration();
  }

  selectShape(idx: number | null): void {
    if (idx === null) {
      this.selectShapes([], null);
      return;
    }
    this.selectShapes([idx], idx);
  }

  selectShapes(indices: number[], primaryIdx: number | null = null): void {
    this.textEditor.deactivate();
    const valid = indices.filter((i) => Number.isInteger(i) && i >= 0 && i < this.shapes.length);
    this.selectedIndices = new Set(valid);

    if (this.selectedIndices.size === 0) {
      this.selectedIdx = null;
      this.selector.hide();
      this.refreshSelectionDecoration();
      this.callbacks?.onSelectionChanged(null, []);
      return;
    }

    if (primaryIdx !== null && this.selectedIndices.has(primaryIdx)) {
      this.selectedIdx = primaryIdx;
    } else {
      this.selectedIdx = valid[valid.length - 1] ?? null;
    }

    this.refreshSelectionDecoration();
    this.callbacks?.onSelectionChanged(this.selectedIdx, [...this.selectedIndices]);

    if (!this.slideEl) {
      this.selector.hide();
      return;
    }

    if (this.selectedIdx !== null && this.selectedIndices.size === 1) {
      const shape = this.shapes[this.selectedIdx];
      if (shape?.type !== 'table') this.selector.show(shape as ShapeBase, this.slideEl);
      else this.selector.hide();
    } else {
      this.selector.hide();
    }
  }

  getSelectedIndices(): number[] {
    return [...this.selectedIndices].sort((a, b) => a - b);
  }

  private refreshSelectionDecoration(): void {
    if (!this.slideEl) return;
    const all = this.slideEl.querySelectorAll<HTMLElement>('[data-shape-idx]');
    all.forEach((el) => el.classList.remove('shape-multi-selected'));
    if (this.selectedIndices.size <= 1) return;
    for (const idx of this.selectedIndices) {
      const shape = this.shapes[idx];
      if (!shape) continue;
      const el = this.slideEl.querySelector<HTMLElement>(`[data-shape-idx="${idx}"]`);
      if (el) el.classList.add('shape-multi-selected');
    }
  }

  // ─── Pointer events ────────────────────────────────────────────────────────

  private onPointerDown(e: PointerEvent): void {
    // If text editor is active and click is inside it, let it handle the event
    if (this.textEditor.isActive) {
      const target = e.target as HTMLElement;
      if (this.textEditor.contains(target)) return;
      this.textEditor.deactivate();
    }

    const target = e.target as HTMLElement;

    // Clicked on a resize/rotate handle?
    const handleEl = target.closest('[data-handle]') as HTMLElement | null;
    if (handleEl && this.selectedIdx !== null && this.selectedIndices.size === 1) {
      const handleType = handleEl.dataset.handle as HandleType;
      this.startDrag(e, handleType === 'rotate' ? 'rotate' : `resize-${handleType}` as DragMode);
      return;
    }

    // Clicked on a shape?
    const shapeEl = target.closest('[data-shape-idx]') as HTMLElement | null;
    if (shapeEl && !shapeEl.dataset.selectorOverlay) {
      const idx = parseInt(shapeEl.dataset.shapeIdx ?? '', 10);
      if (!Number.isNaN(idx)) {
        const shape = this.shapes[idx];
        if (shape?.type === 'table') {
          this.selectShapes([idx], idx);
          return;
        }

        const toggleMode = e.shiftKey || e.ctrlKey || e.metaKey;
        if (toggleMode) {
          const next = new Set(this.selectedIndices);
          if (next.has(idx) && next.size > 1) {
            next.delete(idx);
          } else {
            next.add(idx);
          }
          this.selectShapes([...next], idx);
          return;
        }

        if (!this.selectedIndices.has(idx) || this.selectedIndices.size !== 1) {
          this.selectShapes([idx], idx);
        }
        this.startDrag(e, 'move');
        return;
      }
    }

    // Clicked on blank slide area
    this.selectShapes([], null);
  }

  private startDrag(e: PointerEvent, mode: DragMode): void {
    if (this.selectedIdx === null || !this.slideEl) return;
    const shape = this.shapes[this.selectedIdx] as ShapeBase;
    if (!shape) return;

    e.preventDefault();
    e.stopPropagation();

    this.isDragging = true;
    this.dragMode = mode;
    this.dragStartX = e.clientX;
    this.dragStartY = e.clientY;
    this.dragStartShapes.clear();

    if (mode === 'move') {
      const moving = this.selectedIndices.size > 0
        ? [...this.selectedIndices]
        : [this.selectedIdx];
      for (const idx of moving) {
        const s = this.shapes[idx] as ShapeBase;
        if (!s) continue;
        this.dragStartShapes.set(idx, {
          x: s.x, y: s.y, width: s.width, height: s.height,
          rotation: s.rotation ?? 0,
        });
      }

      const beforeShapes = [...this.dragStartShapes.entries()].map(([shapeIdx, beforeShape]) => ({
        shapeIdx,
        beforeShape: { ...beforeShape },
      }));
      if (beforeShapes.length > 1) {
        this.callbacks?.onShapesChanging?.(beforeShapes);
      } else {
        this.dragStartShape = { ...beforeShapes[0]?.beforeShape };
        this.callbacks?.onShapeChanging?.(this.selectedIdx, { ...this.dragStartShape });
      }
    } else {
      this.dragStartShape = {
        x: shape.x, y: shape.y, width: shape.width, height: shape.height,
        rotation: shape.rotation ?? 0,
      };
      this.callbacks?.onShapeChanging?.(this.selectedIdx, { ...this.dragStartShape });
    }

    // Cache slide bounding rect (scaled by zoom)
    this.slideRect = this.slideEl.getBoundingClientRect();
    const targetEl = e.target as HTMLElement;
    if (typeof targetEl.setPointerCapture === 'function') {
      try {
        targetEl.setPointerCapture(e.pointerId);
      } catch {
        // Ignore capture failures; document-level pointer listeners still drive dragging.
      }
    }
  }

  private onPointerMove(e: PointerEvent): void {
    if (!this.isDragging || this.selectedIdx === null || !this.slideRect) return;

    const dx = (e.clientX - this.dragStartX) / this.slideRect.width * 100;
    const dy = (e.clientY - this.dragStartY) / this.slideRect.height * 100;
    const { x: sx, y: sy, width: sw, height: sh } = this.dragStartShape as Required<typeof this.dragStartShape>;

    let newProps: Partial<ShapeBase> = {};

    if (this.dragMode === 'move') {
      for (const [idx, before] of this.dragStartShapes) {
        const shape = this.shapes[idx] as ShapeBase;
        if (!shape) continue;
        const updated = {
          x: (before.x ?? shape.x) + dx,
          y: (before.y ?? shape.y) + dy,
        };
        Object.assign(shape, updated);
        this.applyShapeStyle(idx, shape);
      }
      if (this.selectedIdx !== null) {
        const shape = this.shapes[this.selectedIdx] as ShapeBase;
        if (shape) this.selector.update(shape);
      }
      return;
    } else if (this.dragMode === 'rotate') {
      // Calculate angle from shape center to current pointer
      const shape = this.shapes[this.selectedIdx] as ShapeBase;
      const centerX = this.slideRect.left + (shape.x + shape.width / 2) / 100 * this.slideRect.width;
      const centerY = this.slideRect.top + (shape.y + shape.height / 2) / 100 * this.slideRect.height;
      const angle = Math.atan2(e.clientY - centerY, e.clientX - centerX) * 180 / Math.PI + 90;
      newProps = { rotation: Math.round(angle) };
    } else if (this.dragMode) {
      // Resize — derive from handle direction
      newProps = this.computeResize(dx, dy, sx, sy, sw, sh);
    }

    // Apply to DOM immediately for smooth interaction
    const shape = this.shapes[this.selectedIdx] as ShapeBase;
    Object.assign(shape, newProps);
    this.applyShapeStyle(this.selectedIdx, shape);
    this.selector.update(shape);
  }

  private onPointerUp(e: PointerEvent): void {
    if (!this.isDragging || this.selectedIdx === null) return;
    this.isDragging = false;
    if (this.dragMode === 'move' && this.dragStartShapes.size > 1) {
      const updates = [...this.dragStartShapes.keys()].map((idx) => {
        const s = this.shapes[idx] as ShapeBase;
        return {
          shapeIdx: idx,
          updatedFields: {
            x: s.x,
            y: s.y,
          } as Partial<ShapeBase>,
        };
      });
      this.callbacks?.onShapesChanged?.(updates);
    } else {
      const shape = this.shapes[this.selectedIdx] as ShapeBase;
      this.callbacks?.onShapeChanged(this.selectedIdx, {
        x: shape.x, y: shape.y, width: shape.width, height: shape.height,
        rotation: shape.rotation,
      });
    }
    this.dragMode = null;
    this.dragStartShapes.clear();
  }

  private onKeyDown(e: KeyboardEvent): void {
    if (this.textEditor.isActive) return;
    if (this.selectedIdx === null) return;
    const tag = (e.target as HTMLElement).tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA' || (e.target as HTMLElement).isContentEditable) return;

    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      const selected = this.getSelectedIndices();
      this.selectShapes([], null);
      if (selected.length > 1) {
        if (this.callbacks?.onShapesDeleted) {
          this.callbacks.onShapesDeleted(selected);
        } else {
          // Fallback for callers that only support single deletion.
          for (const idx of selected.sort((a, b) => b - a)) {
            this.callbacks?.onShapeDeleted(idx);
          }
        }
      } else if (selected.length === 1) {
        this.callbacks?.onShapeDeleted(selected[0]);
      }
    } else if (e.key === 'Enter') {
      // Activate text editor on enter key
      const shape = this.shapes[this.selectedIdx] as ShapeBase;
      if (shape?.text && this.slideEl && this.selectedIndices.size === 1) {
        this.activateTextEditing(this.selectedIdx);
      }
    }
  }

  /** Double-click to edit text */
  activateTextEditing(idx: number): void {
    if (!this.slideEl) return;
    const shapeEl = this.slideEl.querySelector(`[data-shape-idx="${idx}"]`) as HTMLElement | null;
    if (!shapeEl) return;
    const textBox = shapeEl.querySelector('.shape-text-box') as HTMLElement | null;
    if (!textBox) {
      this.callbacks?.onAddText(idx);
      return;
    }

    const shape = this.shapes[idx] as ShapeBase;
    this.textEditor.activate(textBox, shape, (updatedShape) => {
      this.callbacks?.onShapeChanged(idx, updatedShape);
    });
  }

  // ─── Helpers ───────────────────────────────────────────────────────────────

  private computeResize(
    dx: number, dy: number,
    sx: number, sy: number, sw: number, sh: number,
  ): Partial<ShapeBase> {
    switch (this.dragMode) {
      case 'resize-se': return { width: Math.max(2, sw + dx), height: Math.max(2, sh + dy) };
      case 'resize-s':  return { height: Math.max(2, sh + dy) };
      case 'resize-e':  return { width: Math.max(2, sw + dx) };
      case 'resize-nw': return {
        x: sx + dx, y: sy + dy,
        width: Math.max(2, sw - dx), height: Math.max(2, sh - dy),
      };
      case 'resize-n':  return { y: sy + dy, height: Math.max(2, sh - dy) };
      case 'resize-ne': return {
        y: sy + dy, width: Math.max(2, sw + dx), height: Math.max(2, sh - dy),
      };
      case 'resize-sw': return {
        x: sx + dx, width: Math.max(2, sw - dx), height: Math.max(2, sh + dy),
      };
      case 'resize-w':  return { x: sx + dx, width: Math.max(2, sw - dx) };
      default: return {};
    }
  }

  /** Apply updated position/size directly to the DOM element's style. */
  private applyShapeStyle(idx: number, shape: ShapeBase): void {
    if (!this.slideEl) return;
    const el = this.slideEl.querySelector(`[data-shape-idx="${idx}"]`) as HTMLElement | null;
    if (!el) return;
    el.style.left   = `${shape.x}%`;
    el.style.top    = `${shape.y}%`;
    el.style.width  = `${shape.width}%`;
    el.style.height = `${shape.height}%`;
    if (shape.rotation !== undefined || shape.flipH || shape.flipV) {
      const scaleX = shape.flipH ? -1 : 1;
      const scaleY = shape.flipV ? -1 : 1;
      const hasFlip = shape.flipH || shape.flipV;
      const rotPart = shape.rotation !== undefined ? `rotate(${shape.rotation}deg)` : '';
      el.style.transformOrigin = 'center center';
      if (hasFlip) {
        el.style.transform = `${rotPart}${rotPart ? ' ' : ''}scale(${scaleX}, ${scaleY})`;
      } else {
        el.style.transform = rotPart;
      }
    }
  }
}
