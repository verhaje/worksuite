import type { AnyShape, ShapeBase } from '../types';

export interface SelectionPaneCallbacks {
  onShapeSelect(shapeIdx: number): void;
  onShapeVisibilityToggle(shapeIdx: number): void;
  onShapeReorder(fromIdx: number, toIdx: number): void;
  onShapeRename(shapeIdx: number, name: string): void;
}

/**
 * SelectionPane — Shows a list of all shapes on the current slide with controls
 * for visibility, selection, and z-order manipulation.
 */
export class SelectionPane {
  private panel: HTMLElement | null = null;
  private listContainer: HTMLElement | null = null;
  private callbacks: SelectionPaneCallbacks | null = null;
  private shapes: AnyShape[] = [];
  private selectedIdx: number | null = null;
  private dragSourceIdx: number | null = null;

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'selection-pane-overlay';
    overlay.hidden = true;

    const pane = document.createElement('div');
    pane.className = 'selection-pane';
    pane.setAttribute('role', 'complementary');
    pane.setAttribute('aria-label', 'Selection pane');

    const header = document.createElement('div');
    header.className = 'selection-pane__header';
    
    const title = document.createElement('h3');
    title.className = 'selection-pane__title';
    title.textContent = 'Selection Pane';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'selection-pane__close';
    closeBtn.setAttribute('aria-label', 'Close selection pane');
    closeBtn.textContent = '✕';
    closeBtn.addEventListener('click', () => this.hide());

    header.appendChild(title);
    header.appendChild(closeBtn);

    this.listContainer = document.createElement('div');
    this.listContainer.className = 'selection-pane__list';
    this.listContainer.setAttribute('role', 'list');

    pane.appendChild(header);
    pane.appendChild(this.listContainer);
    overlay.appendChild(pane);
    container.appendChild(overlay);

    this.panel = overlay;
  }

  show(shapes: AnyShape[], selectedIdx: number | null, callbacks: SelectionPaneCallbacks): void {
    if (!this.panel || !this.listContainer) return;
    
    this.shapes = shapes;
    this.selectedIdx = selectedIdx;
    this.callbacks = callbacks;

    this.renderList();
    this.panel.hidden = false;
  }

  hide(): void {
    if (!this.panel) return;
    this.panel.hidden = true;
  }

  dispose(): void {
    this.panel?.remove();
    this.panel = null;
    this.listContainer = null;
    this.callbacks = null;
  }

  private renderList(): void {
    if (!this.listContainer) return;

    this.listContainer.innerHTML = '';

    // Render in reverse z-order (top shapes first)
    const ordered = this.shapes.map((shape, idx) => ({ shape, idx }))
      .sort((a, b) => {
        const aZ = typeof a.shape.zIndex === 'number' ? a.shape.zIndex : Infinity;
        const bZ = typeof b.shape.zIndex === 'number' ? b.shape.zIndex : Infinity;
        return bZ - aZ; // Descending
      });

    for (const { shape, idx } of ordered) {
      const item = this.createShapeItem(shape, idx);
      this.listContainer.appendChild(item);
    }
  }

  private createShapeItem(shape: AnyShape, shapeIdx: number): HTMLElement {
    const item = document.createElement('div');
    item.className = 'selection-pane-item';
    item.setAttribute('role', 'listitem');
    item.dataset.shapeIdx = shapeIdx.toString();
    
    if (shapeIdx === this.selectedIdx) {
      item.classList.add('selected');
    }

    // Hidden indicator
    const hidden = (shape as ShapeBase).hidden ?? false;
    if (hidden) {
      item.classList.add('hidden');
    }

    // Visibility toggle
    const visToggle = document.createElement('button');
    visToggle.className = 'selection-pane-item__visibility';
    visToggle.type = 'button';
    visToggle.textContent = hidden ? '👁️‍🗨️' : '👁️';
    visToggle.title = hidden ? 'Show shape' : 'Hide shape';
    visToggle.setAttribute('aria-label', hidden ? 'Show shape' : 'Hide shape');
    visToggle.addEventListener('click', (e) => {
      e.stopPropagation();
      this.callbacks?.onShapeVisibilityToggle(shapeIdx);
    });

    // Shape name/type
    const name = document.createElement('div');
    name.className = 'selection-pane-item__name';
    name.textContent = this.getShapeName(shape, shapeIdx);

    // Drag handle
    const dragHandle = document.createElement('div');
    dragHandle.className = 'selection-pane-item__drag';
    dragHandle.textContent = '☰';
    dragHandle.title = 'Drag to reorder';
    dragHandle.setAttribute('aria-label', 'Drag to reorder');
    dragHandle.draggable = true;

    item.appendChild(visToggle);
    item.appendChild(name);
    item.appendChild(dragHandle);

    // Click to select
    item.addEventListener('click', () => {
      this.callbacks?.onShapeSelect(shapeIdx);
    });

    // Drag & drop for reordering
    dragHandle.addEventListener('dragstart', (e) => {
      this.dragSourceIdx = shapeIdx;
      e.dataTransfer!.effectAllowed = 'move';
      item.classList.add('dragging');
    });

    item.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.dataTransfer!.dropEffect = 'move';
      item.classList.add('drag-over');
    });

    item.addEventListener('dragleave', () => {
      item.classList.remove('drag-over');
    });

    item.addEventListener('drop', (e) => {
      e.preventDefault();
      item.classList.remove('drag-over');
      
      if (this.dragSourceIdx !== null && this.dragSourceIdx !== shapeIdx) {
        this.callbacks?.onShapeReorder(this.dragSourceIdx, shapeIdx);
      }
    });

    dragHandle.addEventListener('dragend', () => {
      item.classList.remove('dragging');
      this.dragSourceIdx = null;
    });

    return item;
  }

  private getShapeName(shape: AnyShape, idx: number): string {
    const base = shape as ShapeBase;
    
    // Try custom name first
    if (base.name) return base.name;

    // Generate name from type
    const type = shape.type;
    const num = idx + 1;

    switch (type) {
      case 'picture': return `Image ${num}`;
      case 'video': return `Video ${num}`;
      case 'table': return `Table ${num}`;
      case 'chart': return `Chart ${num}`;
      case 'diagram': return `Diagram ${num}`;
      case 'rect':
      case 'ellipse':
      case 'circle':
        if (base.text) return `Text Box ${num}`;
        return `Shape ${num}`;
      default:
        return `${type.charAt(0).toUpperCase() + type.slice(1)} ${num}`;
    }
  }
}
