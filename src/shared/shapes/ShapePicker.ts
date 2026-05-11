/**
 * ShapePicker — A floating panel that displays insertable shapes with previews.
 *
 * Usage:
 *   const picker = new ShapePicker();
 *   picker.toggle(anchorEl, (type) => insertShape(type));
 *
 * Calling toggle() when the panel is already visible closes it (toggle behaviour).
 * The panel closes automatically when the user clicks outside it.
 */

import { SHAPE_DEFINITIONS, SHAPE_CATEGORIES, type ShapeCategory, type ShapeDefinition } from './ShapeDefinitions';

export type ShapeSelectedCallback = (shapeType: string) => void;

export class ShapePicker {
  private panel: HTMLElement | null = null;
  private outsideHandler: ((e: MouseEvent) => void) | null = null;

  /** Open the picker near `anchor`, or close it if already open. */
  toggle(anchor: HTMLElement, onSelect: ShapeSelectedCallback): void {
    if (this.panel) {
      this.hide();
      return;
    }
    this.show(anchor, onSelect);
  }

  /** Force-close the picker if it is open. */
  hide(): void {
    if (this.outsideHandler) {
      document.removeEventListener('mousedown', this.outsideHandler);
      this.outsideHandler = null;
    }
    this.panel?.remove();
    this.panel = null;
  }

  // ── Private ────────────────────────────────────────────────────────────────

  private show(anchor: HTMLElement, onSelect: ShapeSelectedCallback): void {
    this.panel = this.buildPanel(onSelect);
    document.body.appendChild(this.panel);
    this.positionNear(anchor);

    // Delay so this click event doesn't immediately close the panel
    const handler = (e: MouseEvent): void => {
      const t = e.target as Node | null;
      if (this.panel && !this.panel.contains(t) && !anchor.contains(t)) {
        this.hide();
      }
    };
    setTimeout(() => {
      this.outsideHandler = handler;
      document.addEventListener('mousedown', this.outsideHandler);
    }, 0);
  }

  private buildPanel(onSelect: ShapeSelectedCallback): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'shape-picker-panel';
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', 'Insert Shape');

    for (const category of SHAPE_CATEGORIES) {
      const shapes = SHAPE_DEFINITIONS.filter((s) => s.category === category);
      panel.appendChild(this.buildCategory(category, shapes, onSelect));
    }

    return panel;
  }

  private buildCategory(
    label: ShapeCategory,
    shapes: readonly ShapeDefinition[],
    onSelect: ShapeSelectedCallback,
  ): HTMLElement {
    const section = document.createElement('div');
    section.className = 'shape-picker-category';

    const title = document.createElement('div');
    title.className = 'shape-picker-category__title';
    title.textContent = label;
    section.appendChild(title);

    const grid = document.createElement('div');
    grid.className = 'shape-picker-grid';

    for (const shape of shapes) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'shape-picker-btn';
      btn.title = shape.label;
      btn.setAttribute('aria-label', shape.label);
      btn.innerHTML = shape.previewSvg;

      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        onSelect(shape.type);
        this.hide();
      });

      grid.appendChild(btn);
    }

    section.appendChild(grid);
    return section;
  }

  private positionNear(anchor: HTMLElement): void {
    if (!this.panel) return;

    const rect = anchor.getBoundingClientRect();
    const panelWidth = 308;

    let top = rect.bottom + window.scrollY + 6;
    let left = rect.left + window.scrollX;

    if (left + panelWidth > window.innerWidth - 8) {
      left = Math.max(8, window.innerWidth - panelWidth - 8);
    }
    if (top + 440 > window.innerHeight + window.scrollY) {
      top = Math.max(8, rect.top + window.scrollY - 440 - 6);
    }

    this.panel.style.top = `${top}px`;
    this.panel.style.left = `${left}px`;
  }
}
