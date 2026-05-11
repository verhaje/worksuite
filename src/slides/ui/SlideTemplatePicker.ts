/**
 * SlideTemplatePicker — Floating panel for selecting a slide template when adding a new slide.
 *
 * Displays an "Empty Slide" option followed by thumbnails of existing slides as templates.
 * Shows only when the presentation has existing slides to offer as starting points.
 *
 * Usage:
 *   const picker = new SlideTemplatePicker();
 *   picker.toggle(anchorEl, slides, renderer, onSelect);
 *   // onSelect(null)        → insert blank slide
 *   // onSelect(sourceSlide) → insert clone of sourceSlide
 */

import type { ParsedSlide } from '../types';
import type { SlideRenderer } from '../renderers/slide-renderer';

export type TemplateSelectedCallback = (template: ParsedSlide | null) => void;

export class SlideTemplatePicker {
  private panel: HTMLElement | null = null;
  private outsideHandler: ((e: MouseEvent) => void) | null = null;

  /** Open the picker near `anchor`, or close it if already open. */
  toggle(
    anchor: HTMLElement,
    slides: readonly ParsedSlide[],
    renderer: SlideRenderer,
    onSelect: TemplateSelectedCallback,
  ): void {
    if (this.panel) {
      this.hide();
      return;
    }
    this.show(anchor, slides, renderer, onSelect);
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

  private show(
    anchor: HTMLElement,
    slides: readonly ParsedSlide[],
    renderer: SlideRenderer,
    onSelect: TemplateSelectedCallback,
  ): void {
    this.panel = this.buildPanel(slides, renderer, onSelect);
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

  private buildPanel(
    slides: readonly ParsedSlide[],
    renderer: SlideRenderer,
    onSelect: TemplateSelectedCallback,
  ): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'slide-template-picker';
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', 'Choose slide template');

    const title = document.createElement('div');
    title.className = 'slide-template-picker__title';
    title.textContent = 'New Slide';
    panel.appendChild(title);

    const grid = document.createElement('div');
    grid.className = 'slide-template-picker__grid';

    // Empty slide option
    grid.appendChild(this.buildEmptyOption(onSelect));

    // Existing slides as templates
    slides.forEach((slide, idx) => {
      grid.appendChild(this.buildTemplateOption(slide, idx, renderer, onSelect));
    });

    panel.appendChild(grid);
    return panel;
  }

  private buildEmptyOption(onSelect: TemplateSelectedCallback): HTMLElement {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'slide-template-card';
    card.setAttribute('aria-label', 'Empty slide');

    const preview = document.createElement('div');
    preview.className = 'slide-template-card__preview slide-template-card__preview--empty';
    preview.innerHTML = `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">
      <rect x="3" y="5" width="18" height="14" rx="1"/>
      <line x1="12" y1="9" x2="12" y2="15"/>
      <line x1="9" y1="12" x2="15" y2="12"/>
    </svg>`;

    const label = document.createElement('div');
    label.className = 'slide-template-card__label';
    label.textContent = 'Empty';

    card.appendChild(preview);
    card.appendChild(label);

    card.addEventListener('click', (e) => {
      e.stopPropagation();
      onSelect(null);
      this.hide();
    });

    return card;
  }

  private buildTemplateOption(
    slide: ParsedSlide,
    index: number,
    renderer: SlideRenderer,
    onSelect: TemplateSelectedCallback,
  ): HTMLElement {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'slide-template-card';
    const label = slide.layoutName || `Layout ${index + 1}`;
    card.setAttribute('aria-label', label);

    const preview = document.createElement('div');
    preview.className = 'slide-template-card__preview';

    const thumbnail = renderer.createThumbnail(slide, index, () => {
      onSelect(slide);
      this.hide();
    });
    thumbnail.className = 'slide-template-card__thumbnail';
    // Remove the number badge - not needed inside the card
    thumbnail.querySelector('.thumbnail-number')?.remove();
    preview.appendChild(thumbnail);

    const labelEl = document.createElement('div');
    labelEl.className = 'slide-template-card__label';
    labelEl.textContent = label;

    card.appendChild(preview);
    card.appendChild(labelEl);

    card.addEventListener('click', (e) => {
      e.stopPropagation();
      onSelect(slide);
      this.hide();
    });

    return card;
  }

  private positionNear(anchor: HTMLElement): void {
    if (!this.panel) return;

    const rect = anchor.getBoundingClientRect();
    const panelWidth = 340;
    const panelMaxHeight = 320;

    let top = rect.bottom + window.scrollY + 6;
    let left = rect.left + window.scrollX;

    if (left + panelWidth > window.innerWidth - 8) {
      left = Math.max(8, window.innerWidth - panelWidth - 8);
    }
    if (top + panelMaxHeight > window.innerHeight + window.scrollY) {
      top = Math.max(8, rect.top + window.scrollY - panelMaxHeight - 6);
    }

    this.panel.style.top = `${top}px`;
    this.panel.style.left = `${left}px`;
  }
}
