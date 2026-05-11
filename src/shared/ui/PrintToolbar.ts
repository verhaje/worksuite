// PrintToolbar.ts — Lightweight always-visible toolbar strip containing the print button.
//
// Unlike the shared Toolbar, this strip is always rendered regardless of edit mode.
// Used by both the Word and Slides apps.

import { SVG_PRINT } from './ToolbarIcons';

export class PrintToolbar {
  readonly element: HTMLElement;

  constructor(onPrint: () => void) {
    this.element = document.createElement('div');
    this.element.className = 'print-toolbar';

    const btn = document.createElement('button');
    btn.className = 'print-toolbar__btn';
    btn.title = 'Print (Ctrl+P)';
    btn.setAttribute('aria-label', 'Print document');

    const icon = document.createElement('span');
    icon.className = 'toolbar-icon--inline-svg';
    icon.innerHTML = SVG_PRINT;
    btn.appendChild(icon);

    const label = document.createElement('span');
    label.className = 'print-toolbar__label';
    label.textContent = 'Print';

    this.element.appendChild(btn);
    this.element.appendChild(label);

    btn.addEventListener('click', () => onPrint());
  }

  dispose(): void {
    this.element.remove();
  }
}
