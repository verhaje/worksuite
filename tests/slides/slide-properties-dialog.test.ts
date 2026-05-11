import { afterEach, describe, expect, it, vi } from 'vitest';
import { SlidesPropertiesDialog } from '../../src/slides/ui/SlidesPropertiesDialog';
import type { ParsedSlide } from '../../src/slides/types';

function makeSlide(overrides: Partial<ParsedSlide> = {}): ParsedSlide {
  return {
    background: null,
    shapes: [],
    layoutPath: null,
    textStyles: null,
    masterPath: null,
    slideSize: null,
    transition: null,
    headerFooter: null,
    ...overrides,
  };
}

function mountDialog(): SlidesPropertiesDialog {
  const container = document.createElement('div');
  document.body.appendChild(container);

  const dialog = new SlidesPropertiesDialog();
  dialog.mount(container);
  return dialog;
}

afterEach(() => {
  document.body.innerHTML = '';
});

describe('SlidesPropertiesDialog sections', () => {
  it('renders all slide property controls without top tabs', () => {
    const dialog = mountDialog();
    dialog.show(makeSlide(), { onApply: vi.fn() });

    expect(document.querySelector('.slides-props-tabs')).toBeNull();
    const dialogEl = document.querySelector('.slides-props-dialog') as HTMLElement;
    expect(dialogEl.textContent).toContain('Background color');
    expect(dialogEl.textContent).toContain('Type');
    expect(dialogEl.textContent).toContain('Direction');
    expect(dialogEl.textContent).toContain('Duration (ms)');
    expect(dialogEl.textContent).toContain('Advance on click');
    expect(dialogEl.textContent).toContain('Auto-advance');
    expect(dialogEl.textContent).toContain('Auto-advance after (ms)');
    expect(dialogEl.textContent).toContain('Show slide number');
    expect(dialogEl.textContent).toContain('Show footer');
    expect(dialogEl.textContent).toContain('Footer text');
    expect(dialogEl.textContent).toContain('Show date');
    expect(dialogEl.textContent).toContain('Date text');
  });
});