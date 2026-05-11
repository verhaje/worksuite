import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { SHAPE_DEFINITIONS, SHAPE_CATEGORIES } from '@/shared/shapes/ShapeDefinitions';
import { ShapePicker } from '@/shared/shapes/ShapePicker';

// ── ShapeDefinitions ──────────────────────────────────────────────────────────

describe('SHAPE_DEFINITIONS', () => {
  it('contains at least one shape per category', () => {
    for (const category of SHAPE_CATEGORIES) {
      const shapes = SHAPE_DEFINITIONS.filter((s) => s.category === category);
      expect(shapes.length).toBeGreaterThan(0);
    }
  });

  it('every shape has a non-empty type, label and previewSvg', () => {
    for (const shape of SHAPE_DEFINITIONS) {
      expect(shape.type.length).toBeGreaterThan(0);
      expect(shape.label.length).toBeGreaterThan(0);
      expect(shape.previewSvg).toContain('<svg');
    }
  });

  it('type values are unique', () => {
    const types = SHAPE_DEFINITIONS.map((s) => s.type);
    const unique = new Set(types);
    expect(unique.size).toBe(types.length);
  });

  it('previewSvg strings are valid inline SVG snippets (contain polygon, ellipse or rect)', () => {
    for (const shape of SHAPE_DEFINITIONS) {
      const hasSvgContent =
        shape.previewSvg.includes('<polygon') ||
        shape.previewSvg.includes('<ellipse') ||
        shape.previewSvg.includes('<rect');
      expect(hasSvgContent, `${shape.type} previewSvg should contain polygon/ellipse/rect`).toBe(true);
    }
  });
});

// ── ShapePicker ───────────────────────────────────────────────────────────────

describe('ShapePicker', () => {
  let picker: ShapePicker;
  let anchor: HTMLElement;

  beforeEach(() => {
    picker = new ShapePicker();
    anchor = document.createElement('button');
    anchor.style.width = '40px';
    anchor.style.height = '32px';
    document.body.appendChild(anchor);
  });

  afterEach(() => {
    picker.hide();
    anchor.remove();
    // Remove any leftover panels
    document.querySelectorAll('.shape-picker-panel').forEach((el) => el.remove());
  });

  it('does not render a panel before toggle is called', () => {
    expect(document.querySelector('.shape-picker-panel')).toBeNull();
  });

  it('renders a panel in document.body when toggled open', () => {
    picker.toggle(anchor, () => {});
    expect(document.querySelector('.shape-picker-panel')).not.toBeNull();
  });

  it('removes the panel when toggled a second time', () => {
    picker.toggle(anchor, () => {});
    picker.toggle(anchor, () => {}); // second call closes it
    expect(document.querySelector('.shape-picker-panel')).toBeNull();
  });

  it('removes the panel when hide() is called', () => {
    picker.toggle(anchor, () => {});
    picker.hide();
    expect(document.querySelector('.shape-picker-panel')).toBeNull();
  });

  it('renders a button for every shape definition', () => {
    picker.toggle(anchor, () => {});
    const panel = document.querySelector('.shape-picker-panel')!;
    const buttons = panel.querySelectorAll('.shape-picker-btn');
    expect(buttons.length).toBe(SHAPE_DEFINITIONS.length);
  });

  it('calls onSelect with the correct type when a shape button is clicked', () => {
    const onSelect = vi.fn();
    picker.toggle(anchor, onSelect);

    const panel = document.querySelector('.shape-picker-panel')!;
    const firstBtn = panel.querySelector<HTMLButtonElement>('.shape-picker-btn')!;
    firstBtn.click();

    expect(onSelect).toHaveBeenCalledOnce();
    expect(onSelect).toHaveBeenCalledWith(SHAPE_DEFINITIONS[0].type);
  });

  it('closes the panel after a shape is selected', () => {
    picker.toggle(anchor, () => {});
    const panel = document.querySelector<HTMLButtonElement>('.shape-picker-panel')!;
    const firstBtn = panel.querySelector<HTMLButtonElement>('.shape-picker-btn')!;
    firstBtn.click();

    expect(document.querySelector('.shape-picker-panel')).toBeNull();
  });

  it('renders category title sections for each category', () => {
    picker.toggle(anchor, () => {});
    const panel = document.querySelector('.shape-picker-panel')!;
    const titles = Array.from(panel.querySelectorAll('.shape-picker-category__title')).map(
      (el) => el.textContent,
    );
    expect(titles).toEqual(SHAPE_CATEGORIES as string[]);
  });
});
