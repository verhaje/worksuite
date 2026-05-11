import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { ColorPickerDropdown } from '@/shared/ui/ColorPickerDropdown';

function makeAnchor(): HTMLElement {
  const btn = document.createElement('button');
  btn.style.position = 'absolute';
  btn.style.top = '100px';
  btn.style.left = '100px';
  btn.style.width = '40px';
  btn.style.height = '30px';
  document.body.appendChild(btn);
  return btn;
}

describe('ColorPickerDropdown', () => {
  let anchor: HTMLElement;
  let onChange: ReturnType<typeof vi.fn>;

  beforeEach(() => {
    anchor = makeAnchor();
    onChange = vi.fn();
  });

  afterEach(() => {
    // Ensure all dropdowns are removed
    document.querySelectorAll('.color-picker-dropdown').forEach((el) => el.remove());
    anchor.remove();
  });

  // ── open / close ─────────────────────────────────────────────────────────

  it('appends a .color-picker-dropdown panel to the body when opened', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#ff0000', onChange });
    picker.open();
    expect(document.querySelector('.color-picker-dropdown')).not.toBeNull();
    picker.close();
  });

  it('removes the panel from the DOM when closed', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#ff0000', onChange });
    picker.open();
    picker.close();
    expect(document.querySelector('.color-picker-dropdown')).toBeNull();
  });

  it('calling open() twice replaces the panel (only one panel at a time)', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#ff0000', onChange });
    picker.open();
    picker.open();
    const panels = document.querySelectorAll('.color-picker-dropdown');
    expect(panels.length).toBe(1);
    picker.close();
  });

  // ── sections ─────────────────────────────────────────────────────────────

  it('shows Basic Colors and Custom Color sections by default', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const titles = Array.from(panel.querySelectorAll('.color-picker-section__title')).map(
      (el) => el.textContent,
    );
    expect(titles).toContain('Basic Colors');
    expect(titles).toContain('Custom Color');
    picker.close();
  });

  it('does NOT show a Theme Colors section when no themeColors are provided', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const titles = Array.from(panel.querySelectorAll('.color-picker-section__title')).map(
      (el) => el.textContent,
    );
    expect(titles).not.toContain('Theme Colors');
    picker.close();
  });

  it('shows a Theme Colors section when themeColors are provided', () => {
    const picker = new ColorPickerDropdown({
      anchorEl: anchor,
      currentColor: '#000000',
      themeColors: { dk1: '#000000', lt1: '#ffffff', accent1: '#4f81bd' },
      onChange,
    });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const titles = Array.from(panel.querySelectorAll('.color-picker-section__title')).map(
      (el) => el.textContent,
    );
    expect(titles).toContain('Theme Colors');
    picker.close();
  });

  it('shows only theme colors that have valid values', () => {
    const picker = new ColorPickerDropdown({
      anchorEl: anchor,
      currentColor: '#000000',
      themeColors: { dk1: '#111111', accent1: '#4f81bd' }, // only 2 valid entries
      onChange,
    });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const sections = Array.from(panel.querySelectorAll('.color-picker-section'));
    const themeSection = sections.find((s) =>
      s.querySelector('.color-picker-section__title')?.textContent === 'Theme Colors',
    );
    expect(themeSection).not.toBeUndefined();
    const swatches = themeSection!.querySelectorAll('.color-picker-swatch');
    expect(swatches.length).toBe(2);
    picker.close();
  });

  // ── Recently Used section ─────────────────────────────────────────────────

  it('does NOT show Recently Used section when no colors have been picked yet', () => {
    // Note: recent colors are module-global; reset by not picking anything in other tests.
    // This test must run before any confirmColor calls.
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const titles = Array.from(panel.querySelectorAll('.color-picker-section__title')).map(
      (el) => el.textContent,
    );
    expect(titles).not.toContain('Recently Used');
    picker.close();
  });

  // ── Swatch click ──────────────────────────────────────────────────────────

  it('calls onChange with the swatch hex color when a swatch is clicked', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#aabbcc', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    // Click the first swatch in Basic Colors (skip the transparent "No Fill" swatch)
    const swatch = panel.querySelector('.color-picker-swatch:not(.color-picker-swatch--no-fill)') as HTMLButtonElement;
    swatch.click();
    expect(onChange).toHaveBeenCalledOnce();
    const calledWith: string = onChange.mock.calls[0][0];
    expect(calledWith).toMatch(/^#[0-9a-f]{6}$/i);
  });

  it('closes the panel after selecting a swatch', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const swatch = panel.querySelector('.color-picker-swatch') as HTMLButtonElement;
    swatch.click();
    expect(document.querySelector('.color-picker-dropdown')).toBeNull();
  });

  it('marks the swatch matching currentColor as active', () => {
    const BASIC_FIRST = '#000000'; // first color in the basic palette
    const picker = new ColorPickerDropdown({
      anchorEl: anchor,
      currentColor: BASIC_FIRST,
      onChange,
    });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const active = panel.querySelectorAll('.color-picker-swatch--active');
    expect(active.length).toBeGreaterThanOrEqual(1);
    picker.close();
  });

  // ── Custom color section ──────────────────────────────────────────────────

  it('renders a hex text input pre-filled with currentColor', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#336699', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const hexInput = panel.querySelector('.color-picker-hex-input') as HTMLInputElement;
    expect(hexInput.value).toBe('#336699');
    picker.close();
  });

  it('calls onChange when Apply button is clicked with a valid hex value', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const hexInput = panel.querySelector('.color-picker-hex-input') as HTMLInputElement;
    const applyBtn = panel.querySelector('.color-picker-apply-btn') as HTMLButtonElement;
    hexInput.value = '#aabbcc';
    applyBtn.click();
    expect(onChange).toHaveBeenCalledWith('#aabbcc');
  });

  it('does NOT call onChange when Apply is clicked with an invalid hex value', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const hexInput = panel.querySelector('.color-picker-hex-input') as HTMLInputElement;
    const applyBtn = panel.querySelector('.color-picker-apply-btn') as HTMLButtonElement;
    hexInput.value = 'not-a-color';
    applyBtn.click();
    expect(onChange).not.toHaveBeenCalled();
    picker.close();
  });

  it('normalizes 3-digit hex shorthand to 6 digits', () => {
    const picker = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker.open();
    const panel = document.querySelector('.color-picker-dropdown')!;
    const hexInput = panel.querySelector('.color-picker-hex-input') as HTMLInputElement;
    const applyBtn = panel.querySelector('.color-picker-apply-btn') as HTMLButtonElement;
    hexInput.value = '#f0f';
    applyBtn.click();
    expect(onChange).toHaveBeenCalledWith('#ff00ff');
  });

  // ── Recently Used (after picks) ───────────────────────────────────────────

  it('shows Recently Used section after colors have been confirmed', () => {
    // First pick a color to populate the recent list
    const picker1 = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker1.open();
    const panel1 = document.querySelector('.color-picker-dropdown')!;
    const swatch = panel1.querySelector('.color-picker-swatch') as HTMLButtonElement;
    swatch.click(); // click closes and adds to recent

    // Open a new picker — should now show Recently Used
    const picker2 = new ColorPickerDropdown({ anchorEl: anchor, currentColor: '#000000', onChange });
    picker2.open();
    const panel2 = document.querySelector('.color-picker-dropdown')!;
    const titles = Array.from(panel2.querySelectorAll('.color-picker-section__title')).map(
      (el) => el.textContent,
    );
    expect(titles).toContain('Recently Used');
    picker2.close();
  });
});
