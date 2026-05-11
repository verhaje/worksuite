// @vitest-environment jsdom
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { FontPickerDropdown } from '../../src/shared/ui/FontPickerDropdown';

const OPTIONS = [
  { value: 'Arial', label: 'Arial' },
  { value: 'Calibri', label: 'Calibri' },
  { value: 'Georgia', label: 'Georgia' },
  { value: 'Times New Roman', label: 'Times New Roman' },
];

describe('FontPickerDropdown', () => {
  let picker: FontPickerDropdown;

  beforeEach(() => {
    // Fix viewport size
    Object.defineProperty(window, 'innerWidth', { writable: true, configurable: true, value: 1024 });
    Object.defineProperty(window, 'innerHeight', { writable: true, configurable: true, value: 768 });
    picker = new FontPickerDropdown({
      options: OPTIONS,
      value: 'Arial',
    });
    document.body.appendChild(picker.triggerEl);
  });

  afterEach(() => {
    picker.dispose();
    document.querySelectorAll('.font-picker-panel').forEach((el) => el.remove());
    vi.restoreAllMocks();
  });

  it('renders a trigger button showing the current font', () => {
    expect(picker.triggerEl.textContent).toBe('Arial');
    expect(picker.triggerEl.style.fontFamily).toBe('Arial');
  });

  it('updates trigger label and font when setValue is called', () => {
    picker.setValue('Georgia');
    expect(picker.triggerEl.textContent).toBe('Georgia');
    expect(picker.triggerEl.style.fontFamily).toBe('Georgia');
  });

  it('opens a panel on click listing all options', () => {
    picker.triggerEl.click();

    const panel = document.querySelector('.font-picker-panel');
    expect(panel).not.toBeNull();
    const items = panel!.querySelectorAll('.font-picker-option');
    expect(items.length).toBe(OPTIONS.length);
    expect(items[0].textContent).toBe('Arial');
    expect(items[2].textContent).toBe('Georgia');
  });

  it('closes the panel on second click', () => {
    picker.triggerEl.click(); // open
    expect(document.querySelector('.font-picker-panel')).not.toBeNull();
    picker.triggerEl.click(); // close
    expect(document.querySelector('.font-picker-panel')).toBeNull();
  });

  it('fires onPreview when hovering an option', () => {
    const onPreview = vi.fn();
    picker.dispose();
    document.querySelectorAll('.font-picker-panel').forEach((el) => el.remove());

    const p = new FontPickerDropdown({ options: OPTIONS, value: 'Arial', onPreview });
    document.body.appendChild(p.triggerEl);
    p.triggerEl.click();

    const items = document.querySelectorAll('.font-picker-option');
    items[1].dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));

    expect(onPreview).toHaveBeenCalledWith('Calibri');
    p.dispose();
  });

  it('fires onBlur (not onChange) when closed via second click', () => {
    const onChange = vi.fn();
    const onBlur = vi.fn();
    picker.dispose();
    document.querySelectorAll('.font-picker-panel').forEach((el) => el.remove());

    const p = new FontPickerDropdown({ options: OPTIONS, value: 'Arial', onChange, onBlur });
    document.body.appendChild(p.triggerEl);
    p.triggerEl.click(); // open
    p.triggerEl.click(); // close without selecting

    expect(onBlur).toHaveBeenCalled();
    expect(onChange).not.toHaveBeenCalled();
    p.dispose();
  });

  it('fires onChange (not onBlur) when an option is clicked', () => {
    const onChange = vi.fn();
    const onBlur = vi.fn();
    picker.dispose();
    document.querySelectorAll('.font-picker-panel').forEach((el) => el.remove());

    const p = new FontPickerDropdown({ options: OPTIONS, value: 'Arial', onChange, onBlur });
    document.body.appendChild(p.triggerEl);
    p.triggerEl.click(); // open

    const items = document.querySelectorAll<HTMLElement>('.font-picker-option');
    items[2].click(); // select Georgia

    expect(onChange).toHaveBeenCalledWith('Georgia');
    expect(onBlur).not.toHaveBeenCalled();
    expect(document.querySelector('.font-picker-panel')).toBeNull();
    p.dispose();
  });

  it('updates trigger font after selecting an option', () => {
    picker.dispose();
    document.querySelectorAll('.font-picker-panel').forEach((el) => el.remove());

    const p = new FontPickerDropdown({ options: OPTIONS, value: 'Arial' });
    document.body.appendChild(p.triggerEl);
    p.triggerEl.click();

    const items = document.querySelectorAll<HTMLElement>('.font-picker-option');
    items[3].click();

    expect(p.triggerEl.textContent).toBe('Times New Roman');
    expect(p.triggerEl.style.fontFamily).toBe('Times New Roman');
    p.dispose();
  });

  it('panel aria-expanded reflects open state', () => {
    expect(picker.triggerEl.getAttribute('aria-expanded')).toBe('false');
    picker.triggerEl.click();
    expect(picker.triggerEl.getAttribute('aria-expanded')).toBe('true');
    picker.triggerEl.click();
    expect(picker.triggerEl.getAttribute('aria-expanded')).toBe('false');
  });

  it('dispose removes the trigger and any open panel', () => {
    picker.triggerEl.click(); // open panel
    picker.dispose();
    expect(document.querySelector('.font-picker-panel')).toBeNull();
    expect(document.body.contains(picker.triggerEl)).toBe(false);
  });
});
