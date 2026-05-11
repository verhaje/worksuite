/**
 * EyedropperTool — Color picker that captures color from any element on screen.
 */
export class EyedropperTool {
  private overlay: HTMLElement | null = null;
  private cursor: HTMLElement | null = null;
  private preview: HTMLElement | null = null;
  private callback: ((color: string) => void) | null = null;
  private moveHandler: ((e: MouseEvent) => void) | null = null;
  private clickHandler: ((e: MouseEvent) => void) | null = null;

  /**
   * Activate the eyedropper tool.
   * @param callback Called with the picked color (hex string) when user clicks.
   */
  activate(callback: (color: string) => void): void {
    if (this.overlay) return; // Already active

    this.callback = callback;

    // Create overlay
    this.overlay = document.createElement('div');
    this.overlay.className = 'eyedropper-overlay';
    this.overlay.setAttribute('aria-label', 'Eyedropper tool active - click to pick color, Esc to cancel');

    // Create cursor indicator
    this.cursor = document.createElement('div');
    this.cursor.className = 'eyedropper-cursor';

    // Create color preview
    this.preview = document.createElement('div');
    this.preview.className = 'eyedropper-preview';

    this.overlay.appendChild(this.cursor);
    this.overlay.appendChild(this.preview);
    document.body.appendChild(this.overlay);

    // Bind events
    this.moveHandler = (e: MouseEvent) => this.onMouseMove(e);
    this.clickHandler = (e: MouseEvent) => this.onMouseClick(e);

    document.addEventListener('mousemove', this.moveHandler);
    document.addEventListener('click', this.clickHandler, { capture: true });

    // Escape to cancel
    const escHandler = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        this.deactivate();
        document.removeEventListener('keydown', escHandler);
      }
    };
    document.addEventListener('keydown', escHandler);
  }

  deactivate(): void {
    if (this.moveHandler) {
      document.removeEventListener('mousemove', this.moveHandler);
      this.moveHandler = null;
    }
    if (this.clickHandler) {
      document.removeEventListener('click', this.clickHandler, { capture: true });
      this.clickHandler = null;
    }
    this.overlay?.remove();
    this.overlay = null;
    this.cursor = null;
    this.preview = null;
    this.callback = null;
  }

  private onMouseMove(e: MouseEvent): void {
    if (!this.cursor || !this.preview) return;

    // Position cursor
    this.cursor.style.left = e.clientX + 'px';
    this.cursor.style.top = e.clientY + 'px';

    // Position preview offset from cursor
    this.preview.style.left = e.clientX + 20 + 'px';
    this.preview.style.top = e.clientY + 20 + 'px';

    // Get color at cursor position
    const color = this.getColorAtPoint(e.clientX, e.clientY);
    if (color) {
      this.preview.style.backgroundColor = color;
      this.preview.textContent = color;
    }
  }

  private onMouseClick(e: MouseEvent): void {
    e.preventDefault();
    e.stopPropagation();

    const color = this.getColorAtPoint(e.clientX, e.clientY);
    if (color && this.callback) {
      this.callback(color);
    }

    this.deactivate();
  }

  private getColorAtPoint(x: number, y: number): string | null {
    // Temporarily hide the overlay to sample the element beneath
    if (this.overlay) {
      this.overlay.style.pointerEvents = 'none';
    }

    const element = document.elementFromPoint(x, y);
    
    if (this.overlay) {
      this.overlay.style.pointerEvents = '';
    }

    if (!element) return null;

    // Get computed background color
    const style = window.getComputedStyle(element);
    let color = style.backgroundColor;

    // If transparent, try parent elements
    if (!color || color === 'rgba(0, 0, 0, 0)' || color === 'transparent') {
      let parent = element.parentElement;
      while (parent) {
        const parentStyle = window.getComputedStyle(parent);
        const parentColor = parentStyle.backgroundColor;
        if (parentColor && parentColor !== 'rgba(0, 0, 0, 0)' && parentColor !== 'transparent') {
          color = parentColor;
          break;
        }
        parent = parent.parentElement;
      }
    }

    // Also consider text color if no background
    if (!color || color === 'rgba(0, 0, 0, 0)' || color === 'transparent') {
      color = style.color;
    }

    return this.rgbToHex(color);
  }

  private rgbToHex(rgb: string): string {
    // Handle hex format
    if (rgb.startsWith('#')) return rgb;

    // Handle rgb/rgba format
    const match = rgb.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/);
    if (!match) return '#000000';

    const r = parseInt(match[1], 10);
    const g = parseInt(match[2], 10);
    const b = parseInt(match[3], 10);

    return '#' + [r, g, b]
      .map(n => n.toString(16).padStart(2, '0'))
      .join('');
  }
}
