// RowColContextMenu.ts - Lightweight context menu for row / column header right-click

export interface RowContextMenuOptions {
  onInsertAbove: () => void;
  onInsertBelow: () => void;
  onDelete: () => void;
}

export interface ColContextMenuOptions {
  onInsertLeft: () => void;
  onInsertRight: () => void;
  onDelete: () => void;
}

export interface CellContextMenuOptions {
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onInsertRow: () => void;
  onInsertColumn: () => void;
  onClearContent: () => void;
  onClearStyle: () => void;
  onCellFormatting: () => void;
}

type MenuItem = { label: string; action: () => void } | null;

export class RowColContextMenu {
  private menu: HTMLElement | null = null;
  private dismissOnOutside: ((e: MouseEvent) => void) | null = null;

  showRow(x: number, y: number, options: RowContextMenuOptions): void {
    const items: MenuItem[] = [
      { label: 'Insert row above', action: options.onInsertAbove },
      { label: 'Insert row below', action: options.onInsertBelow },
      null,
      { label: 'Delete row', action: options.onDelete },
    ];
    this._show(x, y, items);
  }

  showCol(x: number, y: number, options: ColContextMenuOptions): void {
    const items: MenuItem[] = [
      { label: 'Insert column left', action: options.onInsertLeft },
      { label: 'Insert column right', action: options.onInsertRight },
      null,
      { label: 'Delete column', action: options.onDelete },
    ];
    this._show(x, y, items);
  }

  showCell(x: number, y: number, options: CellContextMenuOptions): void {
    const items: MenuItem[] = [
      { label: 'Cut', action: options.onCut },
      { label: 'Copy', action: options.onCopy },
      { label: 'Paste', action: options.onPaste },
      null,
      { label: 'Insert row', action: options.onInsertRow },
      { label: 'Insert column', action: options.onInsertColumn },
      { label: 'Clear content', action: options.onClearContent },
      { label: 'Clear style', action: options.onClearStyle },
      null,
      { label: 'Cell formatting', action: options.onCellFormatting },
    ];
    this._show(x, y, items);
  }

  dismiss(): void {
    this.menu?.remove();
    this.menu = null;
    if (this.dismissOnOutside) {
      document.removeEventListener('mousedown', this.dismissOnOutside, true);
      this.dismissOnOutside = null;
    }
  }

  private _show(x: number, y: number, items: MenuItem[]): void {
    this.dismiss();

    const menu = document.createElement('div');
    menu.className = 'ss-ctx-menu';
    menu.style.cssText =
      'position:fixed;z-index:9999;background:#fff;border:1px solid #d0d5dd;' +
      'border-radius:6px;box-shadow:0 4px 16px rgba(0,0,0,.14);padding:4px 0;' +
      'min-width:180px;font:13px/1.4 Inter,system-ui,sans-serif;user-select:none;';

    for (const item of items) {
      if (!item) {
        const sep = document.createElement('div');
        sep.style.cssText = 'height:1px;background:#e5e7eb;margin:4px 0;';
        menu.appendChild(sep);
        continue;
      }
      const btn = document.createElement('button');
      btn.textContent = item.label;
      btn.style.cssText =
        'display:block;width:100%;padding:7px 14px;text-align:left;' +
        'background:none;border:none;cursor:pointer;color:#111827;font-size:13px;';
      btn.addEventListener('mouseenter', () => { btn.style.background = '#f3f4f6'; });
      btn.addEventListener('mouseleave', () => { btn.style.background = ''; });
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const action = item.action;
        this.dismiss();
        action();
      });
      menu.appendChild(btn);
    }

    document.body.appendChild(menu);
    this.menu = menu;

    // Position — reveal first to get real dimensions, then clamp
    const menuRect = menu.getBoundingClientRect();
    const left = Math.max(0, Math.min(x, window.innerWidth - menuRect.width - 8));
    const top = Math.max(0, Math.min(y, window.innerHeight - menuRect.height - 8));
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;

    // Dismiss when clicking outside
    this.dismissOnOutside = (e: MouseEvent) => {
      if (!menu.contains(e.target as Node)) this.dismiss();
    };
    document.addEventListener('mousedown', this.dismissOnOutside, { capture: true, once: true });
    menu.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      e.stopPropagation();
    });
  }
}
