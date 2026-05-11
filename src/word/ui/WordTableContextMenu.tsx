import React from 'react';

export type WordTableContextMenuItem = {
  label: string;
  enabled: boolean;
  action: () => void;
};

export class WordTableContextMenuController {
  private readonly menuElement: HTMLDivElement;
  private readonly onDocumentMouseDown: (event: MouseEvent) => void;

  constructor(rootElement: HTMLElement) {
    void rootElement;
    this.menuElement = document.createElement('div');
    this.menuElement.className = 'table-context-menu table-context-menu--hidden';
    document.body.appendChild(this.menuElement);

    this.onDocumentMouseDown = (event: MouseEvent) => {
      const target = event.target;
      if (target instanceof HTMLElement && target.closest('.table-context-menu')) {
        return;
      }

      this.hide();
    };

    document.addEventListener('mousedown', this.onDocumentMouseDown);
  }

  show(items: WordTableContextMenuItem[], clientX: number, clientY: number): void {
    if (items.length === 0) {
      this.hide();
      return;
    }

    this.menuElement.innerHTML = '';
    items.forEach((item) => {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'table-context-menu__item';
      button.textContent = item.label;
      button.disabled = !item.enabled;
      button.addEventListener('click', () => {
        this.hide();
        if (item.enabled) {
          item.action();
        }
      });
      this.menuElement.appendChild(button);
    });

    this.menuElement.classList.remove('table-context-menu--hidden');

    const menuRect = this.menuElement.getBoundingClientRect();
    const clampedLeft = Math.max(4, Math.min(clientX, window.innerWidth - menuRect.width - 4));
    const clampedTop = Math.max(4, Math.min(clientY, window.innerHeight - menuRect.height - 4));
    this.menuElement.style.left = `${clampedLeft}px`;
    this.menuElement.style.top = `${clampedTop}px`;
  }

  hide(): void {
    this.menuElement.classList.add('table-context-menu--hidden');
  }

  dispose(): void {
    document.removeEventListener('mousedown', this.onDocumentMouseDown);
    this.menuElement.remove();
  }
}

const Menu = ({ children }: { children: React.ReactNode }) => <div className="menu">{children}</div>;
const MenuItem = ({ onClick, children }: { onClick: () => void, children: React.ReactNode }) => <button onClick={onClick}>{children}</button>;

export const WordTableContextMenu = ({ onCopy, onCut, onPaste }: { onCopy: () => void, onCut: () => void, onPaste: () => void }) => {
  return (
    <Menu>
      <MenuItem onClick={onCopy}>Copy</MenuItem>
      <MenuItem onClick={onCut}>Cut</MenuItem>
      <MenuItem onClick={onPaste}>Paste</MenuItem>
    </Menu>
  );
};
