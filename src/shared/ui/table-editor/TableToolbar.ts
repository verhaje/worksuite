// TableToolbar.ts — Contextual formatting toolbar for table editing (Phase 5)
// Provides buttons for alignment, padding, row/column operations, and clipboard operations

import type { TableEditor } from './TableEditor.js';
import type { SelectionRange } from './types.js';

export interface TableToolbarOptions {
  table: TableEditor;
  container: HTMLElement;
  onSelectionChange: (selection: SelectionRange | null) => void;
}

export class TableToolbar {
  private readonly table: TableEditor;
  private readonly container: HTMLElement;
  private toolbarEl: HTMLElement | null = null;

  constructor(options: TableToolbarOptions) {
    this.table = options.table;
    this.container = options.container;
  }

  /**
   * Render the toolbar with formatting buttons
   */
  render(): void {
    if (this.toolbarEl) this.toolbarEl.remove();

    this.toolbarEl = document.createElement('div');
    this.toolbarEl.className = 'te-mini-toolbar te-toolbar';

    this.toolbarEl.appendChild(this.createButtonGroup('History', [
      { icon: '↶', label: 'Undo', action: () => this.table.undo() },
      { icon: '↷', label: 'Redo', action: () => this.table.redo() },
    ]));

    // Text alignment group
    this.toolbarEl.appendChild(this.createButtonGroup('Alignment', [
      { icon: '⬅️', label: 'Left', action: () => this.table.setTextAlignment('left') },
      { icon: '⏸️', label: 'Center', action: () => this.table.setTextAlignment('center') },
      { icon: '➡️', label: 'Right', action: () => this.table.setTextAlignment('right') },
    ]));

    // Vertical alignment group
    this.toolbarEl.appendChild(this.createButtonGroup('Vertical', [
      { icon: '▲', label: 'Top', action: () => this.table.setVerticalAlignment('top') },
      { icon: '■', label: 'Middle', action: () => this.table.setVerticalAlignment('middle') },
      { icon: '▼', label: 'Bottom', action: () => this.table.setVerticalAlignment('bottom') },
    ]));

    // Padding group
    this.toolbarEl.appendChild(this.createButtonGroup('Padding', [
      { icon: '∘', label: 'Compact', action: () => this.table.setCellPadding('compact') },
      { icon: '●', label: 'Normal', action: () => this.table.setCellPadding('normal') },
      { icon: '◉', label: 'Spacious', action: () => this.table.setCellPadding('spacious') },
    ]));

    // Rich text group
    this.toolbarEl.appendChild(this.createButtonGroup('Format', [
      { icon: '𝐁', label: 'Bold', action: () => this.table.toggleRichTextFormat('bold') },
      { icon: '𝘐', label: 'Italic', action: () => this.table.toggleRichTextFormat('italic') },
      { icon: 'U', label: 'Underline', action: () => this.table.toggleRichTextFormat('underline') },
    ]));

    // Clipboard group
    this.toolbarEl.appendChild(this.createButtonGroup('Clipboard', [
      { icon: '📋', label: 'Copy', action: () => this.table.copyCells() },
      { icon: '📌', label: 'Paste', action: () => this.table.pasteCells() },
    ]));

    // Row operations group
    this.toolbarEl.appendChild(this.createButtonGroup('Rows', [
      { icon: '+', label: 'Add Row', action: () => this.table.addRowAfterSelection() },
      { icon: '-', label: 'Delete Row', action: () => this.table.deleteSelectedRow() },
      { icon: '⧉', label: 'Duplicate Row', action: () => this.table.duplicateSelectedRow() },
    ]));

    // Column operations group
    this.toolbarEl.appendChild(this.createButtonGroup('Columns', [
      { icon: '+', label: 'Add Column', action: () => this.table.addColumnAfterSelection() },
      { icon: '-', label: 'Delete Column', action: () => this.table.deleteSelectedColumn() },
      { icon: '⧉', label: 'Duplicate Column', action: () => this.table.duplicateSelectedColumn() },
    ]));

    // Merge operations group
    this.toolbarEl.appendChild(this.createButtonGroup('Merge', [
      { icon: '🔗', label: 'Merge', action: () => this.table.mergeSelectedCells() },
      { icon: '🔓', label: 'Unmerge', action: () => this.table.unmergeSelectedCell() },
    ]));

    this.container.appendChild(this.toolbarEl);
  }

  /**
   * Create a button group with separator
   */
  private createButtonGroup(label: string, buttons: Array<{ icon: string; label: string; action: () => void }>): HTMLElement {
    const group = document.createElement('div');
    group.className = 'te-toolbar-group';
    group.title = label;

    buttons.forEach(({ icon, label: btnLabel, action }) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'te-toolbar-btn';
      btn.title = btnLabel;
      btn.textContent = icon;
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', action);
      group.appendChild(btn);
    });

    return group;
  }

  /**
   * Show/hide toolbar
   */
  setVisible(visible: boolean): void {
    if (this.toolbarEl) {
      this.toolbarEl.style.display = visible ? 'flex' : 'none';
    }
  }

  /**
   * Destroy toolbar
   */
  destroy(): void {
    if (this.toolbarEl) {
      this.toolbarEl.remove();
      this.toolbarEl = null;
    }
  }
}
