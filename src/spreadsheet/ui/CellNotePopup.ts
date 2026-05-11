// CellNotePopup.ts — Hover tooltip and in-place editor for cell notes.

const BTN = 'padding:5px 12px;border:1px solid #d0d0d0;border-radius:4px;cursor:pointer;background:#fff;font-size:12px;color:#333;';
const BTN_PRIMARY = 'padding:5px 12px;border:1px solid #1a73e8;border-radius:4px;cursor:pointer;background:#1a73e8;font-size:12px;color:#fff;';
const BTN_DANGER = 'padding:5px 12px;border:1px solid #dc2626;border-radius:4px;cursor:pointer;background:#fff;font-size:12px;color:#dc2626;';

export interface NoteEditorOptions {
  row: number;
  col: number;
  currentNote: string;
  /** Viewport rect of the anchor cell (from getBoundingClientRect). */
  anchorRect: DOMRect;
  onSave: (text: string) => void;
  onDelete: () => void;
}

/**
 * Manages the ephemeral note tooltip and optional note editor popup.
 * One instance is shared across all sheets.
 */
export class CellNotePopup {
  private tooltip: HTMLElement | null = null;
  private editor: HTMLElement | null = null;
  private editorDismiss: ((e: MouseEvent) => void) | null = null;

  // ─── Tooltip ─────────────────────────────────────────────────────────────

  /**
   * Show a read-only tooltip near the given cell rect.
   * Idempotent — safe to call repeatedly while hovering adjacent cells.
   */
  showTooltip(text: string, anchorRect: DOMRect): void {
    if (!this.tooltip) {
      this.tooltip = document.createElement('div');
      this.tooltip.className = 'cell-note-tooltip';
      document.body.appendChild(this.tooltip);
    }

    this.tooltip.textContent = text;
    this.tooltip.style.display = 'block';

    // Position below the cell, or above if too close to the bottom
    const GAP = 4;
    const tipHeight = this.tooltip.offsetHeight || 60;
    const tipWidth = this.tooltip.offsetWidth || 200;
    const spaceBelow = window.innerHeight - anchorRect.bottom;

    let top = spaceBelow >= tipHeight + GAP
      ? anchorRect.bottom + GAP
      : anchorRect.top - tipHeight - GAP;

    let left = anchorRect.left;
    if (left + tipWidth > window.innerWidth - 8) {
      left = window.innerWidth - tipWidth - 8;
    }

    this.tooltip.style.left = `${Math.max(4, left)}px`;
    this.tooltip.style.top = `${Math.max(4, top)}px`;
  }

  hideTooltip(): void {
    if (this.tooltip) {
      this.tooltip.style.display = 'none';
    }
  }

  // ─── Editor ──────────────────────────────────────────────────────────────

  /**
   * Open the note editor popup anchored to the given cell rect.
   * If an editor is already open, it is closed first.
   */
  openEditor(options: NoteEditorOptions): void {
    this.closeEditor();
    this.hideTooltip();

    const { row, col, currentNote, anchorRect, onSave, onDelete } = options;
    const isNew = currentNote.trim() === '';

    const popup = document.createElement('div');
    popup.className = 'cell-note-editor';
    popup.style.cssText = `
      position:fixed;z-index:10000;
      background:#fff;border:1px solid #d0d0d0;border-radius:6px;
      box-shadow:0 4px 20px rgba(0,0,0,.18);
      padding:12px;display:flex;flex-direction:column;gap:8px;
      width:260px;font-family:system-ui,sans-serif;font-size:13px;
    `;

    // Header
    const header = document.createElement('div');
    header.style.cssText = 'display:flex;align-items:center;justify-content:space-between;';
    const title = document.createElement('span');
    title.style.cssText = 'font-weight:600;font-size:13px;color:#111;';
    // Show cell coordinate in title (e.g. "Note — A1")
    title.textContent = isNew ? 'Add Note' : 'Edit Note';
    const closeBtn = document.createElement('button');
    closeBtn.textContent = '×';
    closeBtn.style.cssText = 'background:none;border:none;font-size:16px;cursor:pointer;color:#888;padding:0 4px;line-height:1;';
    closeBtn.addEventListener('click', () => this.closeEditor());
    header.appendChild(title);
    header.appendChild(closeBtn);

    // Textarea
    const textarea = document.createElement('textarea');
    textarea.value = currentNote;
    textarea.rows = 4;
    textarea.style.cssText = `
      resize:vertical;border:1px solid #d0d0d0;border-radius:4px;
      padding:6px 8px;font-size:12px;font-family:inherit;
      line-height:1.5;outline:none;width:100%;box-sizing:border-box;
    `;
    textarea.addEventListener('focus', () => { textarea.style.borderColor = '#1a73e8'; });
    textarea.addEventListener('blur', () => { textarea.style.borderColor = '#d0d0d0'; });

    // Footer buttons
    const footer = document.createElement('div');
    footer.style.cssText = 'display:flex;gap:6px;justify-content:flex-end;flex-wrap:wrap;';

    if (!isNew) {
      const deleteBtn = document.createElement('button');
      deleteBtn.textContent = 'Delete';
      deleteBtn.style.cssText = BTN_DANGER + 'margin-right:auto;';
      deleteBtn.addEventListener('click', () => {
        this.closeEditor();
        onDelete();
      });
      footer.appendChild(deleteBtn);
    }

    const cancelBtn = document.createElement('button');
    cancelBtn.textContent = 'Cancel';
    cancelBtn.style.cssText = BTN;
    cancelBtn.addEventListener('click', () => this.closeEditor());

    const saveBtn = document.createElement('button');
    saveBtn.textContent = 'Save';
    saveBtn.style.cssText = BTN_PRIMARY;
    saveBtn.addEventListener('click', () => {
      this.closeEditor();
      onSave(textarea.value);
    });

    footer.appendChild(cancelBtn);
    footer.appendChild(saveBtn);

    popup.appendChild(header);
    popup.appendChild(textarea);
    popup.appendChild(footer);
    document.body.appendChild(popup);
    this.editor = popup;

    // Position popup
    this._positionPopup(popup, anchorRect);

    // Focus textarea after position
    requestAnimationFrame(() => {
      textarea.focus();
      textarea.setSelectionRange(textarea.value.length, textarea.value.length);
    });

    // Save on Ctrl/Cmd+Enter
    textarea.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        this.closeEditor();
        onSave(textarea.value);
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        this.closeEditor();
      }
    });

    // Dismiss on outside click
    this.editorDismiss = (e: MouseEvent) => {
      if (this.editor && !this.editor.contains(e.target as Node)) {
        this.closeEditor();
      }
    };
    // Delay to avoid the same click that opened the editor from closing it
    setTimeout(() => {
      document.addEventListener('mousedown', this.editorDismiss!, { capture: true });
    }, 100);
  }

  closeEditor(): void {
    if (this.editorDismiss) {
      document.removeEventListener('mousedown', this.editorDismiss, { capture: true });
      this.editorDismiss = null;
    }
    this.editor?.remove();
    this.editor = null;
  }

  dispose(): void {
    this.hideTooltip();
    this.tooltip?.remove();
    this.tooltip = null;
    this.closeEditor();
  }

  // ─── Private helpers ──────────────────────────────────────────────────────

  private _positionPopup(popup: HTMLElement, anchorRect: DOMRect): void {
    const GAP = 6;
    const popupW = 260;

    // Prefer to appear below the cell; fall back to above
    const spaceBelow = window.innerHeight - anchorRect.bottom;
    const popupH = popup.offsetHeight || 160;

    let top = spaceBelow >= popupH + GAP
      ? anchorRect.bottom + GAP
      : anchorRect.top - popupH - GAP;

    let left = anchorRect.left;
    if (left + popupW > window.innerWidth - 8) {
      left = window.innerWidth - popupW - 8;
    }

    popup.style.top = `${Math.max(4, top)}px`;
    popup.style.left = `${Math.max(4, left)}px`;
  }
}
