// NameManagerDialog.ts - Modal dialog for viewing and managing named ranges

import type { NamedRange } from '../types';
import { NamedRangeManager } from '../data/NamedRangeManager';

export interface NameManagerCallbacks {
  getAll: () => NamedRange[];
  add: (name: string, refersTo: string) => string | null; // returns error msg or null on success
  remove: (name: string, scope?: string) => void;
  update: (oldName: string, oldScope: string | undefined, name: string, refersTo: string) => string | null;
}

/**
 * Modal dialog for managing named ranges.
 * Designed to be opened by SpreadsheetApp in edit mode.
 */
export class NameManagerDialog {
  private overlay: HTMLElement | null = null;

  /**
   * Open the dialog. Returns a promise that resolves when the dialog is closed.
   * `selectionRef` is the current selection (e.g. "Sheet1!A1:B5") pre-filled for new names.
   */
  open(callbacks: NameManagerCallbacks, selectionRef = ''): Promise<void> {
    return new Promise<void>((resolve) => {
      this.overlay = this.buildDOM(callbacks, selectionRef, () => {
        this.overlay?.remove();
        this.overlay = null;
        resolve();
      });
      document.body.appendChild(this.overlay);

      // Focus the overlay for keyboard accessibility
      (this.overlay.querySelector('.nm-dialog') as HTMLElement | null)?.focus();
    });
  }

  close(): void {
    this.overlay?.remove();
    this.overlay = null;
  }

  // ---- Private DOM builders ----

  private buildDOM(
    cb: NameManagerCallbacks,
    selectionRef: string,
    onClose: () => void,
  ): HTMLElement {
    const overlay = document.createElement('div');
    overlay.className = 'nm-overlay';
    overlay.style.cssText = `
      position:fixed; inset:0; background:rgba(0,0,0,.45);
      display:flex; align-items:center; justify-content:center;
      z-index:9999; font-family:system-ui,sans-serif;
    `;

    const dialog = document.createElement('div');
    dialog.className = 'nm-dialog';
    dialog.tabIndex = -1;
    dialog.style.cssText = `
      background:#fff; border-radius:8px; box-shadow:0 8px 32px rgba(0,0,0,.25);
      width:560px; max-width:95vw; max-height:80vh;
      display:flex; flex-direction:column; overflow:hidden;
    `;

    dialog.innerHTML = `
      <div class="nm-header" style="display:flex;align-items:center;justify-content:space-between;
        padding:14px 18px;border-bottom:1px solid #e0e0e0;flex-shrink:0">
        <strong style="font-size:15px">Name Manager</strong>
        <button class="nm-close-btn" title="Close"
          style="background:none;border:none;font-size:20px;cursor:pointer;color:#555;padding:2px 6px">×</button>
      </div>
      <div class="nm-body" style="flex:1;overflow:auto;padding:14px 18px;display:flex;flex-direction:column;gap:12px">
        <div class="nm-list-section">
          <div style="font-size:12px;font-weight:600;margin-bottom:6px;color:#555;text-transform:uppercase;letter-spacing:.5px">Defined Names</div>
          <table class="nm-table" style="width:100%;border-collapse:collapse;font-size:13px">
            <thead>
              <tr style="color:#555;font-size:11px;text-transform:uppercase;letter-spacing:.5px">
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid #e0e0e0">Name</th>
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid #e0e0e0">Refers To</th>
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid #e0e0e0">Scope</th>
                <th style="padding:4px 8px;border-bottom:1px solid #e0e0e0"></th>
              </tr>
            </thead>
            <tbody class="nm-tbody"></tbody>
          </table>
          <p class="nm-empty-msg" style="color:#999;font-size:13px;margin:8px 0 0">No named ranges defined.</p>
        </div>
        <hr style="margin:4px 0;border:none;border-top:1px solid #e0e0e0">
        <div class="nm-add-section">
          <div style="font-size:12px;font-weight:600;margin-bottom:8px;color:#555;text-transform:uppercase;letter-spacing:.5px">Add / Edit Name</div>
          <div style="display:grid;grid-template-columns:1fr 2fr;gap:8px;align-items:start">
            <label style="font-size:12px;display:flex;flex-direction:column;gap:3px">
              Name
              <input class="nm-name-input" type="text" placeholder="e.g. SalesData"
                style="padding:5px 7px;border:1px solid #ccc;border-radius:4px;font-size:13px">
            </label>
            <label style="font-size:12px;display:flex;flex-direction:column;gap:3px">
              Refers To
              <input class="nm-ref-input" type="text" placeholder="e.g. Sheet1!$A$1:$A$10"
                style="padding:5px 7px;border:1px solid #ccc;border-radius:4px;font-size:13px">
            </label>
          </div>
          <div style="display:flex;gap:8px;margin-top:8px;align-items:center">
            <button class="nm-save-btn"
              style="padding:5px 14px;border:1px solid #1a73e8;border-radius:4px;background:#1a73e8;color:#fff;font-size:13px;cursor:pointer">
              Save
            </button>
            <button class="nm-cancel-edit-btn"
              style="padding:5px 14px;border:1px solid #ccc;border-radius:4px;background:#fff;color:#333;font-size:13px;cursor:pointer;display:none">
              Cancel
            </button>
            <span class="nm-error-msg" style="color:#d32f2f;font-size:12px"></span>
          </div>
        </div>
      </div>
      <div class="nm-footer" style="padding:10px 18px;border-top:1px solid #e0e0e0;display:flex;justify-content:flex-end;flex-shrink:0">
        <button class="nm-done-btn"
          style="padding:6px 18px;border:none;border-radius:4px;background:#555;color:#fff;font-size:13px;cursor:pointer">
          Close
        </button>
      </div>
    `;

    overlay.appendChild(dialog);

    // State for the edit form
    let editingName: string | undefined;
    let editingScope: string | undefined;

    const tbody = dialog.querySelector('.nm-tbody') as HTMLTableSectionElement;
    const nameInput = dialog.querySelector('.nm-name-input') as HTMLInputElement;
    const refInput = dialog.querySelector('.nm-ref-input') as HTMLInputElement;
    const errorMsg = dialog.querySelector('.nm-error-msg') as HTMLElement;
    const saveBtn = dialog.querySelector('.nm-save-btn') as HTMLButtonElement;
    const cancelEditBtn = dialog.querySelector('.nm-cancel-edit-btn') as HTMLButtonElement;
    const emptyMsg = dialog.querySelector('.nm-empty-msg') as HTMLElement;

    const refreshList = (): void => {
      tbody.innerHTML = '';
      const all = cb.getAll();
      emptyMsg.style.display = all.length === 0 ? '' : 'none';
      for (const nr of all) {
        const tr = document.createElement('tr');
        tr.style.cssText = 'border-bottom:1px solid #f0f0f0';
        tr.innerHTML = `
          <td style="padding:5px 8px;font-weight:500">${htmlEscape(nr.name)}</td>
          <td style="padding:5px 8px;color:#1a73e8;font-family:monospace;font-size:12px">${htmlEscape(nr.refersTo)}</td>
          <td style="padding:5px 8px;color:#777;font-size:12px">${nr.scope ? htmlEscape(nr.scope) : 'Workbook'}</td>
          <td style="padding:5px 8px;white-space:nowrap">
            <button class="nm-edit-btn"
              style="padding:2px 8px;font-size:11px;border:1px solid #ccc;border-radius:3px;cursor:pointer;margin-right:4px;background:#fff">
              Edit
            </button>
            <button class="nm-del-btn"
              style="padding:2px 8px;font-size:11px;border:1px solid #fcc;border-radius:3px;cursor:pointer;background:#fff;color:#c00">
              Delete
            </button>
          </td>
        `;
        const editBtn = tr.querySelector('.nm-edit-btn') as HTMLButtonElement;
        const delBtn = tr.querySelector('.nm-del-btn') as HTMLButtonElement;
        editBtn.addEventListener('click', () => {
          editingName = nr.name;
          editingScope = nr.scope;
          nameInput.value = nr.name;
          refInput.value = nr.refersTo;
          errorMsg.textContent = '';
          saveBtn.textContent = 'Update';
          cancelEditBtn.style.display = '';
          nameInput.focus();
        });
        delBtn.addEventListener('click', () => {
          if (confirm(`Delete named range "${nr.name}"?`)) {
            cb.remove(nr.name, nr.scope);
            if (editingName === nr.name) resetForm();
            refreshList();
          }
        });
        tbody.appendChild(tr);
      }
    };

    const resetForm = (): void => {
      editingName = undefined;
      editingScope = undefined;
      nameInput.value = '';
      refInput.value = selectionRef;
      errorMsg.textContent = '';
      saveBtn.textContent = 'Save';
      cancelEditBtn.style.display = 'none';
    };

    saveBtn.addEventListener('click', () => {
      const name = nameInput.value.trim();
      const ref = refInput.value.trim();
      if (!name) { errorMsg.textContent = 'Name is required.'; return; }
      if (!ref) { errorMsg.textContent = 'Refers To is required.'; return; }

      let err: string | null;
      if (editingName !== undefined) {
        err = cb.update(editingName, editingScope, name, ref);
      } else {
        err = cb.add(name, ref);
      }

      if (err) { errorMsg.textContent = err; return; }
      resetForm();
      refreshList();
    });

    cancelEditBtn.addEventListener('click', resetForm);

    // Close
    const doClose = (): void => { resetForm(); onClose(); };
    dialog.querySelector('.nm-close-btn')!.addEventListener('click', doClose);
    dialog.querySelector('.nm-done-btn')!.addEventListener('click', doClose);
    overlay.addEventListener('click', (e) => { if (e.target === overlay) doClose(); });
    dialog.addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Escape') { e.stopPropagation(); doClose(); }
    });

    // Pre-fill
    refInput.value = selectionRef;
    refreshList();

    return overlay;
  }
}

function htmlEscape(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
