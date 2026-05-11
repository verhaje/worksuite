import type { DiagramNode, DiagramShape, DiagramType } from '../types';

export interface DiagramEditCallbacks {
  onChanging(): void;
  onChanged(nodes: DiagramNode[], diagramType: DiagramType, accentColor: string): void;
}

/**
 * Modal dialog for editing diagram node text, type, and accent colour.
 */
export class DiagramEditDialog {
  private overlay: HTMLElement | null = null;
  private nodeList!: HTMLElement;
  private typeSelect!: HTMLSelectElement;
  private colorInput!: HTMLInputElement;
  private callbacks: DiagramEditCallbacks | null = null;
  private nodes: DiagramNode[] = [];

  mount(container: HTMLElement): void {
    const overlay = document.createElement('div');
    overlay.className = 'dgm-edit-overlay';
    overlay.hidden = true;

    const dialog = document.createElement('div');
    dialog.className = 'dgm-edit-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', 'Edit Diagram');

    // Header
    const header = document.createElement('div');
    header.className = 'dgm-edit-header';

    const title = document.createElement('h3');
    title.className = 'dgm-edit-title';
    title.textContent = 'Edit Diagram';

    const closeBtn = document.createElement('button');
    closeBtn.type = 'button';
    closeBtn.className = 'dgm-edit-close';
    closeBtn.textContent = 'Close';
    closeBtn.setAttribute('aria-label', 'Close diagram editor');

    header.appendChild(title);
    header.appendChild(closeBtn);

    // Controls row (type + color)
    const controls = document.createElement('div');
    controls.className = 'dgm-edit-controls';

    const typeLabel = document.createElement('label');
    typeLabel.className = 'dgm-edit-label';
    typeLabel.textContent = 'Type';
    typeLabel.htmlFor = 'dgm-type-select';

    this.typeSelect = document.createElement('select');
    this.typeSelect.id = 'dgm-type-select';
    this.typeSelect.className = 'dgm-edit-select';
    const typeOptions: Array<{ value: DiagramType; label: string }> = [
      { value: 'list',      label: 'List' },
      { value: 'process',   label: 'Process' },
      { value: 'hierarchy', label: 'Hierarchy' },
      { value: 'cycle',     label: 'Cycle' },
    ];
    for (const opt of typeOptions) {
      const option = document.createElement('option');
      option.value = opt.value;
      option.textContent = opt.label;
      this.typeSelect.appendChild(option);
    }

    const colorLabel = document.createElement('label');
    colorLabel.className = 'dgm-edit-label';
    colorLabel.textContent = 'Color';
    colorLabel.htmlFor = 'dgm-accent-color';

    this.colorInput = document.createElement('input');
    this.colorInput.type = 'color';
    this.colorInput.id = 'dgm-accent-color';
    this.colorInput.className = 'dgm-edit-color';
    this.colorInput.value = '#3b82f6';

    controls.appendChild(typeLabel);
    controls.appendChild(this.typeSelect);
    controls.appendChild(colorLabel);
    controls.appendChild(this.colorInput);

    // Node list
    this.nodeList = document.createElement('div');
    this.nodeList.className = 'dgm-edit-node-list';

    // Add node button
    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = 'dgm-edit-add-btn';
    addBtn.textContent = '+ Add Item';

    // Footer
    const footer = document.createElement('div');
    footer.className = 'dgm-edit-footer';

    const applyBtn = document.createElement('button');
    applyBtn.type = 'button';
    applyBtn.className = 'dgm-edit-apply-btn';
    applyBtn.textContent = 'Apply';

    footer.appendChild(applyBtn);

    dialog.appendChild(header);
    dialog.appendChild(controls);
    dialog.appendChild(this.nodeList);
    dialog.appendChild(addBtn);
    dialog.appendChild(footer);
    overlay.appendChild(dialog);
    container.appendChild(overlay);
    this.overlay = overlay;

    // Events
    closeBtn.addEventListener('click', () => this.hide());
    overlay.addEventListener('pointerdown', (e) => {
      if (e.target === overlay) this.hide();
    });

    addBtn.addEventListener('click', () => {
      const newNode: DiagramNode = {
        id: `node-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        text: 'New Item',
      };
      this.nodes.push(newNode);
      this.appendNodeRow(newNode, this.nodes.length - 1);
    });

    applyBtn.addEventListener('click', () => {
      this.commit();
      this.hide();
    });
  }

  show(shape: DiagramShape, callbacks: DiagramEditCallbacks): void {
    this.callbacks = callbacks;
    this.nodes = shape.nodes.map(n => ({ ...n }));
    this.typeSelect.value = shape.diagramType;
    this.colorInput.value = shape.accentColor ?? '#3b82f6';

    this.nodeList.innerHTML = '';
    this.nodes.forEach((node, i) => this.appendNodeRow(node, i));

    if (this.overlay) this.overlay.hidden = false;
    // Focus first text input if available
    const firstInput = this.nodeList.querySelector('input[type="text"]') as HTMLInputElement | null;
    firstInput?.focus();
  }

  hide(): void {
    if (this.overlay) this.overlay.hidden = true;
    this.callbacks = null;
    this.nodes = [];
  }

  dispose(): void {
    this.overlay?.remove();
    this.overlay = null;
  }

  // ─── Private helpers ────────────────────────────────────────────────────────

  private appendNodeRow(node: DiagramNode, index: number): void {
    const row = document.createElement('div');
    row.className = 'dgm-edit-node-row';
    row.dataset.nodeId = node.id;

    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'dgm-edit-node-input';
    input.value = node.text;
    input.setAttribute('aria-label', `Item ${index + 1} text`);

    input.addEventListener('input', () => {
      const n = this.nodes.find(n => n.id === node.id);
      if (n) n.text = input.value;
    });

    const removeBtn = document.createElement('button');
    removeBtn.type = 'button';
    removeBtn.className = 'dgm-edit-remove-btn';
    removeBtn.textContent = '×';
    removeBtn.setAttribute('aria-label', `Remove item ${index + 1}`);

    removeBtn.addEventListener('click', () => {
      this.nodes = this.nodes.filter(n => n.id !== node.id);
      row.remove();
    });

    row.appendChild(input);
    row.appendChild(removeBtn);
    this.nodeList.appendChild(row);
  }

  private commit(): void {
    if (!this.callbacks) return;
    this.callbacks.onChanging();
    const diagramType = this.typeSelect.value as DiagramType;
    const accentColor = this.colorInput.value;
    this.callbacks.onChanged(this.nodes, diagramType, accentColor);
  }
}
