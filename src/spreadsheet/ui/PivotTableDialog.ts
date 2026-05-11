// PivotTableDialog.ts — Configuration dialog for creating/editing a pivot table.
//
// Tabs:
//   1. Source  — source data range
//   2. Fields  — drag fields into Rows / Columns / Values / Filters
//   3. Filter  — select which values to include for filter fields

import type { PivotTable, PivotField, PivotValueField, PivotAggregation } from '../types';
import { readSourceData } from '../data/PivotEngine';
import type { CellStore } from '../data/CellStore';

const AGGREGATIONS: Array<{ value: PivotAggregation; label: string }> = [
  { value: 'sum', label: 'Sum' },
  { value: 'count', label: 'Count' },
  { value: 'average', label: 'Average' },
  { value: 'min', label: 'Min' },
  { value: 'max', label: 'Max' },
  { value: 'count-numbers', label: 'Count Numbers' },
];

export class PivotTableDialog {
  private overlay: HTMLElement | null = null;
  private resolveFn: ((pivot: PivotTable | null) => void) | null = null;

  open(
    initial: PivotTable,
    stores: Map<string, CellStore>,
    sheetNames: string[],
  ): Promise<PivotTable | null> {
    return new Promise((resolve) => {
      this.resolveFn = resolve;
      this.buildDOM(initial, stores, sheetNames);
    });
  }

  close(): void {
    this.overlay?.remove();
    this.overlay = null;
    this.resolveFn?.(null);
    this.resolveFn = null;
  }

  // ── DOM construction ──────────────────────────────────────────────────────

  private buildDOM(
    initial: PivotTable,
    stores: Map<string, CellStore>,
    sheetNames: string[],
  ): void {
    this.overlay?.remove();

    const overlay = document.createElement('div');
    overlay.className = 'chart-dialog-overlay';
    this.overlay = overlay;

    const dialog = document.createElement('div');
    dialog.className = 'chart-dialog pivot-dialog';
    dialog.style.maxWidth = '640px';
    overlay.appendChild(dialog);

    // Header
    const header = document.createElement('div');
    header.className = 'chart-dialog__header';
    header.innerHTML = `<h2 class="chart-dialog__title">Pivot Table</h2>`;
    const closeBtn = document.createElement('button');
    closeBtn.className = 'chart-dialog__close';
    closeBtn.textContent = '×';
    closeBtn.addEventListener('click', () => this.close());
    header.appendChild(closeBtn);
    dialog.appendChild(header);

    // Body
    const body = document.createElement('div');
    body.className = 'chart-dialog__body';
    body.style.flexDirection = 'column';
    body.style.padding = '0';
    dialog.appendChild(body);

    // Working copy of the pivot
    let pivot: PivotTable = structuredClone(initial);
    // Ensure activeFilters is not cloned as plain object
    pivot.activeFilters = initial.activeFilters
      ? new Map(
          [...initial.activeFilters].map(([k, v]) => [k, new Set(v)]),
        )
      : undefined;

    // Tabs
    const tabs = document.createElement('div');
    tabs.className = 'chart-dialog__tabs';
    tabs.style.padding = '0 16px';
    body.appendChild(tabs);

    const panels = document.createElement('div');
    panels.className = 'chart-dialog__panels';
    panels.style.cssText = 'flex:1;overflow-y:auto;padding:16px;';
    body.appendChild(panels);

    const tabNames = ['Source', 'Fields', 'Filter'];
    const panelEls: HTMLElement[] = [];

    tabNames.forEach((name, i) => {
      const btn = document.createElement('button');
      btn.className = 'chart-dialog__tab';
      btn.textContent = name;
      btn.addEventListener('click', () => {
        tabs.querySelectorAll('.chart-dialog__tab').forEach((b, j) =>
          b.classList.toggle('chart-dialog__tab--active', j === i),
        );
        panelEls.forEach((p, j) => {
          p.style.display = j === i ? '' : 'none';
        });
        // Rebuild filter panel when switching to it
        if (i === 2) {
          panelEls[2].innerHTML = '';
          this.buildFilterPanel(panelEls[2], pivot, stores);
        }
      });
      tabs.appendChild(btn);
    });
    tabs.querySelectorAll<HTMLButtonElement>('.chart-dialog__tab')[0].classList.add('chart-dialog__tab--active');

    // Panel 0 – Source
    const sourcePanel = this.buildSourcePanel(pivot, stores, sheetNames, (updated) => {
      pivot = updated;
      // Re-seed fields panel
      panelEls[1].innerHTML = '';
      this.buildFieldsPanel(panelEls[1], pivot, stores);
    });
    sourcePanel.style.display = '';
    panelEls.push(sourcePanel);

    // Panel 1 – Fields
    const fieldsPanel = document.createElement('div');
    fieldsPanel.className = 'chart-dialog__panel';
    this.buildFieldsPanel(fieldsPanel, pivot, stores);
    fieldsPanel.style.display = 'none';
    panelEls.push(fieldsPanel);

    // Panel 2 – Filter
    const filterPanel = document.createElement('div');
    filterPanel.className = 'chart-dialog__panel';
    this.buildFilterPanel(filterPanel, pivot, stores);
    filterPanel.style.display = 'none';
    panelEls.push(filterPanel);

    for (const p of panelEls) panels.appendChild(p);

    // Footer
    const footer = document.createElement('div');
    footer.style.cssText =
      'display:flex;justify-content:flex-end;gap:8px;padding:12px 16px;border-top:1px solid var(--border,#334155);flex-shrink:0;';

    const cancelBtn = document.createElement('button');
    cancelBtn.textContent = 'Cancel';
    cancelBtn.className = 'pivot-dialog__btn pivot-dialog__btn--secondary';
    cancelBtn.addEventListener('click', () => this.close());

    const applyBtn = document.createElement('button');
    applyBtn.textContent = 'Apply';
    applyBtn.className = 'pivot-dialog__btn pivot-dialog__btn--primary';
    applyBtn.addEventListener('click', () => {
      this.overlay?.remove();
      this.overlay = null;
      this.resolveFn?.(pivot);
      this.resolveFn = null;
    });

    footer.appendChild(cancelBtn);
    footer.appendChild(applyBtn);
    dialog.appendChild(footer);

    // Close on backdrop click
    overlay.addEventListener('click', (e) => {
      if (e.target === overlay) this.close();
    });

    document.body.appendChild(overlay);
  }

  // ── Source panel ──────────────────────────────────────────────────────────

  private buildSourcePanel(
    pivot: PivotTable,
    stores: Map<string, CellStore>,
    sheetNames: string[],
    onChange: (updated: PivotTable) => void,
  ): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-dialog__panel';

    panel.innerHTML = `
      <div class="chart-dialog__section-title">Data Source</div>
      <div class="chart-dialog__form-group" style="margin-bottom:12px;">
        <label style="font-size:12px;color:var(--text-secondary,#94a3b8);display:block;margin-bottom:4px;">
          Source Range (e.g. Sheet1!A1:D20)
        </label>
        <input type="text" class="pivot-input" id="pivot-source-ref"
          style="width:100%;padding:6px 10px;border-radius:4px;border:1px solid var(--border,#334155);
          background:var(--bg-surface,#0f172a);color:var(--text-primary,#f8fafc);font-size:13px;"
          value="${escapeHtml(pivot.sourceRef)}" placeholder="Sheet1!A1:D20" />
        <div id="pivot-source-status" style="font-size:11px;margin-top:4px;color:var(--text-secondary,#94a3b8);"></div>
      </div>
      <div class="chart-dialog__section-title">Output Location</div>
      <div class="chart-dialog__form-group">
        <label style="font-size:12px;color:var(--text-secondary,#94a3b8);display:block;margin-bottom:4px;">
          Target Sheet
        </label>
        <select class="pivot-select" id="pivot-target-sheet"
          style="width:100%;padding:6px 8px;border-radius:4px;border:1px solid var(--border,#334155);
          background:var(--bg-surface,#0f172a);color:var(--text-primary,#f8fafc);font-size:13px;">
          ${sheetNames.map((s) => `<option value="${escapeHtml(s)}"${s === pivot.targetSheet ? ' selected' : ''}>${escapeHtml(s)}</option>`).join('')}
        </select>
      </div>
    `;

    const refInput = panel.querySelector<HTMLInputElement>('#pivot-source-ref')!;
    const status = panel.querySelector<HTMLElement>('#pivot-source-status')!;
    const sheetSelect = panel.querySelector<HTMLSelectElement>('#pivot-target-sheet')!;

    const validate = (): void => {
      const ref = refInput.value.trim();
      if (!ref) { status.textContent = ''; return; }
      const source = readSourceData(stores, ref);
      if (!source) {
        status.style.color = '#f87171';
        status.textContent = 'Cannot read source range. Check the reference.';
      } else {
        status.style.color = '#4ade80';
        status.textContent = `✓ ${source.rows.length} data rows, ${source.headers.length} columns found.`;
        pivot.sourceRef = ref;
        pivot.rowFields = [];
        pivot.colFields = [];
        pivot.valueFields = [];
        pivot.filterFields = [];
        onChange(pivot);
      }
    };

    refInput.addEventListener('change', validate);
    refInput.addEventListener('blur', validate);

    sheetSelect.addEventListener('change', () => {
      pivot.targetSheet = sheetSelect.value;
    });

    return panel;
  }

  // ── Fields panel ─────────────────────────────────────────────────────────

  private buildFieldsPanel(
    panel: HTMLElement,
    pivot: PivotTable,
    stores: Map<string, CellStore>,
  ): void {
    panel.innerHTML = '';

    const source = pivot.sourceRef ? readSourceData(stores, pivot.sourceRef) : null;
    if (!source) {
      const msg = document.createElement('p');
      msg.style.cssText = 'color:var(--text-secondary,#94a3b8);font-size:13px;';
      msg.textContent = 'Set the source range on the Source tab first.';
      panel.appendChild(msg);
      return;
    }

    const availableFields: PivotField[] = source.headers.map((name, i) => ({ fieldIndex: i, name }));

    const grid = document.createElement('div');
    grid.style.cssText = 'display:grid;grid-template-columns:1fr 1fr;gap:12px;';
    panel.appendChild(grid);

    // Helper to build a field zone
    const makeZone = (title: string, currentFields: PivotField[] | PivotValueField[], zone: string): HTMLElement => {
      const box = document.createElement('div');
      box.style.cssText =
        'background:var(--bg-surface,#0f172a);border:1px solid var(--border,#334155);border-radius:6px;padding:8px;';

      const heading = document.createElement('div');
      heading.style.cssText = 'font-size:11px;font-weight:600;color:var(--text-secondary,#94a3b8);margin-bottom:6px;text-transform:uppercase;letter-spacing:.05em;';
      heading.textContent = title;
      box.appendChild(heading);

      const list = document.createElement('div');
      list.style.cssText = 'display:flex;flex-direction:column;gap:4px;min-height:40px;';
      box.appendChild(list);

      const renderList = (): void => {
        list.innerHTML = '';
        for (const field of currentFields) {
          const item = document.createElement('div');
          item.style.cssText =
            'display:flex;align-items:center;gap:4px;background:var(--bg-elevated,#1e293b);' +
            'border:1px solid var(--border,#334155);border-radius:4px;padding:3px 6px;font-size:12px;';

          const label = document.createElement('span');
          label.style.cssText = 'flex:1;color:var(--text-primary,#f8fafc);';
          label.textContent = 'name' in field ? field.name : '';

          // If it's a value field, show aggregation selector
          if (zone === 'values') {
            const vf = field as PivotValueField;
            const sel = document.createElement('select');
            sel.style.cssText =
              'font-size:11px;background:transparent;border:none;color:var(--text-secondary,#94a3b8);cursor:pointer;';
            AGGREGATIONS.forEach(({ value, label: lbl }) => {
              const opt = document.createElement('option');
              opt.value = value;
              opt.textContent = lbl;
              opt.selected = value === vf.aggregation;
              sel.appendChild(opt);
            });
            sel.addEventListener('change', () => {
              vf.aggregation = sel.value as PivotAggregation;
            });
            item.appendChild(label);
            item.appendChild(sel);
          } else {
            item.appendChild(label);
          }

          const removeBtn = document.createElement('button');
          removeBtn.textContent = '×';
          removeBtn.style.cssText =
            'background:transparent;border:none;color:var(--text-secondary,#94a3b8);cursor:pointer;padding:0 2px;font-size:14px;line-height:1;';
          removeBtn.addEventListener('click', () => {
            const idx = (currentFields as any[]).indexOf(field);
            if (idx !== -1) (currentFields as any[]).splice(idx, 1);
            renderList();
            rebuildAvailable();
          });
          item.appendChild(removeBtn);

          list.appendChild(item);
        }
      };

      renderList();
      box.dataset.renderList = 'true';
      (box as any)._renderList = renderList;

      return box;
    };

    const rowZone = makeZone('Rows', pivot.rowFields, 'rows');
    const colZone = makeZone('Columns', pivot.colFields, 'cols');
    const valZone = makeZone('Values', pivot.valueFields, 'values');
    const filterZone = makeZone('Filters', pivot.filterFields, 'filters');

    grid.appendChild(rowZone);
    grid.appendChild(colZone);
    grid.appendChild(valZone);
    grid.appendChild(filterZone);

    // Available fields list
    const availSection = document.createElement('div');
    availSection.style.cssText = 'margin-top:12px;';
    const availHeading = document.createElement('div');
    availHeading.style.cssText = 'font-size:11px;font-weight:600;color:var(--text-secondary,#94a3b8);margin-bottom:6px;text-transform:uppercase;letter-spacing:.05em;';
    availHeading.textContent = 'Available Fields';
    availSection.appendChild(availHeading);

    const availList = document.createElement('div');
    availList.style.cssText = 'display:flex;flex-wrap:wrap;gap:6px;';
    availSection.appendChild(availList);
    panel.appendChild(availSection);

    const isUsed = (fi: number): boolean => {
      const inRows = pivot.rowFields.some((f) => f.fieldIndex === fi);
      const inCols = pivot.colFields.some((f) => f.fieldIndex === fi);
      const inVals = pivot.valueFields.some((f) => f.fieldIndex === fi);
      const inFilters = pivot.filterFields.some((f) => f.fieldIndex === fi);
      return inRows || inCols || inVals || inFilters;
    };

    const rebuildAvailable = (): void => {
      availList.innerHTML = '';
      for (const field of availableFields) {
        if (isUsed(field.fieldIndex)) continue;
        const chip = document.createElement('div');
        chip.style.cssText =
          'display:inline-flex;align-items:center;gap:6px;background:var(--bg-surface,#0f172a);' +
          'border:1px solid var(--border,#334155);border-radius:4px;padding:3px 8px;font-size:12px;color:var(--text-primary,#f8fafc);';

        const chipLabel = document.createElement('span');
        chipLabel.textContent = field.name;
        chip.appendChild(chipLabel);

        // Add-to buttons
        const addRow = makeAddBtn('R', 'Add to Rows', () => {
          pivot.rowFields.push({ ...field });
          rebuildAll();
        });
        const addCol = makeAddBtn('C', 'Add to Columns', () => {
          pivot.colFields.push({ ...field });
          rebuildAll();
        });
        const addVal = makeAddBtn('V', 'Add to Values', () => {
          pivot.valueFields.push({ fieldIndex: field.fieldIndex, name: field.name, aggregation: 'sum' });
          rebuildAll();
        });
        const addFilter = makeAddBtn('F', 'Add to Filters', () => {
          pivot.filterFields.push({ ...field });
          rebuildAll();
        });
        chip.appendChild(addRow);
        chip.appendChild(addCol);
        chip.appendChild(addVal);
        chip.appendChild(addFilter);

        availList.appendChild(chip);
      }
    };

    const rebuildAll = (): void => {
      for (const zone of [rowZone, colZone, valZone, filterZone]) {
        (zone as any)._renderList?.();
      }
      rebuildAvailable();
    };

    rebuildAvailable();
  }

  // ── Filter panel ─────────────────────────────────────────────────────────

  private buildFilterPanel(
    panel: HTMLElement,
    pivot: PivotTable,
    stores: Map<string, CellStore>,
  ): void {
    if (pivot.filterFields.length === 0) {
      const msg = document.createElement('p');
      msg.style.cssText = 'color:var(--text-secondary,#94a3b8);font-size:13px;';
      msg.textContent = 'No filter fields configured. Add filter fields on the Fields tab.';
      panel.appendChild(msg);
      return;
    }

    const source = pivot.sourceRef ? readSourceData(stores, pivot.sourceRef) : null;
    if (!source) {
      const msg = document.createElement('p');
      msg.style.cssText = 'color:var(--text-secondary,#94a3b8);font-size:13px;';
      msg.textContent = 'Source data not available.';
      panel.appendChild(msg);
      return;
    }

    if (!pivot.activeFilters) pivot.activeFilters = new Map();

    for (const filterField of pivot.filterFields) {
      const uniqueVals = [
        ...new Set(source.rows.map((r) => String(r.values[filterField.fieldIndex] ?? ''))),
      ].sort();

      if (!pivot.activeFilters.has(filterField.fieldIndex)) {
        pivot.activeFilters.set(filterField.fieldIndex, new Set(uniqueVals));
      }

      const allowed = pivot.activeFilters.get(filterField.fieldIndex)!;

      const section = document.createElement('div');
      section.style.cssText = 'margin-bottom:16px;';

      const title = document.createElement('div');
      title.className = 'chart-dialog__section-title';
      title.textContent = filterField.name;
      section.appendChild(title);

      const selectAll = document.createElement('label');
      selectAll.style.cssText = 'display:flex;align-items:center;gap:6px;font-size:12px;color:var(--text-secondary,#94a3b8);margin-bottom:6px;cursor:pointer;';
      const selectAllCb = document.createElement('input');
      selectAllCb.type = 'checkbox';
      selectAllCb.checked = allowed.size === uniqueVals.length;
      selectAll.appendChild(selectAllCb);
      selectAll.appendChild(document.createTextNode('(Select All)'));
      section.appendChild(selectAll);

      const valList = document.createElement('div');
      valList.style.cssText = 'display:flex;flex-direction:column;gap:3px;max-height:150px;overflow-y:auto;';
      section.appendChild(valList);

      const checkboxes: HTMLInputElement[] = [];

      for (const val of uniqueVals) {
        const lbl = document.createElement('label');
        lbl.style.cssText = 'display:flex;align-items:center;gap:6px;font-size:12px;color:var(--text-primary,#f8fafc);cursor:pointer;';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.value = val;
        cb.checked = allowed.has(val);
        cb.addEventListener('change', () => {
          if (cb.checked) allowed.add(val);
          else allowed.delete(val);
          selectAllCb.checked = allowed.size === uniqueVals.length;
          selectAllCb.indeterminate = allowed.size > 0 && allowed.size < uniqueVals.length;
        });
        lbl.appendChild(cb);
        lbl.appendChild(document.createTextNode(val || '(blank)'));
        checkboxes.push(cb);
        valList.appendChild(lbl);
      }

      selectAllCb.indeterminate = allowed.size > 0 && allowed.size < uniqueVals.length;
      selectAllCb.addEventListener('change', () => {
        for (const cb of checkboxes) {
          cb.checked = selectAllCb.checked;
          if (selectAllCb.checked) allowed.add(cb.value);
          else allowed.delete(cb.value);
        }
        selectAllCb.indeterminate = false;
      });

      panel.appendChild(section);
    }
  }
}

// ── Helpers ───────────────────────────────────────────────────────────────────

function makeAddBtn(label: string, title: string, onClick: () => void): HTMLButtonElement {
  const btn = document.createElement('button');
  btn.textContent = label;
  btn.title = title;
  btn.style.cssText =
    'background:var(--accent,#3b82f6);border:none;color:#fff;cursor:pointer;' +
    'padding:1px 5px;font-size:10px;border-radius:3px;font-weight:600;';
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    onClick();
  });
  return btn;
}

function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
