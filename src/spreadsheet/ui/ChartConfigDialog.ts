// ChartConfigDialog.ts — Multi-tab chart configuration dialog.
//
// Tabs:
//   1. Type    — Chart type picker (bar, col, line, pie, area, scatter, doughnut, radar)
//                with sub-type options (grouped, stacked, 100% stacked, smooth lines)
//   2. Data    — Data source configuration: category range, series (name ref + data ref + colour)
//   3. Style   — Visual styling: title, background, border, legend position, data labels
//   4. Axes    — Axis titles, Y min/max, gridline toggles

import type { UserChart, ChartType, LegendPosition } from '../types';
import { ChartRenderer } from '../renderer/ChartRenderer';
import type { ChartData } from '../types';

const CHART_TYPES: Array<{ type: ChartType; label: string; icon: string }> = [
  {
    type: 'col',
    label: 'Column',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <rect x="4" y="14" width="8" height="14" rx="1" fill="#4472C4"/>
      <rect x="16" y="6" width="8" height="22" rx="1" fill="#ED7D31"/>
      <rect x="28" y="18" width="8" height="10" rx="1" fill="#A5A5A5"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'bar',
    label: 'Bar',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <rect x="2" y="4" width="18" height="6" rx="1" fill="#4472C4"/>
      <rect x="2" y="13" width="28" height="6" rx="1" fill="#ED7D31"/>
      <rect x="2" y="22" width="12" height="6" rx="1" fill="#A5A5A5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'line',
    label: 'Line',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <polyline points="4,24 14,14 24,18 34,8" stroke="#4472C4" stroke-width="2" fill="none" stroke-linejoin="round"/>
      <polyline points="4,28 14,20 24,24 34,16" stroke="#ED7D31" stroke-width="2" fill="none" stroke-linejoin="round" stroke-dasharray="3 2"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'pie',
    label: 'Pie',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M20 16 L20 4 A12 12 0 0 1 32 16 Z" fill="#4472C4"/>
      <path d="M20 16 L32 16 A12 12 0 0 1 12.1 26.1 Z" fill="#ED7D31"/>
      <path d="M20 16 L12.1 26.1 A12 12 0 1 1 20 4 Z" fill="#A5A5A5"/>
    </svg>`,
  },
  {
    type: 'area',
    label: 'Area',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M4 28 L14 16 L24 20 L34 10 L34 28 Z" fill="#4472C4" opacity="0.35"/>
      <polyline points="4,28 14,16 24,20 34,10" stroke="#4472C4" stroke-width="2" fill="none" stroke-linejoin="round"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'doughnut',
    label: 'Doughnut',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M20 16 L20 4 A12 12 0 0 1 32 16 Z" fill="#4472C4"/>
      <path d="M20 16 L32 16 A12 12 0 0 1 12.1 26.1 Z" fill="#ED7D31"/>
      <path d="M20 16 L12.1 26.1 A12 12 0 1 1 20 4 Z" fill="#A5A5A5"/>
      <circle cx="20" cy="16" r="6" fill="var(--bg-elevated,#1e293b)"/>
    </svg>`,
  },
  {
    type: 'scatter',
    label: 'Scatter',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <circle cx="10" cy="22" r="2.5" fill="#4472C4"/>
      <circle cx="18" cy="12" r="2.5" fill="#4472C4"/>
      <circle cx="26" cy="18" r="2.5" fill="#4472C4"/>
      <circle cx="33" cy="8" r="2.5" fill="#4472C4"/>
      <circle cx="14" cy="26" r="2.5" fill="#ED7D31"/>
      <circle cx="22" cy="20" r="2.5" fill="#ED7D31"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'radar',
    label: 'Radar',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <polygon points="20,4 34,24 6,24" stroke="#94a3b8" stroke-width="1" fill="none"/>
      <polygon points="20,8 30,22 10,22" stroke="#94a3b8" stroke-width="1" fill="none"/>
      <polygon points="20,4 25,20 12,20 10.7,13 20,4" fill="#4472C4" opacity="0.35" stroke="#4472C4" stroke-width="1.5" stroke-linejoin="round"/>
    </svg>`,
  },
];

const DEFAULT_COLORS = [
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
  '#70AD47', '#264478', '#9B57A0', '#636363', '#EB5757',
];

export class ChartConfigDialog {
  private readonly dialog: HTMLElement;
  private readonly overlay: HTMLElement;
  private chart: UserChart;
  private readonly onSave: (updatedChart: UserChart) => void;
  private readonly onCancel: () => void;
  private activeTab = 0;
  private previewCanvas!: HTMLCanvasElement;
  private previewData: ChartData;
  private readonly resolvePreviewData: (chart: UserChart) => ChartData;

  constructor(
    chart: UserChart,
    resolvePreviewData: (chart: UserChart) => ChartData,
    onSave: (updatedChart: UserChart) => void,
    onCancel: () => void,
  ) {
    this.chart = { ...chart, series: chart.series.map((s) => ({ ...s })), axes: { ...chart.axes } };
    this.onSave = onSave;
    this.onCancel = onCancel;
    this.resolvePreviewData = resolvePreviewData;
    this.previewData = resolvePreviewData(this.chart);

    this.overlay = this.buildOverlay();
    this.dialog = this.buildDialog();
    this.overlay.appendChild(this.dialog);
    document.body.appendChild(this.overlay);
    this.switchTab(0);
  }

  private buildOverlay(): HTMLElement {
    const el = document.createElement('div');
    el.className = 'chart-dialog-overlay';
    el.addEventListener('click', (e) => {
      if (e.target === el) this.cancel();
    });
    return el;
  }

  private buildDialog(): HTMLElement {
    const dialog = document.createElement('div');
    dialog.className = 'chart-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');

    // Header
    const header = document.createElement('div');
    header.className = 'chart-dialog__header';
    header.innerHTML = `<h2 class="chart-dialog__title">Format Chart</h2>`;
    const closeBtn = document.createElement('button');
    closeBtn.className = 'chart-dialog__close';
    closeBtn.innerHTML = '&times;';
    closeBtn.setAttribute('aria-label', 'Close');
    closeBtn.addEventListener('click', () => this.cancel());
    header.appendChild(closeBtn);
    dialog.appendChild(header);

    // Body
    const body = document.createElement('div');
    body.className = 'chart-dialog__body';

    // Tabs
    const tabBar = this.buildTabBar();
    body.appendChild(tabBar);

    // Tab panels
    const panels = document.createElement('div');
    panels.className = 'chart-dialog__panels';

    const tabType = this.buildTypeTab();
    const tabData = this.buildDataTab();
    const tabStyle = this.buildStyleTab();
    const tabAxes = this.buildAxesTab();

    panels.appendChild(tabType);
    panels.appendChild(tabData);
    panels.appendChild(tabStyle);
    panels.appendChild(tabAxes);
    body.appendChild(panels);

    // Preview
    const preview = this.buildPreviewSection();
    body.appendChild(preview);

    dialog.appendChild(body);

    // Footer
    const footer = document.createElement('div');
    footer.className = 'chart-dialog__footer';

    const cancelBtn = document.createElement('button');
    cancelBtn.className = 'btn btn-secondary';
    cancelBtn.textContent = 'Cancel';
    cancelBtn.addEventListener('click', () => this.cancel());

    const saveBtn = document.createElement('button');
    saveBtn.className = 'btn btn-primary';
    saveBtn.textContent = 'Apply';
    saveBtn.addEventListener('click', () => this.save());

    footer.appendChild(cancelBtn);
    footer.appendChild(saveBtn);
    dialog.appendChild(footer);

    return dialog;
  }

  private buildTabBar(): HTMLElement {
    const tabs = ['Type', 'Data', 'Style', 'Axes'];
    const bar = document.createElement('div');
    bar.className = 'chart-dialog__tabs';
    tabs.forEach((label, idx) => {
      const btn = document.createElement('button');
      btn.className = 'chart-dialog__tab';
      btn.textContent = label;
      btn.dataset.tabIdx = String(idx);
      btn.addEventListener('click', () => this.switchTab(idx));
      bar.appendChild(btn);
    });
    return bar;
  }

  private switchTab(idx: number): void {
    this.activeTab = idx;
    const bar = this.dialog.querySelector('.chart-dialog__tabs');
    if (bar) {
      bar.querySelectorAll('.chart-dialog__tab').forEach((b, i) => {
        b.classList.toggle('chart-dialog__tab--active', i === idx);
      });
    }
    this.dialog.querySelectorAll('.chart-dialog__panel').forEach((p, i) => {
      (p as HTMLElement).style.display = i === idx ? 'block' : 'none';
    });
  }

  // ── Preview ─────────────────────────────────────────────────────────────────

  private buildPreviewSection(): HTMLElement {
    const section = document.createElement('div');
    section.className = 'chart-dialog__preview';

    const label = document.createElement('div');
    label.className = 'chart-dialog__preview-label';
    label.textContent = 'Preview';
    section.appendChild(label);

    const dpr = window.devicePixelRatio || 1;
    this.previewCanvas = document.createElement('canvas');
    this.previewCanvas.width = 340 * dpr;
    this.previewCanvas.height = 180 * dpr;
    this.previewCanvas.style.width = '340px';
    this.previewCanvas.style.height = '180px';
    this.previewCanvas.className = 'chart-dialog__preview-canvas';

    section.appendChild(this.previewCanvas);
    this.refreshPreview();
    return section;
  }

  private refreshPreview(): void {
    this.previewData = this.resolvePreviewData(this.chart);
    const dpr = window.devicePixelRatio || 1;
    const ctx = this.previewCanvas?.getContext('2d');
    if (!ctx) return;
    ctx.resetTransform();
    ctx.clearRect(0, 0, this.previewCanvas.width, this.previewCanvas.height);
    ctx.scale(dpr, dpr);
    ChartRenderer.drawChart(ctx, this.previewData, 340, 180);
  }

  // ── Type Tab ────────────────────────────────────────────────────────────────

  private buildTypeTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-dialog__panel';

    // Chart type grid
    const grid = document.createElement('div');
    grid.className = 'chart-type-grid';

    for (const def of CHART_TYPES) {
      const tile = document.createElement('button');
      tile.className = 'chart-type-tile';
      tile.classList.toggle('chart-type-tile--active', this.chart.type === def.type);
      tile.title = def.label;
      tile.innerHTML = `${def.icon}<span>${def.label}</span>`;
      tile.addEventListener('click', () => {
        this.chart.type = def.type;
        panel.querySelectorAll('.chart-type-tile').forEach((t) => t.classList.remove('chart-type-tile--active'));
        tile.classList.add('chart-type-tile--active');
        this.refreshPreview();
      });
      grid.appendChild(tile);
    }
    panel.appendChild(grid);

    // Sub-type section
    panel.appendChild(this.buildSectionTitle('Sub-type'));

    const subGroup = document.createElement('div');
    subGroup.className = 'chart-dialog__form-group';

    subGroup.appendChild(this.buildCheckbox('Stacked', this.chart.stacked, (v) => { this.chart.stacked = v; this.refreshPreview(); }));
    subGroup.appendChild(this.buildCheckbox('100% Stacked', this.chart.stacked100, (v) => { this.chart.stacked100 = v; this.refreshPreview(); }));
    subGroup.appendChild(this.buildCheckbox('Show data labels', this.chart.showDataLabels, (v) => { this.chart.showDataLabels = v; this.refreshPreview(); }));
    subGroup.appendChild(this.buildCheckbox('Smooth lines (line/area)', this.chart.smoothLines, (v) => { this.chart.smoothLines = v; this.refreshPreview(); }));

    panel.appendChild(subGroup);
    return panel;
  }

  // ── Data Tab ────────────────────────────────────────────────────────────────

  private buildDataTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-dialog__panel';

    panel.appendChild(this.buildSectionTitle('Categories'));
    panel.appendChild(this.buildTextInput(
      'Category labels range (e.g. Sheet1!A2:A10)',
      this.chart.categoryRef,
      (v) => { this.chart.categoryRef = v; this.refreshPreview(); },
    ));

    panel.appendChild(this.buildSectionTitle('Series'));

    const seriesList = document.createElement('div');
    seriesList.className = 'chart-series-list';
    panel.appendChild(seriesList);

    const renderSeriesList = (): void => {
      seriesList.innerHTML = '';
      this.chart.series.forEach((s, idx) => {
        const card = document.createElement('div');
        card.className = 'chart-series-card';

        const header = document.createElement('div');
        header.className = 'chart-series-card__header';
        header.innerHTML = `<strong>Series ${idx + 1}</strong>`;

        const removeBtn = document.createElement('button');
        removeBtn.className = 'btn-ghost chart-series-card__remove';
        removeBtn.textContent = '×';
        removeBtn.title = 'Remove series';
        removeBtn.addEventListener('click', () => {
          this.chart.series.splice(idx, 1);
          renderSeriesList();
          this.refreshPreview();
        });
        header.appendChild(removeBtn);
        card.appendChild(header);

        card.appendChild(this.buildLabelledInput('Name', s.name, (v) => { s.name = v; this.refreshPreview(); }));
        card.appendChild(this.buildLabelledInput('Name cell ref (optional)', s.nameRef ?? '', (v) => { s.nameRef = v || undefined; }));
        card.appendChild(this.buildLabelledInput('Data range (e.g. Sheet1!B2:B10)', s.dataRef, (v) => { s.dataRef = v; this.refreshPreview(); }));

        const colorRow = document.createElement('div');
        colorRow.className = 'chart-series-card__color-row';
        colorRow.innerHTML = `<label>Color</label>`;
        const colorInput = document.createElement('input');
        colorInput.type = 'color';
        colorInput.value = s.color ?? this.chart.colors[idx % this.chart.colors.length] ?? '#4472C4';
        colorInput.addEventListener('input', () => { s.color = colorInput.value; this.refreshPreview(); });
        colorRow.appendChild(colorInput);
        card.appendChild(colorRow);

        seriesList.appendChild(card);
      });
    };

    renderSeriesList();

    const addBtn = document.createElement('button');
    addBtn.className = 'btn btn-secondary chart-series-add';
    addBtn.textContent = '+ Add Series';
    addBtn.addEventListener('click', () => {
      this.chart.series.push({ name: `Series ${this.chart.series.length + 1}`, dataRef: '' });
      renderSeriesList();
    });
    panel.appendChild(addBtn);

    return panel;
  }

  // ── Style Tab ───────────────────────────────────────────────────────────────

  private buildStyleTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-dialog__panel';

    panel.appendChild(this.buildSectionTitle('Chart Title'));
    panel.appendChild(this.buildTextInput('Title', this.chart.title, (v) => { this.chart.title = v; this.refreshPreview(); }));

    panel.appendChild(this.buildSectionTitle('Colors'));
    const colorPalette = document.createElement('div');
    colorPalette.className = 'chart-color-palette';

    this.chart.colors.slice(0, 10).forEach((col, idx) => {
      const inp = document.createElement('input');
      inp.type = 'color';
      inp.value = col;
      inp.title = `Color ${idx + 1}`;
      inp.addEventListener('input', () => {
        this.chart.colors[idx] = inp.value;
        this.refreshPreview();
      });
      colorPalette.appendChild(inp);
    });
    panel.appendChild(colorPalette);

    panel.appendChild(this.buildSectionTitle('Background'));
    const bgRow = document.createElement('div');
    bgRow.className = 'chart-dialog__row';
    bgRow.appendChild(this.buildColorRow('Background color', this.chart.backgroundColor, (v) => { this.chart.backgroundColor = v; }));
    bgRow.appendChild(this.buildColorRow('Border color', this.chart.borderColor, (v) => { this.chart.borderColor = v; }));
    panel.appendChild(bgRow);

    panel.appendChild(this.buildSectionTitle('Legend'));
    panel.appendChild(this.buildCheckbox('Show legend', this.chart.showLegend, (v) => { this.chart.showLegend = v; this.refreshPreview(); }));

    const legendPositionRow = document.createElement('div');
    legendPositionRow.className = 'chart-dialog__form-group';
    const posLabel = document.createElement('label');
    posLabel.textContent = 'Legend position';
    const posSelect = document.createElement('select');
    posSelect.className = 'chart-dialog__select';
    const positions: LegendPosition[] = ['top', 'bottom', 'left', 'right', 'none'];
    positions.forEach((pos) => {
      const opt = document.createElement('option');
      opt.value = pos;
      opt.textContent = pos.charAt(0).toUpperCase() + pos.slice(1);
      opt.selected = this.chart.legendPosition === pos;
      posSelect.appendChild(opt);
    });
    posSelect.addEventListener('change', () => { this.chart.legendPosition = posSelect.value as LegendPosition; this.refreshPreview(); });
    legendPositionRow.appendChild(posLabel);
    legendPositionRow.appendChild(posSelect);
    panel.appendChild(legendPositionRow);

    return panel;
  }

  // ── Axes Tab ────────────────────────────────────────────────────────────────

  private buildAxesTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.className = 'chart-dialog__panel';
    const ax = this.chart.axes;

    panel.appendChild(this.buildSectionTitle('Horizontal Axis (Category)'));
    panel.appendChild(this.buildLabelledInput('X-axis title', ax.xTitle, (v) => { ax.xTitle = v; this.refreshPreview(); }));
    panel.appendChild(this.buildCheckbox('Show X gridlines', ax.showXGridlines, (v) => { ax.showXGridlines = v; this.refreshPreview(); }));

    panel.appendChild(this.buildSectionTitle('Vertical Axis (Value)'));
    panel.appendChild(this.buildLabelledInput('Y-axis title', ax.yTitle, (v) => { ax.yTitle = v; this.refreshPreview(); }));
    panel.appendChild(this.buildCheckbox('Show Y gridlines', ax.showYGridlines, (v) => { ax.showYGridlines = v; this.refreshPreview(); }));

    const minMaxRow = document.createElement('div');
    minMaxRow.className = 'chart-dialog__row';
    minMaxRow.appendChild(this.buildLabelledInput('Min value (auto)', ax.yMin !== undefined ? String(ax.yMin) : '', (v) => {
      ax.yMin = v !== '' ? parseFloat(v) : undefined;
    }, 'number'));
    minMaxRow.appendChild(this.buildLabelledInput('Max value (auto)', ax.yMax !== undefined ? String(ax.yMax) : '', (v) => {
      ax.yMax = v !== '' ? parseFloat(v) : undefined;
    }, 'number'));
    panel.appendChild(minMaxRow);

    return panel;
  }

  // ── Helpers ─────────────────────────────────────────────────────────────────

  private buildSectionTitle(text: string): HTMLElement {
    const h = document.createElement('h3');
    h.className = 'chart-dialog__section-title';
    h.textContent = text;
    return h;
  }

  private buildCheckbox(label: string, checked: boolean, onChange: (v: boolean) => void): HTMLElement {
    const row = document.createElement('label');
    row.className = 'chart-dialog__checkbox-row';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = checked;
    cb.addEventListener('change', () => onChange(cb.checked));
    row.appendChild(cb);
    row.append(label);
    return row;
  }

  private buildTextInput(placeholder: string, value: string, onChange: (v: string) => void): HTMLElement {
    const inp = document.createElement('input');
    inp.type = 'text';
    inp.className = 'chart-dialog__input';
    inp.placeholder = placeholder;
    inp.value = value;
    inp.addEventListener('input', () => onChange(inp.value));
    return inp;
  }

  private buildLabelledInput(label: string, value: string, onChange: (v: string) => void, type = 'text'): HTMLElement {
    const group = document.createElement('div');
    group.className = 'chart-dialog__form-group';
    const lbl = document.createElement('label');
    lbl.className = 'chart-dialog__label';
    lbl.textContent = label;
    const inp = document.createElement('input');
    inp.type = type;
    inp.className = 'chart-dialog__input';
    inp.value = value;
    inp.addEventListener('input', () => onChange(inp.value));
    group.appendChild(lbl);
    group.appendChild(inp);
    return group;
  }

  private buildColorRow(label: string, value: string, onChange: (v: string) => void): HTMLElement {
    const group = document.createElement('div');
    group.className = 'chart-dialog__form-group';
    const lbl = document.createElement('label');
    lbl.className = 'chart-dialog__label';
    lbl.textContent = label;
    const inp = document.createElement('input');
    inp.type = 'color';
    inp.value = value;
    inp.style.height = '32px';
    inp.addEventListener('input', () => onChange(inp.value));
    group.appendChild(lbl);
    group.appendChild(inp);
    return group;
  }

  // ── Actions ─────────────────────────────────────────────────────────────────

  private save(): void {
    this.onSave({ ...this.chart });
    this.destroy();
  }

  private cancel(): void {
    this.onCancel();
    this.destroy();
  }

  private destroy(): void {
    this.overlay.remove();
  }
}
