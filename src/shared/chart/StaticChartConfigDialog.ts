/**
 * StaticChartConfigDialog — 4-tab modal for configuring user-created static charts.
 *
 * Tabs:
 *  1. Type  — pick chart type (col, bar, line, area, pie, doughnut)
 *  2. Data  — inline editable grid: categories (rows) + series (columns)
 *  3. Style — title, legend, colors, background
 *  4. Axes  — axis titles, Y min/max, gridlines
 */

import type { StaticUserChart, StaticChartType, StaticLegendPosition, StaticChartSeries } from './types';
import { drawStaticChart } from './ChartCanvasRenderer';

// ─── Chart type tiles ─────────────────────────────────────────────────────────

const CHART_TILES: Array<{ type: StaticChartType; label: string; icon: string }> = [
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
    type: 'pie',
    label: 'Pie',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <circle cx="20" cy="16" r="12" fill="#A5A5A5"/>
      <path d="M20 16 L20 4 A12 12 0 0 1 31.4 20.2 Z" fill="#4472C4"/>
      <path d="M20 16 L31.4 20.2 A12 12 0 0 1 11.2 24.3 Z" fill="#ED7D31"/>
      <circle cx="20" cy="16" r="12" stroke="rgba(15,23,42,0.18)" stroke-width="1" fill="none"/>
    </svg>`,
  },
  {
    type: 'doughnut',
    label: 'Doughnut',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <circle cx="20" cy="16" r="9" fill="none" stroke="#A5A5A5" stroke-width="6"/>
      <circle cx="20" cy="16" r="9" fill="none" stroke="#4472C4" stroke-width="6" stroke-dasharray="24 60" transform="rotate(-90 20 16)"/>
      <circle cx="20" cy="16" r="9" fill="none" stroke="#ED7D31" stroke-width="6" stroke-dasharray="16 68" stroke-dashoffset="-24" transform="rotate(-90 20 16)"/>
      <circle cx="20" cy="16" r="5" fill="var(--bg-elevated,#ffffff)"/>
    </svg>`,
  },
  {
    type: 'scatter' as StaticChartType,
    label: 'Scatter',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <circle cx="10" cy="22" r="2.5" fill="#4472C4"/>
      <circle cx="18" cy="12" r="2.5" fill="#4472C4"/>
      <circle cx="26" cy="18" r="2.5" fill="#ED7D31"/>
      <circle cx="34" cy="8" r="2.5" fill="#ED7D31"/>
      <circle cx="14" cy="26" r="2.5" fill="#4472C4"/>
      <circle cx="30" cy="24" r="2.5" fill="#ED7D31"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'bubble' as StaticChartType,
    label: 'Bubble',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <circle cx="12" cy="22" r="5" fill="#4472C4" opacity="0.6"/>
      <circle cx="26" cy="14" r="8" fill="#ED7D31" opacity="0.6"/>
      <circle cx="34" cy="24" r="3" fill="#A5A5A5" opacity="0.6"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
  {
    type: 'stock' as StaticChartType,
    label: 'Stock',
    icon: `<svg viewBox="0 0 40 32" width="40" height="32" fill="none" xmlns="http://www.w3.org/2000/svg">
      <line x1="8" y1="6" x2="8" y2="26" stroke="#94a3b8" stroke-width="1"/>
      <rect x="5" y="10" width="6" height="8" fill="#22c55e"/>
      <line x1="20" y1="8" x2="20" y2="24" stroke="#94a3b8" stroke-width="1"/>
      <rect x="17" y="14" width="6" height="6" fill="#ef4444"/>
      <line x1="32" y1="4" x2="32" y2="22" stroke="#94a3b8" stroke-width="1"/>
      <rect x="29" y="8" width="6" height="10" fill="#22c55e"/>
      <line x1="2" y1="30" x2="38" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
      <line x1="2" y1="2" x2="2" y2="30" stroke="#94a3b8" stroke-width="1.5"/>
    </svg>`,
  },
];

const DEFAULT_COLORS = [
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5',
  '#70AD47', '#264478', '#9B57A0', '#636363', '#EB5757',
];

// ─── Dialog class ─────────────────────────────────────────────────────────────

export class StaticChartConfigDialog {
  private readonly overlay: HTMLElement;
  private readonly dialog: HTMLElement;
  private chart: StaticUserChart;
  private readonly onSave: (chart: StaticUserChart) => void;
  private readonly onCancel: () => void;
  private activeTab = 0;
  private previewCanvas!: HTMLCanvasElement;
  private tabContentEl!: HTMLElement;
  private tabBarEl!: HTMLElement;

  constructor(
    chart: StaticUserChart,
    onSave: (chart: StaticUserChart) => void,
    onCancel: () => void,
  ) {
    this.chart = this.cloneChart(chart);
    this.onSave = onSave;
    this.onCancel = onCancel;

    this.overlay = this.buildOverlay();
    this.dialog = this.buildDialog();
    this.overlay.appendChild(this.dialog);
    document.body.appendChild(this.overlay);
    this.switchTab(0);
    // Ensure canvas is visible before first draw
    requestAnimationFrame(() => this.refreshPreview());
  }

  destroy(): void {
    this.overlay.remove();
  }

  // ─── Private helpers ────────────────────────────────────────────────────────

  private cloneChart(c: StaticUserChart): StaticUserChart {
    return {
      ...c,
      categories: [...c.categories],
      series: c.series.map(s => ({ ...s, data: [...s.data], xyData: s.xyData ? s.xyData.map(p => ({ ...p })) : undefined })),
      colors: [...c.colors],
      axes: { ...c.axes },
      stockData: c.stockData ? c.stockData.map(p => ({ ...p })) : undefined,
    };
  }

  private refreshPreview(): void {
    if (!this.previewCanvas) return;
    const w = this.previewCanvas.offsetWidth || 320;
    const h = this.previewCanvas.offsetHeight || 200;
    const dpr = window.devicePixelRatio || 1;
    if (this.previewCanvas.width !== w * dpr || this.previewCanvas.height !== h * dpr) {
      this.previewCanvas.width = w * dpr;
      this.previewCanvas.height = h * dpr;
      this.previewCanvas.style.width = `${w}px`;
      this.previewCanvas.style.height = `${h}px`;
    }
    const ctx = this.previewCanvas.getContext('2d');
    if (ctx) {
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      drawStaticChart(ctx, this.chart, w, h);
    }
  }

  private buildOverlay(): HTMLElement {
    const el = document.createElement('div');
    el.className = 'chart-dialog-overlay';
    el.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:10000;display:flex;align-items:center;justify-content:center;';
    // Use mousedown instead of click so drag-selecting text in fields does not close the dialog.
    el.addEventListener('mousedown', (e) => { if (e.target === el) this.cancel(); });
    return el;
  }

  private buildDialog(): HTMLElement {
    const dialog = document.createElement('div');
    dialog.className = 'chart-dialog static-chart-config-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.style.cssText = 'background:var(--bg-elevated,#1e293b);border-radius:10px;box-shadow:0 8px 40px rgba(0,0,0,.5);width:760px;max-width:96vw;max-height:90vh;display:flex;flex-direction:column;overflow:hidden;';

    // Header
    const header = document.createElement('div');
    header.style.cssText = 'padding:16px 20px 0;display:flex;align-items:center;justify-content:space-between;';
    header.innerHTML = `<h3 style="margin:0;font-size:15px;font-weight:600;color:var(--text-primary,#f1f5f9);">Configure Chart</h3>`;
    const closeBtn = document.createElement('button');
    closeBtn.textContent = '✕';
    closeBtn.style.cssText = 'background:none;border:none;color:var(--text-secondary,#94a3b8);font-size:18px;cursor:pointer;padding:2px 6px;';
    closeBtn.addEventListener('click', () => this.cancel());
    header.appendChild(closeBtn);
    dialog.appendChild(header);

    // Tabs
    const tabBar = this.buildTabBar();
    dialog.appendChild(tabBar);

    // Body
    const body = document.createElement('div');
    body.className = 'chart-dialog-body';
    body.style.cssText = 'display:flex;flex:1;overflow:hidden;min-height:0;';

    // Left panel: tabs content
    const tabContent = document.createElement('div');
    tabContent.className = 'chart-dialog-tab-content';
    tabContent.style.cssText = 'flex:1;overflow-y:auto;padding:16px 20px;min-width:0;';

    // Right panel: preview
    const previewPanel = document.createElement('div');
    previewPanel.style.cssText = 'width:340px;flex-shrink:0;padding:16px;border-left:1px solid var(--border,#334155);display:flex;flex-direction:column;';
    const previewLabel = document.createElement('div');
    previewLabel.style.cssText = 'font-size:11px;color:var(--text-secondary,#94a3b8);margin-bottom:8px;';
    previewLabel.textContent = 'Preview';
    this.previewCanvas = document.createElement('canvas');
    this.previewCanvas.style.cssText = 'flex:1;min-height:0;width:100%;border-radius:6px;background:#fff;';
    previewPanel.appendChild(previewLabel);
    previewPanel.appendChild(this.previewCanvas);

    body.appendChild(tabContent);
    body.appendChild(previewPanel);
    dialog.appendChild(body);

    // Footer
    const footer = document.createElement('div');
    footer.style.cssText = 'padding:12px 20px;border-top:1px solid var(--border,#334155);display:flex;justify-content:flex-end;gap:8px;';
    const cancelBtn = document.createElement('button');
    cancelBtn.className = 'btn btn-secondary';
    cancelBtn.textContent = 'Cancel';
    cancelBtn.style.cssText = 'padding:7px 16px;border-radius:6px;border:1px solid var(--border,#334155);background:transparent;color:var(--text-primary,#f1f5f9);cursor:pointer;font-size:13px;';
    cancelBtn.addEventListener('click', () => this.cancel());
    const saveBtn = document.createElement('button');
    saveBtn.className = 'btn btn-primary';
    saveBtn.textContent = 'Apply';
    saveBtn.style.cssText = 'padding:7px 16px;border-radius:6px;border:none;background:#3b82f6;color:#fff;cursor:pointer;font-size:13px;';
    saveBtn.addEventListener('click', () => this.save());
    footer.appendChild(cancelBtn);
    footer.appendChild(saveBtn);
    dialog.appendChild(footer);

    // Store refs for switchTab
    this.tabContentEl = tabContent;
    this.tabBarEl = tabBar;

    return dialog;
  }

  private buildTabBar(): HTMLElement {
    const bar = document.createElement('div');
    bar.className = 'chart-dialog-tabs';
    bar.style.cssText = 'display:flex;gap:2px;padding:8px 20px 0;border-bottom:1px solid var(--border,#334155);';
    ['Type', 'Data', 'Style', 'Axes'].forEach((label, i) => {
      const tab = document.createElement('button');
      tab.className = 'chart-tab-btn';
      tab.dataset.tabIdx = String(i);
      tab.textContent = label;
      tab.style.cssText = 'background:none;border:none;cursor:pointer;padding:6px 14px;font-size:13px;color:var(--text-secondary,#94a3b8);border-bottom:2px solid transparent;margin-bottom:-1px;';
      tab.addEventListener('click', () => this.switchTab(i));
      bar.appendChild(tab);
    });
    return bar;
  }

  private switchTab(idx: number): void {
    this.activeTab = idx;
    const tabContent = this.tabContentEl;
    const tabBar = this.tabBarEl;

    // Update tab styles
    tabBar.querySelectorAll('.chart-tab-btn').forEach((btn, i) => {
      const active = i === idx;
      (btn as HTMLElement).style.color = active ? 'var(--text-primary,#f1f5f9)' : 'var(--text-secondary,#94a3b8)';
      (btn as HTMLElement).style.borderBottomColor = active ? '#3b82f6' : 'transparent';
    });

    tabContent.innerHTML = '';
    switch (idx) {
      case 0: tabContent.appendChild(this.buildTypeTab()); break;
      case 1: tabContent.appendChild(this.buildDataTab()); break;
      case 2: tabContent.appendChild(this.buildStyleTab()); break;
      case 3: tabContent.appendChild(this.buildAxesTab()); break;
    }
    this.refreshPreview();
  }

  // ─── Tab: Type ───────────────────────────────────────────────────────────────

  private buildTypeTab(): HTMLElement {
    const panel = document.createElement('div');

    const grid = document.createElement('div');
    grid.style.cssText = 'display:grid;grid-template-columns:repeat(3,1fr);gap:10px;';

    CHART_TILES.forEach(tile => {
      const btn = document.createElement('button');
      const isSelected = this.chart.type === tile.type;
      btn.style.cssText = `display:flex;flex-direction:column;align-items:center;gap:6px;padding:12px;border-radius:8px;border:2px solid ${isSelected ? '#3b82f6' : 'var(--border,#334155)'};background:${isSelected ? 'rgba(59,130,246,.1)' : 'transparent'};cursor:pointer;color:var(--text-primary,#f1f5f9);`;
      btn.innerHTML = `${tile.icon}<span style="font-size:11px;">${tile.label}</span>`;
      btn.addEventListener('click', () => {
        this.chart.type = tile.type;
        this.switchTab(0);
      });
      grid.appendChild(btn);
    });

    panel.appendChild(grid);
    return panel;
  }

  // ─── Tab: Data ───────────────────────────────────────────────────────────────

  private buildDataTab(): HTMLElement {
    const type = this.chart.type;
    if (type === 'scatter' || type === 'bubble') return this.buildXYDataTab();
    if (type === 'stock') return this.buildStockDataTab();
    return this.buildStandardDataTab();
  }

  private buildStandardDataTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.style.cssText = 'display:flex;flex-direction:column;gap:12px;';

    const toolbar = document.createElement('div');
    toolbar.style.cssText = 'display:flex;gap:8px;flex-wrap:wrap;';

    const addCatBtn = this.makeSmallButton('+ Row', () => {
      this.chart.categories.push(`Category ${this.chart.categories.length + 1}`);
      this.chart.series.forEach(s => s.data.push(0));
      this.switchTab(1);
    });
    const removeCatBtn = this.makeSmallButton('− Row', () => {
      if (this.chart.categories.length <= 1) return;
      this.chart.categories.pop();
      this.chart.series.forEach(s => s.data.pop());
      this.switchTab(1);
    });
    const addSeriesBtn = this.makeSmallButton('+ Series', () => {
      const idx = this.chart.series.length;
      const palette = this.chart.colors.length > 0 ? this.chart.colors : DEFAULT_COLORS;
      this.chart.series.push({
        name: `Series ${idx + 1}`,
        data: this.chart.categories.map(() => 0),
        color: palette[idx % palette.length],
      } as StaticChartSeries);
      this.switchTab(1);
    });
    const removeSeriesBtn = this.makeSmallButton('− Series', () => {
      if (this.chart.series.length <= 1) return;
      this.chart.series.pop();
      this.switchTab(1);
    });
    toolbar.appendChild(addCatBtn);
    toolbar.appendChild(removeCatBtn);
    toolbar.appendChild(addSeriesBtn);
    toolbar.appendChild(removeSeriesBtn);
    panel.appendChild(toolbar);

    const tableWrapper = document.createElement('div');
    tableWrapper.style.cssText = 'overflow-x:auto;';
    const table = document.createElement('table');
    table.style.cssText = 'border-collapse:collapse;width:100%;font-size:12px;min-width:300px;';

    const headerRow = document.createElement('tr');
    headerRow.appendChild(this.makeHeaderCell('Category'));
    this.chart.series.forEach((s, si) => {
      const th = document.createElement('th');
      th.style.cssText = 'border:1px solid var(--border,#334155);padding:4px;background:var(--bg-elevated,#ffffff);';
      const nameInput = document.createElement('input');
      nameInput.type = 'text';
      nameInput.value = s.name;
      nameInput.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:80px;font-size:12px;outline:none;';
      nameInput.addEventListener('input', () => {
        this.chart.series[si].name = nameInput.value;
        this.refreshPreview();
      });
      th.appendChild(nameInput);
      headerRow.appendChild(th);
    });
    table.appendChild(headerRow);

    this.chart.categories.forEach((cat, ri) => {
      const row = document.createElement('tr');
      const catCell = document.createElement('td');
      catCell.style.cssText = 'border:1px solid var(--border,#334155);padding:2px;background:var(--bg-elevated,#ffffff);';
      const catInput = document.createElement('input');
      catInput.type = 'text';
      catInput.value = cat;
      catInput.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:80px;font-size:12px;outline:none;';
      catInput.addEventListener('input', () => {
        this.chart.categories[ri] = catInput.value;
        this.refreshPreview();
      });
      catCell.appendChild(catInput);
      row.appendChild(catCell);

      this.chart.series.forEach((s, si) => {
        const td = document.createElement('td');
        td.style.cssText = 'border:1px solid var(--border,#334155);padding:2px;';
        const valInput = document.createElement('input');
        valInput.type = 'number';
        valInput.value = String(s.data[ri] ?? 0);
        valInput.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:70px;font-size:12px;outline:none;text-align:right;';
        valInput.addEventListener('input', () => {
          const num = parseFloat(valInput.value);
          this.chart.series[si].data[ri] = Number.isNaN(num) ? 0 : num;
          this.refreshPreview();
        });
        td.appendChild(valInput);
        row.appendChild(td);
      });
      table.appendChild(row);
    });

    tableWrapper.appendChild(table);
    panel.appendChild(tableWrapper);
    return panel;
  }

  private buildXYDataTab(): HTMLElement {
    const isBubble = this.chart.type === 'bubble';
    const panel = document.createElement('div');
    panel.style.cssText = 'display:flex;flex-direction:column;gap:16px;';

    this.chart.series.forEach((s, si) => {
      if (!s.xyData) s.xyData = [];
      const section = document.createElement('div');
      const header = document.createElement('div');
      header.style.cssText = 'display:flex;align-items:center;gap:8px;margin-bottom:6px;';
      const nameInput = document.createElement('input');
      nameInput.type = 'text';
      nameInput.value = s.name;
      nameInput.style.cssText = 'font-size:12px;font-weight:600;color:var(--text-primary,#f1f5f9);background:transparent;border:none;border-bottom:1px solid var(--border,#334155);outline:none;';
      nameInput.addEventListener('input', () => { this.chart.series[si].name = nameInput.value; this.refreshPreview(); });
      header.appendChild(nameInput);
      const addPtBtn = this.makeSmallButton('+ Point', () => {
        this.chart.series[si].xyData = [...(this.chart.series[si].xyData ?? []), { x: 0, y: 0, r: 5 }];
        this.switchTab(1);
      });
      const removePtBtn = this.makeSmallButton('− Point', () => {
        const pts = this.chart.series[si].xyData ?? [];
        if (pts.length > 1) { this.chart.series[si].xyData = pts.slice(0, -1); this.switchTab(1); }
      });
      header.appendChild(addPtBtn);
      header.appendChild(removePtBtn);
      section.appendChild(header);

      const tableWrapper = document.createElement('div');
      tableWrapper.style.cssText = 'overflow-x:auto;';
      const table = document.createElement('table');
      table.style.cssText = 'border-collapse:collapse;font-size:12px;';
      const headRow = document.createElement('tr');
      headRow.appendChild(this.makeHeaderCell('#'));
      headRow.appendChild(this.makeHeaderCell('X'));
      headRow.appendChild(this.makeHeaderCell('Y'));
      if (isBubble) headRow.appendChild(this.makeHeaderCell('Size'));
      table.appendChild(headRow);

      (s.xyData ?? []).forEach((pt, pi) => {
        const row = document.createElement('tr');
        const makePtInput = (key: 'x' | 'y' | 'r', val: number) => {
          const td = document.createElement('td');
          td.style.cssText = 'border:1px solid var(--border,#334155);padding:2px;';
          const inp = document.createElement('input');
          inp.type = 'number';
          inp.value = String(val);
          inp.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:60px;font-size:12px;outline:none;text-align:right;';
          inp.addEventListener('input', () => {
            const n = parseFloat(inp.value);
            const pts = this.chart.series[si].xyData!;
            pts[pi] = { ...pts[pi], [key]: Number.isNaN(n) ? 0 : n };
            this.refreshPreview();
          });
          td.appendChild(inp);
          return td;
        };
        const labelCell = document.createElement('td');
        labelCell.style.cssText = 'border:1px solid var(--border,#334155);padding:2px 6px;color:var(--text-secondary,#94a3b8);font-size:11px;';
        labelCell.textContent = `${pi + 1}`;
        row.appendChild(labelCell);
        row.appendChild(makePtInput('x', pt.x));
        row.appendChild(makePtInput('y', pt.y));
        if (isBubble) row.appendChild(makePtInput('r', pt.r ?? 5));
        table.appendChild(row);
      });
      tableWrapper.appendChild(table);
      section.appendChild(tableWrapper);
      panel.appendChild(section);
    });

    return panel;
  }

  private buildStockDataTab(): HTMLElement {
    if (!this.chart.stockData) this.chart.stockData = [];
    const panel = document.createElement('div');
    panel.style.cssText = 'display:flex;flex-direction:column;gap:12px;';

    const toolbar = document.createElement('div');
    toolbar.style.cssText = 'display:flex;gap:8px;';
    const addBtn = this.makeSmallButton('+ Row', () => {
      this.chart.categories.push(`Day ${this.chart.categories.length + 1}`);
      this.chart.stockData!.push({ open: 100, high: 110, low: 90, close: 105 });
      this.switchTab(1);
    });
    const removeBtn = this.makeSmallButton('− Row', () => {
      if ((this.chart.stockData?.length ?? 0) <= 1) return;
      this.chart.categories.pop();
      this.chart.stockData!.pop();
      this.switchTab(1);
    });
    toolbar.appendChild(addBtn);
    toolbar.appendChild(removeBtn);
    panel.appendChild(toolbar);

    const tableWrapper = document.createElement('div');
    tableWrapper.style.cssText = 'overflow-x:auto;';
    const table = document.createElement('table');
    table.style.cssText = 'border-collapse:collapse;font-size:12px;';
    const headRow = document.createElement('tr');
    ['Date', 'Open', 'High', 'Low', 'Close'].forEach(h => headRow.appendChild(this.makeHeaderCell(h)));
    table.appendChild(headRow);

    this.chart.categories.forEach((cat, ri) => {
      const pt = this.chart.stockData![ri] ?? { open: 0, high: 0, low: 0, close: 0 };
      const row = document.createElement('tr');

      const catCell = document.createElement('td');
      catCell.style.cssText = 'border:1px solid var(--border,#334155);padding:2px;';
      const catInput = document.createElement('input');
      catInput.type = 'text';
      catInput.value = cat;
      catInput.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:60px;font-size:12px;outline:none;';
      catInput.addEventListener('input', () => { this.chart.categories[ri] = catInput.value; this.refreshPreview(); });
      catCell.appendChild(catInput);
      row.appendChild(catCell);

      (['open', 'high', 'low', 'close'] as const).forEach(key => {
        const td = document.createElement('td');
        td.style.cssText = 'border:1px solid var(--border,#334155);padding:2px;';
        const inp = document.createElement('input');
        inp.type = 'number';
        inp.value = String(pt[key]);
        inp.style.cssText = 'background:transparent;border:none;color:var(--text-primary,#f1f5f9);width:60px;font-size:12px;outline:none;text-align:right;';
        inp.addEventListener('input', () => {
          const n = parseFloat(inp.value);
          this.chart.stockData![ri] = { ...this.chart.stockData![ri], [key]: Number.isNaN(n) ? 0 : n };
          this.refreshPreview();
        });
        td.appendChild(inp);
        row.appendChild(td);
      });
      table.appendChild(row);
    });

    tableWrapper.appendChild(table);
    panel.appendChild(tableWrapper);
    return panel;
  }

  // ─── Tab: Style ──────────────────────────────────────────────────────────────

  private buildStyleTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.style.cssText = 'display:flex;flex-direction:column;gap:14px;';

    panel.appendChild(this.buildField('Title', () => {
      const input = document.createElement('input');
      input.type = 'text';
      input.value = this.chart.title;
      input.className = 'chart-config-input';
      this.styleInput(input);
      input.addEventListener('input', () => { this.chart.title = input.value; this.refreshPreview(); });
      return input;
    }));

    panel.appendChild(this.buildField('Legend', () => {
      const sel = document.createElement('select');
      this.styleSelect(sel);
      const opts: Array<{ value: StaticLegendPosition; label: string }> = [
        { value: 'bottom', label: 'Bottom' },
        { value: 'top', label: 'Top' },
        { value: 'left', label: 'Left' },
        { value: 'right', label: 'Right' },
        { value: 'none', label: 'None' },
      ];
      opts.forEach(o => {
        const opt = document.createElement('option');
        opt.value = o.value;
        opt.textContent = o.label;
        opt.selected = this.chart.legendPosition === o.value;
        sel.appendChild(opt);
      });
      sel.addEventListener('change', () => {
        this.chart.legendPosition = sel.value as StaticLegendPosition;
        this.chart.showLegend = sel.value !== 'none';
        this.refreshPreview();
      });
      return sel;
    }));

    panel.appendChild(this.buildField('Background', () => {
      const input = document.createElement('input');
      input.type = 'color';
      input.value = this.chart.backgroundColor;
      input.style.cssText = 'width:40px;height:28px;border:none;padding:0;cursor:pointer;background:transparent;';
      input.addEventListener('input', () => { this.chart.backgroundColor = input.value; this.refreshPreview(); });
      return input;
    }));

    panel.appendChild(this.buildField('Border Color', () => {
      const input = document.createElement('input');
      input.type = 'color';
      input.value = this.chart.borderColor;
      input.style.cssText = 'width:40px;height:28px;border:none;padding:0;cursor:pointer;background:transparent;';
      input.addEventListener('input', () => { this.chart.borderColor = input.value; this.refreshPreview(); });
      return input;
    }));

    // Series color overrides
    const seriesSection = document.createElement('div');
    const seriesLabel = document.createElement('label');
    seriesLabel.textContent = 'Series Colors';
    seriesLabel.style.cssText = 'font-size:12px;color:var(--text-secondary,#94a3b8);display:block;margin-bottom:6px;';
    seriesSection.appendChild(seriesLabel);
    const seriesColors = document.createElement('div');
    seriesColors.style.cssText = 'display:flex;flex-wrap:wrap;gap:8px;';
    const palette = this.chart.colors.length > 0 ? this.chart.colors : DEFAULT_COLORS;
    this.chart.series.forEach((s, si) => {
      const row = document.createElement('div');
      row.style.cssText = 'display:flex;align-items:center;gap:4px;';
      const colorInput = document.createElement('input');
      colorInput.type = 'color';
      colorInput.value = s.color ?? palette[si % palette.length];
      colorInput.style.cssText = 'width:28px;height:24px;border:none;padding:0;cursor:pointer;background:transparent;';
      colorInput.addEventListener('input', () => { this.chart.series[si].color = colorInput.value; this.refreshPreview(); });
      const name = document.createElement('span');
      name.textContent = s.name;
      name.style.cssText = 'font-size:11px;color:var(--text-secondary,#94a3b8);';
      row.appendChild(colorInput);
      row.appendChild(name);
      seriesColors.appendChild(row);
    });
    seriesSection.appendChild(seriesColors);
    panel.appendChild(seriesSection);

    return panel;
  }

  // ─── Tab: Axes ───────────────────────────────────────────────────────────────

  private buildAxesTab(): HTMLElement {
    const panel = document.createElement('div');
    panel.style.cssText = 'display:flex;flex-direction:column;gap:14px;';

    panel.appendChild(this.buildField('X-Axis Title', () => {
      const input = document.createElement('input');
      input.type = 'text';
      input.value = this.chart.axes.xTitle ?? '';
      this.styleInput(input);
      input.addEventListener('input', () => { this.chart.axes.xTitle = input.value; this.refreshPreview(); });
      return input;
    }));

    panel.appendChild(this.buildField('Y-Axis Title', () => {
      const input = document.createElement('input');
      input.type = 'text';
      input.value = this.chart.axes.yTitle ?? '';
      this.styleInput(input);
      input.addEventListener('input', () => { this.chart.axes.yTitle = input.value; this.refreshPreview(); });
      return input;
    }));

    panel.appendChild(this.buildField('Y Min', () => {
      const input = document.createElement('input');
      input.type = 'number';
      input.value = this.chart.axes.yMin != null ? String(this.chart.axes.yMin) : '';
      input.placeholder = 'Auto';
      this.styleInput(input);
      input.addEventListener('input', () => {
        const num = parseFloat(input.value);
        this.chart.axes.yMin = Number.isNaN(num) ? null : num;
        this.refreshPreview();
      });
      return input;
    }));

    panel.appendChild(this.buildField('Y Max', () => {
      const input = document.createElement('input');
      input.type = 'number';
      input.value = this.chart.axes.yMax != null ? String(this.chart.axes.yMax) : '';
      input.placeholder = 'Auto';
      this.styleInput(input);
      input.addEventListener('input', () => {
        const num = parseFloat(input.value);
        this.chart.axes.yMax = Number.isNaN(num) ? null : num;
        this.refreshPreview();
      });
      return input;
    }));

    panel.appendChild(this.buildField('Gridlines', () => {
      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.checked = this.chart.axes.showGridLines ?? true;
      chk.style.cssText = 'width:16px;height:16px;cursor:pointer;';
      chk.addEventListener('change', () => { this.chart.axes.showGridLines = chk.checked; this.refreshPreview(); });
      return chk;
    }));

    return panel;
  }

  // ─── Reusable field builder ──────────────────────────────────────────────────

  private buildField(label: string, buildControl: () => HTMLElement): HTMLElement {
    const row = document.createElement('div');
    row.style.cssText = 'display:flex;align-items:center;gap:12px;';
    const lbl = document.createElement('label');
    lbl.textContent = label;
    lbl.style.cssText = 'font-size:12px;color:var(--text-secondary,#94a3b8);width:100px;flex-shrink:0;';
    row.appendChild(lbl);
    row.appendChild(buildControl());
    return row;
  }

  private makeHeaderCell(text: string): HTMLElement {
    const th = document.createElement('th');
    th.textContent = text;
    th.style.cssText = 'border:1px solid var(--border,#334155);padding:4px 8px;background:var(--bg-elevated,#ffffff);font-size:12px;color:var(--text-secondary,#94a3b8);text-align:left;';
    return th;
  }

  private makeSmallButton(text: string, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.textContent = text;
    btn.style.cssText = 'padding:4px 10px;font-size:11px;border-radius:5px;border:1px solid var(--border,#334155);background:transparent;color:var(--text-secondary,#94a3b8);cursor:pointer;';
    btn.addEventListener('click', onClick);
    return btn;
  }

  private styleInput(input: HTMLInputElement): void {
    input.style.cssText = 'background:var(--bg-elevated,#ffffff);border:1px solid var(--border,#334155);border-radius:5px;padding:5px 8px;color:var(--text-primary,#0f172a);font-size:12px;flex:1;min-width:0;outline:none;';
  }

  private styleSelect(sel: HTMLSelectElement): void {
    sel.style.cssText = 'background:var(--bg-elevated,#ffffff);border:1px solid var(--border,#334155);border-radius:5px;padding:5px 8px;color:var(--text-primary,#0f172a);font-size:12px;flex:1;min-width:0;outline:none;';
  }

  // ─── Save / cancel ──────────────────────────────────────────────────────────

  private save(): void {
    this.onSave(this.cloneChart(this.chart));
    this.destroy();
  }

  private cancel(): void {
    this.onCancel();
    this.destroy();
  }
}
