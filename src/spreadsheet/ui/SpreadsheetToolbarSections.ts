// SpreadsheetToolbarSections.ts — Section definitions and context builder for the Spreadsheet toolbar.
//
// Reads visual cell formatting from computed CSS (quick, avoids coupling to StyleResult internals).
// Applies formatting by setting inline styles on selected <td> elements, with an override map
// that is reapplied after each sheet render so edits survive tab switches.

import { TOOLBAR_FONT_OPTIONS } from '@/shared/fonts';
import { SVG_BOLD, SVG_ITALIC, SVG_UNDERLINE, SVG_CHART, SVG_PIVOT_TABLE, SVG_ALIGN_LEFT, SVG_ALIGN_CENTER, SVG_ALIGN_RIGHT, SVG_FILL_COLOR, SVG_BORDER_COLOR, SVG_BORDER_STYLE, SVG_IMAGE, SVG_SHAPES, SVG_FILTER, SVG_FORMAT_PAINTER } from '@/shared/ui/ToolbarIcons';
import type { RibbonTabDef, ToolbarContext, ToolbarSectionDef } from '@/shared/ui/Toolbar';

// ── Context shape ─────────────────────────────────────────────────────────────

export interface SpreadsheetToolbarContext extends ToolbarContext {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontFamily: string;
  fontSize: string;
  color: string;
  bgColor: string;
  alignment: string;
  numberFormat: string;
  borderColor: string;
  borderStyle: string;
  /** True when format painter mode is active. */
  formatPainterActive: boolean;
  /** Optional theme colours keyed by OOXML names (dk1, lt1, accent1…6, etc.). */
  themeColors?: Record<string, string> | null;
  /** True when Windows ML is supported in the desktop runtime. */
  windowsMlSupported: boolean;
  /** True when Windows ML hardware acceleration is available on the device. */
  windowsMlHardwareAvailable: boolean;
}

export const DEFAULT_SPREADSHEET_CONTEXT: SpreadsheetToolbarContext = {
  bold: false,
  italic: false,
  underline: false,
  fontFamily: '',
  fontSize: '',
  color: '#000000',
  bgColor: '#ffffff',
  alignment: 'left',
  numberFormat: 'General',
  borderColor: '#000000',
  borderStyle: 'none',
  formatPainterActive: false,
  windowsMlSupported: false,
  windowsMlHardwareAvailable: true,
};

// ── Context builder ───────────────────────────────────────────────────────────

/**
 * Reads formatting of the currently selected <td> via window.getComputedStyle.
 * Returns DEFAULT_SPREADSHEET_CONTEXT when no cell is selected.
 */
export function buildSpreadsheetToolbarContext(
  td: HTMLTableCellElement | null,
  windowsMlSupported = false,
  windowsMlHardwareAvailable = true,
  formatPainterActive = false,
): SpreadsheetToolbarContext {
  if (!td) {
    return {
      ...DEFAULT_SPREADSHEET_CONTEXT,
      windowsMlSupported,
      windowsMlHardwareAvailable,
      formatPainterActive,
    };
  }

  const cs = window.getComputedStyle(td);
  const rawBg = cs.backgroundColor;
  const rawColor = cs.color;

  return {
    bold: cs.fontWeight === 'bold' || parseInt(cs.fontWeight, 10) >= 700,
    italic: cs.fontStyle === 'italic' || cs.fontStyle === 'oblique',
    underline: cs.textDecoration.includes('underline'),
    fontFamily: extractFirstFont(cs.fontFamily),
    fontSize: cssPxToPt(cs.fontSize),
    color: toHexColor(rawColor),
    bgColor: toHexColor(rawBg),
    alignment: cs.textAlign === 'start' ? 'left' : cs.textAlign,
    numberFormat: td.dataset.numberFormat ?? 'General',
    borderColor: toHexColor(cs.borderTopColor),
    borderStyle: resolveBorderStyle(cs),
    formatPainterActive,
    windowsMlSupported,
    windowsMlHardwareAvailable,
  };
}

// ── Inline style overrides ────────────────────────────────────────────────────

/** key = "row-col" (1-based), value = CSS property map */
export type CellStyleOverrides = Map<string, Record<string, string>>;

/** Apply style overrides to the sheet table after render. */
export function applyStyleOverrides(tableContainer: HTMLElement, overrides: CellStyleOverrides): void {
  overrides.forEach((styles, key) => {
    const [row, col] = key.split('-');
    const td = tableContainer.querySelector(
      `td[data-row-index="${row}"][data-col-index="${col}"]`,
    ) as HTMLTableCellElement | null;
    if (!td) return;
    Object.assign(td.style, styles);
  });
}

/** Record a style override for a cell and apply it immediately. */
export function setStyleOverride(
  overrides: CellStyleOverrides,
  td: HTMLTableCellElement,
  property: string,
  value: string,
): void {
  const row = td.dataset.rowIndex ?? '';
  const col = td.dataset.colIndex ?? '';
  if (!row || !col) return;

  const key = `${row}-${col}`;
  const existing = overrides.get(key) ?? {};
  existing[property] = value;
  overrides.set(key, existing);

  (td.style as any)[property] = value;
}

// ── Section factories ─────────────────────────────────────────────────────────

export interface ISpreadsheetToolbarActions {
  onToggleBold: () => void;
  onToggleItalic: () => void;
  onToggleUnderline: () => void;
  onFontFamilyChange: (value: string) => void;
  onFontFamilyPreview: (value: string) => void;
  onFontFamilyPreviewReset: () => void;
  onFontSizeChange: (value: string) => void;
  onFontSizePreview: (value: string) => void;
  onFontSizePreviewReset: () => void;
  onColorChange: (value: string) => void;
  onColorPreview: (value: string) => void;
  onBgColorChange: (value: string) => void;
  onBgColorPreview: (value: string) => void;
  onAlignmentChange: (value: string) => void;
  onNumberFormatChange: (value: string) => void;
  onBorderColorChange: (value: string) => void;
  onBorderStyleChange: (value: string) => void;
  /** Called with the anchor element so the picker can position itself correctly. */
  onInsertChart: (anchorEl: HTMLElement) => void;
  /** Open the Name Manager dialog. */
  onOpenNameManager: () => void;
  /** Open the Sort dialog. */
  onOpenSortDialog: () => void;
  /** Toggle AutoFilter on/off. */
  onToggleAutoFilter: () => void;
  /** Toggle format painter mode. */
  onToggleFormatPainter: () => void;
  /** Open the Pivot Table dialog. */
  onInsertPivotTable: () => void;
  /** Open a file picker to insert an image. */
  onInsertImage: () => void;
  /** Open the shape picker to insert a shape. */
  onInsertShape: (anchorEl: HTMLElement) => void;
  /** Summarize selected text with Windows ML. */
  onWindowsMlSummary: () => void;
}

export function buildSpreadsheetToolbarSections(actions: ISpreadsheetToolbarActions): ToolbarSectionDef[] {
  return [
    clipboardSection(actions),
    textSection(actions),
    alignmentSection(actions),
    numberFormatSection(actions),
    cellSection(actions),
    insertSection(actions),
    dataToolsSection(actions),
    windowsMlSection(actions),
    namesSection(actions),
  ];
}

export function buildSpreadsheetRibbonTabs(actions: ISpreadsheetToolbarActions): RibbonTabDef[] {
  return [
    {
      id: 'ss-home',
      title: 'Home',
      groups: [
        {
          id: 'ss-home-ai',
          title: 'AI',
          priority: 5,
          items: windowsMlSection(actions).items,
          visibleWhen: windowsMlSection(actions).visibleWhen,
        },
        { id: 'ss-home-clipboard', title: 'Clipboard', priority: 8, items: clipboardSection(actions).items },
        { id: 'ss-home-text', title: 'Text', priority: 10, items: textSection(actions).items },
        { id: 'ss-home-alignment', title: 'Alignment', priority: 20, items: alignmentSection(actions).items },
        { id: 'ss-home-number', title: 'Number', priority: 30, items: numberFormatSection(actions).items },
        { id: 'ss-home-cell', title: 'Cell', priority: 40, items: cellSection(actions).items },
        { id: 'ss-home-insert', title: 'Insert', priority: 50, items: insertSection(actions).items },
      ],
    },
    {
      id: 'ss-data-tab',
      title: 'Data',
      groups: [
        { id: 'ss-data-names', title: 'Names', priority: 10, items: namesSection(actions).items },
        { id: 'ss-data-tools', title: 'Tools', priority: 20, items: dataToolsSection(actions).items },
      ],
    },
  ];
}

function clipboardSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-clipboard',
    title: 'Clipboard',
    items: [
      {
        type: 'icon-button',
        id: 'ss-format-painter',
        label: 'Format Painter',
        iconSvg: SVG_FORMAT_PAINTER,
        activeWhen: (ctx) => Boolean((ctx as SpreadsheetToolbarContext).formatPainterActive),
        onClick: () => a.onToggleFormatPainter(),
      },
    ],
  };
}

function textSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-text',
    title: 'Text',
    items: [
      {
        type: 'select',
        id: 'ss-font-family',
        previewMode: 'font-family',
        defaultValue: '',
        options: TOOLBAR_FONT_OPTIONS,
        valueFrom: (ctx) => String(ctx.fontFamily ?? ''),
        onPreview: (v) => a.onFontFamilyPreview(v),
        onBlur: () => a.onFontFamilyPreviewReset(),
        onChange: (v) => a.onFontFamilyChange(v),
      },
      {
        type: 'select',
        id: 'ss-font-size',
        previewMode: 'font-size',
        defaultValue: '',
        options: [
          { value: '8pt', label: '8' },
          { value: '9pt', label: '9' },
          { value: '10pt', label: '10' },
          { value: '11pt', label: '11' },
          { value: '12pt', label: '12' },
          { value: '14pt', label: '14' },
          { value: '16pt', label: '16' },
          { value: '18pt', label: '18' },
          { value: '24pt', label: '24' },
          { value: '36pt', label: '36' },
        ],
        valueFrom: (ctx) => String(ctx.fontSize ?? ''),
        onPreview: (v) => a.onFontSizePreview(v),
        onBlur: () => a.onFontSizePreviewReset(),
        onChange: (v) => a.onFontSizeChange(v),
      },
      {
        type: 'color-picker',
        id: 'ss-font-color',
        defaultValue: '#000000',
        valueFrom: (ctx) => String(ctx.color ?? '#000000'),
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (v) => a.onColorPreview(v),
        onChange: (v) => a.onColorChange(v),
      },
      {
        type: 'icon-button',
        id: 'ss-bold',
        label: 'Bold',
        iconSvg: SVG_BOLD,
        activeWhen: (ctx) => Boolean(ctx.bold),
        onClick: () => a.onToggleBold(),
      },
      {
        type: 'icon-button',
        id: 'ss-italic',
        label: 'Italic',
        iconSvg: SVG_ITALIC,
        activeWhen: (ctx) => Boolean(ctx.italic),
        onClick: () => a.onToggleItalic(),
      },
      {
        type: 'icon-button',
        id: 'ss-underline',
        label: 'Underline',
        iconSvg: SVG_UNDERLINE,
        activeWhen: (ctx) => Boolean(ctx.underline),
        onClick: () => a.onToggleUnderline(),
      },
    ],
  };
}

function alignmentSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-alignment',
    title: 'Alignment',
    items: [
      {
        type: 'icon-button',
        id: 'ss-align-left',
        label: 'Align Left',
        iconSvg: SVG_ALIGN_LEFT,
        activeWhen: (ctx) => ctx.alignment === 'left' || ctx.alignment === 'start',
        onClick: () => a.onAlignmentChange('left'),
      },
      {
        type: 'icon-button',
        id: 'ss-align-center',
        label: 'Align Center',
        iconSvg: SVG_ALIGN_CENTER,
        activeWhen: (ctx) => ctx.alignment === 'center',
        onClick: () => a.onAlignmentChange('center'),
      },
      {
        type: 'icon-button',
        id: 'ss-align-right',
        label: 'Align Right',
        iconSvg: SVG_ALIGN_RIGHT,
        activeWhen: (ctx) => ctx.alignment === 'right',
        onClick: () => a.onAlignmentChange('right'),
      },
    ],
  };
}

function numberFormatSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-number-format',
    title: 'Number',
    items: [
      {
        type: 'select',
        id: 'ss-format',
        defaultValue: 'General',
        options: [
          { value: 'General',                  label: 'General' },
          { value: '0',                         label: 'Integer' },
          { value: '#,##0',                     label: 'Number' },
          { value: '#,##0.00',                  label: 'Number (2dp)' },
          { value: '$#,##0.00',                 label: 'Currency (USD)' },
          { value: '€#,##0.00',                 label: 'Currency (EUR)' },
          { value: '0%',                        label: 'Percentage' },
          { value: '0.00%',                     label: 'Percentage (2dp)' },
          { value: '0.00E+00',                  label: 'Scientific' },
          { value: 'yyyy-mm-dd',                label: 'Date (ISO)' },
          { value: 'mm/dd/yyyy',                label: 'Date (US)' },
          { value: 'dd/mm/yyyy',                label: 'Date (EU)' },
          { value: 'd mmm yyyy',                label: 'Date (Long)' },
          { value: 'dddd, mmmm d, yyyy',        label: 'Date (Full)' },
          { value: 'h:mm AM/PM',                label: 'Time' },
          { value: 'hh:mm:ss',                  label: 'Time (24h)' },
          { value: 'mm/dd/yyyy h:mm AM/PM',     label: 'Date + Time' },
          { value: '@',                         label: 'Text' },
        ],
        valueFrom: (ctx) => String(ctx.numberFormat ?? 'General'),
        onChange: (v) => a.onNumberFormatChange(v),
      },
    ],
  };
}

function cellSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-cell',
    title: 'Cell',
    items: [
      {
        type: 'color-picker',
        id: 'ss-bg-color',
        iconSvg: SVG_FILL_COLOR,
        defaultValue: '#ffffff',
        valueFrom: (ctx) => String(ctx.bgColor ?? '#ffffff'),
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (v) => a.onBgColorPreview(v),
        onChange: (v) => a.onBgColorChange(v),
      },
      {
        type: 'color-picker',
        id: 'ss-border-color',
        iconSvg: SVG_BORDER_COLOR,
        defaultValue: '#000000',
        valueFrom: (ctx) => String((ctx as any).borderColor ?? '#000000'),
        onChange: (v) => a.onBorderColorChange(v),
      },
      {
        type: 'select',
        id: 'ss-border-style',
        defaultValue: 'none',
        options: [
          { value: 'none',       label: '— No Border' },
          { value: '1px solid',  label: '─ Thin' },
          { value: '2px solid',  label: '━ Medium' },
          { value: '3px solid',  label: '▬ Thick' },
          { value: '1px dashed', label: '╌ Dashed' },
          { value: '1px dotted', label: '⋯ Dotted' },
          { value: '2px double', label: '═ Double' },
        ],
        valueFrom: (ctx) => String((ctx as any).borderStyle ?? 'none'),
        onChange: (v) => a.onBorderStyleChange(v),
      },
    ],
  };
}

function insertSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-insert',
    title: 'Insert',
    items: [
      {
        type: 'icon-button',
        id: 'ss-insert-image',
        label: 'Image',
        iconSvg: SVG_IMAGE,
        onClick: () => a.onInsertImage(),
      },
      {
        type: 'icon-button',
        id: 'ss-insert-chart',
        label: 'Chart',
        iconSvg: SVG_CHART,
        onClick: (_ctx, anchorEl) => a.onInsertChart(anchorEl as HTMLElement),
      },
      {
        type: 'icon-button',
        id: 'ss-insert-pivot',
        label: 'Pivot Table',
        iconSvg: SVG_PIVOT_TABLE,
        onClick: () => a.onInsertPivotTable(),
      },
      {
        type: 'icon-button',
        id: 'ss-insert-shape',
        label: 'Shape',
        iconSvg: SVG_SHAPES,
        onClick: (_ctx, anchorEl) => a.onInsertShape(anchorEl as HTMLElement),
      },
    ],
  };
}

function windowsMlSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-ai',
    title: 'AI',
    visibleWhen: (ctx) => Boolean((ctx as SpreadsheetToolbarContext).windowsMlSupported),
    items: [
      {
        type: 'button',
        id: 'ss-windows-ml-summary',
        label: 'Summary',
        title: 'Summarize selected text',
        disabledWhen: (ctx) => !(ctx as SpreadsheetToolbarContext).windowsMlHardwareAvailable,
        onClick: () => a.onWindowsMlSummary(),
      },
    ],
  };
}

function namesSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-names',
    title: 'Names',
    items: [
      {
        type: 'button',
        id: 'ss-name-manager',
        label: 'Name Manager',
        title: 'Manage named ranges (Ctrl+F3)',
        onClick: () => a.onOpenNameManager(),
      },
    ],
  };
}

function dataToolsSection(a: ISpreadsheetToolbarActions): ToolbarSectionDef {
  return {
    id: 'ss-data',
    title: 'Data',
    items: [
      {
        type: 'button',
        id: 'ss-autofilter',
        label: 'Filter',
        title: 'Toggle AutoFilter (Ctrl+Shift+L)',
        icon: SVG_FILTER,
        onClick: () => a.onToggleAutoFilter(),
      },
      {
        type: 'button',
        id: 'ss-sort',
        label: 'Sort…',
        title: 'Sort data (Ctrl+Shift+S)',
        onClick: () => a.onOpenSortDialog(),
      },
    ],
  };
}

// ── Helpers ───────────────────────────────────────────────────────────────────

function resolveBorderStyle(cs: CSSStyleDeclaration): string {
  const style = cs.borderTopStyle;
  if (!style || style === 'none') return 'none';
  const px = Math.round(parseFloat(cs.borderTopWidth ?? '0'));
  return `${px}px ${style}`;
}

function toHexColor(color: string): string {
  if (!color || color === 'transparent' || color === 'rgba(0, 0, 0, 0)') return '#ffffff';
  if (/^#[0-9a-f]{6}$/i.test(color)) return color;
  const m = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!m) return '#000000';
  const hex = (n: string): string => Number(n).toString(16).padStart(2, '0');
  return `#${hex(m[1])}${hex(m[2])}${hex(m[3])}`;
}

function cssPxToPt(pxStr: string): string {
  const px = parseFloat(pxStr);
  if (Number.isNaN(px)) return '';
  return `${Math.round(px * 0.75)}pt`;
}

function extractFirstFont(fontFamily: string): string {
  const first = fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '');
  return first;
}
