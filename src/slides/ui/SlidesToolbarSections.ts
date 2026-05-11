import { TOOLBAR_FONT_OPTIONS } from '@/shared/fonts';
import {
  SVG_BOLD, SVG_ITALIC, SVG_UNDERLINE,
  SVG_ALIGN_LEFT, SVG_ALIGN_CENTER, SVG_ALIGN_RIGHT,
  SVG_LIST_NONE, SVG_LIST_BULLET, SVG_LIST_NUMBERED,
  SVG_INDENT, SVG_OUTDENT, SVG_IMAGE, SVG_VIDEO,
  SVG_FILL_COLOR, SVG_TABLE_INSERT, SVG_TABLE_MERGE, SVG_TABLE_UNMERGE,
  SVG_ORDER_BEFORE, SVG_ORDER_AFTER, SVG_MARKER_COLOR, SVG_SHAPES, SVG_BORDER_COLOR, SVG_CHART,
  SVG_TABLE_ROW_ADD, SVG_TABLE_ROW_DELETE, SVG_TABLE_COL_ADD, SVG_TABLE_COL_DELETE, SVG_TABLE_DESIGN,
  SVG_TABLE_MERGE_ROWS, SVG_TABLE_MERGE_COLS, SVG_TABLE_SELECT_ROW, SVG_TABLE_SELECT_COL,
  SVG_ANIMATION, SVG_SETTINGS, SVG_PAINT,
} from '@/shared/ui/ToolbarIcons';
import type { RibbonTabDef, ToolbarContext, ToolbarSectionDef } from '@/shared/ui/Toolbar';
import type { TextRun, ShapeBase } from '../types';

// ---------------------------------------------------------------------------
// Context
// ---------------------------------------------------------------------------

export interface SlidesToolbarContext extends ToolbarContext {
  hasTextSelection: boolean;
  /** True when the selected shape has text content (even without an active text selection). */
  hasTextShape: boolean;
  hasShapeSelected: boolean;
  hasMultipleShapesSelected: boolean;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontFamily: string;
  fontSize: string;
  color: string;
  highlightColor: string;
  alignment: string;
  listType: string;
  shapeFillColor: string;
  shapeStrokeColor: string;
  shapeStrokeStyle: string;
  /** True when the selected shape is a table. */
  isTableSelected: boolean;
  /** True when more than one table cell is selected (enables Merge button). */
  tableMultiCellSelected: boolean;
  /** True when the selected cell is already merged (enables Unmerge button). */
  tableAnchorIsMerged: boolean;
  /** True when the selection spans more than one row (enables Merge Rows). */
  tableMultiRowSelected: boolean;
  /** True when the selection spans more than one column (enables Merge Columns). */
  tableMultiColSelected: boolean;
  /** Optional document theme colours keyed by OOXML names (dk1, lt1, accent1…6, etc.). */
  themeColors?: Record<string, string> | null;
  /** Active table border color for toolbar controls. */
  tableBorderColor: string;
  /** Active table border style for toolbar controls. */
  tableBorderStyle: 'solid' | 'dashed' | 'dotted' | 'none';
  /** True when Windows ML is supported in the desktop runtime. */
  windowsMlSupported: boolean;
  /** True when Windows ML hardware acceleration is available on the device. */
  windowsMlHardwareAvailable: boolean;
}

export const DEFAULT_SLIDES_CONTEXT: SlidesToolbarContext = {
  hasTextSelection: false,
  hasTextShape: false,
  hasShapeSelected: false,
  hasMultipleShapesSelected: false,
  bold: false,
  italic: false,
  underline: false,
  fontFamily: '',
  fontSize: '',
  color: '#000000',
  highlightColor: '',
  alignment: 'left',
  listType: 'none',
  shapeFillColor: '#3b82f6',
  shapeStrokeColor: '#111827',
  shapeStrokeStyle: 'solid',
  isTableSelected: false,
  tableMultiCellSelected: false,
  tableAnchorIsMerged: false,
  tableMultiRowSelected: false,
  tableMultiColSelected: false,
  tableBorderColor: '#111827',
  tableBorderStyle: 'solid',
  windowsMlSupported: false,
  windowsMlHardwareAvailable: true,
};

// ---------------------------------------------------------------------------
// Context builder
// ---------------------------------------------------------------------------

export interface SlidesTableState {
  isTableSelected?: boolean;
  tableMultiCellSelected?: boolean;
  tableAnchorIsMerged?: boolean;
  /** True when the selection spans multiple rows (enables Merge Rows). */
  tableMultiRowSelected?: boolean;
  /** True when the selection spans multiple columns (enables Merge Columns). */
  tableMultiColSelected?: boolean;
  tableBorderColor?: string;
  tableBorderStyle?: 'solid' | 'dashed' | 'dotted' | 'none';
}

export function buildSlidesToolbarContext(
  sel: Selection | null,
  hasShapeSelected = false,
  shapeTextRun?: TextRun | null,
  selectedShape?: ShapeBase | null,
  selectedShapeCount = 0,
  themeColors?: Record<string, string> | null,
  tableState?: SlidesTableState,
  windowsMlSupported = false,
  windowsMlHardwareAvailable = true,
): SlidesToolbarContext {
  const tableCtx: Pick<SlidesToolbarContext, 'isTableSelected' | 'tableMultiCellSelected' | 'tableAnchorIsMerged' | 'tableMultiRowSelected' | 'tableMultiColSelected' | 'tableBorderColor' | 'tableBorderStyle'> = {
    isTableSelected: tableState?.isTableSelected ?? false,
    tableMultiCellSelected: tableState?.tableMultiCellSelected ?? false,
    tableAnchorIsMerged: tableState?.tableAnchorIsMerged ?? false,
    tableMultiRowSelected: tableState?.tableMultiRowSelected ?? false,
    tableMultiColSelected: tableState?.tableMultiColSelected ?? false,
    tableBorderColor: tableState?.tableBorderColor ?? '#111827',
    tableBorderStyle: tableState?.tableBorderStyle ?? 'solid',
  };

  if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
    const range = sel.getRangeAt(0);
    const el = (range.commonAncestorContainer.nodeType === Node.ELEMENT_NODE
      ? range.commonAncestorContainer
      : range.commonAncestorContainer.parentElement) as HTMLElement | null;

    if (el) {
      const style = window.getComputedStyle(el);
      const fontWeight = parseInt(style.fontWeight, 10);
      const li = el.closest('li');
      const listEl = li?.parentElement;
      const listType = listEl?.tagName === 'UL' ? 'bullet' : listEl?.tagName === 'OL' ? 'decimal' : 'none';

      return {
        ...tableCtx,
        hasTextSelection: true,
        hasTextShape: hasShapeSelected && shapeTextRun != null,
        hasShapeSelected,
        hasMultipleShapesSelected: selectedShapeCount > 1,
        bold: fontWeight >= 700,
        italic: style.fontStyle === 'italic',
        underline: style.textDecoration.includes('underline'),
        fontFamily: style.fontFamily.split(',')[0].replace(/['"]/g, '').trim(),
        fontSize: Math.round(parseFloat(style.fontSize) * 0.75) + 'pt',
        color: rgbToHex(style.color),
        highlightColor: style.backgroundColor && style.backgroundColor !== 'rgba(0, 0, 0, 0)' && style.backgroundColor !== 'transparent' ? rgbToHex(style.backgroundColor) : '',
        alignment: style.textAlign || 'left',
        listType,
        shapeFillColor: resolveShapeFillColor(selectedShape),
        shapeStrokeColor: resolveShapeStrokeColor(selectedShape),
        shapeStrokeStyle: resolveShapeStrokeStyle(selectedShape),
        themeColors: themeColors ?? null,
        windowsMlSupported,
        windowsMlHardwareAvailable,
      };
    }
  }

  // No live text selection — derive styles from the shape's first text run if available.
  if (shapeTextRun != null) {
    return {
      ...tableCtx,
      hasTextSelection: false,
      hasTextShape: true,
      hasShapeSelected,
      hasMultipleShapesSelected: selectedShapeCount > 1,
      bold: shapeTextRun.bold ?? false,
      italic: shapeTextRun.italic ?? false,
      underline: shapeTextRun.underline ?? false,
      fontFamily: shapeTextRun.fontFamily ?? '',
      fontSize: shapeTextRun.fontSize != null ? `${Math.round(shapeTextRun.fontSize * 0.75)}pt` : '',
      color: shapeTextRun.color ?? '#000000',
      highlightColor: shapeTextRun.highlight ?? '',
      alignment: shapeTextRun.align === 'ctr' ? 'center' : shapeTextRun.align === 'r' ? 'right' : 'left',
      listType: 'none',
      shapeFillColor: resolveShapeFillColor(selectedShape),
      shapeStrokeColor: resolveShapeStrokeColor(selectedShape),
      shapeStrokeStyle: resolveShapeStrokeStyle(selectedShape),
      themeColors: themeColors ?? null,
      windowsMlSupported,
      windowsMlHardwareAvailable,
    };
  }

  return {
    ...DEFAULT_SLIDES_CONTEXT,
    ...tableCtx,
    hasShapeSelected,
    hasMultipleShapesSelected: selectedShapeCount > 1,
    shapeFillColor: resolveShapeFillColor(selectedShape),
    shapeStrokeColor: resolveShapeStrokeColor(selectedShape),
    shapeStrokeStyle: resolveShapeStrokeStyle(selectedShape),
    themeColors: themeColors ?? null,
    windowsMlSupported,
    windowsMlHardwareAvailable,
  };
}

function rgbToHex(rgb: string): string {
  const m = rgb.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/);
  if (!m) return '#000000';
  return '#' + [m[1], m[2], m[3]]
    .map((n) => parseInt(n, 10).toString(16).padStart(2, '0'))
    .join('');
}

function resolveShapeFillColor(shape?: ShapeBase | null): string {
  const fill = shape?.fill;
  if (typeof fill === 'string' && fill !== 'none') return fill;
  if (fill && typeof fill === 'object' && (fill as { type?: string }).type === 'solid') {
    return ((fill as { color?: string }).color) ?? '#3b82f6';
  }
  return '#3b82f6';
}

function resolveShapeStrokeColor(shape?: ShapeBase | null): string {
  const stroke = shape?.stroke;
  if (typeof stroke === 'string' && stroke !== 'none') return stroke;
  return '#111827';
}

function resolveShapeStrokeStyle(shape?: ShapeBase | null): string {
  const dash = shape?.strokeDash;
  if (!shape || shape.stroke === 'none') return 'none';
  if (!dash || dash === 'solid') return 'solid';
  if (dash === 'dot' || dash === 'sysDot') return 'dot';
  return 'dash';
}

// ---------------------------------------------------------------------------
// Actions interface
// ---------------------------------------------------------------------------

export interface ISlidesToolbarActions {
  onToggleBold(): void;
  onToggleItalic(): void;
  onToggleUnderline(): void;
  onFontFamilyChange(value: string): void;
  onFontFamilyPreview(value: string): void;
  onFontFamilyPreviewReset(): void;
  onFontSizeChange(value: string): void;
  onFontSizePreview(value: string): void;
  onFontSizePreviewReset(): void;
  onColorChange(value: string): void;
  onColorPreview(value: string): void;
  onHighlightColorChange(value: string): void;
  onHighlightColorPreview(value: string): void;
  onAlignmentChange(value: string): void;
  onListChange(value: string): void;
  onIndentList(): void;
  onOutdentList(): void;
  onWindowsMlSummary(): void;
}

// ---------------------------------------------------------------------------
// Shape toolbar actions
// ---------------------------------------------------------------------------

export interface ISlidesShapeActions {
  onAddTextBox(): void;
  onAddImage(): void;
  onAddVideo(): void;
  /** Called when the user picks table dimensions from the grid picker. */
  onAddTableWithSize(rows: number, cols: number): void;
  onAddShape(): void;
  onAddDiagram(): void;
  onAddChart(): void;
  onAddAnimation(): void;
  onDeleteShape(): void;
  onShapeFillColorChange(value: string): void;
  onShapeStrokeColorChange(value: string): void;
  onShapeStrokeStyleChange(value: string): void;
  onAlignShapes(mode: 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom'): void;
  onDistributeHorizontally?(): void;
  onDistributeVertically?(): void;
  onOrderBefore(): void;
  onOrderAfter(): void;
  onEyedropperFill?(): void;
  onEyedropperStroke?(): void;
  onSelectionPane?(): void;
  onThemeEditor?(): void;
  onAddSlide(): void;
  /** Merge the currently selected cells in the active table editor. */
  onMergeTableCells(): void;
  /** Unmerge the currently selected (merged) cell in the active table editor. */
  onUnmergeTableCells(): void;
  /** Insert a row after the current selection in the active table editor. */
  onInsertTableRow(): void;
  /** Delete the selected row from the active table editor. */
  onDeleteTableRow(): void;
  /** Insert a column after the current selection in the active table editor. */
  onInsertTableColumn(): void;
  /** Delete the selected column from the active table editor. */
  onDeleteTableColumn(): void;
  /** Open the table design/theme preset picker. */
  onTableDesign(): void;
  /** Set border color for selected table cells. */
  onTableBorderColorChange(value: string): void;
  /** Set border style for selected table cells. */
  onTableBorderStyleChange(value: 'solid' | 'dashed' | 'dotted' | 'none'): void;
  /** Merge all cells across selected rows (full table width). */
  onMergeTableRows(): void;
  /** Merge all cells across selected columns (full table height). */
  onMergeTableColumns(): void;
  /** Select the entire row of the current cell. */
  onSelectTableRow(): void;
  /** Select the entire column of the current cell. */
  onSelectTableColumn(): void;
  /** Open the slide properties dialog. */
  onSlideProperties(): void;
}

// ---------------------------------------------------------------------------
// Section definitions
// ---------------------------------------------------------------------------

export function buildSlidesToolbarSections(
  actions: ISlidesToolbarActions,
  shapeActions: ISlidesShapeActions,
): ToolbarSectionDef[] {
  return [
    // ── Insert section (always visible in edit mode) ──────────────────────
    {
      id: 'slides-insert',
      title: 'Insert',
      items: [
        {
          type: 'icon-button',
          id: 'slides-add-text',
          label: 'Add Text Box',
          glyph: 'T+',
          onClick: shapeActions.onAddTextBox,
        },
        {
          type: 'icon-button',
          id: 'slides-add-image',
          label: 'Insert Image',
          iconSvg: SVG_IMAGE,
          onClick: shapeActions.onAddImage,
        },
        {
          type: 'icon-button',
          id: 'slides-add-video',
          label: 'Insert Video',
          iconSvg: SVG_VIDEO,
          onClick: shapeActions.onAddVideo,
        },
        {
          type: 'icon-button',
          id: 'slides-add-shape',
          label: 'Shapes',
          iconSvg: SVG_SHAPES,
          onClick: shapeActions.onAddShape,
        },
        {
          type: 'table-picker',
          id: 'slides-add-table',
          label: 'Insert Table',
          iconSvg: SVG_TABLE_INSERT,
          onChange: (rows, cols) => shapeActions.onAddTableWithSize(rows, cols),
        },
        {
          type: 'icon-button',
          id: 'slides-add-diagram',
          label: 'Insert Diagram',
          glyph: '⬡',
          onClick: shapeActions.onAddDiagram,
        },
        {
          type: 'icon-button',
          id: 'slides-add-chart',
          label: 'Insert Chart',
          iconSvg: SVG_CHART,
          onClick: shapeActions.onAddChart,
        },
        {
          type: 'icon-button',
          id: 'slides-add-animation',
          label: 'Animations',
          iconSvg: SVG_ANIMATION,
          onClick: shapeActions.onAddAnimation,
        },
        { type: 'separator' },
        {
          type: 'button',
          id: 'slides-add-slide',
          label: '+Slide',
          title: 'Add Slide',
          onClick: shapeActions.onAddSlide,
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-properties',
          label: 'Slide Properties',
          iconSvg: SVG_SETTINGS,
          onClick: shapeActions.onSlideProperties,
        },
      ],
    },
    // ── Design section (theme editor, slide size) ──────────────────────────
    {
      id: 'slides-design',
      title: 'Design',
      items: [
        {
          type: 'icon-button',
          id: 'slides-theme-editor',
          label: 'Theme Editor',
          iconSvg: SVG_PAINT,
          onClick: shapeActions.onThemeEditor,
        },
      ],
    },
    // ── Shape section (visible when a shape is selected) ──────────────────
    {
      id: 'slides-windows-ml',
      title: 'AI',
      visibleWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).windowsMlSupported),
      items: [
        {
          type: 'button',
          id: 'slides-windows-ml-summary',
          label: 'Summary',
          title: 'Summarize selected text',
          disabledWhen: (ctx) => !(ctx as SlidesToolbarContext).windowsMlHardwareAvailable,
          onClick: () => actions.onWindowsMlSummary(),
        },
      ],
    },
    {
      id: 'slides-shape',
      title: 'Shape',
      visibleWhen: (ctx) => {
        const slidesCtx = ctx as SlidesToolbarContext;
        return Boolean(slidesCtx.hasShapeSelected && !slidesCtx.isTableSelected);
      },
      items: [
        {
          type: 'button',
          id: 'slides-delete-shape',
          label: '🗑',
          title: 'Delete Shape',
          onClick: shapeActions.onDeleteShape,
        },
        {
          type: 'color-picker',
          id: 'slides-shape-fill',
          iconSvg: SVG_FILL_COLOR,
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).shapeFillColor,
          themeColorsFrom: (ctx) => (ctx as SlidesToolbarContext).themeColors ?? null,
          onChange: (value) => shapeActions.onShapeFillColorChange(value),
        },
        {
          type: 'color-picker',
          id: 'slides-shape-border-color',
          iconSvg: SVG_BORDER_COLOR,
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).shapeStrokeColor,
          themeColorsFrom: (ctx) => (ctx as SlidesToolbarContext).themeColors ?? null,
          onChange: (value) => shapeActions.onShapeStrokeColorChange(value),
        },
        {
          type: 'select',
          id: 'slides-shape-border-style',
          options: [
            { value: 'none', label: 'No Border' },
            { value: 'solid', label: 'Solid' },
            { value: 'dash', label: 'Dashed' },
            { value: 'dot', label: 'Dotted' },
          ],
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).shapeStrokeStyle,
          onChange: (value) => shapeActions.onShapeStrokeStyleChange(value),
        },
        { type: 'separator' },
        {
          type: 'button',
          id: 'slides-shape-align-left',
          label: 'L',
          title: 'Align Left',
          onClick: () => shapeActions.onAlignShapes('left'),
        },
        {
          type: 'button',
          id: 'slides-shape-align-center',
          label: 'C',
          title: 'Align Center',
          onClick: () => shapeActions.onAlignShapes('center'),
        },
        {
          type: 'button',
          id: 'slides-shape-align-right',
          label: 'R',
          title: 'Align Right',
          onClick: () => shapeActions.onAlignShapes('right'),
        },
        {
          type: 'button',
          id: 'slides-shape-align-top',
          label: 'T',
          title: 'Align Top',
          onClick: () => shapeActions.onAlignShapes('top'),
        },
        {
          type: 'button',
          id: 'slides-shape-align-middle',
          label: 'M',
          title: 'Align Middle',
          onClick: () => shapeActions.onAlignShapes('middle'),
        },
        {
          type: 'button',
          id: 'slides-shape-align-bottom',
          label: 'B',
          title: 'Align Bottom',
          onClick: () => shapeActions.onAlignShapes('bottom'),
        },
        {
          type: 'icon-button',
          id: 'slides-order-before',
          label: 'Move Before',
          iconSvg: SVG_ORDER_BEFORE,
          disabledWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).hasMultipleShapesSelected),
          onClick: shapeActions.onOrderBefore,
        },
        {
          type: 'icon-button',
          id: 'slides-order-after',
          label: 'Move After',
          iconSvg: SVG_ORDER_AFTER,
          disabledWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).hasMultipleShapesSelected),
          onClick: shapeActions.onOrderAfter,
        },
      ],
    },
    // ── Text formatting (visible when text is selected OR shape with text is selected) ──
    {
      id: 'slides-text',
      title: 'Text',
      visibleWhen: (ctx) => Boolean(
        (ctx as SlidesToolbarContext).hasTextSelection
        || (ctx as SlidesToolbarContext).hasTextShape,
      ),
      items: [
        {
          type: 'select',
          id: 'slides-font-family',
          groupLabel: 'Font',
          previewMode: 'font-family',
          options: TOOLBAR_FONT_OPTIONS,
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).fontFamily,
          onPreview: actions.onFontFamilyPreview,
          onBlur: actions.onFontFamilyPreviewReset,
          onChange: actions.onFontFamilyChange,
        },
        {
          type: 'select',
          id: 'slides-font-size',
          groupLabel: 'Size',
          previewMode: 'font-size',
          options: ['8pt', '10pt', '11pt', '12pt', '14pt', '16pt', '18pt', '20pt', '24pt', '28pt', '32pt', '36pt', '48pt', '72pt']
            .map((s) => ({ value: s, label: s })),
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).fontSize,
          onPreview: actions.onFontSizePreview,
          onBlur: actions.onFontSizePreviewReset,
          onChange: actions.onFontSizeChange,
        },
        {
          type: 'color-picker',
          id: 'slides-color',
          groupLabel: 'Color',
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).color,
          themeColorsFrom: (ctx) =>
            (ctx as SlidesToolbarContext).themeColors ?? null,
          onPreview: actions.onColorPreview,
          onChange: actions.onColorChange,
        },
        {
          type: 'color-picker',
          id: 'slides-highlight-color',
          groupLabel: 'Highlight',
          defaultValue: '#ffff00',
          iconSvg: SVG_MARKER_COLOR,
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).highlightColor || '#ffff00',
          themeColorsFrom: (ctx) =>
            (ctx as SlidesToolbarContext).themeColors ?? null,
          onPreview: actions.onHighlightColorPreview,
          onChange: actions.onHighlightColorChange,
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-bold',
          label: 'Bold',
          iconSvg: SVG_BOLD,
          activeWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).bold),
          onClick: actions.onToggleBold,
        },
        {
          type: 'icon-button',
          id: 'slides-italic',
          label: 'Italic',
          iconSvg: SVG_ITALIC,
          activeWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).italic),
          onClick: actions.onToggleItalic,
        },
        {
          type: 'icon-button',
          id: 'slides-underline',
          label: 'Underline',
          iconSvg: SVG_UNDERLINE,
          activeWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).underline),
          onClick: actions.onToggleUnderline,
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-align-left',
          label: 'Align Left',
          iconSvg: SVG_ALIGN_LEFT,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).alignment === 'left',
          onClick: () => actions.onAlignmentChange('left'),
        },
        {
          type: 'icon-button',
          id: 'slides-align-center',
          label: 'Align Center',
          iconSvg: SVG_ALIGN_CENTER,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).alignment === 'center',
          onClick: () => actions.onAlignmentChange('center'),
        },
        {
          type: 'icon-button',
          id: 'slides-align-right',
          label: 'Align Right',
          iconSvg: SVG_ALIGN_RIGHT,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).alignment === 'right',
          onClick: () => actions.onAlignmentChange('right'),
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-list-none',
          label: 'No List',
          iconSvg: SVG_LIST_NONE,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).listType === 'none',
          onClick: () => actions.onListChange('none'),
        },
        {
          type: 'icon-button',
          id: 'slides-list-bullet',
          label: 'Bulleted List',
          iconSvg: SVG_LIST_BULLET,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).listType === 'bullet',
          onClick: () => actions.onListChange('bullet'),
        },
        {
          type: 'icon-button',
          id: 'slides-list-numbered',
          label: 'Numbered List',
          iconSvg: SVG_LIST_NUMBERED,
          activeWhen: (ctx) => (ctx as SlidesToolbarContext).listType === 'decimal',
          onClick: () => actions.onListChange('decimal'),
        },
        {
          type: 'icon-button',
          id: 'slides-indent',
          label: 'Indent',
          iconSvg: SVG_INDENT,
          onClick: actions.onIndentList,
        },
        {
          type: 'icon-button',
          id: 'slides-outdent',
          label: 'Outdent',
          iconSvg: SVG_OUTDENT,
          onClick: actions.onOutdentList,
        },
      ],
    },
    // ── Table section (visible when a table shape is selected) ────────────
    {
      id: 'slides-table',
      title: 'Table',
      visibleWhen: (ctx) => Boolean((ctx as SlidesToolbarContext).isTableSelected),
      items: [
        {
          type: 'color-picker',
          id: 'slides-table-border-color',
          iconSvg: SVG_BORDER_COLOR,
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).tableBorderColor,
          themeColorsFrom: (ctx) => (ctx as SlidesToolbarContext).themeColors ?? null,
          onChange: (value) => shapeActions.onTableBorderColorChange(value),
        },
        {
          type: 'select',
          id: 'slides-table-border-style',
          options: [
            { value: 'solid', label: 'Solid Border' },
            { value: 'dashed', label: 'Dashed Border' },
            { value: 'dotted', label: 'Dotted Border' },
            { value: 'none', label: 'No Border' },
          ],
          valueFrom: (ctx) => (ctx as SlidesToolbarContext).tableBorderStyle,
          onChange: (value) => shapeActions.onTableBorderStyleChange(value as 'solid' | 'dashed' | 'dotted' | 'none'),
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-insert-row',
          label: 'Add Row',
          iconSvg: SVG_TABLE_ROW_ADD,
          onClick: () => shapeActions.onInsertTableRow(),
        },
        {
          type: 'icon-button',
          id: 'slides-delete-row',
          label: 'Remove Row',
          iconSvg: SVG_TABLE_ROW_DELETE,
          onClick: () => shapeActions.onDeleteTableRow(),
        },
        {
          type: 'icon-button',
          id: 'slides-insert-col',
          label: 'Add Column',
          iconSvg: SVG_TABLE_COL_ADD,
          onClick: () => shapeActions.onInsertTableColumn(),
        },
        {
          type: 'icon-button',
          id: 'slides-delete-col',
          label: 'Remove Column',
          iconSvg: SVG_TABLE_COL_DELETE,
          onClick: () => shapeActions.onDeleteTableColumn(),
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-merge-cells',
          label: 'Merge Cells',
          iconSvg: SVG_TABLE_MERGE,
          disabledWhen: (ctx) => !Boolean((ctx as SlidesToolbarContext).tableMultiCellSelected),
          onClick: () => shapeActions.onMergeTableCells(),
        },
        {
          type: 'icon-button',
          id: 'slides-unmerge-cell',
          label: 'Unmerge Cell',
          iconSvg: SVG_TABLE_UNMERGE,
          disabledWhen: (ctx) => !Boolean((ctx as SlidesToolbarContext).tableAnchorIsMerged),
          onClick: () => shapeActions.onUnmergeTableCells(),
        },
        {
          type: 'icon-button',
          id: 'slides-merge-rows',
          label: 'Merge Rows',
          iconSvg: SVG_TABLE_MERGE_ROWS,
          disabledWhen: (ctx) => !Boolean((ctx as SlidesToolbarContext).tableMultiRowSelected),
          onClick: () => shapeActions.onMergeTableRows(),
        },
        {
          type: 'icon-button',
          id: 'slides-merge-cols',
          label: 'Merge Columns',
          iconSvg: SVG_TABLE_MERGE_COLS,
          disabledWhen: (ctx) => !Boolean((ctx as SlidesToolbarContext).tableMultiColSelected),
          onClick: () => shapeActions.onMergeTableColumns(),
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-select-row',
          label: 'Select Row',
          iconSvg: SVG_TABLE_SELECT_ROW,
          onClick: () => shapeActions.onSelectTableRow(),
        },
        {
          type: 'icon-button',
          id: 'slides-select-col',
          label: 'Select Column',
          iconSvg: SVG_TABLE_SELECT_COL,
          onClick: () => shapeActions.onSelectTableColumn(),
        },
        { type: 'separator' },
        {
          type: 'icon-button',
          id: 'slides-table-design',
          label: 'Table Design',
          iconSvg: SVG_TABLE_DESIGN,
          onClick: () => shapeActions.onTableDesign(),
        },
        { type: 'separator' },
        {
          type: 'button',
          id: 'slides-delete-table',
          label: '🗑 Table',
          title: 'Delete Table',
          onClick: shapeActions.onDeleteShape,
        },
      ],
    },
  ];
}

export function buildSlidesRibbonTabs(
  actions: ISlidesToolbarActions,
  shapeActions: ISlidesShapeActions,
): RibbonTabDef[] {
  const sections = buildSlidesToolbarSections(actions, shapeActions);
  const byId = new Map(sections.map((section) => [section.id, section]));

  const insert = byId.get('slides-insert');
  const design = byId.get('slides-design');
  const text = byId.get('slides-text');
  const windowsMl = byId.get('slides-windows-ml');
  const shape = byId.get('slides-shape');
  const table = byId.get('slides-table');

  if (!insert || !design || !text || !windowsMl || !shape || !table) return [];

  return [
    {
      id: 'slides-home-tab',
      title: 'Home',
      groups: [
        {
          id: 'slides-home-text',
          title: text.title,
          items: text.items,
          priority: 10,
          visibleWhen: text.visibleWhen,
        },
        {
          id: 'slides-home-ai',
          title: windowsMl.title,
          items: windowsMl.items,
          priority: 5,
          visibleWhen: windowsMl.visibleWhen,
        },
      ],
    },
    {
      id: 'slides-insert-tab',
      title: 'Insert',
      groups: [
        {
          id: 'slides-insert-group',
          title: insert.title,
          items: insert.items,
          priority: 10,
        },
      ],
    },
    {
      id: 'slides-design-tab',
      title: 'Design',
      groups: [
        {
          id: 'slides-design-group',
          title: design.title,
          items: design.items,
          priority: 10,
        },
      ],
    },
    {
      id: 'slides-shape-tab',
      title: 'Shape',
      contextual: true,
      visibleWhen: (ctx) => {
        const slidesCtx = ctx as SlidesToolbarContext;
        return Boolean(slidesCtx.hasShapeSelected && !slidesCtx.isTableSelected);
      },
      groups: [
        {
          id: 'slides-shape-group',
          title: shape.title,
          items: shape.items,
          priority: 90,
          visibleWhen: shape.visibleWhen,
        },
      ],
    },
    {
      id: 'slides-table-tab',
      title: 'Table',
      contextual: true,
      visibleWhen: table.visibleWhen,
      groups: [
        {
          id: 'slides-table-group',
          title: table.title,
          items: table.items,
          priority: 90,
          visibleWhen: table.visibleWhen,
        },
      ],
    },
  ];
}
