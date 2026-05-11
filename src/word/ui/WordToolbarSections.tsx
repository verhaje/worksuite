// WordToolbarSections.ts — Section definitions and context builder for the Word app toolbar.
//
// Consumed by DocumentViewer which instantiates the shared Toolbar with these sections.
// All Word-specific action callbacks are injected via IWordToolbarActions.

import { TOOLBAR_FONT_OPTIONS } from '@/shared/fonts';
import { HeaderStyleLevel, InlineStyleCommand, ParagraphAlignment, ParagraphListType } from '../interfaces';
import type { INamedStyle } from '../interfaces/INamedStyle';
import type { RibbonTabDef, ToolbarContext, ToolbarSectionDef } from '@/shared/ui/Toolbar';
import {
  SVG_BOLD, SVG_ITALIC, SVG_UNDERLINE, SVG_SHAPES, SVG_IMAGE, SVG_CHART,
  SVG_ALIGN_LEFT, SVG_ALIGN_CENTER, SVG_ALIGN_RIGHT, SVG_ALIGN_JUSTIFY,
  SVG_LIST_NONE, SVG_LIST_BULLET, SVG_LIST_NUMBERED,
  SVG_INDENT, SVG_OUTDENT, SVG_TABLE_INSERT, SVG_TABLE_MERGE, SVG_TABLE_UNMERGE,
  SVG_MARKER_COLOR, SVG_LINK, SVG_FILL_COLOR, SVG_BORDER_COLOR,
  SVG_TABLE_ROW_ADD, SVG_TABLE_ROW_DELETE, SVG_TABLE_COL_ADD, SVG_TABLE_COL_DELETE, SVG_TABLE_DESIGN, SVG_SPELLING,
  SVG_SAVE, SVG_LINE_BREAK,
} from '@/shared/ui/ToolbarIcons';

// ── Inline SVG icons (local — not exported to other apps) ────────────────────

const SVG_DOCUMENT_PROPERTIES = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8"/><path d="M8 12h8"/><path d="M8 16h5"/><path d="M17.5 6.5l1 1"/><path d="M15.5 18.5l4-4-2-2-4 4-.5 2.5z"/></svg>`;

const SVG_COLUMN_SETTINGS = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="7" height="16" rx="1"/><rect x="14" y="4" width="7" height="16" rx="1"/><circle cx="17" cy="20" r="3" fill="currentColor" stroke="none"/><path d="M15.5 20h3m-1.5-1.5v3" stroke="white" stroke-width="1.2"/></svg>`;



// ── Context shape ─────────────────────────────────────────────────────────────

export interface WordToolbarContext extends ToolbarContext {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  hasShapeSelected: boolean;
  shapeFillColor: string;
  shapeStrokeColor: string;
  shapeStrokeStyle: string;
  fontFamily: string;
  fontSize: string;
  color: string;
  highlightColor: string;
  headerLevel: HeaderStyleLevel | '';
  alignment: ParagraphAlignment | '';
  listType: ParagraphListType | '';
  isInsideTable: boolean;
  /** True when more than one table cell is selected (enables Merge button). */
  tableMultiCellSelected: boolean;
  /** True when the selected cell is already merged (enables Unmerge button). */
  tableAnchorIsMerged: boolean;
  /** Optional theme colours keyed by OOXML names (dk1, lt1, accent1…6, etc.). */
  themeColors?: Record<string, string> | null;
  /** Active border color for table toolbar controls. */
  tableBorderColor: string;
  /** Active border style for table toolbar controls. */
  tableBorderStyle: 'solid' | 'dashed' | 'dotted' | 'none';
  /** Named styles from the loaded document, used for the style picker. */
  namedStyles?: INamedStyle[];
  /** w:styleId of the currently selected paragraph's named style. */
  currentStyleId?: string;
  /** Number of columns for the current section. */
  columnCount?: number;
  /** Column gap in pixels for the current section. */
  columnGapPx?: number;
  /** Whether to show a vertical separator line between columns. */
  columnSeparator?: boolean;
  /** True when Windows ML is supported in the desktop runtime. */
  windowsMlSupported: boolean;
  /** True when Windows ML hardware acceleration is available on the device. */
  windowsMlHardwareAvailable: boolean;
}

export const DEFAULT_WORD_CONTEXT: WordToolbarContext = {
  bold: false,
  italic: false,
  underline: false,
  hasShapeSelected: false,
  shapeFillColor: '#3b82f6',
  shapeStrokeColor: '#1e40af',
  shapeStrokeStyle: 'solid',
  fontFamily: 'Calibri',
  fontSize: '11pt',
  color: '#000000',
  highlightColor: '',
  headerLevel: 'normal',
  alignment: 'left',
  listType: 'none',
  isInsideTable: false,
  tableMultiCellSelected: false,
  tableAnchorIsMerged: false,
  tableBorderColor: '#111827',
  tableBorderStyle: 'solid',
  columnCount: 1,
  columnGapPx: 36,
  columnSeparator: false,
  windowsMlSupported: false,
  windowsMlHardwareAvailable: true,
};

// ── Action interface ──────────────────────────────────────────────────────────

export interface IWordToolbarActions {
  onToggleStyle: (style: InlineStyleCommand) => void;
  onFontFamilyChange: (fontFamily: string) => void;
  onFontFamilyPreview: (fontFamily: string) => void;
  onFontSizeChange: (fontSize: string) => void;
  onFontSizePreview: (fontSize: string) => void;
  onFontColorChange: (color: string) => void;
  onFontColorPreview: (color: string) => void;
  onHighlightColorChange: (color: string) => void;
  onHighlightColorPreview: (color: string) => void;
  onHeaderLevelChange: (level: HeaderStyleLevel) => void;
  onParagraphAlignmentChange: (alignment: ParagraphAlignment) => void;
  onParagraphListChange: (listType: ParagraphListType) => void;
  onIndentListLevel: () => void;
  onOutdentListLevel: () => void;
  onInsertImage: () => void;
  onInsertShape: () => void;
  onInsertChart: () => void;
  onAddHyperlink: () => void;
  onInsertTableRow: () => void;
  onDeleteTableRow: () => void;
  onInsertTableCell: () => void;
  onDeleteTableCell: () => void;
  /** Called when the user picks table dimensions from the grid picker. */
  onInsertTableWithSize: (rows: number, cols: number) => void;
  onInsertCoverPage: () => void;
  /** Merge the currently selected cells in the active table. */
  onMergeTableCells: () => void;
  /** Unmerge the currently selected (merged) cell. */
  onUnmergeTableCell: () => void;
  /** Open the table design/theme picker. */
  onTableDesign: () => void;
  /** Set border color for selected table cells. */
  onTableBorderColorChange: (color: string) => void;
  /** Set border style for selected table cells. */
  onTableBorderStyleChange: (style: 'solid' | 'dashed' | 'dotted' | 'none') => void;
  /** Delete the selected table. */
  onDeleteTable: () => void;
  onShapeFillColorChange: (color: string) => void;
  onShapeFillColorPreview: (color: string) => void;
  onShapeStrokeColorChange: (color: string) => void;
  onShapeStrokeColorPreview: (color: string) => void;
  onShapeStrokeStyleChange: (style: string) => void;
  /** Called to clear any in-flight preview styles on the selected runs. */
  onClearRunPreview: () => void;
  /** Opens the spelling language dialog. */
  onOpenSpellingLanguageDialog: () => void;
  /** Applies a named style (by styleId) to the selected paragraphs. */
  onApplyNamedStyle: (styleId: string) => void;
  /** Opens the Style Editor dialog. */
  onOpenStyleEditor: () => void;
  /** Sets the column count for the current section. */
  onSetSectionColumns: (count: number, gapPx?: number, separator?: boolean) => void;
  /** Opens the column properties dialog. */
  onOpenColumnProperties: () => void;
  /** Insert a line break at the current cursor position. */
  onInsertLineBreak: () => void;
  /** Save the document (triggers file download). */
  onSaveDocument: () => void;
  /** Opens a simple document properties editor. */
  onEditDocumentProperties: () => void;
  /** Summarize selected text with Windows ML. */
  onWindowsMlSummary: () => void;
}

// ── Section factories ─────────────────────────────────────────────────────────

/**
 * Returns all Word toolbar section definitions.
 * Pass the result directly to the Toolbar constructor.
 */
export function buildWordToolbarSections(actions: IWordToolbarActions): ToolbarSectionDef[] {
  return [
    textStyleSection(actions),
    paragraphSection(actions),
    insertSection(actions),
    windowsMlSection(actions),
    shapeSection(actions),
    tableSection(actions),
  ];
}

export function buildWordRibbonTabs(actions: IWordToolbarActions): RibbonTabDef[] {
  const sections = buildWordToolbarSections(actions);
  const byId = new Map(sections.map((section) => [section.id, section]));

  const text = byId.get('word-text-style');
  const paragraph = byId.get('word-paragraph');
  const insert = byId.get('word-insert');
  const windowsMl = byId.get('word-windows-ml');
  const shape = byId.get('word-shape');
  const table = byId.get('word-table');

  if (!text || !paragraph || !insert || !windowsMl || !shape || !table) return [];

  return [
    {
      id: 'word-home-tab',
      title: 'Home',
      groups: [
        { id: 'word-home-text', title: text.title, items: text.items, priority: 10 },
        { id: 'word-home-paragraph', title: paragraph.title, items: paragraph.items, priority: 20 },
        {
          id: 'word-home-ai',
          title: windowsMl.title,
          items: windowsMl.items,
          priority: 5,
          visibleWhen: windowsMl.visibleWhen,
        },
      ],
    },
    {
      id: 'word-insert-tab',
      title: 'Insert',
      groups: [
        { id: 'word-insert-group', title: insert.title, items: insert.items, priority: 10 },
      ],
    },
    {
      id: 'word-shape-tab',
      title: 'Shape',
      contextual: true,
      visibleWhen: shape.visibleWhen,
      groups: [
        {
          id: 'word-shape-group',
          title: shape.title,
          items: shape.items,
          priority: 90,
          visibleWhen: shape.visibleWhen,
        },
      ],
    },
    {
      id: 'word-table-tab',
      title: 'Table',
      contextual: true,
      visibleWhen: table.visibleWhen,
      groups: [
        {
          id: 'word-table-group',
          title: table.title,
          items: table.items,
          priority: 90,
          visibleWhen: table.visibleWhen,
        },
      ],
    },
  ];
}

function shapeSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-shape',
    title: 'Shape',
    visibleWhen: (ctx) => Boolean((ctx as WordToolbarContext).hasShapeSelected),
    items: [
      {
        type: 'color-picker',
        id: 'word-shape-fill',
        iconSvg: SVG_FILL_COLOR,
        valueFrom: (ctx) => (ctx as WordToolbarContext).shapeFillColor,
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (value) => a.onShapeFillColorPreview(value),
        onChange: (value) => a.onShapeFillColorChange(value),
      },
      {
        type: 'color-picker',
        id: 'word-shape-border-color',
        iconSvg: SVG_BORDER_COLOR,
        valueFrom: (ctx) => (ctx as WordToolbarContext).shapeStrokeColor,
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (value) => a.onShapeStrokeColorPreview(value),
        onChange: (value) => a.onShapeStrokeColorChange(value),
      },
      {
        type: 'select',
        id: 'word-shape-border-style',
        options: [
          { value: 'none', label: 'No Border' },
          { value: 'solid', label: 'Solid' },
          { value: 'dash', label: 'Dashed' },
          { value: 'dot', label: 'Dotted' },
        ],
        valueFrom: (ctx) => (ctx as WordToolbarContext).shapeStrokeStyle,
        onChange: (value) => a.onShapeStrokeStyleChange(value),
      },
    ],
  };
}

function textStyleSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-text-style',
    title: 'Text Style',
    items: [
      {
        type: 'select',
        id: 'word-font-family',
        previewMode: 'font-family',
        defaultValue: 'Calibri',
        options: TOOLBAR_FONT_OPTIONS,
        valueFrom: (ctx) => String(ctx.fontFamily ?? 'Calibri'),
        onChange: (value) => a.onFontFamilyChange(value),
        onPreview: (value) => a.onFontFamilyPreview(value),
        onBlur: () => a.onClearRunPreview(),
      },
      {
        type: 'select',
        id: 'word-font-size',
        previewMode: 'font-size',
        defaultValue: '11pt',
        options: [
          { value: '10pt', label: '10' },
          { value: '11pt', label: '11' },
          { value: '12pt', label: '12' },
          { value: '14pt', label: '14' },
          { value: '16pt', label: '16' },
          { value: '18pt', label: '18' },
          { value: '24pt', label: '24' },
          { value: '32pt', label: '32' },
        ],
        valueFrom: (ctx) => String(ctx.fontSize ?? '11pt'),
        onChange: (value) => a.onFontSizeChange(value),
        onPreview: (value) => a.onFontSizePreview(value),
        onBlur: () => a.onClearRunPreview(),
      },
      {
        type: 'color-picker',
        id: 'word-font-color',
        defaultValue: '#000000',
        valueFrom: (ctx) => String(ctx.color ?? '#000000'),
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (value) => a.onFontColorPreview(value),
        onChange: (value) => a.onFontColorChange(value),
      },
      {
        type: 'color-picker',
        id: 'word-highlight-color',
        defaultValue: '#ffff00',
        iconSvg: SVG_MARKER_COLOR,
        valueFrom: (ctx) => String(ctx.highlightColor || '#ffff00'),
        themeColorsFrom: (ctx) =>
          (ctx.themeColors as Record<string, string> | null | undefined) ?? null,
        onPreview: (value) => a.onHighlightColorPreview(value),
        onChange: (value) => a.onHighlightColorChange(value),
      },
      {
        type: 'icon-button',
        id: 'word-spelling-language',
        label: 'Spelling language',
        iconSvg: SVG_SPELLING,
        onClick: () => a.onOpenSpellingLanguageDialog(),
      },
      {
        type: 'icon-button',
        id: 'word-bold',
        label: 'B',
        noTooltip: true,
        iconSvg: SVG_BOLD,
        activeWhen: (ctx) => Boolean(ctx.bold),
        onClick: () => a.onToggleStyle('bold'),
      },
      {
        type: 'icon-button',
        id: 'word-italic',
        label: 'I',
        noTooltip: true,
        iconSvg: SVG_ITALIC,
        activeWhen: (ctx) => Boolean(ctx.italic),
        onClick: () => a.onToggleStyle('italic'),
      },
      {
        type: 'icon-button',
        id: 'word-underline',
        label: 'U',
        noTooltip: true,
        iconSvg: SVG_UNDERLINE,
        activeWhen: (ctx) => Boolean(ctx.underline),
        onClick: () => a.onToggleStyle('underline'),
      },
    ],
  };
}

function paragraphSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-paragraph',
    title: 'Paragraph',
    items: [
      {
        type: 'select',
        id: 'word-named-style',
        groupLabel: 'Style',
        defaultValue: '',
        optionsFrom: (ctx) => {
          const wctx = ctx as WordToolbarContext;
          const styles = wctx.namedStyles ?? [];
          const paraStyles = styles.filter((s) => s.type === 'paragraph' || !s.type);
          if (paraStyles.length === 0) {
            return [
              { value: 'normal', label: 'Normal' },
              { value: 'heading1', label: 'Heading 1' },
              { value: 'heading2', label: 'Heading 2' },
              { value: 'heading3', label: 'Heading 3' },
            ];
          }
          return paraStyles.map((s) => ({ value: s.id, label: s.name }));
        },
        valueFrom: (ctx) => String((ctx as WordToolbarContext).currentStyleId ?? ''),
        onChange: (value) => a.onApplyNamedStyle(value),
      },
      {
        type: 'icon-button',
        id: 'word-open-style-editor',
        label: 'Style Editor',
        iconSvg: '<svg viewBox="0 0 16 16" fill="currentColor"><path d="M2 2h12v2H2zm0 4h8v2H2zm0 4h10v2H2z"/></svg>',
        onClick: () => a.onOpenStyleEditor(),
      },
      {
        type: 'select',
        id: 'word-column-count',
        groupLabel: 'Columns',
        defaultValue: '1',
        options: [
          { value: '1', label: '1 column' },
          { value: '2', label: '2 columns' },
          { value: '3', label: '3 columns' },
        ],
        valueFrom: (ctx) => String((ctx as WordToolbarContext).columnCount ?? 1),
        onChange: (value) => a.onSetSectionColumns(parseInt(value, 10) || 1),
      },
      {
        type: 'icon-button',
        id: 'word-column-properties',
        label: 'More column options',
        iconSvg: SVG_COLUMN_SETTINGS,
        onClick: () => a.onOpenColumnProperties(),
      },
      {
        type: 'icon-button',
        id: 'word-align-left',
        label: 'Align Left',
        iconSvg: SVG_ALIGN_LEFT,
        activeWhen: (ctx) => (ctx as WordToolbarContext).alignment === 'left',
        onClick: () => a.onParagraphAlignmentChange('left'),
      },
      {
        type: 'icon-button',
        id: 'word-align-center',
        label: 'Align Center',
        iconSvg: SVG_ALIGN_CENTER,
        activeWhen: (ctx) => (ctx as WordToolbarContext).alignment === 'center',
        onClick: () => a.onParagraphAlignmentChange('center'),
      },
      {
        type: 'icon-button',
        id: 'word-align-right',
        label: 'Align Right',
        iconSvg: SVG_ALIGN_RIGHT,
        activeWhen: (ctx) => (ctx as WordToolbarContext).alignment === 'right',
        onClick: () => a.onParagraphAlignmentChange('right'),
      },
      {
        type: 'icon-button',
        id: 'word-align-justify',
        label: 'Align Justify',
        iconSvg: SVG_ALIGN_JUSTIFY,
        activeWhen: (ctx) => (ctx as WordToolbarContext).alignment === 'justify',
        onClick: () => a.onParagraphAlignmentChange('justify'),
      },
      {
        type: 'icon-button',
        id: 'word-list-none',
        label: 'No List',
        iconSvg: SVG_LIST_NONE,
        activeWhen: (ctx) => (ctx as WordToolbarContext).listType === 'none',
        onClick: () => a.onParagraphListChange('none'),
      },
      {
        type: 'icon-button',
        id: 'word-list-bullet',
        label: 'Bulleted List',
        iconSvg: SVG_LIST_BULLET,
        activeWhen: (ctx) => (ctx as WordToolbarContext).listType === 'bullet',
        onClick: () => a.onParagraphListChange('bullet'),
      },
      {
        type: 'icon-button',
        id: 'word-list-numbered',
        label: 'Numbered List',
        iconSvg: SVG_LIST_NUMBERED,
        activeWhen: (ctx) => (ctx as WordToolbarContext).listType === 'decimal',
        onClick: () => a.onParagraphListChange('decimal'),
      },
      {
        type: 'icon-button',
        id: 'word-indent',
        label: 'Indent List',
        iconSvg: SVG_INDENT,
        onClick: () => a.onIndentListLevel(),
      },
      {
        type: 'icon-button',
        id: 'word-outdent',
        label: 'Outdent List',
        iconSvg: SVG_OUTDENT,
        onClick: () => a.onOutdentListLevel(),
      },
    ],
  };
}

function insertSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-insert',
    title: 'Insert',
    items: [
      {
        type: 'icon-button',
        id: 'word-image',
        label: 'Insert Image',
        iconSvg: SVG_IMAGE,
        onClick: () => a.onInsertImage(),
      },
      {
        type: 'icon-button',
        id: 'word-insert-shape',
        label: 'Shapes',
        iconSvg: SVG_SHAPES,
        onClick: () => a.onInsertShape(),
      },
      {
        type: 'icon-button',
        id: 'word-insert-chart',
        label: 'Insert Chart',
        iconSvg: SVG_CHART,
        onClick: () => a.onInsertChart(),
      },
      {
        type: 'table-picker',
        id: 'word-insert-table',
        label: 'Insert Table',
        iconSvg: SVG_TABLE_INSERT,
        onChange: (rows, cols) => a.onInsertTableWithSize(rows, cols),
      },
      {
        type: 'icon-button',
        id: 'word-add-link',
        label: 'Insert link',
        iconSvg: SVG_LINK,
        onClick: () => a.onAddHyperlink(),
      },
      {
        type: 'icon-button',
        id: 'word-line-break',
        label: 'Line Break',
        iconSvg: SVG_LINE_BREAK,
        onClick: () => a.onInsertLineBreak(),
      },
      {
        type: 'icon-button',
        id: 'word-save-docx',
        label: 'Save .docx',
        iconSvg: SVG_SAVE,
        onClick: () => a.onSaveDocument(),
      },
      {
        type: 'icon-button',
        id: 'word-document-properties',
        label: 'Document properties',
        iconSvg: SVG_DOCUMENT_PROPERTIES,
        onClick: () => a.onEditDocumentProperties(),
      },
    ],
  };
}

function windowsMlSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-windows-ml',
    title: 'AI',
    visibleWhen: (ctx) => Boolean((ctx as WordToolbarContext).windowsMlSupported),
    items: [
      {
        type: 'button',
        id: 'word-windows-ml-summary',
        label: 'Summary',
        title: 'Summarize selected text',
        disabledWhen: (ctx) => !(ctx as WordToolbarContext).windowsMlHardwareAvailable,
        onClick: () => a.onWindowsMlSummary(),
      },
    ],
  };
}

function tableSection(a: IWordToolbarActions): ToolbarSectionDef {
  return {
    id: 'word-table',
    title: 'Table',
    visibleWhen: (ctx) => Boolean(ctx.isInsideTable),
    items: [
      {
        type: 'color-picker',
        id: 'word-table-border-color',
        iconSvg: SVG_BORDER_COLOR,
        valueFrom: (ctx) => (ctx as WordToolbarContext).tableBorderColor,
        themeColorsFrom: (ctx) => (ctx as WordToolbarContext).themeColors ?? null,
        onChange: (color) => a.onTableBorderColorChange(color),
      },
      {
        type: 'select',
        id: 'word-table-border-style',
        options: [
          { value: 'solid', label: 'Solid Border' },
          { value: 'dashed', label: 'Dashed Border' },
          { value: 'dotted', label: 'Dotted Border' },
          { value: 'none', label: 'No Border' },
        ],
        valueFrom: (ctx) => (ctx as WordToolbarContext).tableBorderStyle,
        onChange: (value) => a.onTableBorderStyleChange(value as 'solid' | 'dashed' | 'dotted' | 'none'),
      },
      { type: 'separator' },
      {
        type: 'icon-button',
        id: 'word-insert-row',
        label: 'Insert row after',
        iconSvg: SVG_TABLE_ROW_ADD,
        onClick: () => a.onInsertTableRow(),
      },
      {
        type: 'icon-button',
        id: 'word-insert-cell',
        label: 'Insert column after',
        iconSvg: SVG_TABLE_COL_ADD,
        onClick: () => a.onInsertTableCell(),
      },
      { type: 'separator' },
      {
        type: 'icon-button',
        id: 'word-merge-cells',
        label: 'Merge Cells',
        iconSvg: SVG_TABLE_MERGE,
        disabledWhen: (ctx) => !Boolean((ctx as WordToolbarContext).tableMultiCellSelected),
        onClick: () => a.onMergeTableCells(),
      },
      {
        type: 'icon-button',
        id: 'word-unmerge-cell',
        label: 'Unmerge Cell',
        iconSvg: SVG_TABLE_UNMERGE,
        disabledWhen: (ctx) => !Boolean((ctx as WordToolbarContext).tableAnchorIsMerged),
        onClick: () => a.onUnmergeTableCell(),
      },
      { type: 'separator' },
      {
        type: 'icon-button',
        id: 'word-table-design',
        label: 'Table Design',
        iconSvg: SVG_TABLE_DESIGN,
        onClick: () => a.onTableDesign(),
      },
      {
        type: 'button',
        id: 'word-delete-table',
        label: 'Delete Table',
        onClick: () => a.onDeleteTable(),
      },
    ],
  };
}
