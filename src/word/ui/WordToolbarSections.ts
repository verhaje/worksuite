// WordToolbarSections.ts — Toolbar structure and context for Word app.

import { TOOLBAR_FONT_OPTIONS } from '@/shared/fonts';
import {
  SVG_BOLD, SVG_ITALIC, SVG_UNDERLINE, SVG_STRIKETHROUGH,
  SVG_SUBSCRIPT, SVG_SUPERSCRIPT,
  SVG_ALIGN_LEFT, SVG_ALIGN_CENTER, SVG_ALIGN_RIGHT, SVG_ALIGN_JUSTIFY,
  SVG_LIST_NONE, SVG_LIST_BULLET, SVG_LIST_NUMBERED,
  SVG_INDENT, SVG_OUTDENT, SVG_IMAGE, SVG_LINK, SVG_PAGE_NUMBER, SVG_TOC, SVG_COMMENT,
  SVG_MARKER_COLOR, SVG_SHAPES, SVG_CHART, SVG_TABLE_INSERT,
  SVG_PRINT, SVG_PRESENT, SVG_CAST, SVG_SETTINGS, SVG_SPELLING,
  SVG_TABLE_ROW_ADD, SVG_TABLE_ROW_DELETE, SVG_TABLE_COL_ADD, SVG_TABLE_COL_DELETE,
  SVG_TABLE_MERGE, SVG_TABLE_UNMERGE, SVG_TABLE_DESIGN, SVG_BORDER_COLOR, SVG_BORDER_STYLE,
} from '@/shared/ui/ToolbarIcons';
import type { RibbonTabDef, ToolbarContext } from '@/shared/ui/Toolbar';
import type { HeaderStyleLevel, ParagraphAlignment, ParagraphListType } from '../interfaces';
import type { INamedStyle } from '../interfaces/INamedStyle';

// ── Context ───────────────────────────────────────────────────────────────────

export interface WordToolbarContext extends ToolbarContext {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  subscript: boolean;
  superscript: boolean;
  fontFamily: string;
  fontSize: string;
  color: string;
  highlightColor: string;
  headerLevel: HeaderStyleLevel | '';
  alignment: ParagraphAlignment | '';
  listType: ParagraphListType | '';
  hasShapeSelected?: boolean;
  shapeFillColor?: string;
  shapeStrokeColor?: string;
  shapeStrokeStyle?: 'none' | 'solid' | 'dash' | 'dot';
  isInsideTable: boolean;
  tableMultiCellSelected: boolean;
  tableAnchorIsMerged: boolean;
  tableBorderColor: string;
  tableBorderStyle: 'solid' | 'dashed' | 'dotted' | 'none';
  themeColors?: Record<string, string> | null;
  namedStyles?: INamedStyle[];
  currentStyleId?: string;
  columnCount?: number;
  columnGapPx?: number;
  columnSeparator?: boolean;
  windowsMlSupported: boolean;
  windowsMlHardwareAvailable: boolean;
  wordCount?: number;
  characterCount?: number;
}

export const DEFAULT_WORD_CONTEXT: WordToolbarContext = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  subscript: false,
  superscript: false,
  fontFamily: 'Calibri',
  fontSize: '11pt',
  color: '#000000',
  highlightColor: '',
  headerLevel: 'normal',
  alignment: 'left',
  listType: 'none',
  hasShapeSelected: false,
  shapeFillColor: '#60a5fa',
  shapeStrokeColor: '#1e40af',
  shapeStrokeStyle: 'solid',
  isInsideTable: false,
  tableMultiCellSelected: false,
  tableAnchorIsMerged: false,
  tableBorderColor: '#111827',
  tableBorderStyle: 'solid',
  windowsMlSupported: false,
  windowsMlHardwareAvailable: true,
  wordCount: 0,
  characterCount: 0,
};

// ── Actions ───────────────────────────────────────────────────────────────────

export interface IWordToolbarActions {
  onToggleStyle: (style: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'subscript' | 'superscript') => void;
  onFontFamilyChange: (fontFamily: string) => void;
  onFontFamilyPreview: (fontFamily: string) => void;
  onFontSizeChange: (fontSize: string) => void;
  onFontSizePreview: (fontSize: string) => void;
  onFontColorChange: (color: string) => void;
  onFontColorPreview: (color: string) => void;
  onHighlightColorChange: (color: string) => void;
  onHighlightColorPreview: (color: string) => void;
  onClearRunPreview: () => void;
  onHeaderLevelChange: (level: HeaderStyleLevel) => void;
  onParagraphAlignmentChange: (alignment: ParagraphAlignment) => void;
  onParagraphListChange: (listType: ParagraphListType) => void;
  onIndentListLevel: () => void;
  onOutdentListLevel: () => void;
  onInsertImage: () => void;
  onInsertPageNumber: () => void;
  onInsertTableOfContents: () => void;
  onInsertComment: () => void;
  onInsertShape: () => void;
  onInsertChart: () => void;
  onAddHyperlink: () => void;
  onInsertTableRow: () => void;
  onDeleteTableRow: () => void;
  onInsertTableCell: () => void;
  onDeleteTableCell: () => void;
  onInsertTableWithSize: (rows: number, cols: number) => void;
  onInsertCoverPage: () => void;
  onMergeTableCells: () => void;
  onUnmergeTableCell: () => void;
  onTableDesign: () => void;
  onTableBorderColorChange: (color: string) => void;
  onTableBorderStyleChange: (style: 'solid' | 'dashed' | 'dotted' | 'none') => void;
  onDeleteTable: () => void;
  onShapeFillColorChange: (color: string) => void;
  onShapeFillColorPreview: (color: string) => void;
  onShapeStrokeColorChange: (color: string) => void;
  onShapeStrokeColorPreview: (color: string) => void;
  onShapeStrokeStyleChange: (style: 'none' | 'solid' | 'dash' | 'dot') => void;
  onOpenSpellingLanguageDialog: () => void;
  onApplyNamedStyle: (styleId: string) => void;
  onOpenStyleEditor: () => void;
  onSetSectionColumns: (count: number, gapPx?: number, separator?: boolean) => void;
  onOpenColumnProperties: () => void;
  onInsertLineBreak: () => void;
  onSaveDocument: () => void;
  onEditDocumentProperties: () => void;
  onWindowsMlSummary: () => void;
}

// ── Sections (legacy flat structure) ─────────────────────────────────────────

function textFormattingSection(actions: IWordToolbarActions) {
  return {
    id: 'word-text',
    title: 'Text',
    items: [
      {
        type: 'icon-button' as const,
        id: 'word-bold',
        label: 'Bold',
        iconSvg: SVG_BOLD,
        onClick: () => actions.onToggleStyle('bold'),
        activeWhen: (ctx: WordToolbarContext) => ctx.bold,
      },
      {
        type: 'icon-button' as const,
        id: 'word-italic',
        label: 'Italic',
        iconSvg: SVG_ITALIC,
        onClick: () => actions.onToggleStyle('italic'),
        activeWhen: (ctx: WordToolbarContext) => ctx.italic,
      },
      {
        type: 'icon-button' as const,
        id: 'word-underline',
        label: 'Underline',
        iconSvg: SVG_UNDERLINE,
        onClick: () => actions.onToggleStyle('underline'),
        activeWhen: (ctx: WordToolbarContext) => ctx.underline,
      },
      {
        type: 'icon-button' as const,
        id: 'word-strikethrough',
        label: 'Strikethrough',
        iconSvg: SVG_STRIKETHROUGH,
        onClick: () => actions.onToggleStyle('strikethrough'),
        activeWhen: (ctx: WordToolbarContext) => ctx.strikethrough,
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-subscript',
        label: 'Subscript',
        iconSvg: SVG_SUBSCRIPT,
        onClick: () => actions.onToggleStyle('subscript'),
        activeWhen: (ctx: WordToolbarContext) => ctx.subscript,
      },
      {
        type: 'icon-button' as const,
        id: 'word-superscript',
        label: 'Superscript',
        iconSvg: SVG_SUPERSCRIPT,
        onClick: () => actions.onToggleStyle('superscript'),
        activeWhen: (ctx: WordToolbarContext) => ctx.superscript,
      },
      { type: 'separator' as const },
      {
        type: 'select' as const,
        id: 'word-font-family',
        groupLabel: 'Font',
        options: TOOLBAR_FONT_OPTIONS,
        previewMode: 'font-family' as const,
        valueFrom: (ctx: WordToolbarContext) => ctx.fontFamily,
        onPreview: (value) => actions.onFontFamilyPreview(value),
        onBlur: () => actions.onClearRunPreview(),
        onChange: (value) => actions.onFontFamilyChange(value),
      },
      {
        type: 'select' as const,
        id: 'word-font-size',
        groupLabel: 'Size',
        options: [
          { value: '8pt', label: '8' },
          { value: '9pt', label: '9' },
          { value: '10pt', label: '10' },
          { value: '11pt', label: '11' },
          { value: '12pt', label: '12' },
          { value: '14pt', label: '14' },
          { value: '16pt', label: '16' },
          { value: '18pt', label: '18' },
          { value: '20pt', label: '20' },
          { value: '22pt', label: '22' },
          { value: '24pt', label: '24' },
          { value: '26pt', label: '26' },
          { value: '28pt', label: '28' },
          { value: '36pt', label: '36' },
          { value: '48pt', label: '48' },
          { value: '72pt', label: '72' },
        ],
        previewMode: 'font-size' as const,
        valueFrom: (ctx: WordToolbarContext) => ctx.fontSize,
        onPreview: (value) => actions.onFontSizePreview(value),
        onBlur: () => actions.onClearRunPreview(),
        onChange: (value) => actions.onFontSizeChange(value),
      },
      { type: 'separator' as const },
      {
        type: 'color-picker' as const,
        id: 'word-font-color',
        groupLabel: 'Color',
        valueFrom: (ctx: WordToolbarContext) => ctx.color,
        themeColorsFrom: (ctx: WordToolbarContext) => ctx.themeColors ?? null,
        onPreview: (color) => actions.onFontColorPreview(color),
        onChange: (color) => actions.onFontColorChange(color),
      },
      {
        type: 'color-picker' as const,
        id: 'word-highlight-color',
        groupLabel: 'Highlight',
        iconSvg: SVG_MARKER_COLOR,
        valueFrom: (ctx: WordToolbarContext) => ctx.highlightColor,
        themeColorsFrom: (ctx: WordToolbarContext) => ctx.themeColors ?? null,
        onPreview: (color) => actions.onHighlightColorPreview(color),
        onChange: (color) => actions.onHighlightColorChange(color),
      },
    ],
  };
}

function paragraphSection(actions: IWordToolbarActions) {
  return {
    id: 'word-paragraph',
    title: 'Paragraph',
    items: [
      {
        type: 'select' as const,
        id: 'word-header-level',
        groupLabel: 'Style',
        options: [
          { value: 'normal', label: 'Normal' },
          { value: 'heading1', label: 'Heading 1' },
          { value: 'heading2', label: 'Heading 2' },
          { value: 'heading3', label: 'Heading 3' },
        ],
        previewMode: 'header-style' as const,
        valueFrom: (ctx: WordToolbarContext) => ctx.headerLevel || 'normal',
        onChange: (value) => actions.onHeaderLevelChange(value as HeaderStyleLevel),
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-align-left',
        label: 'Align Left',
        iconSvg: SVG_ALIGN_LEFT,
        onClick: () => actions.onParagraphAlignmentChange('left'),
        activeWhen: (ctx: WordToolbarContext) => ctx.alignment === 'left',
      },
      {
        type: 'icon-button' as const,
        id: 'word-align-center',
        label: 'Align Center',
        iconSvg: SVG_ALIGN_CENTER,
        onClick: () => actions.onParagraphAlignmentChange('center'),
        activeWhen: (ctx: WordToolbarContext) => ctx.alignment === 'center',
      },
      {
        type: 'icon-button' as const,
        id: 'word-align-right',
        label: 'Align Right',
        iconSvg: SVG_ALIGN_RIGHT,
        onClick: () => actions.onParagraphAlignmentChange('right'),
        activeWhen: (ctx: WordToolbarContext) => ctx.alignment === 'right',
      },
      {
        type: 'icon-button' as const,
        id: 'word-align-justify',
        label: 'Justify',
        iconSvg: SVG_ALIGN_JUSTIFY,
        onClick: () => actions.onParagraphAlignmentChange('justify'),
        activeWhen: (ctx: WordToolbarContext) => ctx.alignment === 'justify',
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-list-none',
        label: 'No List',
        iconSvg: SVG_LIST_NONE,
        onClick: () => actions.onParagraphListChange('none'),
        activeWhen: (ctx: WordToolbarContext) => ctx.listType === 'none',
      },
      {
        type: 'icon-button' as const,
        id: 'word-list-bullet',
        label: 'Bullet List',
        iconSvg: SVG_LIST_BULLET,
        onClick: () => actions.onParagraphListChange('bullet'),
        activeWhen: (ctx: WordToolbarContext) => ctx.listType === 'bullet',
      },
      {
        type: 'icon-button' as const,
        id: 'word-list-numbered',
        label: 'Numbered List',
        iconSvg: SVG_LIST_NUMBERED,
        onClick: () => actions.onParagraphListChange('decimal'),
        activeWhen: (ctx: WordToolbarContext) => ctx.listType === 'decimal',
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-indent',
        label: 'Increase Indent',
        iconSvg: SVG_INDENT,
        onClick: () => actions.onIndentListLevel(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-outdent',
        label: 'Decrease Indent',
        iconSvg: SVG_OUTDENT,
        onClick: () => actions.onOutdentListLevel(),
      },
    ],
  };
}

function insertSection(actions: IWordToolbarActions) {
  return {
    id: 'word-insert',
    title: 'Insert',
    items: [
      {
        type: 'table-picker' as const,
        id: 'word-insert-table',
        label: 'Insert Table',
        iconSvg: SVG_TABLE_INSERT,
        maxRows: 8,
        maxCols: 8,
        onChange: (rows, cols) => actions.onInsertTableWithSize(rows, cols),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-image',
        label: 'Insert Image',
        iconSvg: SVG_IMAGE,
        onClick: () => actions.onInsertImage(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-page-number',
        label: 'Insert Page Number',
        iconSvg: SVG_PAGE_NUMBER,
        onClick: () => actions.onInsertPageNumber(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-toc',
        label: 'Table of Contents',
        iconSvg: SVG_TOC,
        onClick: () => actions.onInsertTableOfContents(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-comment',
        label: 'Insert Comment',
        iconSvg: SVG_COMMENT,
        onClick: () => actions.onInsertComment(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-shape',
        label: 'Insert Shape',
        iconSvg: SVG_SHAPES,
        onClick: () => actions.onInsertShape(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-chart',
        label: 'Insert Chart',
        iconSvg: SVG_CHART,
        onClick: () => actions.onInsertChart(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-insert-link',
        label: 'Insert Hyperlink',
        iconSvg: SVG_LINK,
        onClick: () => actions.onAddHyperlink(),
      },
    ],
  };
}

function tableSection(actions: IWordToolbarActions) {
  return {
    id: 'word-table',
    title: 'Table',
    visibleWhen: (ctx: WordToolbarContext) => ctx.isInsideTable,
    items: [
      {
        type: 'icon-button' as const,
        id: 'word-table-insert-row',
        label: 'Insert Row',
        iconSvg: SVG_TABLE_ROW_ADD,
        onClick: () => actions.onInsertTableRow(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-table-delete-row',
        label: 'Delete Row',
        iconSvg: SVG_TABLE_ROW_DELETE,
        onClick: () => actions.onDeleteTableRow(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-table-insert-cell',
        label: 'Insert Cell',
        iconSvg: SVG_TABLE_COL_ADD,
        onClick: () => actions.onInsertTableCell(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-table-delete-cell',
        label: 'Delete Cell',
        iconSvg: SVG_TABLE_COL_DELETE,
        onClick: () => actions.onDeleteTableCell(),
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-table-merge',
        label: 'Merge Cells',
        iconSvg: SVG_TABLE_MERGE,
        onClick: () => actions.onMergeTableCells(),
        disabledWhen: (ctx: WordToolbarContext) => !ctx.tableMultiCellSelected,
      },
      {
        type: 'icon-button' as const,
        id: 'word-table-unmerge',
        label: 'Unmerge Cell',
        iconSvg: SVG_TABLE_UNMERGE,
        onClick: () => actions.onUnmergeTableCell(),
        disabledWhen: (ctx: WordToolbarContext) => !ctx.tableAnchorIsMerged,
      },
      { type: 'separator' as const },
      {
        type: 'icon-button' as const,
        id: 'word-table-design',
        label: 'Table Design',
        iconSvg: SVG_TABLE_DESIGN,
        onClick: () => actions.onTableDesign(),
      },
      {
        type: 'color-picker' as const,
        id: 'word-table-border-color',
        groupLabel: 'Border',
        iconSvg: SVG_BORDER_COLOR,
        valueFrom: (ctx: WordToolbarContext) => ctx.tableBorderColor,
        onChange: (color) => actions.onTableBorderColorChange(color),
      },
      {
        type: 'select' as const,
        id: 'word-table-border-style',
        groupLabel: 'Border Style',
        options: [
          { value: 'solid', label: 'Solid' },
          { value: 'dashed', label: 'Dashed' },
          { value: 'dotted', label: 'Dotted' },
          { value: 'none', label: 'None' },
        ],
        valueFrom: (ctx: WordToolbarContext) => ctx.tableBorderStyle,
        onChange: (value) => actions.onTableBorderStyleChange(value as any),
      },
    ],
  };
}

function shapeSection(actions: IWordToolbarActions) {
  return {
    id: 'word-shape',
    title: 'Shape',
    visibleWhen: (ctx: WordToolbarContext) => Boolean(ctx.hasShapeSelected),
    items: [
      {
        type: 'color-picker' as const,
        id: 'word-shape-fill',
        groupLabel: 'Fill',
        valueFrom: (ctx: WordToolbarContext) => ctx.shapeFillColor ?? '#60a5fa',
        themeColorsFrom: (ctx: WordToolbarContext) => ctx.themeColors ?? null,
        onPreview: (color) => actions.onShapeFillColorPreview(color),
        onChange: (color) => actions.onShapeFillColorChange(color),
      },
      {
        type: 'color-picker' as const,
        id: 'word-shape-stroke',
        groupLabel: 'Stroke',
        valueFrom: (ctx: WordToolbarContext) => ctx.shapeStrokeColor ?? '#1e40af',
        themeColorsFrom: (ctx: WordToolbarContext) => ctx.themeColors ?? null,
        onPreview: (color) => actions.onShapeStrokeColorPreview(color),
        onChange: (color) => actions.onShapeStrokeColorChange(color),
      },
      {
        type: 'select' as const,
        id: 'word-shape-stroke-style',
        groupLabel: 'Stroke Style',
        options: [
          { value: 'solid', label: 'Solid' },
          { value: 'dash', label: 'Dashed' },
          { value: 'dot', label: 'Dotted' },
          { value: 'none', label: 'None' },
        ],
        valueFrom: (ctx: WordToolbarContext) => ctx.shapeStrokeStyle ?? 'solid',
        onChange: (value) => actions.onShapeStrokeStyleChange(value as any),
      },
    ],
  };
}

function toolsSection(actions: IWordToolbarActions) {
  return {
    id: 'word-tools',
    title: 'Tools',
    items: [
      {
        type: 'icon-button' as const,
        id: 'word-spelling',
        label: 'Spelling & Language',
        iconSvg: SVG_SPELLING,
        onClick: () => actions.onOpenSpellingLanguageDialog(),
      },
      {
        type: 'icon-button' as const,
        id: 'word-properties',
        label: 'Document Properties',
        iconSvg: SVG_SETTINGS,
        onClick: () => actions.onEditDocumentProperties(),
      },
    ],
  };
}

// ── Ribbon Tabs ───────────────────────────────────────────────────────────────

export function buildWordRibbonTabs(actions: IWordToolbarActions): RibbonTabDef[] {
  return [
    {
      id: 'word-home',
      title: 'Home',
      groups: [
        {
          id: 'word-home-text',
          title: 'Font',
          priority: 10,
          items: textFormattingSection(actions).items,
        },
        {
          id: 'word-home-paragraph',
          title: 'Paragraph',
          priority: 20,
          items: paragraphSection(actions).items,
        },
      ],
    },
    {
      id: 'word-insert-tab',
      title: 'Insert',
      groups: [
        {
          id: 'word-insert-objects',
          title: 'Insert',
          priority: 10,
          items: insertSection(actions).items,
        },
      ],
    },
    {
      id: 'word-table-tab',
      title: 'Table',
      contextual: true,
      visibleWhen: (ctx: WordToolbarContext) => ctx.isInsideTable,
      groups: [
        {
          id: 'word-table-tools',
          title: 'Table Tools',
          priority: 10,
          items: tableSection(actions).items,
        },
      ],
    },
    {
      id: 'word-shape-tab',
      title: 'Shape',
      contextual: true,
      visibleWhen: (ctx: WordToolbarContext) => Boolean(ctx.hasShapeSelected),
      groups: [
        {
          id: 'word-shape-format',
          title: 'Shape Format',
          priority: 10,
          items: shapeSection(actions).items,
        },
      ],
    },
    {
      id: 'word-review-tab',
      title: 'Review',
      groups: [
        {
          id: 'word-review-tools',
          title: 'Proofing',
          priority: 10,
          items: toolsSection(actions).items,
        },
      ],
    },
  ];
}
