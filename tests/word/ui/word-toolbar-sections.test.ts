import { describe, expect, it, vi } from 'vitest';
import {
  buildWordRibbonTabs,
  buildWordToolbarSections,
  DEFAULT_WORD_CONTEXT,
  type IWordToolbarActions,
  type WordToolbarContext,
} from '../../../src/word/ui/WordToolbarSections';
import type { ToolbarSelectDef } from '../../../src/shared/ui/Toolbar';
import type { INamedStyle } from '../../../src/word/interfaces/INamedStyle';

function createActions(): IWordToolbarActions {
  return {
    onToggleStyle: vi.fn(),
    onFontFamilyChange: vi.fn(),
    onFontFamilyPreview: vi.fn(),
    onFontSizeChange: vi.fn(),
    onFontSizePreview: vi.fn(),
    onFontColorChange: vi.fn(),
    onFontColorPreview: vi.fn(),
    onHighlightColorChange: vi.fn(),
    onHighlightColorPreview: vi.fn(),
    onHeaderLevelChange: vi.fn(),
    onParagraphAlignmentChange: vi.fn(),
    onParagraphListChange: vi.fn(),
    onIndentListLevel: vi.fn(),
    onOutdentListLevel: vi.fn(),
    onInsertImage: vi.fn(),
    onInsertShape: vi.fn(),
    onInsertChart: vi.fn(),
    onAddHyperlink: vi.fn(),
    onInsertTableRow: vi.fn(),
    onDeleteTableRow: vi.fn(),
    onInsertTableCell: vi.fn(),
    onDeleteTableCell: vi.fn(),
    onInsertTableWithSize: vi.fn(),
    onInsertCoverPage: vi.fn(),
    onMergeTableCells: vi.fn(),
    onUnmergeTableCell: vi.fn(),
    onTableDesign: vi.fn(),
    onTableBorderColorChange: vi.fn(),
    onTableBorderStyleChange: vi.fn(),
    onDeleteTable: vi.fn(),
    onShapeFillColorChange: vi.fn(),
    onShapeFillColorPreview: vi.fn(),
    onShapeStrokeColorChange: vi.fn(),
    onShapeStrokeColorPreview: vi.fn(),
    onShapeStrokeStyleChange: vi.fn(),
    onClearRunPreview: vi.fn(),
    onOpenSpellingLanguageDialog: vi.fn(),
    onApplyNamedStyle: vi.fn(),
    onOpenStyleEditor: vi.fn(),
    onSetSectionColumns: vi.fn(),
    onOpenColumnProperties: vi.fn(),
  };
}

describe('WordToolbarSections insert section', () => {
  it('does not render the legacy cover insert button', () => {
    const sections = buildWordToolbarSections(createActions());
    const insertSection = sections.find((section) => section.id === 'word-insert');

    expect(insertSection).toBeDefined();
    const itemIds = (insertSection?.items ?? []).map((item) => item.id);

    expect(itemIds).not.toContain('word-insert-cover-page');
  });

  it('renders a spelling language button in the text style section', () => {
    const sections = buildWordToolbarSections(createActions());
    const textStyleSection = sections.find((section) => section.id === 'word-text-style');
    const itemIds = (textStyleSection?.items ?? []).map((item) => item.id);

    expect(itemIds).toContain('word-spelling-language');
  });
});

describe('Word ribbon tabs', () => {
  it('builds Home, Insert, Shape and Table tabs', () => {
    const tabs = buildWordRibbonTabs(createActions());
    const tabIds = tabs.map((tab) => tab.id);

    expect(tabIds).toContain('word-home-tab');
    expect(tabIds).toContain('word-insert-tab');
    expect(tabIds).toContain('word-shape-tab');
    expect(tabIds).toContain('word-table-tab');
  });

  it('marks shape and table tabs as contextual', () => {
    const tabs = buildWordRibbonTabs(createActions());
    const shapeTab = tabs.find((tab) => tab.id === 'word-shape-tab');
    const tableTab = tabs.find((tab) => tab.id === 'word-table-tab');

    expect(shapeTab?.contextual).toBe(true);
    expect(tableTab?.contextual).toBe(true);
  });
});

describe('WordToolbarSections paragraph section — named style picker', () => {
  it('includes word-named-style select in the paragraph section', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph');
    const itemIds = para!.items.map((i) => i.id);
    expect(itemIds).toContain('word-named-style');
  });

  it('includes word-column-count select in the paragraph section', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph');
    const itemIds = para!.items.map((i) => i.id);
    expect(itemIds).toContain('word-column-count');
  });

  it('includes word-open-style-editor button in the paragraph section', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph');
    const itemIds = para!.items.map((i) => i.id);
    expect(itemIds).toContain('word-open-style-editor');
  });

  it('optionsFrom falls back to Normal/H1/H2/H3 when no namedStyles in context', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-named-style') as ToolbarSelectDef;

    const ctx: WordToolbarContext = { ...DEFAULT_WORD_CONTEXT };
    const opts = select.optionsFrom!(ctx);
    const values = opts.map((o) => o.value);
    expect(values).toContain('normal');
    expect(values).toContain('heading1');
    expect(values).toContain('heading2');
    expect(values).toContain('heading3');
  });

  it('optionsFrom returns document styles when namedStyles are provided', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-named-style') as ToolbarSelectDef;

    const namedStyles: INamedStyle[] = [
      { id: 'Normal', name: 'Normal', type: 'paragraph' },
      { id: 'Heading1', name: 'Heading 1', type: 'paragraph' },
    ];
    const ctx: WordToolbarContext = { ...DEFAULT_WORD_CONTEXT, namedStyles };
    const opts = select.optionsFrom!(ctx);
    const values = opts.map((o) => o.value);
    expect(values).toEqual(['Normal', 'Heading1']);
  });

  it('optionsFrom filters out non-paragraph styles', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-named-style') as ToolbarSelectDef;

    const namedStyles: INamedStyle[] = [
      { id: 'Normal', name: 'Normal', type: 'paragraph' },
      { id: 'DefaultChar', name: 'Default Char', type: 'character' },
      { id: 'TableNormal', name: 'Table Normal', type: 'table' },
    ];
    const ctx: WordToolbarContext = { ...DEFAULT_WORD_CONTEXT, namedStyles };
    const opts = select.optionsFrom!(ctx);
    expect(opts.map((o) => o.value)).toEqual(['Normal']);
  });

  it('onApplyNamedStyle action fires when style select changes', () => {
    const actions = createActions();
    const sections = buildWordToolbarSections(actions);
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-named-style') as ToolbarSelectDef;

    select.onChange('Heading1', DEFAULT_WORD_CONTEXT);

    expect(actions.onApplyNamedStyle).toHaveBeenCalledWith('Heading1');
  });

  it('onSetSectionColumns action fires when column select changes', () => {
    const actions = createActions();
    const sections = buildWordToolbarSections(actions);
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-column-count') as ToolbarSelectDef;

    select.onChange('2', DEFAULT_WORD_CONTEXT);

    expect(actions.onSetSectionColumns).toHaveBeenCalledWith(2);
  });

  it('valueFrom for word-column-count reads columnCount from context', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const select = para.items.find((i) => i.id === 'word-column-count') as ToolbarSelectDef;

    const ctx: WordToolbarContext = { ...DEFAULT_WORD_CONTEXT, columnCount: 3 };
    expect(select.valueFrom(ctx)).toBe('3');
  });

  it('includes word-column-properties button in the paragraph section', () => {
    const sections = buildWordToolbarSections(createActions());
    const para = sections.find((s) => s.id === 'word-paragraph');
    const itemIds = para!.items.map((i) => i.id);
    expect(itemIds).toContain('word-column-properties');
  });

  it('word-column-properties button fires onOpenColumnProperties', () => {
    const actions = createActions();
    const sections = buildWordToolbarSections(actions);
    const para = sections.find((s) => s.id === 'word-paragraph')!;
    const btn = para.items.find((i) => i.id === 'word-column-properties');
    expect(btn).toBeDefined();
    expect(btn?.type).toBe('icon-button');
    if (btn?.type === 'icon-button') {
      btn.onClick(DEFAULT_WORD_CONTEXT);
    }
    expect(actions.onOpenColumnProperties).toHaveBeenCalled();
  });

  it('DEFAULT_WORD_CONTEXT contains columnGapPx and columnSeparator defaults', () => {
    expect(DEFAULT_WORD_CONTEXT.columnGapPx).toBe(36);
    expect(DEFAULT_WORD_CONTEXT.columnSeparator).toBe(false);
  });
});
