import { describe, it, expect, vi } from 'vitest';
import {
  buildSlidesRibbonTabs,
  buildSlidesToolbarSections,
  type ISlidesToolbarActions,
  type ISlidesShapeActions,
} from '../../src/slides/ui/SlidesToolbarSections';

function makeToolbarActions(): ISlidesToolbarActions {
  return {
    onToggleBold: vi.fn(),
    onToggleItalic: vi.fn(),
    onToggleUnderline: vi.fn(),
    onFontFamilyChange: vi.fn(),
    onFontFamilyPreview: vi.fn(),
    onFontFamilyPreviewReset: vi.fn(),
    onFontSizeChange: vi.fn(),
    onFontSizePreview: vi.fn(),
    onFontSizePreviewReset: vi.fn(),
    onColorChange: vi.fn(),
    onColorPreview: vi.fn(),
    onHighlightColorChange: vi.fn(),
    onHighlightColorPreview: vi.fn(),
    onAlignmentChange: vi.fn(),
    onListChange: vi.fn(),
    onIndentList: vi.fn(),
    onOutdentList: vi.fn(),
  };
}

function makeShapeActions(): ISlidesShapeActions {
  return {
    onAddTextBox: vi.fn(),
    onAddImage: vi.fn(),
    onAddVideo: vi.fn(),
    onAddTableWithSize: vi.fn(),
    onAddShape: vi.fn(),
    onAddDiagram: vi.fn(),
    onAddChart: vi.fn(),
    onAddAnimation: vi.fn(),
    onDeleteShape: vi.fn(),
    onShapeFillColorChange: vi.fn(),
    onShapeStrokeColorChange: vi.fn(),
    onShapeStrokeStyleChange: vi.fn(),
    onAlignShapes: vi.fn(),
    onOrderBefore: vi.fn(),
    onOrderAfter: vi.fn(),
    onAddSlide: vi.fn(),
    onMergeTableCells: vi.fn(),
    onUnmergeTableCells: vi.fn(),
    onInsertTableRow: vi.fn(),
    onDeleteTableRow: vi.fn(),
    onInsertTableColumn: vi.fn(),
    onDeleteTableColumn: vi.fn(),
    onTableDesign: vi.fn(),
  };
}

describe('Slides toolbar insert section', () => {
  it('does not include the Header/Footer toolbar button', () => {
    const sections = buildSlidesToolbarSections(makeToolbarActions(), makeShapeActions());
    const insertSection = sections.find((section) => section.id === 'slides-insert');

    expect(insertSection).toBeDefined();
    const hasHeaderFooterButton = insertSection!.items.some(
      (item) => 'id' in item && item.id === 'slides-header-footer',
    );
    expect(hasHeaderFooterButton).toBe(false);
  });

  it('includes the Animations insert tool', () => {
    const sections = buildSlidesToolbarSections(makeToolbarActions(), makeShapeActions());
    const insertSection = sections.find((section) => section.id === 'slides-insert');

    expect(insertSection).toBeDefined();
    const hasAnimationsButton = insertSection!.items.some(
      (item) => 'id' in item && item.id === 'slides-add-animation',
    );
    expect(hasAnimationsButton).toBe(true);
  });
});

describe('Slides toolbar table section', () => {
  it('includes row, column, merge, unmerge and design buttons', () => {
    const sections = buildSlidesToolbarSections(makeToolbarActions(), makeShapeActions());
    const tableSection = sections.find((s) => s.id === 'slides-table');

    expect(tableSection).toBeDefined();
    const ids = tableSection!.items
      .filter((item): item is { id: string } & typeof item => 'id' in item)
      .map((item) => item.id);

    expect(ids).toContain('slides-insert-row');
    expect(ids).toContain('slides-delete-row');
    expect(ids).toContain('slides-insert-col');
    expect(ids).toContain('slides-delete-col');
    expect(ids).toContain('slides-merge-cells');
    expect(ids).toContain('slides-unmerge-cell');
    expect(ids).toContain('slides-table-design');
    expect(ids).toContain('slides-delete-table');
  });

  it('calls onInsertTableRow when add row button is clicked', () => {
    const shapeActions = makeShapeActions();
    const sections = buildSlidesToolbarSections(makeToolbarActions(), shapeActions);
    const tableSection = sections.find((s) => s.id === 'slides-table')!;
    const addRowBtn = tableSection.items.find(
      (item): item is { id: string; onClick: () => void } & typeof item =>
        'id' in item && item.id === 'slides-insert-row',
    );
    addRowBtn!.onClick();
    expect(shapeActions.onInsertTableRow).toHaveBeenCalledOnce();
  });

  it('calls onTableDesign when design button is clicked', () => {
    const shapeActions = makeShapeActions();
    const sections = buildSlidesToolbarSections(makeToolbarActions(), shapeActions);
    const tableSection = sections.find((s) => s.id === 'slides-table')!;
    const designBtn = tableSection.items.find(
      (item): item is { id: string; onClick: () => void } & typeof item =>
        'id' in item && item.id === 'slides-table-design',
    );
    designBtn!.onClick();
    expect(shapeActions.onTableDesign).toHaveBeenCalledOnce();
  });
});

describe('Slides ribbon tabs', () => {
  it('builds core and contextual tabs', () => {
    const tabs = buildSlidesRibbonTabs(makeToolbarActions(), makeShapeActions());
    const tabIds = tabs.map((tab) => tab.id);

    expect(tabIds).toContain('slides-home-tab');
    expect(tabIds).toContain('slides-shape-tab');
    expect(tabIds).toContain('slides-table-tab');
  });
});
