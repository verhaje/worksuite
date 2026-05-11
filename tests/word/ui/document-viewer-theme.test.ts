import { beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentViewer, type IDocumentViewerActions, type IToolbarSelectionState } from '../../../src/word/ui/DocumentViewer';
import { Toolbar } from '../../../src/shared/ui/Toolbar';

function createActions(): IDocumentViewerActions {
  return {
    onNewFile: vi.fn(),
    onSave: vi.fn(),
    onToggleEditMode: vi.fn(),
    onUndo: vi.fn(),
    onRedo: vi.fn(),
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
  };
}

describe('DocumentViewer theme colors', () => {
  let root: HTMLElement;

  beforeEach(() => {
    document.body.innerHTML = '<div id="root"></div>';
    root = document.getElementById('root') as HTMLElement;
  });

  it('passes document theme colors through to the toolbar context', () => {
    const refreshSpy = vi.spyOn(Toolbar.prototype, 'refresh');
    const viewer = new DocumentViewer(root, createActions());

    const state: IToolbarSelectionState = {
      bold: false,
      italic: false,
      underline: false,
      fontFamily: 'Calibri',
      fontSize: '11pt',
      color: '#000000',
      highlightColor: '',
      headerLevel: 'normal',
      alignment: 'left',
      listType: 'none',
    };

    viewer.syncSelectionState(state, false, false, false, {
      accent1: '#4472C4',
      accent2: '#ED7D31',
    });

    expect(refreshSpy).toHaveBeenCalledTimes(1);
    expect(refreshSpy).toHaveBeenCalledWith(expect.objectContaining({
      themeColors: {
        accent1: '#4472C4',
        accent2: '#ED7D31',
      },
    }));

    refreshSpy.mockRestore();
  });
});