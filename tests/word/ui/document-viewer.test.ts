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

describe('DocumentViewer', () => {
  let root: HTMLElement;

  beforeEach(() => {
    document.body.innerHTML = '<div id="root"></div>';
    root = document.getElementById('root') as HTMLElement;
  });

  it('shows rendered content inside the viewer host', () => {
    const viewer = new DocumentViewer(root, createActions());
    const rendered = document.createElement('div');
    rendered.textContent = 'Rendered document';

    viewer.show('example.docx', rendered);

    expect(viewer.getContentElement().textContent).toContain('Rendered document');
  });

  it('uses flex-safe viewer sizing to avoid viewport overflow', () => {
    new DocumentViewer(root, createActions());

    const viewerHost = root.querySelector('.document-viewer') as HTMLElement | null;
    const viewerContent = root.querySelector('.viewer-content') as HTMLElement | null;

    expect(viewerHost).not.toBeNull();
    expect(viewerHost!.style.height).toBe('100%');
    expect(viewerHost!.style.minHeight).toBe('0');
    expect(viewerContent).not.toBeNull();
    expect(viewerContent!.style.minHeight).toBe('0');
  });

  it('passes selection state and table flags through to the toolbar context', () => {
    const refreshSpy = vi.spyOn(Toolbar.prototype, 'refresh');
    const viewer = new DocumentViewer(root, createActions());

    const state: IToolbarSelectionState = {
      bold: true,
      italic: true,
      underline: false,
      hasShapeSelected: true,
      shapeFillColor: '#00ff00',
      shapeStrokeColor: '#ff0000',
      shapeStrokeStyle: 'dash',
      fontFamily: 'Arial',
      fontSize: '14pt',
      color: '#336699',
      highlightColor: '#ffff00',
      headerLevel: 'heading2',
      alignment: 'center',
      listType: 'decimal',
    };

    viewer.syncSelectionState(state, true, true, false, { accent1: '#4472C4' });

    expect(refreshSpy).toHaveBeenCalledWith(expect.objectContaining({
      bold: true,
      italic: true,
      underline: false,
      hasShapeSelected: true,
      shapeFillColor: '#00ff00',
      shapeStrokeColor: '#ff0000',
      shapeStrokeStyle: 'dash',
      fontFamily: 'Arial',
      fontSize: '14pt',
      color: '#336699',
      highlightColor: '#ffff00',
      headerLevel: 'heading2',
      alignment: 'center',
      listType: 'decimal',
      isInsideTable: true,
      tableMultiCellSelected: true,
      tableAnchorIsMerged: false,
      themeColors: { accent1: '#4472C4' },
    }));

    refreshSpy.mockRestore();
  });

  it('falls back to default toolbar values when no selection state is provided', () => {
    const refreshSpy = vi.spyOn(Toolbar.prototype, 'refresh');
    const viewer = new DocumentViewer(root, createActions());

    viewer.syncSelectionState(null);

    expect(refreshSpy).toHaveBeenCalledWith(expect.objectContaining({
      bold: false,
      italic: false,
      underline: false,
      fontFamily: 'Calibri',
      fontSize: '11pt',
      color: '#000000',
      listType: 'none',
      themeColors: null,
    }));

    refreshSpy.mockRestore();
  });

  it('delegates edit-mode and undo-redo state to the shared toolbar', () => {
    const setEditModeSpy = vi.spyOn(Toolbar.prototype, 'setEditMode');
    const setUndoRedoStateSpy = vi.spyOn(Toolbar.prototype, 'setUndoRedoState');
    const viewer = new DocumentViewer(root, createActions());

    viewer.setEditMode(true);
    viewer.setUndoRedoState(true, false);

    expect(setEditModeSpy).toHaveBeenCalledWith(true);
    expect(setUndoRedoStateSpy).toHaveBeenCalledWith(true, false);

    setEditModeSpy.mockRestore();
    setUndoRedoStateSpy.mockRestore();
  });
});
