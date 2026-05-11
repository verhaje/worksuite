import { describe, expect, it, vi } from 'vitest';
import { TableSelectionController, type TableSelectionControllerHost, type TableCellPath } from '../../src/shared/ui/TableSelectionController';

function createHost(): {
  host: TableSelectionControllerHost;
  state: {
    selectedTableCellPaths: TableCellPath[];
    selectedTableRowPaths: [number, number][];
    selectedTableColumnSelection: { tableIndex: number; columnIndexes: number[] } | null;
    selectedPath: number[] | null;
    selectedType: string | null;
  };
} {
  const state = {
    selectedTableCellPaths: [] as TableCellPath[],
    selectedTableRowPaths: [] as [number, number][],
    selectedTableColumnSelection: null as { tableIndex: number; columnIndexes: number[] } | null,
    selectedPath: null as number[] | null,
    selectedType: null as string | null,
  };

  const host: TableSelectionControllerHost = {
    parsePath: () => null,
    getRootElement: () => document.createElement('div'),
    getTableCellType: () => 'tableCell',
    getTableRowType: () => 'tableRow',
    getSelectedTableCellPaths: () => state.selectedTableCellPaths,
    setSelectedTableCellPaths: (paths) => {
      state.selectedTableCellPaths = paths;
    },
    getSelectedTableRowPaths: () => state.selectedTableRowPaths,
    setSelectedTableRowPaths: (paths) => {
      state.selectedTableRowPaths = paths;
    },
    getSelectedTableColumnSelection: () => state.selectedTableColumnSelection,
    setSelectedTableColumnSelection: (selection) => {
      state.selectedTableColumnSelection = selection;
    },
    getSelectedTableCellPath: () => state.selectedTableCellPaths[0] ?? null,
    setSelectedPath: (path) => {
      state.selectedPath = path;
    },
    setSelectedType: (type) => {
      state.selectedType = type;
    },
    setSelectedParagraphIndexes: vi.fn(),
    setLastParagraphRangeSelection: vi.fn(),
    refreshSelectionUi: vi.fn(),
  };

  return { host, state };
}

describe('TableSelectionController', () => {
  it('selects rectangular cell ranges inside a table', () => {
    const { host, state } = createHost();
    const controller = new TableSelectionController(host);

    controller.selectTableCellRange([2, 1, 1], [2, 2, 3]);

    expect(state.selectedTableCellPaths).toEqual([
      [2, 1, 1],
      [2, 1, 2],
      [2, 1, 3],
      [2, 2, 1],
      [2, 2, 2],
      [2, 2, 3],
    ]);
    expect(state.selectedPath).toEqual([2, 2, 3]);
    expect(state.selectedType).toBe('tableCell');
  });
});
