import { describe, it, expect, vi } from 'vitest';
import {
  buildSpreadsheetRibbonTabs,
  buildSpreadsheetToolbarSections,
  type ISpreadsheetToolbarActions,
} from '../../src/spreadsheet/ui/SpreadsheetToolbarSections';

function makeActions(): ISpreadsheetToolbarActions {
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
    onBgColorChange: vi.fn(),
    onBgColorPreview: vi.fn(),
    onAlignmentChange: vi.fn(),
    onNumberFormatChange: vi.fn(),
    onBorderColorChange: vi.fn(),
    onBorderStyleChange: vi.fn(),
    onInsertChart: vi.fn(),
    onOpenNameManager: vi.fn(),
    onOpenSortDialog: vi.fn(),
    onInsertPivotTable: vi.fn(),
    onInsertImage: vi.fn(),
    onInsertShape: vi.fn(),
  };
}

describe('Spreadsheet cell toolbar section', () => {
  it('does not include group labels for cell property controls', () => {
    const sections = buildSpreadsheetToolbarSections(makeActions());
    const cellSection = sections.find((section) => section.id === 'ss-cell');

    expect(cellSection).toBeDefined();
    for (const item of cellSection!.items) {
      expect((item as { groupLabel?: string }).groupLabel).toBeUndefined();
    }
  });
});

describe('Spreadsheet ribbon tabs', () => {
  it('builds Home and Data tabs', () => {
    const tabs = buildSpreadsheetRibbonTabs(makeActions());
    const tabIds = tabs.map((tab) => tab.id);

    expect(tabIds).toEqual(['ss-home', 'ss-data-tab']);
  });
});
