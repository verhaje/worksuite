import { describe, it, expect, beforeEach } from 'vitest';
import { ClipboardManager } from '@/shared/ClipboardManager';
import type { IDocumentElement } from '@/word/interfaces';
import { ElementType } from '@/word/interfaces';
import type { AnyShape } from '@/slides/types';
import type { UserChart } from '@/spreadsheet/types';

// ── helpers ──────────────────────────────────────────────────────────────────

function makeDocElement(overrides: Partial<IDocumentElement> = {}): IDocumentElement {
  return {
    type: ElementType.Image,
    children: [],
    style: {},
    ...overrides,
  } as IDocumentElement;
}

function makeShape(overrides: Partial<AnyShape> = {}): AnyShape {
  return {
    type: 'rect',
    x: 10,
    y: 10,
    width: 100,
    height: 80,
    ...overrides,
  } as unknown as AnyShape;
}

function makeChart(overrides: Partial<UserChart> = {}): UserChart {
  return {
    id: 'chart-1',
    type: 'col',
    title: 'Test Chart',
    series: [],
    categoryRef: '',
    left: 50,
    top: 50,
    width: 300,
    height: 200,
    rotation: 0,
    colors: [],
    backgroundColor: '#fff',
    borderColor: '#000',
    showLegend: false,
    legendPosition: 'bottom',
    stacked: false,
    stacked100: false,
    showDataLabels: false,
    smoothLines: false,
    axes: { xTitle: '', yTitle: '', showXGridlines: true, showYGridlines: true, xNumberFormat: 'General', yNumberFormat: 'General' },
    ...overrides,
  };
}

// ── tests ─────────────────────────────────────────────────────────────────────

describe('ClipboardManager', () => {
  let clipboard: ClipboardManager;

  beforeEach(() => {
    // Reset the singleton between tests by accessing the private field via casting
    (ClipboardManager as any)._instance = null;
    clipboard = ClipboardManager.getInstance();
  });

  it('starts empty', () => {
    expect(clipboard.isEmpty()).toBe(true);
    expect(clipboard.currentKind).toBe(null);
    expect(clipboard.paste()).toBe(null);
  });

  it('returns the same singleton instance', () => {
    const a = ClipboardManager.getInstance();
    const b = ClipboardManager.getInstance();
    expect(a).toBe(b);
  });

  describe('word elements', () => {
    it('stores and retrieves word elements', () => {
      const el = makeDocElement();
      clipboard.copyWordElements([el]);
      expect(clipboard.isEmpty()).toBe(false);
      expect(clipboard.currentKind).toBe('word-elements');

      const clip = clipboard.paste();
      expect(clip).not.toBe(null);
      expect(clip?.kind).toBe('word-elements');
      if (clip?.kind === 'word-elements') {
        expect(clip.elements).toHaveLength(1);
        expect(clip.elements[0].type).toBe(ElementType.Image);
      }
    });

    it('paste returns deep clones, not the originals', () => {
      const el = makeDocElement({ style: { width: '100px' } });
      clipboard.copyWordElements([el]);

      const clip1 = clipboard.paste();
      const clip2 = clipboard.paste();
      expect(clip1).not.toBe(clip2); // different object each call
      if (clip1?.kind === 'word-elements' && clip2?.kind === 'word-elements') {
        expect(clip1.elements[0]).not.toBe(clip2.elements[0]);
      }
    });

    it('copies a deep clone at copy time', () => {
      const style: Record<string, string> = { width: '100px' };
      const el = makeDocElement({ style });
      clipboard.copyWordElements([el]);

      // Mutate the original style after copying
      style.width = '999px';

      const clip = clipboard.paste();
      if (clip?.kind === 'word-elements') {
        // Stored clone should still have the original value
        expect((clip.elements[0].style as Record<string, string>).width).toBe('100px');
      }
    });

    it('copies multiple elements', () => {
      const elements = [makeDocElement(), makeDocElement({ type: ElementType.Shape })];
      clipboard.copyWordElements(elements);
      const clip = clipboard.paste();
      if (clip?.kind === 'word-elements') {
        expect(clip.elements).toHaveLength(2);
      }
    });
  });

  describe('slide shapes', () => {
    it('stores and retrieves slide shapes', () => {
      const shape = makeShape({ x: 20, y: 30 });
      clipboard.copySlideShapes([shape]);

      expect(clipboard.currentKind).toBe('slide-shapes');
      const clip = clipboard.paste();
      if (clip?.kind === 'slide-shapes') {
        expect(clip.shapes).toHaveLength(1);
        expect((clip.shapes[0] as AnyShape & { x: number }).x).toBe(20);
      }
    });

    it('overwriting with slide shapes replaces previous word elements', () => {
      clipboard.copyWordElements([makeDocElement()]);
      clipboard.copySlideShapes([makeShape()]);
      expect(clipboard.currentKind).toBe('slide-shapes');
    });

    it('pastes a clone, not the stored reference', () => {
      const shape = makeShape();
      clipboard.copySlideShapes([shape]);

      const clip1 = clipboard.paste();
      const clip2 = clipboard.paste();
      if (clip1?.kind === 'slide-shapes' && clip2?.kind === 'slide-shapes') {
        expect(clip1.shapes[0]).not.toBe(clip2.shapes[0]);
      }
    });

    it('copies multiple shapes', () => {
      clipboard.copySlideShapes([makeShape(), makeShape({ x: 50 })]);
      const clip = clipboard.paste();
      if (clip?.kind === 'slide-shapes') {
        expect(clip.shapes).toHaveLength(2);
      }
    });
  });

  describe('spreadsheet charts', () => {
    it('stores and retrieves spreadsheet charts', () => {
      const chart = makeChart({ id: 'chart-42', title: 'Revenue' });
      clipboard.copySpreadsheetCharts([chart]);

      expect(clipboard.currentKind).toBe('spreadsheet-charts');
      const clip = clipboard.paste();
      if (clip?.kind === 'spreadsheet-charts') {
        expect(clip.charts).toHaveLength(1);
        expect(clip.charts[0].id).toBe('chart-42');
        expect(clip.charts[0].title).toBe('Revenue');
      }
    });

    it('pastes deep clones each time', () => {
      clipboard.copySpreadsheetCharts([makeChart()]);
      const a = clipboard.paste();
      const b = clipboard.paste();
      if (a?.kind === 'spreadsheet-charts' && b?.kind === 'spreadsheet-charts') {
        expect(a.charts[0]).not.toBe(b.charts[0]);
      }
    });

    it('overwrites previous slide shapes', () => {
      clipboard.copySlideShapes([makeShape()]);
      clipboard.copySpreadsheetCharts([makeChart()]);
      expect(clipboard.currentKind).toBe('spreadsheet-charts');
    });
  });

  describe('clear', () => {
    it('makes the clipboard empty', () => {
      clipboard.copyWordElements([makeDocElement()]);
      clipboard.clear();
      expect(clipboard.isEmpty()).toBe(true);
      expect(clipboard.paste()).toBe(null);
    });
  });
});
