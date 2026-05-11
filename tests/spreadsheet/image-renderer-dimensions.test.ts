// @vitest-environment jsdom
import { describe, it, expect } from 'vitest';
import { ImageRenderer } from '../../src/spreadsheet/renderer/ImageRenderer';
import type { ImageAnchor } from '../../src/spreadsheet/types';

describe('ImageRenderer dimension-aware positioning', () => {
  it('positions and sizes images using actual column widths and row heights', () => {
    const container = document.createElement('div');

    const images: ImageAnchor[] = [
      {
        embed: 'rId1',
        dataUrl: 'data:image/png;base64,AAA',
        from: { col: 2, row: 2 },
        to: { col: 3, row: 3 },
        type: 'twoCellAnchor',
      },
    ];

    const columnWidths = new Map<number, number>([
      [1, 50],
      [2, 100],
      [3, 120],
    ]);
    const rowHeights = new Map<number, number>([
      [1, 30],
      [2, 40],
      [3, 60],
    ]);

    ImageRenderer.renderImages(container, images, columnWidths, rowHeights);

    const overlay = container.querySelector('.image-overlay') as HTMLDivElement | null;
    expect(overlay).not.toBeNull();

    const img = container.querySelector('img') as HTMLImageElement | null;
    expect(img).not.toBeNull();

    expect(img!.style.left).toBe('50px'); // col 1 width
    expect(img!.style.top).toBe('30px'); // row 1 height
    expect(img!.style.width).toBe('220px'); // col2 + col3
    expect(img!.style.height).toBe('100px'); // row2 + row3
  });

  it('falls back to default dimensions when map entries are missing', () => {
    const container = document.createElement('div');

    const images: ImageAnchor[] = [
      {
        embed: 'rId2',
        dataUrl: 'data:image/png;base64,AAA',
        from: { col: 1, row: 1 },
        to: { col: 2, row: 2 },
        type: 'twoCellAnchor',
      },
    ];

    ImageRenderer.renderImages(container, images, new Map(), new Map());

    const img = container.querySelector('img') as HTMLImageElement | null;
    expect(img).not.toBeNull();

    expect(img!.style.left).toBe('0px');
    expect(img!.style.top).toBe('0px');
    expect(img!.style.width).toBe('128px'); // 2 * default 64
    expect(img!.style.height).toBe('40px'); // 2 * default 20
  });
});
