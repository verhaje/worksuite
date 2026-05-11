// ImageRenderer.ts - Renders image overlays on the sheet table

import type { ImageAnchor } from '../types';

/**
 * Renders image overlays positioned over the table based on cell coordinates.
 */
export class ImageRenderer {
  /**
   * Create an absolutely-positioned image overlay container and append it to the table container.
   */
  static renderImages(
    tableContainer: HTMLElement,
    images: ImageAnchor[],
    columnWidths: Map<number, number>,
    rowHeights: Map<number, number>
  ): void {
    if (!images.length) return;

    const imageContainer = document.createElement('div');
    imageContainer.className = 'image-overlay';
    imageContainer.style.position = 'absolute';
    imageContainer.style.top = '0';
    imageContainer.style.left = '0';
    imageContainer.style.pointerEvents = 'none';
    imageContainer.style.zIndex = '10';

    const DEFAULT_COL_WIDTH = 64;
    const DEFAULT_ROW_HEIGHT = 20;

    const getColOffset = (colIndex: number): number => {
      let offset = 0;
      for (let c = 1; c < colIndex; c += 1) {
        offset += columnWidths.get(c) ?? DEFAULT_COL_WIDTH;
      }
      return offset;
    };

    const getRowOffset = (rowIndex: number): number => {
      let offset = 0;
      for (let r = 1; r < rowIndex; r += 1) {
        offset += rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT;
      }
      return offset;
    };

    const getSpanWidth = (startCol: number, endCol: number): number => {
      let width = 0;
      for (let c = startCol; c <= endCol; c += 1) {
        width += columnWidths.get(c) ?? DEFAULT_COL_WIDTH;
      }
      return width;
    };

    const getSpanHeight = (startRow: number, endRow: number): number => {
      let height = 0;
      for (let r = startRow; r <= endRow; r += 1) {
        height += rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT;
      }
      return height;
    };

    images.forEach((image) => {
      const img = document.createElement('img');
      img.src = image.dataUrl || '';
      img.style.position = 'absolute';
      img.style.pointerEvents = 'auto';

      const startCol = image.from.col;
      const startRow = image.from.row;
      const endCol = image.to.col;
      const endRow = image.to.row;

      const left = getColOffset(startCol);
      const top = getRowOffset(startRow);
      const width = getSpanWidth(startCol, endCol);
      const height = getSpanHeight(startRow, endRow);

      img.style.left = `${left}px`;
      img.style.top = `${top}px`;
      img.style.width = `${width}px`;
      img.style.height = `${height}px`;
      img.style.objectFit = 'contain';

      imageContainer.appendChild(img);
    });

    tableContainer.style.position = 'relative';
    tableContainer.appendChild(imageContainer);
  }
}
