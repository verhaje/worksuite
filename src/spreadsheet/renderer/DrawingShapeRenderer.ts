// DrawingShapeRenderer.ts - Renders geometric shape overlays on the sheet table

import type { ShapeAnchor } from '../types';
import { SHAPE_CLIP_PATHS, LINE_SHAPE_TYPES } from '../../shared/shapes/ShapeGeometry';

/**
 * Renders geometric shape overlays (xdr:sp elements from XLSX drawings)
 * as absolutely-positioned HTML divs over the sheet table.
 */
export class DrawingShapeRenderer {
  /**
   * Render shape overlays into tableContainer.
   *
   * @param tableContainer - The sheet's table container element
   * @param shapes - Shape anchors parsed from the drawing XML
   * @param columnWidths - Map from 1-based column index to pixel width
   * @param rowHeights - Map from 1-based row index to pixel height
   */
  static renderShapes(
    tableContainer: HTMLElement,
    shapes: ShapeAnchor[],
    columnWidths: Map<number, number>,
    rowHeights: Map<number, number>
  ): void {
    if (!shapes.length) return;

    const shapeContainer = document.createElement('div');
    shapeContainer.className = 'shape-overlay';
    shapeContainer.style.position = 'absolute';
    shapeContainer.style.top = '0';
    shapeContainer.style.left = '0';
    shapeContainer.style.pointerEvents = 'none';
    shapeContainer.style.zIndex = '11';

    const DEFAULT_COL_WIDTH = 64;
    const DEFAULT_ROW_HEIGHT = 20;

    const getColOffset = (colIndex: number): number => {
      let offset = 0;
      for (let c = 1; c < colIndex; c++) {
        offset += columnWidths.get(c) ?? DEFAULT_COL_WIDTH;
      }
      return offset;
    };

    const getRowOffset = (rowIndex: number): number => {
      let offset = 0;
      for (let r = 1; r < rowIndex; r++) {
        offset += rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT;
      }
      return offset;
    };

    const getSpanWidth = (fromCol: number, toCol: number): number => {
      let width = 0;
      for (let c = fromCol; c <= toCol; c++) {
        width += columnWidths.get(c) ?? DEFAULT_COL_WIDTH;
      }
      return width;
    };

    const getSpanHeight = (fromRow: number, toRow: number): number => {
      let height = 0;
      for (let r = fromRow; r <= toRow; r++) {
        height += rowHeights.get(r) ?? DEFAULT_ROW_HEIGHT;
      }
      return height;
    };

    shapes.forEach((shape) => {
      const left = getColOffset(shape.from.col);
      const top = getRowOffset(shape.from.row);
      const width = getSpanWidth(shape.from.col, shape.to.col);
      const height = getSpanHeight(shape.from.row, shape.to.row);

      if (LINE_SHAPE_TYPES.has(shape.shapeType as any)) {
        DrawingShapeRenderer.renderLineShape(shapeContainer, shape, left, top, width, height);
      } else {
        DrawingShapeRenderer.renderBlockShape(shapeContainer, shape, left, top, width, height);
      }
    });

    tableContainer.style.position = 'relative';
    tableContainer.appendChild(shapeContainer);
  }

  private static renderBlockShape(
    container: HTMLElement,
    shape: ShapeAnchor,
    left: number,
    top: number,
    width: number,
    height: number
  ): void {
    const div = document.createElement('div');
    div.style.position = 'absolute';
    div.style.left = `${left}px`;
    div.style.top = `${top}px`;
    div.style.width = `${width}px`;
    div.style.height = `${height}px`;
    div.style.pointerEvents = 'auto';
    div.style.boxSizing = 'border-box';

    const fill = shape.fillColor ? `#${shape.fillColor}` : '#4472C4';
    const stroke = shape.strokeColor ? `#${shape.strokeColor}` : '#000000';
    const strokePx = shape.strokeWidth ?? 1;

    const clipStyle = SHAPE_CLIP_PATHS[shape.shapeType];
    if (clipStyle) {
      if (clipStyle.startsWith('border-radius:')) {
        div.style.background = fill;
        div.style.border = `${strokePx}px solid ${stroke}`;
        div.style.cssText += ` ${clipStyle};`;
      } else {
        div.style.background = fill;
        div.style.cssText += ` ${clipStyle};`;
        // Stroke overlay for clip-path shapes
        if (strokePx > 0) {
          div.style.outline = `${strokePx}px solid ${stroke}`;
        }
      }
    } else {
      div.style.background = fill;
      div.style.border = `${strokePx}px solid ${stroke}`;
    }

    if (shape.text) {
      div.textContent = shape.text;
      div.style.display = 'flex';
      div.style.alignItems = 'center';
      div.style.justifyContent = 'center';
      div.style.fontSize = '11px';
      div.style.overflow = 'hidden';
    }

    container.appendChild(div);
  }

  private static renderLineShape(
    container: HTMLElement,
    shape: ShapeAnchor,
    left: number,
    top: number,
    width: number,
    height: number
  ): void {
    const svgNs = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(svgNs, 'svg');
    svg.style.position = 'absolute';
    svg.style.left = `${left}px`;
    svg.style.top = `${top}px`;
    svg.style.width = `${width}px`;
    svg.style.height = `${height}px`;
    svg.style.overflow = 'visible';
    svg.style.pointerEvents = 'auto';
    svg.setAttribute('xmlns', svgNs);

    const stroke = shape.strokeColor ? `#${shape.strokeColor}` : '#000000';
    const strokePx = shape.strokeWidth ?? 1;

    const line = document.createElementNS(svgNs, 'line');
    line.setAttribute('x1', '0');
    line.setAttribute('y1', '0');
    line.setAttribute('x2', String(width));
    line.setAttribute('y2', String(height));
    line.setAttribute('stroke', stroke);
    line.setAttribute('stroke-width', String(strokePx));

    svg.appendChild(line);
    container.appendChild(svg);
  }
}
