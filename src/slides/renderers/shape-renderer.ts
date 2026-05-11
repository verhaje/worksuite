import { StyleBuilder } from './style-builder';
import { TextFormatter } from './text-formatter';
import { ChartRenderer } from './chart-renderer';
import { DiagramRenderer } from './diagram-renderer';
import { ShapeParser } from '../parsers/shape-parser';
import { SHAPE_CLIP_PATHS, LINE_SHAPE_TYPES } from '../../shared/shapes/ShapeGeometry';
import { staticChartToSlidesChartData } from '@/shared/chart/staticChartUtils';
import type {
    AnyShape, ShapeBase, TextContent, TextRun, BulletInfo,
    TableShape, TableCell, TableRow, GradientFillObject, SolidFillObject, ImageFillObject,
    LineShape, VideoShape, PictureShape, CustomShape, DiagramShape,
    GlowEffect, InnerShadow, ReflectionEffect, ChartShape
} from '../types';

const LINE_TYPES = LINE_SHAPE_TYPES;

/**
 * Converts a PPTX prstDash value to a CSS border-style keyword.
 * Used for HTML div-based shapes that use CSS borders.
 */
function prstDashToBorderStyle(dash: ShapeBase['strokeDash'] | undefined): string {
    if (!dash || dash === 'solid') return 'solid';
    if (dash === 'dot' || dash === 'sysDot') return 'dotted';
    return 'dashed';
}

/**
 * Converts a PPTX prstDash value to an SVG stroke-dasharray string.
 * Used for SVG-based shapes (lines, custom geometry).
 * Values are relative units (stroke-width multiples).
 */
function prstDashToSvgDashArray(dash: ShapeBase['strokeDash'] | undefined): string | null {
    switch (dash) {
        case 'dot':
        case 'sysDot':       return '1 3';
        case 'dash':
        case 'sysDash':      return '5 3';
        case 'dashDot':
        case 'sysDashDot':   return '5 3 1 3';
        case 'lgDash':       return '10 4';
        case 'lgDashDot':    return '10 4 1 4';
        case 'lgDashDotDot': return '10 4 1 4 1 4';
        default:             return null;
    }
}

const CLIP_PATHS = SHAPE_CLIP_PATHS;

/** Renders PowerPoint shapes to HTML/CSS */
export class ShapeRenderer {
    private readonly styleBuilder: StyleBuilder;
    private readonly textFormatter: TextFormatter;
    private readonly chartRenderer: ChartRenderer;
    private readonly diagramRenderer: DiagramRenderer;

    constructor(styleBuilder: StyleBuilder, textFormatter: TextFormatter) {
        this.styleBuilder = styleBuilder;
        this.textFormatter = textFormatter;
        this.chartRenderer = new ChartRenderer();
        this.diagramRenderer = new DiagramRenderer();
    }

    renderShapes(shapes: AnyShape[] = [], editMode = false): string {
        const hasAnyZIndex = shapes.some(s => typeof (s as ShapeBase).zIndex === 'number');
        const withIndices = shapes.map((shape, originalIndex) => ({ shape, originalIndex }));
        const ordered = hasAnyZIndex
            ? withIndices.sort((a, b) => {
                    const aZ = typeof a.shape.zIndex === 'number' ? a.shape.zIndex : Infinity;
                    const bZ = typeof b.shape.zIndex === 'number' ? b.shape.zIndex : Infinity;
                    if (aZ !== bZ) return aZ - bZ;
                    return a.originalIndex - b.originalIndex;
                })
            : withIndices;

        return ordered.map(({ shape, originalIndex }) => this.renderShape(shape, editMode ? originalIndex : undefined)).join('');
    }

    renderShape(shape: AnyShape, shapeIdx?: number): string {
        if (!shape) return '';

        const idxPart = shapeIdx !== undefined ? ` data-shape-idx="${shapeIdx}"` : '';
        const shapeIdPart = typeof shape.shapeId === 'number' ? ` data-shape-id="${shape.shapeId}"` : '';
        const idxAttr = idxPart + shapeIdPart;

        if (shape.type === 'group' && Array.isArray((shape as ShapeBase & { shapes?: AnyShape[] }).shapes)) {
            return this.renderShapes((shape as ShapeBase & { shapes: AnyShape[] }).shapes);
        }

        const style = this.buildShapeStyle(shape);
        const clipPath = this.getShapeClipPath(shape.type);
        let transform = shape.rotation ? `transform-origin: center center; transform: rotate(${shape.rotation}deg);` : '';

        if (shape.flipH || shape.flipV) {
            const scaleX = shape.flipH ? -1 : 1;
            const scaleY = shape.flipV ? -1 : 1;
            const rotPart = shape.rotation ? `rotate(${shape.rotation}deg) ` : '';
            transform = `transform-origin: center center; transform: ${rotPart}scale(${scaleX}, ${scaleY});`;
        }

        if (shape.type === 'picture' && (shape as PictureShape).src) {
            const fullStyle = `${style}${transform}`;
            return `<div class="slide-shape picture"${idxAttr} style="${fullStyle}"><img src="${(shape as PictureShape).src}" alt="" draggable="false" style="pointer-events:none;user-select:none;-webkit-user-drag:none;" /></div>`;
        }

        if (shape.type === 'video' && (shape as VideoShape).src) {
            return this.renderVideoShape(shape as VideoShape, style, transform, idxAttr);
        }

        if (shape.type === 'custom' && (shape as CustomShape).customGeometry) {
            return this.renderCustomGeometry(shape as CustomShape, idxAttr);
        }

        if (LINE_TYPES.has(shape.type)) {
            return this.renderLineShape(shape as LineShape, idxAttr);
        }

        if (shape.type === 'table') {
            return this.renderTableShape(shape as TableShape, idxAttr);
        }

        if (shape.type === 'diagram') {
            return this.diagramRenderer.render(shape as DiagramShape, idxAttr);
        }

        if (shape.type === 'chart') {
            const chartShape = shape as ChartShape;
            // If it's a user-created static chart, convert to ChartData first
            const chartData = chartShape.userChart
                ? staticChartToSlidesChartData(chartShape.userChart)
                : chartShape.chartData ?? null;
            return this.chartRenderer.render(
                { ...chartShape, chartData } as ShapeBase & { chartData?: import('../types').ChartData },
                idxAttr,
            );
        }

        let textContent = '';
        let hasText = false;
        if (shape.text) {
            const boxStyle = this.buildTextBoxStyle(shape);
            textContent = `<div class="shape-text-box" style="${boxStyle}">${this.formatShapeText((shape.text as TextContent).paragraphs)}</div>`;
            hasText = true;
        }

        const fullStyle = `${style}${clipPath}${transform}`;
        const shapeClass = hasText ? 'slide-shape with-text' : 'slide-shape';
        const strokeSvg = clipPath.includes('polygon(') ? this.buildPolygonStrokeSvg(shape, clipPath) : '';
        return `<div class="${shapeClass}"${idxAttr} style="${fullStyle}">${strokeSvg}${textContent}</div>`;
    }

    isLineShape(type: string): boolean {
        return LINE_TYPES.has(type);
    }

    buildTextBoxStyle(shape: ShapeBase): string {
        const cxEMU = typeof shape.cxEMU === 'number' && shape.cxEMU > 0 ? shape.cxEMU : null;
        const cyEMU = typeof shape.cyEMU === 'number' && shape.cyEMU > 0 ? shape.cyEMU : null;

        let left = 0, right = 0, top = 0, bottom = 0;
        if (shape.textInsetsEMU && cxEMU && cyEMU) {
            left = (shape.textInsetsEMU.left / cxEMU) * 100;
            right = (shape.textInsetsEMU.right / cxEMU) * 100;
            top = (shape.textInsetsEMU.top / cyEMU) * 100;
            bottom = (shape.textInsetsEMU.bottom / cyEMU) * 100;
        }

        const autoFit = shape.textAutoFit ?? null;
        const innerWidth = Math.max(0, 100 - left - right);
        const innerHeight = Math.max(0, 100 - top - bottom);
        const usesColumns = (shape.textColumns ?? 1) > 1;
        const overflowMode = autoFit === 'norm' || autoFit === 'shape' ? 'visible' : 'hidden';
        let style = `position: absolute; left: ${left}%; top: ${top}%; box-sizing: border-box; overflow: ${overflowMode};`;

        if (autoFit === 'shape') {
            // Keep shape auto-fit text constrained to the shape box; max-content causes long lines to overflow.
            style += `right: ${right}%; bottom: ${bottom}%; min-width: ${innerWidth}%; min-height: ${innerHeight}%; width: auto; height: auto;`;
        } else {
            style += `right: ${right}%; bottom: ${bottom}%;`;
        }

        if (usesColumns) {
            style += 'display: block;';
        } else {
            style += 'display: flex; flex-direction: column; align-items: stretch;';
        }

        if (autoFit === 'norm') {
            style += 'font-size: 0.9em; line-height: 1.12; height: auto; min-height: 100%; bottom: auto;';
        }

        if (usesColumns) {
            style += `column-count: ${shape.textColumns};`;
            if (typeof shape.textColumnSpacingEMU === 'number') {
                style += `column-gap: ${(shape.textColumnSpacingEMU / 914400) * 96}px;`;
            }
        }

        const writingModeStyle = this.getTextWritingModeStyle(shape.textVertical);
        if (writingModeStyle) {
            style += writingModeStyle;
        }

        if (typeof shape.textBodyRotation === 'number' && shape.textBodyRotation !== 0) {
            style += `transform: rotate(${shape.textBodyRotation}deg); transform-origin: center center;`;
        }

        if (shape.textVAlign === 'bottom') {
            style += 'justify-content: flex-end;';
        } else if (shape.textVAlign === 'middle') {
            style += 'justify-content: center;';
        } else {
            style += 'justify-content: flex-start;';
        }

        if (shape.textWrap === false) {
            style += 'white-space: nowrap;';
        } else {
            style += 'white-space: normal;';
        }

        return style;
    }

    private getTextWritingModeStyle(textVertical?: string): string {
        switch (textVertical) {
            case 'vert':
            case 'eaVert':
            case 'mongolianVert':
                return 'writing-mode: vertical-rl; text-orientation: mixed;';
            case 'vert270':
            case 'wordArtVertRtl':
                return 'writing-mode: vertical-lr; text-orientation: mixed;';
            case 'wordArtVert':
                return 'writing-mode: vertical-rl; text-orientation: upright;';
            default:
                return '';
        }
    }

    renderLineShape(shape: LineShape, idxAttr = ''): string {
        const strokeColor = shape.stroke ?? '#000000';
        const strokeWidth = Math.max(1, shape.strokeWidth ?? 1);
        const x = shape.x;
        const y = shape.y;
        const width = Math.max(0.1, shape.width);
        const height = Math.max(0.1, shape.height);

        let x1: string | number = 0, y1: string | number = 0, x2: string | number = '100%', y2: string | number = '100%';
        if (shape.linePoints) {
            x1 = `${shape.linePoints.x1}%`;
            y1 = `${shape.linePoints.y1}%`;
            x2 = `${shape.linePoints.x2}%`;
            y2 = `${shape.linePoints.y2}%`;
        } else {
            const isHorizontal = height <= width * 0.2;
            const isVertical = width <= height * 0.2;
            if (isHorizontal) {
                y1 = '50%'; y2 = '50%';
                x1 = 0; x2 = '100%';
            } else if (isVertical) {
                x1 = '50%'; x2 = '50%';
                y1 = 0; y2 = '100%';
            }

            if (shape.flipH) { const tmp = x1; x1 = x2; x2 = tmp; }
            if (shape.flipV) { const tmp = y1; y1 = y2; y2 = tmp; }
        }

        const zIndexStyle = typeof shape.zIndex === 'number' ? `z-index: ${shape.zIndex};` : '';
        const style = `position: absolute; left: ${x}%; top: ${y}%; width: ${width}%; height: ${height}%; overflow: visible; ${zIndexStyle}`;

        const toNum = (v: string | number): number => {
            if (typeof v === 'string') return parseFloat(v) || 0;
            return Number(v) || 0;
        };
        const vx1 = toNum(x1), vy1 = toNum(y1), vx2 = toNum(x2), vy2 = toNum(y2);
        const uid = Math.random().toString(36).slice(2, 9);
        const hasStartArrow = !!shape.arrowHead;
        const hasEndArrow = !!shape.arrowTail;
        const markerStartId = hasStartArrow ? `arrow-start-${uid}` : null;
        const markerEndId = hasEndArrow ? `arrow-end-${uid}` : null;
        const markerSize = 10;

        const markerStart = markerStartId ? `
            <marker id="${markerStartId}" viewBox="0 0 10 10" refX="0" refY="5" markerWidth="${markerSize}" markerHeight="${markerSize}" markerUnits="strokeWidth" orient="auto-start-reverse">
                <path d="M0 0 L10 5 L0 10 Z" fill="${strokeColor}" />
            </marker>` : '';

        const markerEnd = markerEndId ? `
            <marker id="${markerEndId}" viewBox="0 0 10 10" refX="10" refY="5" markerWidth="${markerSize}" markerHeight="${markerSize}" markerUnits="strokeWidth" orient="auto">
                <path d="M0 0 L10 5 L0 10 Z" fill="${strokeColor}" />
            </marker>` : '';

        const markerStartAttr = markerStartId ? `marker-start="url(#${markerStartId})"` : '';
        const markerEndAttr = markerEndId ? `marker-end="url(#${markerEndId})"` : '';

        const dashArray = prstDashToSvgDashArray(shape.strokeDash);
        const dashAttr = dashArray ? ` stroke-dasharray="${dashArray}"` : '';

        const pathD = this.buildConnectorPath(shape.type, vx1, vy1, vx2, vy2);
        const lineEl = pathD
            ? `<path d="${pathD}" fill="none" stroke="${strokeColor}" stroke-width="${strokeWidth}px" stroke-linecap="round" vector-effect="non-scaling-stroke"${dashAttr} ${markerStartAttr} ${markerEndAttr}/>`
            : `<line x1="${vx1}" y1="${vy1}" x2="${vx2}" y2="${vy2}" stroke="${strokeColor}" stroke-width="${strokeWidth}px" stroke-linecap="round" vector-effect="non-scaling-stroke"${dashAttr} ${markerStartAttr} ${markerEndAttr}/>`;

        return `<div class="slide-shape line-shape"${idxAttr} style="${style}">
            <svg viewBox="0 0 100 100" width="100%" height="100%" preserveAspectRatio="none" style="overflow: visible;">
                <defs>${markerStart}${markerEnd}</defs>
                ${lineEl}
            </svg>
        </div>`;
    }

    /**
     * Builds an SVG path `d` attribute for bent and curved connectors.
     * Returns `null` for straight lines — the caller should use a `<line>` element instead.
     * Coordinates are in the 0–100 viewBox space.
     */
    private buildConnectorPath(
        type: string,
        x1: number, y1: number, x2: number, y2: number,
    ): string | null {
        switch (type) {
            case 'bentConnector2': {
                // Single 90° bend: go horizontally to x2, then vertically to y2
                return `M ${x1},${y1} L ${x2},${y1} L ${x2},${y2}`;
            }
            case 'bentConnector3': {
                // Two 90° bends via horizontal midpoint
                const midX = (x1 + x2) / 2;
                return `M ${x1},${y1} L ${midX},${y1} L ${midX},${y2} L ${x2},${y2}`;
            }
            case 'bentConnector4': {
                // Three bends: go 1/3 into x, then full y halfway, then rest of x
                const t1 = x1 + (x2 - x1) / 3;
                const t2 = x1 + (2 * (x2 - x1)) / 3;
                const midY = (y1 + y2) / 2;
                return `M ${x1},${y1} L ${t1},${y1} L ${t1},${midY} L ${t2},${midY} L ${t2},${y2} L ${x2},${y2}`;
            }
            case 'bentConnector5': {
                // Four bends
                const t1 = x1 + (x2 - x1) / 4;
                const t3 = x1 + (3 * (x2 - x1)) / 4;
                const midY = (y1 + y2) / 2;
                return `M ${x1},${y1} L ${t1},${y1} L ${t1},${midY} L ${t3},${midY} L ${t3},${y2} L ${x2},${y2}`;
            }
            case 'curvedConnector2': {
                // Single cubic bezier: control points at (x2, y1)
                return `M ${x1},${y1} Q ${x2},${y1} ${x2},${y2}`;
            }
            case 'curvedConnector3': {
                // S-curve cubic bezier
                return `M ${x1},${y1} C ${x1 + (x2 - x1) * 0.5},${y1} ${x1 + (x2 - x1) * 0.5},${y2} ${x2},${y2}`;
            }
            case 'curvedConnector4': {
                // Double-hump bezier
                const cx1 = x1 + (x2 - x1) * 0.3;
                const cx2 = x1 + (x2 - x1) * 0.7;
                return `M ${x1},${y1} C ${cx1},${y1} ${cx1},${y2} ${(x1 + x2) / 2},${(y1 + y2) / 2} S ${cx2},${y2} ${x2},${y2}`;
            }
            case 'curvedConnector5': {
                // Three-segment bezier
                const mx = (x1 + x2) / 2;
                const my = (y1 + y2) / 2;
                return `M ${x1},${y1} C ${x1 + (mx - x1) * 0.6},${y1} ${mx - (mx - x1) * 0.6},${my} ${mx},${my} S ${x2 - (x2 - mx) * 0.4},${y2} ${x2},${y2}`;
            }
            default:
                return null;
        }
    }

    renderCustomGeometry(shape: CustomShape, idxAttr = ''): string {
        if (!shape.customGeometry || !shape.customGeometry.length) {
            return this.renderShape({ ...shape, type: 'rect' } as AnyShape);
        }

        const x = shape.x, y = shape.y;
        const width = Math.max(0.1, shape.width), height = Math.max(0.1, shape.height);

        let pathsHTML = '';
        for (const path of shape.customGeometry) {
            let fillColor = 'none';
            let fillOpacity = 1;
            if (shape.fill == null || shape.fill === 'none') {
                fillColor = 'none';
            } else if (typeof shape.fill === 'string') {
                fillColor = shape.fill;
            } else if ((shape.fill as SolidFillObject).type === 'solid') {
                fillColor = (shape.fill as SolidFillObject).color ?? '#ffffff';
                if ((shape.fill as SolidFillObject).opacity !== undefined) {
                    fillOpacity = (shape.fill as SolidFillObject).opacity;
                }
            } else if ((shape.fill as GradientFillObject).type === 'gradient') {
                fillColor = '#ffffff';
            }
            const strokeColor = (shape.stroke && shape.stroke !== 'none') ? shape.stroke : 'none';
            const strokeWidth = shape.strokeWidth ?? 1;
            const opacityAttr = fillOpacity < 1 ? ` fill-opacity="${fillOpacity}"` : '';
            const pathData = (path as unknown as { data?: string; d?: string }).data ?? (path as unknown as { d?: string }).d ?? '';
            const dashArray = prstDashToSvgDashArray(shape.strokeDash);
            const dashAttr = (strokeColor !== 'none' && dashArray) ? ` stroke-dasharray="${dashArray}"` : '';
            pathsHTML += `<path d="${pathData}" fill="${fillColor}"${opacityAttr} stroke="${strokeColor}" stroke-width="${strokeWidth}"${dashAttr} vector-effect="non-scaling-stroke"/>`;
        }

        const zIndexStyle = typeof shape.zIndex === 'number' ? `z-index: ${shape.zIndex};` : '';
        const scaleX = shape.flipH ? -1 : 1;
        const scaleY = shape.flipV ? -1 : 1;
        const hasFlip = shape.flipH || shape.flipV;
        const rotPart = shape.rotation ? `rotate(${shape.rotation}deg)` : '';
        const flipPart = hasFlip ? `scale(${scaleX}, ${scaleY})` : '';
        const originStyle = (rotPart || flipPart) ? 'transform-origin: center center; ' : '';
        const transformStyle = (rotPart || flipPart) ? `transform: ${[rotPart, flipPart].filter(Boolean).join(' ')};` : '';
        const style = `position: absolute; left: ${x}%; top: ${y}%; width: ${width}%; height: ${height}%; overflow: visible; ${originStyle}${transformStyle}${zIndexStyle}`;

        let textContent = '';
        if (shape.text) {
            const boxStyle = this.buildTextBoxStyle(shape);
            textContent = `<div class="shape-text-box" style="${boxStyle}">${this.formatShapeText((shape.text as TextContent).paragraphs)}</div>`;
        }

        return `<div class="slide-shape custom-geometry"${idxAttr} style="${style}">
            <svg width="100%" height="100%" viewBox="0 0 100 100" preserveAspectRatio="none" style="overflow: visible;">
                ${pathsHTML}
            </svg>
            ${textContent}
        </div>`;
    }

    renderVideoShape(shape: VideoShape, style: string, transform: string, idxAttr = ''): string {
        const fullStyle = `${style}${transform}`;
        const posterAttr = shape.poster ? ` poster="${shape.poster}"` : '';
        const mimeType = shape.mimeType ?? '';

        if (mimeType === 'image/gif' || (shape.src && /\.gif($|\?)/i.test(shape.src))) {
            return `<div class="slide-shape video"${idxAttr} style="${fullStyle}"><img src="${shape.src}" alt="" style="width:100%;height:100%;object-fit:contain;" /></div>`;
        }

        const typeAttr = mimeType ? ` type="${mimeType}"` : '';

        if (shape.isAudio || (mimeType && mimeType.startsWith('audio/'))) {
            const bgStyle = shape.poster ? `background-image:url('${shape.poster}');background-size:contain;background-repeat:no-repeat;background-position:center;` : '';
            return `<div class="slide-shape audio"${idxAttr} style="${fullStyle}${bgStyle}">` +
                `<audio controls preload="metadata" style="position:absolute;bottom:0;left:0;width:100%;">` +
                `<source src="${shape.src}"${typeAttr} />Your browser does not support audio playback.</audio></div>`;
        }

        return `<div class="slide-shape video"${idxAttr} style="${fullStyle}">` +
            `<video controls preload="metadata"${posterAttr} style="width:100%;height:100%;object-fit:contain;">` +
            `<source src="${shape.src}"${typeAttr} />Your browser does not support video playback.</video></div>`;
    }

    renderTableShape(shape: TableShape, idxAttr = ''): string {
        const columns = shape.columnWidths ?? [];
        const rows = shape.rows ?? [];
        const rowHeights = shape.rowHeights ?? [];
        const width = Math.max(1, shape.width ?? 10);
        const height = Math.max(1, shape.height ?? 10);
        const x = shape.x ?? 0, y = shape.y ?? 0;

        const colTemplate = columns.length > 0
            ? columns.map(w => `${w.toFixed(2)}%`).join(' ')
            : `repeat(${rows[0]?.cells?.length ?? 1}, 1fr)`;
        const rowTemplate = rowHeights.length > 0
            ? rowHeights.map(h => `${h.toFixed(2)}%`).join(' ')
            : `repeat(${rows.length ?? 1}, 1fr)`;
        const zIndexStyle = typeof shape.zIndex === 'number' ? `z-index: ${shape.zIndex};` : '';
        const transform = shape.rotation ? `transform-origin: center center; transform: rotate(${shape.rotation}deg);` : '';
        const tableStyle = `position: absolute; left: ${x}%; top: ${y}%; width: ${width}%; height: ${height}%; display: grid; grid-template-columns: ${colTemplate}; grid-template-rows: ${rowTemplate}; ${zIndexStyle}${transform}box-sizing: border-box; overflow: visible;`;

        let cellsHtml = '';
        for (const row of rows) {
            for (const cell of (row.cells ?? [])) {
                const colSpan = Math.max(1, cell.colSpan ?? 1);
                const rowSpan = Math.max(1, cell.rowSpan ?? 1);

                let cellFill = '';
                if (cell.fill && cell.fill !== 'none') {
                    if (typeof cell.fill === 'string') {
                        cellFill = `background-color: ${cell.fill};`;
                    } else if ((cell.fill as GradientFillObject).type === 'gradient') {
                        const gf = cell.fill as GradientFillObject;
                        const firstStop = gf.gradient?.stops?.[0];
                        const color = firstStop?.color ?? '#ffffff';
                        cellFill = `background-color: ${color};`;
                    }
                }

                const margins = (cell as TableCell & { margins?: { l: number; r: number; t: number; b: number } }).margins
                    ?? { l: 8, r: 8, t: 4, b: 4 };
                const padding = `padding: ${margins.t / 4}px ${margins.r / 4}px ${margins.b / 4}px ${margins.l / 4}px;`;

                let borderStyle = 'border: 1px solid #ddd;';
                if (cell.borders) {
                    const borders: string[] = [];
                    if (cell.borders.top?.color) borders.push(`border-top: ${cell.borders.top.width ?? 1}px solid ${cell.borders.top.color};`);
                    if (cell.borders.bottom?.color) borders.push(`border-bottom: ${cell.borders.bottom.width ?? 1}px solid ${cell.borders.bottom.color};`);
                    if (cell.borders.left?.color) borders.push(`border-left: ${cell.borders.left.width ?? 1}px solid ${cell.borders.left.color};`);
                    if (cell.borders.right?.color) borders.push(`border-right: ${cell.borders.right.width ?? 1}px solid ${cell.borders.right.color};`);
                    if (borders.length > 0) {
                        borderStyle = borders.join('');
                    } else if (shape.stroke) {
                        borderStyle = `border: ${shape.strokeWidth ?? 1}px solid ${shape.stroke};`;
                    }
                }

                const headerStyle = cell.isHeader ? 'font-weight: 700; text-align: center; vertical-align: middle;' : '';
                const colSpanStyle = colSpan > 1 ? `grid-column: span ${colSpan};` : '';
                const rowSpanStyle = rowSpan > 1 ? `grid-row: span ${rowSpan};` : '';
                const textContent = cell.text
                    ? `<div class="table-text-box">${this.formatShapeText((cell.text as TextContent).paragraphs)}</div>`
                    : '';

                cellsHtml += `<div class="table-cell" style="box-sizing: border-box; overflow: visible; ${borderStyle}${cellFill}${padding}${headerStyle}${colSpanStyle}${rowSpanStyle}">${textContent}</div>`;
            }
        }

        return `<div class="slide-shape table-shape"${idxAttr} style="${tableStyle}">${cellsHtml}</div>`;
    }

    buildShapeStyle(shape: ShapeBase): string {
        const slideWidthEMU = ShapeParser.SLIDE_WIDTH_EMU;
        const slideHeightEMU = ShapeParser.SLIDE_HEIGHT_EMU;

        let width = typeof shape.width === 'number' ? shape.width : 0;
        let height = typeof shape.height === 'number' ? shape.height : 0;

        if ((width === 0 || !Number.isFinite(width)) && typeof shape.cxEMU === 'number' && shape.cxEMU > 0) {
            width = (shape.cxEMU / slideWidthEMU) * 100;
        }
        if ((height === 0 || !Number.isFinite(height)) && typeof shape.cyEMU === 'number' && shape.cyEMU > 0) {
            height = (shape.cyEMU / slideHeightEMU) * 100;
        }

        const placeholderType = (shape.placeholderType ?? '').toLowerCase();
        const isFooterLikePlaceholder = shape.isPlaceholder && (
            placeholderType === 'sldnum' ||
            placeholderType === 'ftr' ||
            placeholderType === 'footer' ||
            placeholderType === 'dt'
        );
        if (isFooterLikePlaceholder) {
            if (width < 2) width = 2.5;
            if (height < 2) height = 2.8;
        }

        width = Math.max(0.1, width);
        height = Math.max(0.1, height);

        const x = shape.x ?? 0;
        const y = shape.y ?? 0;

        let style = `position: absolute; left: ${x}%; top: ${y}%; width: ${width}%; height: ${height}%; box-sizing: border-box;`;

        if (typeof shape.zIndex === 'number') {
            style += `z-index: ${shape.zIndex};`;
        }

        if (isFooterLikePlaceholder) {
            // Keep footer/date/slide-number placeholders above decorative bars from templates.
            style += 'z-index: 10000;';
        }

        if (shape.fill) {
            if (shape.fill === 'none') {
                style += 'background: transparent;';
            } else if (typeof shape.fill === 'string') {
                style += `background-color: ${shape.fill};`;
            } else if ((shape.fill as SolidFillObject).type === 'solid') {
                const sf = shape.fill as SolidFillObject;
                const color = sf.color;
                const opacity = sf.opacity !== undefined ? sf.opacity : 1;
                if (opacity < 1) {
                    style += `background-color: ${this.hexToRgba(color, opacity)};`;
                } else {
                    style += `background-color: ${color};`;
                }
            } else if ((shape.fill as GradientFillObject).type === 'gradient') {
                style += this.styleBuilder.createGradientStyle((shape.fill as GradientFillObject).gradient);
            } else if ((shape.fill as ImageFillObject).type === 'image') {
                const imgFill = shape.fill as ImageFillObject;
                style += `background-image: url('${imgFill.url}'); background-size: cover; background-position: center;`;
            }
        }

        if (shape.type === 'picture' && (shape as PictureShape).src) {
            style += `background-image: url('${(shape as PictureShape).src}'); background-size: cover; background-repeat: no-repeat; background-position: center;`;
        }

        if (shape.stroke && shape.stroke !== 'none') {
            // For shapes with polygon clip-path, CSS border is clipped to only the bottom edge.
            // Those shapes get an SVG stroke overlay instead (see buildPolygonStrokeSvg).
            const clipPathCss = CLIP_PATHS[shape.type] ?? '';
            const usesPolygonClip = clipPathCss.includes('polygon(');
            if (!usesPolygonClip) {
                const borderStyle = prstDashToBorderStyle(shape.strokeDash);
                style += `border: ${Math.max(1, shape.strokeWidth ?? 1)}px ${borderStyle} ${shape.stroke};`;
            }
        } else if (shape.stroke === 'none') {
            style += 'border: none;';
        }

        const boxShadowParts: string[] = [];

        if (shape.shadow) {
            const s = shape.shadow;
            const ox = (s.distance ?? 0) * Math.cos(((s.angle ?? 0) * Math.PI) / 180);
            const oy = (s.distance ?? 0) * Math.sin(((s.angle ?? 0) * Math.PI) / 180);
            boxShadowParts.push(`${ox}px ${oy}px ${s.blur ?? 0}px ${this.hexToRgba(s.color ?? '#000000', s.opacity ?? 1)}`);
        }

        if (shape.glow) {
            const g = shape.glow as GlowEffect;
            const gc = this.hexToRgba(g.color, g.opacity);
            const r = g.radius;
            boxShadowParts.push(
                `0 0 ${r}px ${gc}`,
                `0 0 ${r * 2}px ${gc}`,
                `0 0 ${Math.round(r * 0.5)}px ${gc}`,
            );
        }

        if (shape.innerShadow) {
            const is = shape.innerShadow as InnerShadow;
            const ox = (is.distance ?? 0) * Math.cos(((is.angle ?? 0) * Math.PI) / 180);
            const oy = (is.distance ?? 0) * Math.sin(((is.angle ?? 0) * Math.PI) / 180);
            boxShadowParts.push(`inset ${ox}px ${oy}px ${is.blur ?? 0}px ${this.hexToRgba(is.color ?? '#000000', is.opacity ?? 1)}`);
        }

        if (boxShadowParts.length) {
            style += `box-shadow: ${boxShadowParts.join(', ')};`;
        }

        if (shape.reflection) {
            const rf = shape.reflection as ReflectionEffect;
            const dist = Math.round(rf.distance);
            const sizeStop = `${Math.round(rf.size * 100)}%`;
            style += `-webkit-box-reflect: below ${dist}px linear-gradient(rgba(0,0,0,${rf.startOpacity}), rgba(0,0,0,${rf.endOpacity}) ${sizeStop}, transparent);`;
        }

        if (shape.cornerRadius !== null && shape.cornerRadius !== undefined) {
            style += `border-radius: ${shape.cornerRadius * 100}%;`;
        }

        style = this.apply3DEffects(shape, style);

        return style;
    }

    apply3DEffects(shape: ShapeBase, style: string): string {
        const type = shape.type;
        if (type === 'cube') {
            style += 'filter: drop-shadow(-2px 2px 3px rgba(0,0,0,0.3)); transform: perspective(1000px) rotateX(5deg) rotateY(-5deg);';
            style += 'box-shadow: inset -2px -2px 5px rgba(0,0,0,0.2), inset 2px 2px 5px rgba(255,255,255,0.3);';
        } else if (type === 'cylinder') {
            style += 'filter: drop-shadow(-2px 2px 3px rgba(0,0,0,0.3)); box-shadow: inset -3px 0 5px rgba(0,0,0,0.2);';
        } else if (type === 'sphere') {
            style += 'filter: drop-shadow(-3px 3px 5px rgba(0,0,0,0.3));';
        } else if (type === 'cone') {
            style += 'filter: drop-shadow(-2px 2px 3px rgba(0,0,0,0.3)); box-shadow: inset 2px 2px 5px rgba(0,0,0,0.15);';
        } else if (type === 'pyramid') {
            style += 'filter: drop-shadow(-2px 3px 4px rgba(0,0,0,0.3)); transform: perspective(1000px) rotateX(3deg);';
        } else if (type === 'ribbon' || type === 'ribbon2') {
            style += 'filter: drop-shadow(2px 2px 3px rgba(0,0,0,0.2));';
        } else if (type.includes('curved') || type === 'doubleWave') {
            style += 'filter: drop-shadow(1px 2px 2px rgba(0,0,0,0.15));';
        } else if (type.includes('action') || type.includes('explosion') || type.includes('star')) {
            style += 'filter: drop-shadow(1px 1px 2px rgba(0,0,0,0.15));';
        }
        return style;
    }

    adjustBrightness(hex: string, amount: number): string {
        const color = hex.replace('#', '');
        const num = parseInt(color, 16);
        const r = Math.min(255, Math.max(0, (num >> 16) + amount));
        const g = Math.min(255, Math.max(0, ((num >> 8) & 0x00ff) + amount));
        const b = Math.min(255, Math.max(0, (num & 0x0000ff) + amount));
        return '#' + (0x1000000 + r * 0x10000 + g * 0x100 + b).toString(16).slice(1);
    }

    hexToRgba(hex: string, alpha = 1): string {
        const clean = hex.replace('#', '');
        const r = parseInt(clean.substring(0, 2), 16);
        const g = parseInt(clean.substring(2, 4), 16);
        const b = parseInt(clean.substring(4, 6), 16);
        return `rgba(${r}, ${g}, ${b}, ${alpha})`;
    }

    getShapeClipPath(type: string): string {
        return CLIP_PATHS[type] ?? '';
    }

    /**
     * Extracts percentage-based polygon points from a CSS clip-path string like
     * `clip-path: polygon(50% 0%, 0% 100%, 100% 100%);`
     * and returns them as SVG `points` attribute value in "x,y x,y ..." form using
     * a 100x100 coordinate space.
     * Returns null if the clip-path is not a simple polygon() form.
     */
    clipPathToSvgPolygonPoints(clipPathCss: string): string | null {
        const polygonMatch = clipPathCss.match(/polygon\(([^)]+)\)/);
        if (!polygonMatch) return null;
        const pairs = polygonMatch[1].split(',').map(p => p.trim());
        const points = pairs.map(pair => {
            const [x, y] = pair.split(/\s+/);
            const xVal = parseFloat(x);
            const yVal = parseFloat(y);
            if (isNaN(xVal) || isNaN(yVal)) return null;
            return `${xVal},${yVal}`;
        });
        if (points.some(p => p === null)) return null;
        return (points as string[]).join(' ');
    }

    /**
     * Builds an SVG overlay string that draws the polygon stroke for shapes
     * that use CSS clip-path: polygon(). The stroke is drawn in the SVG
     * so it is not clipped by the CSS clip-path on the parent div.
     */
    buildPolygonStrokeSvg(shape: ShapeBase, clipPathCss: string): string {
        if (!shape.stroke || shape.stroke === 'none') return '';
        const points = this.clipPathToSvgPolygonPoints(clipPathCss);
        if (!points) return '';
        const strokeWidth = Math.max(1, shape.strokeWidth ?? 1);
        const borderStyle = prstDashToBorderStyle(shape.strokeDash);
        const dashArray = prstDashToSvgDashArray(shape.strokeDash);
        const dashAttr = dashArray ? ` stroke-dasharray="${dashArray}"` : '';
        const strokeLinejoin = 'miter';
        // Use vector-effect non-scaling-stroke so thickness doesn't scale with shape
        return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;" aria-hidden="true"><polygon points="${points}" fill="none" stroke="${shape.stroke}" stroke-width="${strokeWidth}" stroke-linejoin="${strokeLinejoin}"${dashAttr} vector-effect="non-scaling-stroke" /></svg>`;
    }

    formatShapeText(textParts: TextRun[][]): string {
        if (!textParts || !Array.isArray(textParts)) return '';

        const BASE_FONT_SIZE = 18;
        const counters = new Array<number | null>(10).fill(null);

        const escapeAttr = (value: unknown): string => {
            return String(value ?? '')
                .replace(/&/g, '&amp;')
                .replace(/"/g, '&quot;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;');
        };

        return textParts.map(paragraph => {
            const meta = paragraph?.[0] ?? {} as TextRun;
            const paragraphAlign = this.toCssParagraphAlign(meta.align);
            const lvl = typeof meta.indentLevel === 'number' ? meta.indentLevel : 0;
            const bullet = meta.bullet ?? null;
            const spaceBeforeEm = typeof meta.spaceBeforeEm === 'number' ? meta.spaceBeforeEm : null;
            const spaceAfterEm = typeof meta.spaceAfterEm === 'number' ? meta.spaceAfterEm : null;
            const lineHeight = typeof meta.lineHeight === 'number' ? meta.lineHeight : null;

            const runsHtml = paragraph.map(run => {
                let html = this.textFormatter.escapeHtml(run.text);
                let style = '';
                if (run.color) style += `color: ${run.color};`;
                if (run.highlight) style += `background-color: ${run.highlight};`;
                if (run.fontSize) {
                    const emSize = run.fontSize / BASE_FONT_SIZE;
                    style += `font-size: ${emSize.toFixed(3)}em;`;
                }
                if (run.fontFamily) style += `font-family: ${run.fontFamily};`;
                if (run.bold) style += 'font-weight: 700;';
                if (run.italic) style += 'font-style: italic;';
                const decorations: string[] = [];
                if (run.underline) decorations.push('underline');
                if (run.strikethrough) decorations.push('line-through');
                if (decorations.length) style += `text-decoration: ${decorations.join(' ')};`;
                if (run.textTransform && run.textTransform !== 'none') {
                    if (run.textTransform === 'small-caps') style += 'font-variant: small-caps;';
                    else if (run.textTransform === 'uppercase') style += 'text-transform: uppercase;';
                }
                if (run.shadow) {
                    const s = run.shadow;
                    const txOffsetX = (s.distance ?? 0) * Math.cos(((s.angle ?? 0) * Math.PI) / 180);
                    const txOffsetY = (s.distance ?? 0) * Math.sin(((s.angle ?? 0) * Math.PI) / 180);
                    style += `text-shadow: ${txOffsetX}px ${txOffsetY}px ${s.blur ?? 0}px ${s.color ?? '#000'};`;
                }
                if (style) html = `<span style="${style}">${html}</span>`;
                if (run.superscript) html = `<sup>${html}</sup>`;
                if (run.subscript) html = `<sub>${html}</sub>`;

                const link = run.link as unknown as { kind?: string; href?: string; slideIndex?: number } | null;
                if (link?.kind === 'url' && link.href) {
                    const href = escapeAttr(link.href);
                    // Use data-pptx-href to prevent the browser from opening the link on
                    // plain click; SlidesApp handles opening only on Ctrl+click.
                    html = `<a class="pptx-link" data-pptx-href="${href}" title="${href}">${html}</a>`;
                } else if (link?.kind === 'slide' && Number.isFinite(link.slideIndex)) {
                    html = `<a class="pptx-link" data-pptx-slide="${link.slideIndex}">${html}</a>`;
                }
                return html;
            }).join('');

            const bulletEnabled = bullet && bullet.type !== 'none' && (bullet.type === 'char' || bullet.type === 'auto' || bullet.type === 'picture');
            const marLEm = typeof meta.marLEm === 'number' ? meta.marLEm : null;
            const indentEm = typeof meta.indentEm === 'number' ? meta.indentEm : null;
            const marginTop = spaceBeforeEm !== null ? `margin-top: ${spaceBeforeEm.toFixed(3)}em;` : '';
            const marginBottom = spaceAfterEm !== null ? `margin-bottom: ${spaceAfterEm.toFixed(3)}em;` : '';
            const lineHt = lineHeight !== null ? `line-height: ${lineHeight.toFixed(3)};` : '';
            const paragraphStyle = `${marginTop}${marginBottom}${lineHt}`;

            if (!bulletEnabled) {
                for (let i = lvl; i < counters.length; i++) counters[i] = null;
                const padLeft = marLEm !== null ? `padding-left: ${marLEm.toFixed(3)}em;` : '';
                const textIndent = indentEm !== null ? `text-indent: ${indentEm.toFixed(3)}em;` : '';
                return `<div class="pptx-paragraph" style="text-align: ${paragraphAlign}; white-space: inherit; ${padLeft}${textIndent}${paragraphStyle}">${runsHtml}</div>`;
            }

            for (let i = lvl + 1; i < counters.length; i++) counters[i] = null;

            let marker = '•';
            let markerIsHtml = false;
            if (bullet!.type === 'auto') {
                const startAt = Number.isFinite(bullet!.startAt!) ? bullet!.startAt! : 1;
                if (counters[lvl] === null) counters[lvl] = startAt;
                const numType = (bullet!.numType ?? '').toLowerCase();

                const formatAutoNumber = (value: number): string => {
                    const n = Math.max(1, value);
                    const toRoman = (val: number): string => {
                        const romans = [
                            { v: 1000, s: 'M' }, { v: 900, s: 'CM' }, { v: 500, s: 'D' }, { v: 400, s: 'CD' },
                            { v: 100, s: 'C' }, { v: 90, s: 'XC' }, { v: 50, s: 'L' }, { v: 40, s: 'XL' },
                            { v: 10, s: 'X' }, { v: 9, s: 'IX' }, { v: 5, s: 'V' }, { v: 4, s: 'IV' }, { v: 1, s: 'I' }
                        ];
                        let num = val; let res = '';
                        for (const r of romans) { while (num >= r.v) { res += r.s; num -= r.v; } }
                        return res;
                    };
                    const toAlpha = (val: number, upper: boolean): string => {
                        let num = val; let res = '';
                        while (num > 0) {
                            num--;
                            res = String.fromCharCode(97 + (num % 26)) + res;
                            num = Math.floor(num / 26);
                        }
                        return upper ? res.toUpperCase() : res;
                    };
                    if (numType.includes('roman')) {
                        const roman = toRoman(n);
                        return numType.includes('lc') ? roman.toLowerCase() : roman;
                    }
                    if (numType.includes('alpha') || numType.includes('alph')) {
                        return toAlpha(n, numType.includes('uc'));
                    }
                    return String(n);
                };

                const rawMarker = formatAutoNumber(counters[lvl]!);
                let prefix = '', suffix = '.';
                if (numType.includes('parenboth')) { prefix = '('; suffix = ')'; }
                else if (numType.includes('parenr') || numType.includes('paren')) { suffix = ')'; }

                marker = `${prefix}${rawMarker}${suffix}`;
                counters[lvl] = (counters[lvl] ?? 0) + 1;
            } else if (bullet!.type === 'char') {
                marker = bullet!.char ?? '•';
            } else if (bullet!.type === 'picture') {
                const src = bullet!.imageSrc ?? '';
                if (src) {
                    marker = `<img src="${escapeAttr(src)}" alt="" draggable="false" style="display:block;width:100%;height:auto;max-height:1.2em;object-fit:contain;" />`;
                    markerIsHtml = true;
                } else {
                    marker = '•';
                }
            }

            const paddingLeftEm = marLEm !== null ? marLEm : (lvl * 1.25);
            const markerOffsetEm = (indentEm !== null && indentEm < 0) ? indentEm : 0;
            const markerWidthEm = (indentEm !== null && indentEm < 0) ? Math.max(0.5, -indentEm) : 1.2;
            const safeLvl = Math.max(0, Math.min(9, lvl));

            const firstRun = paragraph.find(r => r.text && r.text.trim());
            let markerStyle = `margin-left: ${markerOffsetEm.toFixed(3)}em; width: ${markerWidthEm.toFixed(3)}em;`;

            const bulletColor = bullet!.color ?? firstRun?.color ?? null;
            if (bulletColor && bullet!.type !== 'picture') markerStyle += ` color: ${bulletColor};`;

            const bulletFont = bullet!.font ?? firstRun?.fontFamily ?? null;
            if (bulletFont && bullet!.type !== 'picture') markerStyle += ` font-family: ${bulletFont};`;

            if (bullet && typeof bullet.sizePct === 'number' && bullet.type !== 'picture') {
                const firstRunFontSize = firstRun?.fontSize ?? BASE_FONT_SIZE;
                const bulletFontSize = firstRunFontSize * (bullet.sizePct / 100);
                markerStyle += ` font-size: ${(bulletFontSize / BASE_FONT_SIZE).toFixed(3)}em;`;
            } else if (bullet && typeof bullet.sizePts === 'number' && bullet.type !== 'picture') {
                markerStyle += ` font-size: ${(bullet.sizePts / BASE_FONT_SIZE).toFixed(3)}em;`;
            } else if (firstRun?.fontSize && bullet!.type !== 'picture') {
                markerStyle += ` font-size: ${(firstRun.fontSize / BASE_FONT_SIZE).toFixed(3)}em;`;
            }

            if (bullet!.type === 'picture') {
                markerStyle += ' text-align: center; line-height: 1;';
            }

            return `
                <div class="pptx-paragraph pptx-bullet pptx-lvl-${safeLvl}" style="padding-left: ${paddingLeftEm.toFixed(3)}em; white-space: normal; min-width: 0; width: 100%; ${paragraphStyle}">
                    <span class="pptx-bullet-marker" style="${markerStyle}">${markerIsHtml ? marker : this.textFormatter.escapeHtml(marker)}</span>
                    <span class="pptx-bullet-content" style="text-align: ${paragraphAlign}; white-space: normal; min-width: 0; width: 100%; overflow-wrap: anywhere; word-break: break-word;">${runsHtml}</span>
                </div>
            `;
        }).join('');
    }

    private toCssParagraphAlign(rawAlign: string | undefined): 'left' | 'center' | 'right' | 'justify' {
        if (!rawAlign) return 'left';
        const align = rawAlign.toLowerCase();
        if (align === 'center' || align === 'ctr') return 'center';
        if (align === 'right' || align === 'r' || align === 'end') return 'right';
        if (align === 'justify' || align === 'just') return 'justify';
        return 'left';
    }
}
