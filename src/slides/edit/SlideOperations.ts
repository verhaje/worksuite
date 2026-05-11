import type { AnyShape, ParsedSlide, PictureShape, VideoShape, ShapeBase, TextContent, DiagramShape, DiagramType, DiagramNode, ChartShape } from '../types';
import { createDefaultStaticChart } from '@/shared/chart/staticChartUtils';
import type { StaticChartType } from '@/shared/chart/types';

/** Default slide size used for new presentations (16:9 at standard EMU). */
const DEFAULT_SLIDE_SIZE = {
  cx: 9144000,
  cy: 5143500,
  ratio: 9144000 / 5143500,
  invRatio: 5143500 / 9144000,
};

// ─── Slide-level operations ────────────────────────────────────────────────

/** Create a blank slide with the same slide size as an existing slide (or defaults). */
export function createBlankSlide(referenceSlide?: ParsedSlide): ParsedSlide {
  return {
    background: { type: null, color: '#FFFFFF', gradient: null, image: null },
    shapes: [],
    layoutPath: referenceSlide?.layoutPath ?? '',
    textStyles: referenceSlide?.textStyles ?? null,
    masterPath: referenceSlide?.masterPath ?? '',
    slideSize: referenceSlide?.slideSize ?? DEFAULT_SLIDE_SIZE,
    sourceSlidePath: null,
    sourceSlideRelsPath: null,
  };
}

/** Insert a blank slide after the given index. Returns the new slide index. */
export function addSlide(slides: ParsedSlide[], afterIndex: number): number {
  const ref = slides[afterIndex] ?? slides[slides.length - 1];
  const newSlide = createBlankSlide(ref);
  slides.splice(afterIndex + 1, 0, newSlide);
  return afterIndex + 1;
}

/** Duplicate the slide at the given index. Returns the new slide index. */
export function duplicateSlide(slides: ParsedSlide[], index: number): number {
  const source = slides[index];
  if (!source) return index;
  const clone = structuredClone(source) as ParsedSlide;
  clone.sourceSlidePath = null;
  clone.sourceSlideRelsPath = null;
  slides.splice(index + 1, 0, clone);
  return index + 1;
}

/** Remove the slide at the given index. Returns the new active index. */
export function removeSlide(slides: ParsedSlide[], index: number): number {
  if (slides.length <= 1) return 0;  // never remove the last slide
  slides.splice(index, 1);
  return Math.min(index, slides.length - 1);
}

/**
 * Remove multiple slides by their indices. Indices need not be sorted.
 * Returns the new active index (the first non-deleted slide before the lowest deleted index, or 0).
 */
export function removeSlides(slides: ParsedSlide[], indices: number[]): number {
  if (slides.length - indices.length < 1) return 0; // keep at least one slide
  const sorted = [...new Set(indices)].sort((a, b) => b - a); // descending so splices stay valid
  const minIdx = sorted[sorted.length - 1];
  for (const idx of sorted) {
    slides.splice(idx, 1);
  }
  return Math.min(minIdx, slides.length - 1);
}

/**
 * Move a slide from one index to another. Mutates the array in place.
 * Returns the new index where the slide landed.
 */
export function moveSlide(slides: ParsedSlide[], fromIndex: number, toIndex: number): number {
  if (fromIndex === toIndex) return fromIndex;
  const [slide] = slides.splice(fromIndex, 1);
  const insertAt = toIndex > fromIndex ? toIndex - 1 : toIndex;
  slides.splice(insertAt, 0, slide);
  return insertAt;
}

// ─── Shape-level operations ────────────────────────────────────────────────

/** Generate an incrementing shape ID scoped to a slide. */
function nextShapeId(shapes: AnyShape[]): number {
  const max = shapes.reduce((m, s) => Math.max(m, (s as ShapeBase).shapeId ?? 0), 0);
  return max + 1;
}

/** Add a plain text box at the center of the given slide. Returns the shape index. */
export function addTextBox(slide: ParsedSlide, initialText = 'Text'): number {
  const shape: ShapeBase = {
    type: 'rect',
    x: 30, y: 35, width: 40, height: 15,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    fill: 'none',
    stroke: 'none',
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    text: {
      paragraphs: [[{ text: initialText, fontSize: 24, color: '#000000' }]],
    },
    textVAlign: 'middle',
    textWrap: true,
    zIndex: (slide.shapes.length + 1) * 10,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/**
 * Add a picture shape to the slide.
 * @param src  - Object URL or data URL for the image.
 * @returns The index of the newly added shape.
 */
export function addImage(slide: ParsedSlide, src: string): number {
  const shape: PictureShape = {
    type: 'picture',
    x: 25, y: 20, width: 50, height: 50,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    src,
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/**
 * Add a video (or audio) shape to the slide.
 * @param src      - Data URL for the video/audio file.
 * @param mimeType - MIME type of the media (e.g. "video/mp4").
 * @param isAudio  - True when the file is audio-only.
 * @returns The index of the newly added shape.
 */
export function addVideo(
  slide: ParsedSlide,
  src: string,
  mimeType: string,
  isAudio: boolean,
): number {
  const shape: VideoShape = {
    type: 'video',
    x: 20, y: 15, width: 60, height: 56,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    src,
    mimeType,
    poster: null,
    isAudio,
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/**
 * Add a geometric shape (rectangle, ellipse, arrow, etc.) to the slide.
 * The `shapeType` must match a key in the slides ShapeRenderer CLIP_PATHS map.
 * Returns the index of the newly added shape.
 */
export function addShape(slide: ParsedSlide, shapeType: string): number {
  const shape: ShapeBase = {
    type: shapeType,
    x: 30, y: 30, width: 40, height: 30,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    fill: 'none',
    stroke: '#111827',
    strokeWidth: 1,
    strokeDash: 'solid',
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/** Add a default 3x3 table shape to the slide. Returns the new shape index. */
export function addTable(slide: ParsedSlide, rows = 3, cols = 3): number {
  const rowCount = Math.max(1, rows);
  const colCount = Math.max(1, cols);
  const rowHeights = Array.from({ length: rowCount }, () => 100 / rowCount);
  const columnWidths = Array.from({ length: colCount }, () => 100 / colCount);

  const tableRows = Array.from({ length: rowCount }, (_, r) => ({
    cells: Array.from({ length: colCount }, (_, c) => ({
      text: {
        paragraphs: [[{ text: r === 0 ? `Header ${c + 1}` : '', fontSize: 16, color: '#111827', bold: r === 0 }]],
      },
      fill: r === 0 ? '#eef2ff' : '#ffffff',
      colSpan: 1,
      rowSpan: 1,
      borders: {
        top: { color: '#9ca3af', width: 1 },
        bottom: { color: '#9ca3af', width: 1 },
        left: { color: '#9ca3af', width: 1 },
        right: { color: '#9ca3af', width: 1 },
      },
    })),
  }));

  const shape = {
    type: 'table' as const,
    x: 20,
    y: 22,
    width: 60,
    height: 42,
    xEMU: 0,
    yEMU: 0,
    cxEMU: 0,
    cyEMU: 0,
    columnWidths,
    rowHeights,
    rows: tableRows,
    borderColor: '#9ca3af',
    borderWidth: 1,
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
  };

  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/** Remove the shape at the given index from the slide. */
export function removeShape(slide: ParsedSlide, shapeIdx: number): void {
  slide.shapes.splice(shapeIdx, 1);
}

/** Update mutable fields of a shape. */
export function updateShape(
  slide: ParsedSlide,
  shapeIdx: number,
  fields: Partial<ShapeBase>,
): void {
  const shape = slide.shapes[shapeIdx];
  if (!shape) return;
  Object.assign(shape, fields);
}

/**
 * Update the text content of a shape.
 * Merges new paragraphs, preserving runs where possible.
 */
export function updateShapeText(
  slide: ParsedSlide,
  shapeIdx: number,
  newText: TextContent,
): void {
  const shape = slide.shapes[shapeIdx] as ShapeBase;
  if (!shape) return;
  shape.text = newText;
}

/** Default node labels per diagram type for newly inserted diagrams. */
const DEFAULT_NODES: Record<DiagramType, string[]> = {
  list:      ['First Item', 'Second Item', 'Third Item'],
  process:   ['Step 1', 'Step 2', 'Step 3'],
  hierarchy: ['Manager', 'Report A', 'Report B'],
  cycle:     ['Planning', 'Execution', 'Review', 'Improve'],
};

/**
 * Add a new diagram (SmartArt) shape to the slide.
 * Returns the index of the newly added shape.
 */
export function addDiagram(slide: ParsedSlide, diagramType: DiagramType = 'list'): number {
  const labels = DEFAULT_NODES[diagramType];

  // Build a simple flat list; hierarchy gets parent IDs assigned below
  const nodes = labels.map((text, i) => ({ id: `n${i}`, text }));
  if (diagramType === 'hierarchy' && nodes.length >= 3) {
    (nodes[1] as DiagramShape['nodes'][number]).parentId = 'n0';
    (nodes[2] as DiagramShape['nodes'][number]).parentId = 'n0';
  }

  const shape: DiagramShape = {
    type: 'diagram',
    diagramType,
    nodes,
    accentColor: '#3b82f6',
    x: 20, y: 20, width: 60, height: 55,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    fill: 'none',
    stroke: 'none',
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}

/**
 * Add a static chart shape to the slide.
 * @param type - Optional chart type; defaults to 'col'.
 * Returns the index of the newly added shape.
 */
export function addChart(slide: ParsedSlide, type: StaticChartType = 'col'): number {
  const shape: ChartShape = {
    type: 'chart',
    x: 15, y: 15, width: 70, height: 60,
    xEMU: 0, yEMU: 0, cxEMU: 0, cyEMU: 0,
    fill: 'none',
    stroke: 'none',
    layer: 'slide',
    shapeId: nextShapeId(slide.shapes),
    zIndex: (slide.shapes.length + 1) * 10,
    userChart: createDefaultStaticChart(type),
    chartData: null,
    chartRelId: null,
    chartTarget: null,
  };
  slide.shapes.push(shape as AnyShape);
  return slide.shapes.length - 1;
}
