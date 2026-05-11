/**
 * ShapeDefinitions — Catalogue of insertable shapes shared between the Slides and Word apps.
 *
 * Each entry carries:
 *  - `type`       : geometry key that matches the CLIP_PATHS map in slides/renderers/shape-renderer.ts
 *  - `label`      : human-readable name shown in the shape picker
 *  - `category`   : grouping for the picker panel
 *  - `previewSvg` : inline SVG string rendered inside each picker button
 */

export type ShapeCategory = 'Basic' | 'Arrows' | 'Stars & Banners' | 'Callouts' | 'Flowchart' | '3D & Misc';

export interface ShapeDefinition {
  /** Geometry type key — must match CLIP_PATHS keys used by the slides ShapeRenderer. */
  readonly type: string;
  readonly label: string;
  readonly category: ShapeCategory;
  /** Inline SVG string used as the preview inside the picker button. */
  readonly previewSvg: string;
}

// ── SVG preview helpers ──────────────────────────────────────────────────────

const FILL = 'var(--color-primary, #3b82f6)';

/** Build an SVG polygon preview from a CSS clip-path polygon string (percentage pairs). */
function polygonSvg(clipPathPolygon: string): string {
  // "50% 0%, 0% 100%, 100% 100%" → SVG polygon points "50,0 0,100 100,100"
  const points = clipPathPolygon
    .split(',')
    .map((pair) =>
      pair
        .trim()
        .replace(/%/g, '')
        .trim()
        .split(/\s+/)
        .join(','),
    )
    .join(' ');
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><polygon points="${points}" fill="${FILL}"/></svg>`;
}

function rectSvg(rx = 0): string {
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><rect x="4" y="18" width="92" height="64" rx="${rx}" ry="${rx}" fill="${FILL}"/></svg>`;
}

function ellipseSvg(): string {
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><ellipse cx="50" cy="50" rx="48" ry="34" fill="${FILL}"/></svg>`;
}

function pathSvg(d: string): string {
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><path d="${d}" fill="${FILL}"/></svg>`;
}

function circleSvg(): string {
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><circle cx="50" cy="50" r="46" fill="${FILL}"/></svg>`;
}

function lineSvg(): string {
  return `<svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg" width="28" height="28"><line x1="5" y1="50" x2="95" y2="50" stroke="${FILL}" stroke-width="6" stroke-linecap="round"/></svg>`;
}

// ── Shape catalogue ──────────────────────────────────────────────────────────

export const SHAPE_DEFINITIONS: readonly ShapeDefinition[] = [
  // ── Basic ──────────────────────────────────────────────────────────────────
  { type: 'rect',          label: 'Rectangle',           category: 'Basic',           previewSvg: rectSvg(0) },
  { type: 'roundRect',     label: 'Rounded Rectangle',   category: 'Basic',           previewSvg: rectSvg(12) },
  { type: 'ellipse',       label: 'Ellipse',              category: 'Basic',           previewSvg: ellipseSvg() },
  { type: 'triangle',      label: 'Triangle',             category: 'Basic',           previewSvg: polygonSvg('50% 0%, 0% 100%, 100% 100%') },
  { type: 'rightTriangle', label: 'Right Triangle',       category: 'Basic',           previewSvg: polygonSvg('0% 0%, 0% 100%, 100% 100%') },
  { type: 'diamond',       label: 'Diamond',              category: 'Basic',           previewSvg: polygonSvg('50% 0%, 100% 50%, 50% 100%, 0% 50%') },
  { type: 'parallelogram', label: 'Parallelogram',        category: 'Basic',           previewSvg: polygonSvg('20% 0%, 100% 0%, 80% 100%, 0% 100%') },
  { type: 'trapezoid',     label: 'Trapezoid',            category: 'Basic',           previewSvg: polygonSvg('20% 0%, 80% 0%, 100% 100%, 0% 100%') },
  { type: 'pentagon',      label: 'Pentagon',             category: 'Basic',           previewSvg: polygonSvg('50% 0%, 100% 38%, 82% 100%, 18% 100%, 0% 38%') },
  { type: 'hexagon',       label: 'Hexagon',              category: 'Basic',           previewSvg: polygonSvg('25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%') },
  { type: 'heptagon',      label: 'Heptagon',             category: 'Basic',           previewSvg: polygonSvg('50% 0%, 90% 20%, 100% 60%, 75% 100%, 25% 100%, 0% 60%, 10% 20%') },
  { type: 'octagon',       label: 'Octagon',              category: 'Basic',           previewSvg: polygonSvg('30% 0%, 70% 0%, 100% 30%, 100% 70%, 70% 100%, 30% 100%, 0% 70%, 0% 30%') },
  { type: 'chevron',       label: 'Chevron',              category: 'Basic',           previewSvg: polygonSvg('0% 0%, 75% 0%, 100% 50%, 75% 100%, 0% 100%, 25% 50%') },
  { type: 'plus',          label: 'Plus',                 category: 'Basic',           previewSvg: polygonSvg('33% 0%, 67% 0%, 67% 33%, 100% 33%, 100% 67%, 67% 67%, 67% 100%, 33% 100%, 33% 67%, 0% 67%, 0% 33%, 33% 33%') },
  // ── Arrows ─────────────────────────────────────────────────────────────────
  { type: 'rightArrow',    label: 'Right Arrow',          category: 'Arrows',          previewSvg: polygonSvg('0% 20%, 60% 20%, 60% 0%, 100% 50%, 60% 100%, 60% 80%, 0% 80%') },
  { type: 'leftArrow',     label: 'Left Arrow',           category: 'Arrows',          previewSvg: polygonSvg('40% 0%, 40% 20%, 100% 20%, 100% 80%, 40% 80%, 40% 100%, 0% 50%') },
  { type: 'upArrow',       label: 'Up Arrow',             category: 'Arrows',          previewSvg: polygonSvg('50% 0%, 100% 40%, 80% 40%, 80% 100%, 20% 100%, 20% 40%, 0% 40%') },
  { type: 'downArrow',     label: 'Down Arrow',           category: 'Arrows',          previewSvg: polygonSvg('20% 0%, 80% 0%, 80% 60%, 100% 60%, 50% 100%, 0% 60%, 20% 60%') },
  { type: 'leftRightArrow',label: 'Left-Right Arrow',     category: 'Arrows',          previewSvg: polygonSvg('0% 40%, 40% 40%, 40% 0%, 60% 0%, 60% 40%, 100% 40%, 100% 60%, 60% 60%, 60% 100%, 40% 100%, 40% 60%, 0% 60%') },
  { type: 'upDownArrow',   label: 'Up-Down Arrow',        category: 'Arrows',          previewSvg: polygonSvg('40% 0%, 0% 40%, 40% 40%, 40% 60%, 0% 60%, 40% 100%, 60% 100%, 100% 60%, 60% 60%, 60% 40%, 100% 40%, 60% 0%') },
  { type: 'quadArrow',     label: 'Quad Arrow',           category: 'Arrows',          previewSvg: polygonSvg('35% 0%, 65% 0%, 65% 35%, 100% 35%, 100% 65%, 65% 65%, 65% 100%, 35% 100%, 35% 65%, 0% 65%, 0% 35%, 35% 35%') },
  { type: 'curvedRightArrow', label: 'Curved Right Arrow', category: 'Arrows',         previewSvg: polygonSvg('0% 30%, 60% 30%, 60% 0%, 100% 50%, 60% 100%, 60% 70%, 0% 70%') },
  { type: 'curvedLeftArrow',  label: 'Curved Left Arrow',  category: 'Arrows',         previewSvg: polygonSvg('0% 50%, 40% 0%, 40% 30%, 100% 30%, 100% 70%, 40% 70%, 40% 100%') },
  { type: 'curvedUpArrow',    label: 'Curved Up Arrow',    category: 'Arrows',         previewSvg: polygonSvg('50% 0%, 100% 40%, 70% 40%, 70% 100%, 30% 100%, 30% 40%, 0% 40%') },
  { type: 'curvedDownArrow',  label: 'Curved Down Arrow',  category: 'Arrows',         previewSvg: polygonSvg('30% 0%, 70% 0%, 70% 60%, 100% 60%, 50% 100%, 0% 60%, 30% 60%') },
  // ── Stars & Banners ────────────────────────────────────────────────────────
  { type: 'star4',         label: '4-Point Star',         category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 61% 39%, 100% 50%, 61% 61%, 50% 100%, 39% 61%, 0% 50%, 39% 39%') },
  { type: 'star5',         label: '5-Point Star',         category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 61% 35%, 98% 35%, 68% 57%, 79% 91%, 50% 70%, 21% 91%, 32% 57%, 2% 35%, 39% 35%') },
  { type: 'star6',         label: '6-Point Star',         category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 61% 25%, 90% 10%, 75% 40%, 95% 60%, 60% 50%, 75% 90%, 50% 65%, 25% 90%, 40% 50%, 5% 60%, 25% 40%, 10% 10%') },
  { type: 'star7',         label: '7-Point Star',         category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 59% 30%, 87% 18%, 68% 43%, 98% 50%, 68% 57%, 87% 82%, 59% 70%, 50% 100%, 41% 70%, 13% 82%, 32% 57%, 2% 50%, 32% 43%, 13% 18%, 41% 30%') },
  { type: 'star8',         label: '8-Point Star',         category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 57% 36%, 85% 15%, 64% 43%, 100% 50%, 64% 57%, 85% 85%, 57% 64%, 50% 100%, 43% 64%, 15% 85%, 36% 57%, 0% 50%, 36% 43%, 15% 15%, 43% 36%') },
  { type: 'star10',        label: '10-Point Star',        category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%,55% 32%,72% 12%,64% 44%,90% 37%,73% 62%,100% 72%,75% 80%,90% 100%,60% 92%,50% 100%,40% 92%,10% 100%,25% 80%,0% 72%,27% 62%,10% 37%,36% 44%,28% 12%,45% 32%') },
  { type: 'star12',        label: '12-Point Star',        category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%,54% 29%,66% 10%,64% 39%,79% 21%,70% 47%,90% 40%,74% 60%,100% 63%,77% 74%,96% 84%,69% 82%,75% 100%,55% 88%,50% 100%,45% 88%,25% 100%,31% 82%,4% 84%,23% 74%,0% 63%,26% 60%,10% 47%,30% 40%,21% 21%,36% 39%,34% 10%,46% 29%') },
  { type: 'heart',         label: 'Heart',                category: 'Stars & Banners', previewSvg: polygonSvg('50% 100%, 0% 30%, 25% 0%, 50% 15%, 75% 0%, 100% 30%') },
  { type: 'lightning',     label: 'Lightning Bolt',       category: 'Stars & Banners', previewSvg: polygonSvg('60% 0%, 30% 50%, 55% 50%, 40% 100%, 70% 45%, 45% 45%') },
  { type: 'sun',           label: 'Sun',                  category: 'Stars & Banners', previewSvg: polygonSvg('50% 0%, 56% 26%, 72% 10%, 62% 32%, 90% 30%, 70% 46%, 100% 50%, 70% 54%, 90% 70%, 62% 68%, 72% 90%, 56% 74%, 50% 100%, 44% 74%, 28% 90%, 38% 68%, 10% 70%, 30% 54%, 0% 50%, 30% 46%, 10% 30%, 38% 32%, 28% 10%, 44% 26%') },
  { type: 'moon',          label: 'Moon',                 category: 'Stars & Banners', previewSvg: polygonSvg('100% 0%, 60% 0%, 30% 15%, 10% 35%, 5% 55%, 10% 75%, 30% 90%, 60% 100%, 100% 100%, 74% 80%, 55% 60%, 50% 40%, 55% 20%') },
  // ── Callouts ───────────────────────────────────────────────────────────────
  { type: 'speechBubble',  label: 'Speech Bubble',        category: 'Callouts',        previewSvg: polygonSvg('0% 0%, 100% 0%, 100% 85%, 20% 85%, 10% 100%, 15% 85%, 0% 85%') },
  { type: 'speechBubbleOval', label: 'Oval Speech Bubble', category: 'Callouts',      previewSvg: ellipseSvg() },
  { type: 'calloutRect',   label: 'Callout',              category: 'Callouts',        previewSvg: polygonSvg('0% 0%, 85% 0%, 100% 50%, 85% 100%, 0% 100%') },
  { type: 'calloutRoundRect', label: 'Rounded Callout',   category: 'Callouts',       previewSvg: polygonSvg('5% 0%, 85% 0%, 100% 5%, 100% 50%, 100% 95%, 85% 100%, 5% 100%, 0% 95%, 0% 5%') },
  { type: 'calloutOval',   label: 'Oval Callout',         category: 'Callouts',       previewSvg: ellipseSvg() },
  // ── Flowchart ──────────────────────────────────────────────────────────────
  { type: 'flowChartProcess',    label: 'Process',              category: 'Flowchart', previewSvg: rectSvg(0) },
  { type: 'flowChartDecision',   label: 'Decision',             category: 'Flowchart', previewSvg: polygonSvg('50% 0%, 100% 50%, 50% 100%, 0% 50%') },
  { type: 'flowChartInputOutput',label: 'Input/Output',         category: 'Flowchart', previewSvg: polygonSvg('20% 0%, 100% 0%, 80% 100%, 0% 100%') },
  { type: 'flowChartTerminator', label: 'Terminator',           category: 'Flowchart', previewSvg: polygonSvg('25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%') },
  { type: 'flowChartDocument',   label: 'Document',             category: 'Flowchart', previewSvg: polygonSvg('0% 0%, 100% 0%, 100% 85%, 50% 100%, 0% 85%') },
  { type: 'flowChartMerge',      label: 'Merge',                category: 'Flowchart', previewSvg: polygonSvg('0% 0%, 100% 0%, 50% 50%, 100% 100%, 0% 100%') },
  { type: 'flowChartDelay',      label: 'Delay',                category: 'Flowchart', previewSvg: polygonSvg('50% 0%, 100% 0%, 100% 100%, 50% 100%, 0% 50%') },
  { type: 'flowChartData',       label: 'Data',                 category: 'Flowchart', previewSvg: polygonSvg('0% 25%, 100% 0%, 100% 75%, 0% 100%') },
  // ── 3D & Misc ──────────────────────────────────────────────────────────────
  { type: 'cube',          label: 'Cube',                 category: '3D & Misc',       previewSvg: polygonSvg('20% 0%, 80% 0%, 100% 20%, 100% 80%, 80% 100%, 20% 100%, 0% 80%, 0% 20%') },
  { type: 'cylinder',      label: 'Cylinder',             category: '3D & Misc',       previewSvg: polygonSvg('0% 20%, 50% 0%, 100% 20%, 100% 80%, 50% 100%, 0% 80%') },
  { type: 'cone',          label: 'Cone',                 category: '3D & Misc',       previewSvg: polygonSvg('50% 0%, 100% 100%, 0% 100%') },
  { type: 'pyramid',       label: 'Pyramid',              category: '3D & Misc',       previewSvg: polygonSvg('50% 0%, 100% 100%, 0% 100%') },
  { type: 'ribbon',        label: 'Ribbon',               category: '3D & Misc',       previewSvg: polygonSvg('0% 0%, 100% 10%, 90% 50%, 100% 90%, 0% 100%, 10% 50%') },
  { type: 'blockArcRight', label: 'Block Arc Right',      category: '3D & Misc',       previewSvg: polygonSvg('0% 25%, 75% 25%, 75% 0%, 100% 50%, 75% 100%, 75% 75%, 0% 75%') },
  { type: 'doubleWave',    label: 'Double Wave',          category: '3D & Misc',       previewSvg: polygonSvg('0% 30%, 10% 10%, 20% 30%, 30% 10%, 40% 30%, 50% 10%, 60% 30%, 70% 10%, 80% 30%, 90% 10%, 100% 30%, 100% 70%, 90% 90%, 80% 70%, 70% 90%, 60% 70%, 50% 90%, 40% 70%, 30% 90%, 20% 70%, 10% 90%, 0% 70%') },
];

export const SHAPE_CATEGORIES: readonly ShapeCategory[] = ['Basic', 'Arrows', 'Stars & Banners', 'Callouts', 'Flowchart', '3D & Misc'];
