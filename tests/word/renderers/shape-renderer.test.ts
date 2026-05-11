import { describe, it, expect, beforeEach } from 'vitest';
import { ShapeRenderer } from '../../../src/word/renderers/ShapeRenderer';
import { ShapeElement } from '../../../src/word/models/ShapeElement';
import { ParagraphElement } from '../../../src/word/models/ParagraphElement';
import { RunElement } from '../../../src/word/models/RunElement';

function makeShape(
  geometry: string,
  overrides: Partial<{
    width: string; height: string; backgroundColor: string;
    borderTop: string; hasArrowHead: boolean; hasArrowTail: boolean;
    arrowHeadType: string | null; arrowTailType: string | null;
    borderDash: string; shadowColor: string; shadowOpacity: string;
    shadowOffsetX: string; shadowOffsetY: string; shadowBlur: string;
    rotation: number; flipH: boolean; flipV: boolean; text: string;
  }> = {},
): ShapeElement {
  const richText = overrides.text !== undefined
    ? [new ParagraphElement([new RunElement(overrides.text)])]
    : [];

  const style = {
    width: overrides.width ?? '100px',
    height: overrides.height ?? '50px',
    backgroundColor: overrides.backgroundColor,
    borderTop: overrides.borderTop ?? '1px solid #000000',
    borderDash: overrides.borderDash,
    borderRight: overrides.borderRight,
    borderBottom: overrides.borderBottom,
    borderLeft: overrides.borderLeft,
    shadowColor: overrides.shadowColor,
    shadowOpacity: overrides.shadowOpacity,
    shadowOffsetX: overrides.shadowOffsetX,
    shadowOffsetY: overrides.shadowOffsetY,
    shadowBlur: overrides.shadowBlur,
  };
  return new ShapeElement(
    richText,
    style,
    geometry,
    overrides.hasArrowHead ?? false,
    overrides.hasArrowTail ?? false,
    overrides.rotation ?? 0,
    overrides.flipH ?? false,
    overrides.flipV ?? false,
    overrides.arrowHeadType ?? null,
    overrides.arrowTailType ?? null,
  );
}

function renderShapeChild(child: unknown): HTMLElement {
  const node = document.createElement('span');
  if (child && typeof child === 'object' && 'text' in child && typeof (child as { text: unknown }).text === 'string') {
    node.textContent = (child as { text: string }).text;
    if (node.textContent.includes('\n')) {
      node.style.whiteSpace = 'pre-line';
    }
    return node;
  }

  if (child && typeof child === 'object' && 'children' in child) {
    const children = (child as { children?: unknown[] }).children ?? [];
    node.textContent = children
      .map((item) => (item && typeof item === 'object' && 'text' in item ? String((item as { text?: unknown }).text ?? '') : ''))
      .join('');
    if (node.textContent.includes('\n')) {
      node.style.whiteSpace = 'pre-line';
    }
  }

  return node;
}

describe('ShapeRenderer', () => {
  let renderer: ShapeRenderer;

  beforeEach(() => {
    renderer = new ShapeRenderer();
  });

  it('renders a rect shape as a plain div without SVG', () => {
    const el = makeShape('rect', { backgroundColor: '#FF0000' });
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.className).toBe('docx-shape');
    expect(html.querySelector('svg')).toBeNull();
    expect(html.style.backgroundColor).toBe('rgb(255, 0, 0)');
  });

  it('renders an ellipse shape as an SVG ellipse element', () => {
    const el = makeShape('ellipse');
    const html = renderer.render(el, () => document.createElement('span'));
    const svg = html.querySelector('svg');
    expect(svg).not.toBeNull();
    expect(svg?.querySelector('ellipse')).not.toBeNull();
  });

  it('renders a line shape as an SVG line element', () => {
    const el = makeShape('line', { width: '200px', height: '4px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const line = html.querySelector('svg line');
    expect(line).not.toBeNull();
  });

  it('preserves subpixel stroke widths for line shapes', () => {
    const el = makeShape('line', {
      width: '200px',
      height: '4px',
      borderTop: '0.5px solid #000000',
    });
    const html = renderer.render(el, () => document.createElement('span'));
    const line = html.querySelector('svg line');

    expect(line).not.toBeNull();
    expect(line?.getAttribute('stroke-width')).toBe('0.5');
  });

  it('renders a straightConnector1 as a diagonal SVG line', () => {
    const el = makeShape('straightConnector1', { width: '150px', height: '80px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const line = html.querySelector('svg line') as SVGLineElement | null;
    expect(line).not.toBeNull();
    expect(line?.getAttribute('x1')).toBe('0');
    expect(line?.getAttribute('y1')).toBe('0');
    expect(line?.getAttribute('x2')).toBe('150');
    expect(line?.getAttribute('y2')).toBe('80');
  });

  it('renders a bentConnector as an SVG path element', () => {
    const el = makeShape('bentConnector2', { width: '120px', height: '60px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const path = html.querySelector('svg path');
    expect(path).not.toBeNull();
    expect(path?.getAttribute('d')).toContain('M ');
  });

  it('renders a curvedConnector as an SVG bezier path', () => {
    const el = makeShape('curvedConnector3', { width: '120px', height: '60px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const path = html.querySelector('svg path') as SVGPathElement | null;
    expect(path).not.toBeNull();
    expect(path?.getAttribute('d')).toContain('C ');
  });

  it('renders a line with arrowhead marker', () => {
    const el = makeShape('line', { hasArrowHead: true, width: '100px', height: '4px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const defs = html.querySelector('svg defs');
    const marker = defs?.querySelector('marker');
    expect(marker).not.toBeNull();
    const markerId = marker?.getAttribute('id') ?? '';
    const line = html.querySelector('svg line');
    expect(line?.getAttribute('marker-end')).toBe(`url(#${markerId})`);
  });

  it('renders a line with arrowtail marker', () => {
    const el = makeShape('straightConnector1', { hasArrowTail: true });
    const html = renderer.render(el, () => document.createElement('span'));
    const markers = html.querySelectorAll('svg defs marker');
    expect(markers.length).toBe(1);
    const line = html.querySelector('svg line');
    expect(line?.getAttribute('marker-start')).toContain('url(#');
  });

  it('renders a line with both head and tail markers', () => {
    const el = makeShape('line', { hasArrowHead: true, hasArrowTail: true });
    const html = renderer.render(el, () => document.createElement('span'));
    const markers = html.querySelectorAll('svg defs marker');
    expect(markers.length).toBe(2);
    const line = html.querySelector('svg line');
    expect(line?.getAttribute('marker-end')).toContain('url(#');
    expect(line?.getAttribute('marker-start')).toContain('url(#');
  });

  it('renders diamond marker geometry when arrowhead type is diamond', () => {
    const el = makeShape('line', { hasArrowHead: true, arrowHeadType: 'diamond' });
    const html = renderer.render(el, () => document.createElement('span'));
    const markerPolygon = html.querySelector('svg defs marker polygon');

    expect(markerPolygon).not.toBeNull();
    expect(markerPolygon?.getAttribute('points')).toBe('0,3 4,0 8,3 4,6');
  });

  it('renders oval marker geometry when arrowtail type is oval', () => {
    const el = makeShape('line', { hasArrowTail: true, arrowTailType: 'oval' });
    const html = renderer.render(el, () => document.createElement('span'));
    const markerEllipse = html.querySelector('svg defs marker ellipse');

    expect(markerEllipse).not.toBeNull();
    expect(markerEllipse?.getAttribute('rx')).toBe('3');
    expect(markerEllipse?.getAttribute('ry')).toBe('2');
  });

  it('maps preserved OOXML dash presets to richer SVG stroke-dasharray values', () => {
    const el = makeShape('line', {
      borderTop: '2px dashed #000000',
      borderDash: 'lgDashDotDot',
    });
    const html = renderer.render(el, () => document.createElement('span'));
    const line = html.querySelector('svg line');

    expect(line?.getAttribute('stroke-dasharray')).toBe('20 8 2 8 2 8');
  });

  it('applies parsed box shadow to rect shapes', () => {
    const el = makeShape('rect', {
      backgroundColor: '#FFFFFF',
      shadowColor: '#112233',
      shadowOpacity: '0.5',
      shadowOffsetX: '4px',
      shadowOffsetY: '6px',
      shadowBlur: '8px',
    });
    const html = renderer.render(el, () => document.createElement('span'));

    expect(html.style.boxShadow).toBe('4px 6px 8px rgba(17, 34, 51, 0.5)');
  });

  it('applies parsed drop shadow filter to SVG shapes', () => {
    const el = makeShape('ellipse', {
      shadowColor: '#112233',
      shadowOpacity: '0.5',
      shadowOffsetX: '2px',
      shadowOffsetY: '3px',
      shadowBlur: '4px',
    });
    const html = renderer.render(el, () => document.createElement('span'));
    const svg = html.querySelector('svg') as SVGSVGElement | null;

    expect(svg).not.toBeNull();
    expect(svg?.style.filter).toBe('drop-shadow(2px 3px 4px rgba(17, 34, 51, 0.5))');
  });

  it('does not add markers to non-line shapes', () => {
    const el = makeShape('ellipse', { hasArrowHead: true });
    const html = renderer.render(el, () => document.createElement('span'));
    const defs = html.querySelector('svg defs');
    expect(defs).toBeNull();
  });

  it('renders a star5 as an SVG polygon', () => {
    const el = makeShape('star5', { width: '100px', height: '100px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const polygon = html.querySelector('svg polygon') as SVGPolygonElement | null;
    expect(polygon).not.toBeNull();
    // star5 has 10 points (5 outer + 5 inner)
    const pts = (polygon?.getAttribute('points') ?? '').trim().split(/\s+/);
    expect(pts.length).toBe(10);
  });

  it('renders a pentagon as an SVG polygon with 5 points', () => {
    const el = makeShape('pentagon', { width: '100px', height: '100px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const polygon = html.querySelector('svg polygon') as SVGPolygonElement | null;
    const pts = (polygon?.getAttribute('points') ?? '').trim().split(/\s+/);
    expect(pts.length).toBe(5);
  });

  it('renders a plus shape as an SVG path', () => {
    const el = makeShape('plus', { width: '80px', height: '80px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const path = html.querySelector('svg path');
    expect(path).not.toBeNull();
    expect(path?.getAttribute('d')).toContain('Z');
  });

  it('renders a chevron as an SVG polygon with 6 points', () => {
    const el = makeShape('chevron', { width: '120px', height: '60px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const polygon = html.querySelector('svg polygon') as SVGPolygonElement | null;
    const pts = (polygon?.getAttribute('points') ?? '').trim().split(/\s+/);
    expect(pts.length).toBe(6);
  });

  it('applies rotation CSS transform', () => {
    const el = makeShape('rect', { rotation: 45 });
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.style.transform).toContain('rotate(45deg)');
  });

  it('applies flipH CSS transform', () => {
    const el = makeShape('rect', { flipH: true });
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.style.transform).toContain('scaleX(-1)');
  });

  it('applies flipV CSS transform', () => {
    const el = makeShape('rect', { flipV: true });
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.style.transform).toContain('scaleY(-1)');
  });

  it('combines rotation and flip in a single transform', () => {
    const el = makeShape('rect', { rotation: 90, flipH: true });
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.style.transform).toBe('rotate(90deg) scaleX(-1)');
    expect(html.style.transformOrigin).toBe('center center');
  });

  it('does not set transform when no rotation or flip', () => {
    const el = makeShape('rect');
    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.style.transform).toBe('');
  });

  it('renders shape text label', () => {
    const el = makeShape('rect', { text: 'Hello', backgroundColor: '#FFFFFF' });
    const html = renderer.render(el, (child) => renderShapeChild(child));
    const label = html.querySelector('.docx-shape__text');
    expect(label?.textContent).toBe('Hello');
  });

  it('renders multiline shape text with pre-line whitespace', () => {
    const el = makeShape('rect', { text: 'Line 1\nLine 2', backgroundColor: '#FFFFFF' });
    const html = renderer.render(el, (child) => renderShapeChild(child));
    const label = html.querySelector('.docx-shape__text') as HTMLElement | null;
    const runNode = label?.querySelector('span') as HTMLElement | null;

    expect(label).not.toBeNull();
    expect(label?.textContent).toBe('Line 1\nLine 2');
    expect(runNode?.style.whiteSpace).toBe('pre-line');
  });

  it('renders SVG gradients for non-rect geometries', () => {
    const el = new ShapeElement([], {
      width: '120px',
      height: '80px',
      gradientStartColor: '#112233',
      gradientEndColor: '#99AABB',
      gradientAngle: '45',
      borderTop: '1px solid #000000',
    }, 'ellipse');

    const html = renderer.render(el, () => document.createElement('span'));
    const gradient = html.querySelector('svg defs linearGradient');
    const stops = html.querySelectorAll('svg defs linearGradient stop');
    const ellipse = html.querySelector('svg ellipse');

    expect(gradient).not.toBeNull();
    expect(stops.length).toBe(2);
    expect(stops[0].getAttribute('stop-color')).toBe('#112233');
    expect(stops[1].getAttribute('stop-color')).toBe('#99AABB');
    expect(ellipse?.getAttribute('fill')).toContain('url(#shape-gradient-');
  });

  it('renders CSS linear-gradient for plain rect shapes', () => {
    const el = new ShapeElement([], {
      width: '120px',
      height: '80px',
      gradientStartColor: '#112233',
      gradientEndColor: '#99AABB',
      gradientAngle: '30',
      borderTop: '1px solid #000000',
    }, 'rect');

    const html = renderer.render(el, () => document.createElement('span'));
    expect(html.querySelector('svg')).toBeNull();
    expect(html.style.backgroundImage).toContain('linear-gradient(30deg');
  });

  it('uses flex container alignment styles for shape text placement', () => {
    const el = new ShapeElement([new ParagraphElement([new RunElement('Aligned')])], {
      width: '120px',
      height: '80px',
      textAlign: 'right',
      verticalAlign: 'bottom',
    }, 'rect');

    const html = renderer.render(el, () => document.createElement('span'));

    expect(html.style.display).toBe('flex');
    expect(html.style.justifyContent).toBe('flex-end');
    expect(html.style.alignItems).toBe('flex-end');
  });

  it('renders moon as an SVG path', () => {
    const el = makeShape('moon', { width: '80px', height: '80px' });
    const html = renderer.render(el, () => document.createElement('span'));
    const path = html.querySelector('svg path') as SVGPathElement | null;
    expect(path).not.toBeNull();
    expect(path?.getAttribute('d')).toContain('A ');
  });

  it('renders custom geometry as an SVG path with viewBox 0 0 1 1', () => {
    const el = new ShapeElement(
      [],
      { width: '200px', height: '100px', borderTop: '1px solid #000' },
      'custom',
      false, false, 0, false, false, null, null,
      'M 0 0 L 1 0 L 1 0.9 L 0.5 0.6 L 0 1 Z',
    );
    const html = renderer.render(el, renderShapeChild);
    const svg = html.querySelector('svg') as SVGSVGElement;
    expect(svg).not.toBeNull();
    expect(svg.getAttribute('viewBox')).toBe('0 0 1 1');
    expect(svg.getAttribute('preserveAspectRatio')).toBe('none');
    const path = svg.querySelector('path') as SVGPathElement;
    expect(path).not.toBeNull();
    expect(path.getAttribute('d')).toBe('M 0 0 L 1 0 L 1 0.9 L 0.5 0.6 L 0 1 Z');
  });

  it('renders triangle with adj=100000 as a right-apex triangle', () => {
    const el = new ShapeElement(
      [],
      { width: '200px', height: '100px', backgroundColor: '#D2EAF1' },
      'triangle',
      false, false, 0, false, false, null, null,
      null,
      { adj: 100000 },
    );
    const html = renderer.render(el, renderShapeChild);
    const polygon = html.querySelector('svg polygon') as SVGPolygonElement;
    expect(polygon).not.toBeNull();
    // adj=100000 means apex at far right: x = (100000/100000) * 200 = 200
    expect(polygon.getAttribute('points')).toBe('200,0 200,100 0,100');
  });

  it('renders triangle with default adj (centered apex)', () => {
    const el = new ShapeElement(
      [],
      { width: '200px', height: '100px', backgroundColor: '#FF0000' },
      'triangle',
    );
    const html = renderer.render(el, renderShapeChild);
    const polygon = html.querySelector('svg polygon') as SVGPolygonElement;
    expect(polygon).not.toBeNull();
    // Default adj=50000 means apex at center: x = 100
    expect(polygon.getAttribute('points')).toBe('100,0 200,100 0,100');
  });

  it('renders backgroundImage on the container for non-SVG shapes', () => {
    const el = new ShapeElement(
      [],
      { width: '100px', height: '80px', backgroundImage: 'data:image/png;base64,ABC' },
      'rect',
    );
    const html = renderer.render(el, renderShapeChild);
    expect(html.style.backgroundImage).toContain('data:image/png;base64,ABC');
    expect(html.style.backgroundSize).toBe('cover');
  });

  it('applies transform from style for position centering', () => {
    const el = new ShapeElement(
      [],
      { width: '100px', height: '50px', position: 'absolute', left: '50%', transform: 'translateX(-50%)' },
      'rect',
    );
    const html = renderer.render(el, renderShapeChild);
    expect(html.style.transform).toBe('translateX(-50%)');
    expect(html.style.left).toBe('50%');
  });
});
