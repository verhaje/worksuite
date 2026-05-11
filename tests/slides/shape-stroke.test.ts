import { describe, it, expect } from 'vitest';
import { ShapeRenderer } from '../../src/slides/renderers/shape-renderer';
import { StyleBuilder } from '../../src/slides/renderers/style-builder';
import { TextFormatter } from '../../src/slides/renderers/text-formatter';
import type { ShapeBase } from '../../src/slides/types';

function makeRenderer(): ShapeRenderer {
    return new ShapeRenderer(new StyleBuilder(), new TextFormatter());
}

function makeShape(type: string, stroke?: string): ShapeBase {
    return {
        type,
        x: 10, y: 10, width: 30, height: 20,
        fill: 'none',
        stroke: stroke ?? '#111827',
        strokeWidth: 1,
    };
}

// ── Rect / non-polygon shapes keep CSS border ─────────────────────────────────

describe('ShapeRenderer stroke — rect shape', () => {
    const renderer = makeRenderer();

    it('rect renderShape has CSS border in style', () => {
        const html = renderer.renderShape(makeShape('rect'));
        expect(html).toContain('border: 1px solid #111827');
    });

    it('rect renderShape has no SVG polygon stroke overlay', () => {
        const html = renderer.renderShape(makeShape('rect'));
        expect(html).not.toContain('<svg');
    });

    it('buildShapeStyle for rect includes border when stroke is set', () => {
        const style = renderer.buildShapeStyle(makeShape('rect'));
        expect(style).toContain('border: 1px solid #111827');
    });
});

// ── Ellipse uses border-radius not polygon — keeps CSS border ─────────────────

describe('ShapeRenderer stroke — ellipse shape', () => {
    const renderer = makeRenderer();

    it('ellipse renderShape has CSS border in style', () => {
        const html = renderer.renderShape(makeShape('ellipse'));
        expect(html).toContain('border: 1px solid #111827');
    });

    it('ellipse renderShape has no SVG polygon stroke overlay', () => {
        const html = renderer.renderShape(makeShape('ellipse'));
        expect(html).not.toContain('<svg');
    });
});

// ── Polygon clip-path shapes use SVG stroke overlay ──────────────────────────

describe('ShapeRenderer stroke — triangle (polygon clip-path) shape', () => {
    const renderer = makeRenderer();

    it('triangle renderShape does NOT have CSS border in style', () => {
        const html = renderer.renderShape(makeShape('triangle'));
        expect(html).not.toContain('border: 1px solid');
    });

    it('triangle renderShape has SVG polygon stroke overlay', () => {
        const html = renderer.renderShape(makeShape('triangle'));
        expect(html).toContain('<svg');
        expect(html).toContain('<polygon');
        expect(html).toContain('stroke="#111827"');
        expect(html).toContain('fill="none"');
    });

    it('triangle SVG overlay is absolutely positioned and covers full shape', () => {
        const html = renderer.renderShape(makeShape('triangle'));
        expect(html).toContain('position:absolute');
        expect(html).toContain('width:100%');
        expect(html).toContain('height:100%');
    });

    it('triangle SVG polygon points match triangle clip-path', () => {
        const html = renderer.renderShape(makeShape('triangle'));
        // triangle: polygon(50% 0%, 0% 100%, 100% 100%) → points="50,0 0,100 100,100"
        expect(html).toContain('points="50,0 0,100 100,100"');
    });
});

describe('ShapeRenderer stroke — diamond (polygon clip-path) shape', () => {
    const renderer = makeRenderer();

    it('diamond renderShape does NOT have CSS border in style', () => {
        const html = renderer.renderShape(makeShape('diamond'));
        expect(html).not.toContain('border: 1px solid');
    });

    it('diamond renderShape has SVG polygon stroke overlay', () => {
        const html = renderer.renderShape(makeShape('diamond'));
        expect(html).toContain('<svg');
        expect(html).toContain('<polygon');
        expect(html).toContain('stroke="#111827"');
    });

    it('diamond SVG polygon points match diamond clip-path', () => {
        const html = renderer.renderShape(makeShape('diamond'));
        // diamond: polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%) → points="50,0 100,50 50,100 0,50"
        expect(html).toContain('points="50,0 100,50 50,100 0,50"');
    });
});

// ── Shape with no stroke does not get SVG overlay ────────────────────────────

describe('ShapeRenderer stroke — triangle with no stroke', () => {
    const renderer = makeRenderer();

    it('triangle with stroke=none does not get SVG overlay', () => {
        const shape = makeShape('triangle', 'none');
        const html = renderer.renderShape(shape);
        expect(html).not.toContain('<svg');
    });

    it('triangle with no stroke property does not get SVG overlay', () => {
        const shape: ShapeBase = { type: 'triangle', x: 10, y: 10, width: 30, height: 20, fill: 'none' };
        const html = renderer.renderShape(shape);
        expect(html).not.toContain('<svg');
    });
});

// ── clipPathToSvgPolygonPoints helper ─────────────────────────────────────────

describe('ShapeRenderer.clipPathToSvgPolygonPoints', () => {
    const renderer = makeRenderer();

    it('parses triangle polygon points', () => {
        const result = renderer.clipPathToSvgPolygonPoints('clip-path: polygon(50% 0%, 0% 100%, 100% 100%);');
        expect(result).toBe('50,0 0,100 100,100');
    });

    it('parses diamond polygon points', () => {
        const result = renderer.clipPathToSvgPolygonPoints('clip-path: polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%);');
        expect(result).toBe('50,0 100,50 50,100 0,50');
    });

    it('returns null for non-polygon clip-path (ellipse)', () => {
        const result = renderer.clipPathToSvgPolygonPoints('border-radius: 50%;');
        expect(result).toBeNull();
    });

    it('returns null for empty string', () => {
        const result = renderer.clipPathToSvgPolygonPoints('');
        expect(result).toBeNull();
    });
});
