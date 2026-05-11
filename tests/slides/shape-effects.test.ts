/**
 * Tests for glow, inner-shadow and reflection effect parsing & rendering.
 * Mirrors the logic in:
 *   src/slides/parsers/shape-parser.ts  (extractGlow / extractInnerShadow / extractReflection)
 *   src/slides/renderers/text-formatter.ts  (glow → text-shadow)
 *   src/slides/renderers/shape-renderer.ts  (combined box-shadow + reflection)
 */
import { describe, it, expect } from 'vitest';

// ── Pure helpers mirroring production logic ───────────────────────────────────

function emuToPx(emuStr: string | null, fallback = 0): number {
  const v = parseInt(emuStr ?? '', 10);
  return isNaN(v) ? fallback : (v / 914400) * 96;
}

function hexToRgba(hex: string, opacity: number): string {
  const h = (hex ?? '#000000').replace('#', '').padEnd(6, '0');
  const r = parseInt(h.substring(0, 2), 16) || 0;
  const g = parseInt(h.substring(2, 4), 16) || 0;
  const b = parseInt(h.substring(4, 6), 16) || 0;
  return `rgba(${r},${g},${b},${opacity})`;
}

// ── Mock DOM helpers ──────────────────────────────────────────────────────────

interface MockEl {
  tagName: string;
  attrs: Record<string, string>;
  children: MockEl[];
  getAttribute(name: string): string | null;
  getElementsByTagName(tag: string): MockEl[];
}

function el(tag: string, attrs: Record<string, string> = {}, children: MockEl[] = []): MockEl {
  return {
    tagName: tag,
    attrs,
    children,
    getAttribute(name) { return this.attrs[name] ?? null; },
    getElementsByTagName(tag) {
      const results: MockEl[] = [];
      const search = (node: MockEl) => {
        for (const c of node.children) {
          if (c.tagName === tag) results.push(c);
          search(c);
        }
      };
      search(this);
      return results;
    },
  };
}

// ── Effect parsers (matching shape-parser.ts logic) ───────────────────────────

function parseColorFromEffectEl(node: MockEl): { color: string; opacity: number } {
  const srgb = node.getElementsByTagName('a:srgbClr')[0];
  const color = srgb ? '#' + (srgb.getAttribute('val') ?? '000000') : '#000000';
  const colorEl = srgb;
  const alphaEl = colorEl?.getElementsByTagName('a:alpha')[0];
  const opacity = alphaEl
    ? parseInt(alphaEl.getAttribute('val') ?? '100000', 10) / 100000
    : 1;
  return { color, opacity };
}

function extractGlow(effectLst: MockEl) {
  const glow = effectLst.getElementsByTagName('a:glow')[0];
  if (!glow) return null;
  const radius = emuToPx(glow.getAttribute('rad'));
  if (!radius) return null;
  const { color, opacity } = parseColorFromEffectEl(glow);
  return { radius, color, opacity };
}

function extractInnerShadow(effectLst: MockEl) {
  const inner = effectLst.getElementsByTagName('a:innerShdw')[0];
  if (!inner) return null;
  const blur     = emuToPx(inner.getAttribute('blurRad'));
  const distance = emuToPx(inner.getAttribute('dist'));
  const angle    = parseInt(inner.getAttribute('dir') ?? '0', 10) / 60000;
  const { color, opacity } = parseColorFromEffectEl(inner);
  return { blur, distance, angle, color, opacity };
}

function extractReflection(effectLst: MockEl) {
  const refl = effectLst.getElementsByTagName('a:reflection')[0];
  if (!refl) return null;
  const blur         = emuToPx(refl.getAttribute('blurRad'));
  const distance     = emuToPx(refl.getAttribute('dist'));
  const size         = parseInt(refl.getAttribute('endPos') ?? '34999', 10) / 100000;
  const startOpacity = parseInt(refl.getAttribute('stA') ?? '70000', 10) / 100000;
  const endOpacity   = parseInt(refl.getAttribute('endA') ?? '0', 10) / 100000;
  return { blur, distance, size, startOpacity, endOpacity };
}

// ── CSS builders (matching shape-renderer.ts logic) ───────────────────────────

interface Shape {
  shadow?:      { distance?: number; angle?: number; blur?: number; color?: string; opacity?: number } | null;
  glow?:        { radius: number; color: string; opacity: number } | null;
  innerShadow?: { distance?: number; angle?: number; blur?: number; color?: string; opacity?: number } | null;
  reflection?:  { distance: number; size: number; startOpacity: number; endOpacity: number; blur: number } | null;
}

function buildBoxShadow(shape: Shape): string {
  const parts: string[] = [];
  if (shape.shadow) {
    const s = shape.shadow;
    const ox = (s.distance ?? 0) * Math.cos(((s.angle ?? 0) * Math.PI) / 180);
    const oy = (s.distance ?? 0) * Math.sin(((s.angle ?? 0) * Math.PI) / 180);
    parts.push(`${ox}px ${oy}px ${s.blur ?? 0}px ${hexToRgba(s.color ?? '#000000', s.opacity ?? 1)}`);
  }
  if (shape.glow) {
    const g = shape.glow;
    const gc = hexToRgba(g.color, g.opacity);
    const r = g.radius;
    parts.push(`0 0 ${r}px ${gc}`, `0 0 ${r * 2}px ${gc}`, `0 0 ${Math.round(r * 0.5)}px ${gc}`);
  }
  if (shape.innerShadow) {
    const is_ = shape.innerShadow;
    const ox = (is_.distance ?? 0) * Math.cos(((is_.angle ?? 0) * Math.PI) / 180);
    const oy = (is_.distance ?? 0) * Math.sin(((is_.angle ?? 0) * Math.PI) / 180);
    parts.push(`inset ${ox}px ${oy}px ${is_.blur ?? 0}px ${hexToRgba(is_.color ?? '#000000', is_.opacity ?? 1)}`);
  }
  return parts.length ? `box-shadow: ${parts.join(', ')};` : '';
}

function buildReflection(shape: Shape): string {
  if (!shape.reflection) return '';
  const rf = shape.reflection;
  const dist = Math.round(rf.distance);
  const sizeStop = `${Math.round(rf.size * 100)}%`;
  return `-webkit-box-reflect: below ${dist}px linear-gradient(rgba(0,0,0,${rf.startOpacity}), rgba(0,0,0,${rf.endOpacity}) ${sizeStop}, transparent);`;
}

function buildTextGlowStyle(glow: { radius?: number; color?: string; opacity?: number }): string {
  const r = glow.radius ?? 0;
  const opacity = glow.opacity !== undefined ? Math.min(1, Math.max(0, glow.opacity)) : 1;
  const h = (glow.color ?? '#000000').replace('#', '').padEnd(6, '0');
  const rv = parseInt(h.substring(0, 2), 16) || 0;
  const gv = parseInt(h.substring(2, 4), 16) || 0;
  const bv = parseInt(h.substring(4, 6), 16) || 0;
  const glowColor = `rgba(${rv},${gv},${bv},${Math.round(opacity * 100) / 100})`;
  return `text-shadow: 0 0 ${r}px ${glowColor}, 0 0 ${r * 2}px ${glowColor};`;
}

// ─── extractGlow ──────────────────────────────────────────────────────────────

describe('ShapeParser.extractGlow', () => {
  it('returns null when no glow element present', () => {
    expect(extractGlow(el('a:effectLst'))).toBeNull();
  });

  it('returns null for zero radius', () => {
    const node = el('a:effectLst', {}, [
      el('a:glow', { rad: '0' }, [el('a:srgbClr', { val: 'FF0000' })]),
    ]);
    expect(extractGlow(node)).toBeNull();
  });

  it('parses radius from EMU correctly', () => {
    // 914400 EMU = 96 px
    const node = el('a:effectLst', {}, [
      el('a:glow', { rad: '914400' }, [
        el('a:srgbClr', { val: 'FF0000' }, [el('a:alpha', { val: '60000' })]),
      ]),
    ]);
    const glow = extractGlow(node)!;
    expect(glow).not.toBeNull();
    expect(glow.radius).toBeCloseTo(96, 2);
    expect(glow.color).toBe('#FF0000');
    expect(glow.opacity).toBeCloseTo(0.6, 3);
  });

  it('defaults opacity to 1 when alpha element is absent', () => {
    const node = el('a:effectLst', {}, [
      el('a:glow', { rad: '457200' }, [el('a:srgbClr', { val: '0000FF' })]),
    ]);
    expect(extractGlow(node)!.opacity).toBe(1);
  });

  it('defaults color to #000000 when srgbClr is absent', () => {
    const node = el('a:effectLst', {}, [el('a:glow', { rad: '457200' })]);
    expect(extractGlow(node)!.color).toBe('#000000');
  });
});

// ─── extractInnerShadow ───────────────────────────────────────────────────────

describe('ShapeParser.extractInnerShadow', () => {
  it('returns null when no innerShdw element present', () => {
    expect(extractInnerShadow(el('a:effectLst'))).toBeNull();
  });

  it('parses blur, distance, angle, color and opacity', () => {
    // blurRad: 914400→96px, dist: 457200→48px, dir: 5400000→90°
    const node = el('a:effectLst', {}, [
      el('a:innerShdw', { blurRad: '914400', dist: '457200', dir: '5400000' }, [
        el('a:srgbClr', { val: '222222' }, [el('a:alpha', { val: '80000' })]),
      ]),
    ]);
    const is_ = extractInnerShadow(node)!;
    expect(is_).not.toBeNull();
    expect(is_.blur).toBeCloseTo(96, 2);
    expect(is_.distance).toBeCloseTo(48, 2);
    expect(is_.angle).toBeCloseTo(90, 2);
    expect(is_.color).toBe('#222222');
    expect(is_.opacity).toBeCloseTo(0.8, 3);
  });

  it('defaults opacity to 1 when no alpha element', () => {
    const node = el('a:effectLst', {}, [
      el('a:innerShdw', { blurRad: '100000' }, [el('a:srgbClr', { val: 'FFFFFF' })]),
    ]);
    expect(extractInnerShadow(node)!.opacity).toBe(1);
  });

  it('handles zero values without error', () => {
    const node = el('a:effectLst', {}, [
      el('a:innerShdw', { blurRad: '0', dist: '0', dir: '0' }, [
        el('a:srgbClr', { val: '000000' }),
      ]),
    ]);
    const is_ = extractInnerShadow(node)!;
    expect(is_.blur).toBe(0);
    expect(is_.distance).toBe(0);
    expect(is_.angle).toBe(0);
  });
});

// ─── extractReflection ────────────────────────────────────────────────────────

describe('ShapeParser.extractReflection', () => {
  it('returns null when no reflection element present', () => {
    expect(extractReflection(el('a:effectLst'))).toBeNull();
  });

  it('parses stA, endA, endPos, dist and blurRad', () => {
    const node = el('a:effectLst', {}, [
      el('a:reflection', { blurRad: '6350', stA: '70000', endA: '0', endPos: '34999', dist: '0' }),
    ]);
    const rf = extractReflection(node)!;
    expect(rf).not.toBeNull();
    expect(rf.startOpacity).toBeCloseTo(0.7, 3);
    expect(rf.endOpacity).toBe(0);
    expect(rf.size).toBeCloseTo(0.34999, 4);
    expect(rf.distance).toBe(0);
    expect(rf.blur).toBeGreaterThan(0);
  });

  it('converts distance from EMU to px', () => {
    // 914400 EMU → 96 px
    const node = el('a:effectLst', {}, [
      el('a:reflection', { dist: '914400', stA: '50000', endA: '10000', endPos: '50000' }),
    ]);
    expect(extractReflection(node)!.distance).toBeCloseTo(96, 2);
  });

  it('applies default stA and endA when attributes are absent', () => {
    const node = el('a:effectLst', {}, [el('a:reflection', {})]);
    const rf = extractReflection(node)!;
    expect(rf.startOpacity).toBeCloseTo(0.7, 3);
    expect(rf.endOpacity).toBe(0);
  });
});

// ─── Shape renderer: combined box-shadow ─────────────────────────────────────

describe('ShapeRenderer combined box-shadow', () => {
  it('returns empty string when no effects', () => {
    expect(buildBoxShadow({})).toBe('');
  });

  it('outer shadow only: single box-shadow entry', () => {
    const css = buildBoxShadow({ shadow: { distance: 10, angle: 0, blur: 4, color: '#000000', opacity: 0.5 } });
    expect(css).toMatch(/^box-shadow:/);
    // Single outer shadow — no glow ('0 0') or inset patterns
    expect(css).not.toContain('0 0 ');
    expect(css).not.toContain('inset');
  });

  it('glow only: three box-shadow layers for depth', () => {
    const css = buildBoxShadow({ glow: { radius: 8, color: '#FF0000', opacity: 0.6 } });
    expect(css).toMatch(/^box-shadow:/);
    // All three glow layers use '0 0 Xpx'
    const matches = css.match(/0 0 \d+px/g) ?? [];
    expect(matches.length).toBe(3);
    expect(css).toContain('0 0 8px');
    expect(css).toContain('0 0 16px');
    expect(css).toContain('0 0 4px');
  });

  it('inner shadow uses inset keyword', () => {
    const css = buildBoxShadow({ innerShadow: { distance: 5, angle: 45, blur: 3, color: '#333333', opacity: 1 } });
    expect(css).toContain('inset');
  });

  it('combines outer shadow and glow in a single declaration', () => {
    const css = buildBoxShadow({
      shadow:  { distance: 5, angle: 0, blur: 2, color: '#000000', opacity: 1 },
      glow:    { radius: 6, color: '#FFFF00', opacity: 0.8 },
    });
    // outer shadow at offset; glow layers at 0 0
    expect(css).toContain('0 0 6px');
    expect(css).toContain('5px 0px 2px');
    const glowMatches = css.match(/0 0 \d+px/g) ?? [];
    expect(glowMatches.length).toBe(3); // three glow layers
  });
});

// ─── Shape renderer: reflection ───────────────────────────────────────────────

describe('ShapeRenderer reflection', () => {
  it('returns empty string when no reflection', () => {
    expect(buildReflection({})).toBe('');
  });

  it('generates -webkit-box-reflect with correct values', () => {
    const css = buildReflection({
      reflection: { distance: 2, size: 0.35, startOpacity: 0.7, endOpacity: 0, blur: 1 },
    });
    expect(css).toContain('-webkit-box-reflect');
    expect(css).toContain('below 2px');
    expect(css).toContain('35%');
    expect(css).toContain('rgba(0,0,0,0.7)');
  });

  it('zero distance produces "below 0px"', () => {
    const css = buildReflection({
      reflection: { distance: 0, size: 0.5, startOpacity: 0.5, endOpacity: 0.1, blur: 0 },
    });
    expect(css).toContain('below 0px');
  });
});

// ─── Text formatter: glow → text-shadow ──────────────────────────────────────

describe('TextFormatter glow → text-shadow', () => {
  it('produces two text-shadow layers', () => {
    const css = buildTextGlowStyle({ radius: 6, color: '#FF0000', opacity: 0.7 });
    expect(css).toMatch(/^text-shadow:/);
    expect(css.split(',').length).toBeGreaterThanOrEqual(2);
    expect(css).toContain('0 0 6px');
    expect(css).toContain('0 0 12px');
  });

  it('converts color to rgba', () => {
    const css = buildTextGlowStyle({ radius: 4, color: '#00FF00', opacity: 0.5 });
    expect(css).toContain('rgba(0,255,0,0.5)');
  });

  it('defaults opacity to 1 when not provided', () => {
    const css = buildTextGlowStyle({ radius: 4, color: '#FFFFFF' });
    expect(css).toContain('rgba(255,255,255,1)');
  });

  it('clamps opacity to maximum 1', () => {
    const css = buildTextGlowStyle({ radius: 4, color: '#000000', opacity: 1.5 });
    expect(css).not.toContain('1.5');
  });
});
