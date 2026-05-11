import { describe, expect, it } from 'vitest';
import { resolveShading, resolveWordColorFull, applyTintShade } from '../../../src/word/parsers/colorUtils';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function makeShdElement(attrs: Record<string, string>): Element {
  const doc = new DOMParser().parseFromString(
    `<w:shd xmlns:w="${W}" ${Object.entries(attrs).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>`,
    'text/xml',
  );
  return doc.documentElement;
}

function makeColorElement(attrs: Record<string, string>): Element {
  const doc = new DOMParser().parseFromString(
    `<w:color xmlns:w="${W}" ${Object.entries(attrs).map(([k, v]) => `w:${k}="${v}"`).join(' ')}/>`,
    'text/xml',
  );
  return doc.documentElement;
}

describe('applyTintShade', () => {
  it('returns base color unchanged when neither tint nor shade is given', () => {
    expect(applyTintShade('#4472c4', null, null)).toBe('#4472c4');
  });

  it('lightens color with themeTint FF (max)', () => {
    expect(applyTintShade('#000000', 'ff', null)).toBe('#ffffff');
  });

  it('lightens color with themeTint 80 (50%)', () => {
    const result = applyTintShade('#000000', '80', null);
    // 0 + (255 - 0) * (128/255) ≈ 128 => ~0x80
    expect(result).toBe('#808080');
  });

  it('darkens color with themeShade 00 (fully black)', () => {
    expect(applyTintShade('#ffffff', null, '00')).toBe('#000000');
  });

  it('darkens color with themeShade 80 (50%)', () => {
    const result = applyTintShade('#ffffff', null, '80');
    // 255 * (128/255) = 128 => 0x80
    expect(result).toBe('#808080');
  });

  it('tint takes precedence over shade when both provided', () => {
    const withTintOnly = applyTintShade('#4472c4', '80', null);
    const withBoth = applyTintShade('#4472c4', '80', '80');
    expect(withBoth).toBe(withTintOnly);
  });
});

describe('resolveShading', () => {
  it('returns undefined for fill="auto"', () => {
    const shd = makeShdElement({ fill: 'auto' });
    expect(resolveShading(shd)).toBeUndefined();
  });

  it('returns hex from fill when no themeColor', () => {
    const shd = makeShdElement({ fill: '4472C4' });
    expect(resolveShading(shd)).toBe('#4472C4');
  });

  it('returns themed color when themeColor matches map', () => {
    const map = new Map([['accent1', '#4472c4']]);
    const shd = makeShdElement({ themeColor: 'accent1' });
    expect(resolveShading(shd, map)).toBe('#4472C4');
  });

  it('applies themeTint when themeColor is present', () => {
    const map = new Map([['accent1', '#000000']]);
    const shd = makeShdElement({ themeColor: 'accent1', themeTint: 'ff' });
    expect(resolveShading(shd, map)).toBe('#FFFFFF');
  });

  it('applies themeShade when themeColor is present', () => {
    const map = new Map([['accent1', '#ffffff']]);
    const shd = makeShdElement({ themeColor: 'accent1', themeShade: '00' });
    expect(resolveShading(shd, map)).toBe('#000000');
  });

  it('falls back to fill when themeColor not in map', () => {
    const map = new Map<string, string>();
    const shd = makeShdElement({ themeColor: 'accent1', fill: '4472C4' });
    expect(resolveShading(shd, map)).toBe('#4472C4');
  });

  it('returns undefined when no fill and no themeColor match', () => {
    const shd = makeShdElement({ val: 'clear' });
    expect(resolveShading(shd)).toBeUndefined();
  });
});

describe('resolveWordColorFull', () => {
  it('returns hex from val when no themeColor', () => {
    const color = makeColorElement({ val: '2E74B5' });
    expect(resolveWordColorFull(color)).toBe('#2E74B5');
  });

  it('returns themed color when themeColor matches map', () => {
    const map = new Map([['dk2', '#2e74b5']]);
    const color = makeColorElement({ themeColor: 'dk2' });
    expect(resolveWordColorFull(color, map)).toBe('#2E74B5');
  });

  it('applies themeTint to themed color', () => {
    const map = new Map([['accent1', '#000000']]);
    const color = makeColorElement({ themeColor: 'accent1', themeTint: 'ff' });
    expect(resolveWordColorFull(color, map)).toBe('#FFFFFF');
  });

  it('applies themeShade to themed color', () => {
    const map = new Map([['accent1', '#ffffff']]);
    const color = makeColorElement({ themeColor: 'accent1', themeShade: '00' });
    expect(resolveWordColorFull(color, map)).toBe('#000000');
  });

  it('returns undefined for val="auto"', () => {
    const color = makeColorElement({ val: 'auto' });
    expect(resolveWordColorFull(color)).toBeUndefined();
  });
});
