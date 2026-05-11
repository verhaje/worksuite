import { getAttributeNS } from './namespaces';

/**
 * Resolves a `<w:shd>` element to a CSS background-color string,
 * honoring `w:themeColor` > `w:fill` precedence and applying
 * `w:themeTint` / `w:themeShade` modifiers.
 *
 * Returns undefined if no background should be applied (e.g., fill="auto").
 */
export function resolveShading(
  shd: Element,
  themeColorMap?: ReadonlyMap<string, string>,
): string | undefined {
  const themeColor = getAttributeNS(shd, 'themeColor');
  const themeTint = getAttributeNS(shd, 'themeTint');
  const themeShade = getAttributeNS(shd, 'themeShade');

  if (themeColor && themeColorMap) {
    const base = themeColorMap.get(themeColor);
    if (base) {
      return applyTintShade(base, themeTint, themeShade).toUpperCase();
    }
  }

  const fill = getAttributeNS(shd, 'fill');
  if (fill && fill !== 'auto') {
    const hex = `#${fill}`;
    if (themeTint || themeShade) {
      return applyTintShade(hex, themeTint, themeShade);
    }
    return hex;
  }

  return undefined;
}

/**
 * Resolves a `<w:color>` element to a CSS color string,
 * honoring `w:themeColor` > `w:val` and applying tint/shade modifiers.
 */
export function resolveWordColorFull(
  color: Element,
  themeColorMap?: ReadonlyMap<string, string>,
): string | undefined {
  const themeColor = getAttributeNS(color, 'themeColor');
  const themeTint = getAttributeNS(color, 'themeTint');
  const themeShade = getAttributeNS(color, 'themeShade');

  if (themeColor && themeColorMap) {
    const base = themeColorMap.get(themeColor);
    if (base) {
      return applyTintShade(base, themeTint, themeShade).toUpperCase();
    }
  }

  const val = getAttributeNS(color, 'val');
  if (val && val !== 'auto') {
    return `#${val}`;
  }

  return undefined;
}

/**
 * Applies OOXML themeTint and themeShade to a base #RRGGBB color.
 * - themeTint: hex 00–FF → 0.0–1.0 → lightens by mixing with white
 * - themeShade: hex 00–FF → 0.0–1.0 → darkens by multiplying RGB channels
 *
 * Per OOXML spec these are mutually exclusive; if both are present, tint wins.
 */
export function applyTintShade(
  hex: string,
  themeTint: string | null | undefined,
  themeShade: string | null | undefined,
): string {
  const clean = hex.replace('#', '');
  let r = parseInt(clean.slice(0, 2), 16);
  let g = parseInt(clean.slice(2, 4), 16);
  let b = parseInt(clean.slice(4, 6), 16);

  if (themeTint) {
    const tint = parseInt(themeTint, 16) / 255;
    r = Math.round(r + (255 - r) * tint);
    g = Math.round(g + (255 - g) * tint);
    b = Math.round(b + (255 - b) * tint);
  } else if (themeShade) {
    const shade = parseInt(themeShade, 16) / 255;
    r = Math.round(r * shade);
    g = Math.round(g * shade);
    b = Math.round(b * shade);
  }

  const clamp = (v: number) => Math.min(255, Math.max(0, v));
  const toHex = (v: number) => clamp(v).toString(16).padStart(2, '0');
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
}
