import { getAttributeNS } from './namespaces';

/**
 * Parses a single OOXML border element (<w:top>, <w:bottom>, <w:insideH>, etc.)
 * into a CSS border shorthand string.
 *
 * Returns:
 *  - null     — element is absent (no override; caller uses fallback)
 *  - 'none'   — border is explicitly suppressed (val="nil" or val="none")
 *  - CSS string — e.g. "1px solid #000000"
 */
export function parseBorderElement(node: Element | null): string | null {
  if (!node) return null;

  const val = getAttributeNS(node, 'val') ?? 'single';
  // 'nil' explicitly suppresses the border and wins over any inherited value.
  // 'none' also suppresses — treat both identically as CSS 'none'.
  if (val === 'nil' || val === 'none') return 'none';

  const colorRaw = getAttributeNS(node, 'color');
  const color = colorRaw && colorRaw !== 'auto' ? `#${colorRaw}` : '#000000';

  const szRaw = getAttributeNS(node, 'sz');
  const sz = szRaw ? parseInt(szRaw, 10) : 8;
  const widthPx = Math.max(1, Math.round((Number.isFinite(sz) ? sz : 8) / 6));

  return `${widthPx}px ${mapBorderStyle(val)} ${color}`;
}

function mapBorderStyle(value: string): 'solid' | 'dashed' | 'dotted' | 'double' {
  const normalized = value.toLowerCase();
  if (normalized.includes('double')) return 'double';
  if (normalized.includes('dash')) return 'dashed';
  if (normalized.includes('dot')) return 'dotted';
  return 'solid';
}
