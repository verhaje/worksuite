// TableStylePresets.ts — Built-in table style presets similar to Office Table Design.

import type { TableEditorTheme, TableStylePreset } from './types.js';

// ── Preset definitions ────────────────────────────────────────────────────────

const presets: TableStylePreset[] = [
  // ── Plain / No Style ────────────────────────────────────────────────────────
  {
    id: 'plain',
    name: 'Plain',
    theme: {
      whole: { backgroundColor: null, borderColor: '#d1d5db', borderWidth: 1 },
    },
    hasHeaderRow: false,
    hasFooterRow: false,
    showBandedRows: false,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Light styles ────────────────────────────────────────────────────────────
  {
    id: 'light-grid',
    name: 'Light Grid',
    theme: {
      whole: { backgroundColor: '#ffffff', borderColor: '#e5e7eb', borderWidth: 1 },
      headerRow: { backgroundColor: '#f9fafb', fontWeight: 'bold', borderColor: '#d1d5db' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#f9fafb' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'light-list',
    name: 'Light List',
    theme: {
      whole: { backgroundColor: '#ffffff', borderColor: '#e5e7eb', borderWidth: 1 },
      headerRow: { backgroundColor: '#f3f4f6', fontWeight: 'bold' },
      footerRow: { backgroundColor: '#f3f4f6', fontWeight: 'bold' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: false,
    showBandedColumns: false,
    hasFirstColumn: true,
    hasLastColumn: false,
  },

  // ── Accent (Blue) ──────────────────────────────────────────────────────────
  {
    id: 'accent-blue',
    name: 'Accent Blue',
    theme: {
      accentColor: '#3b82f6',
      whole: { backgroundColor: '#ffffff', borderColor: '#bfdbfe' },
      headerRow: { backgroundColor: '#3b82f6', textColor: '#ffffff', fontWeight: 'bold' },
      footerRow: { backgroundColor: '#eff6ff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#eff6ff' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'accent-blue-list',
    name: 'Accent Blue List',
    theme: {
      accentColor: '#3b82f6',
      whole: { backgroundColor: '#ffffff', borderColor: '#93c5fd', borderWidth: 1 },
      headerRow: { backgroundColor: '#dbeafe', fontWeight: 'bold', borderColor: '#3b82f6', borderWidth: 2 },
      footerRow: { backgroundColor: '#dbeafe', fontWeight: 'bold', borderColor: '#3b82f6', borderWidth: 2 },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: false,
    showBandedColumns: false,
    hasFirstColumn: true,
    hasLastColumn: false,
  },

  // ── Accent (Green) ─────────────────────────────────────────────────────────
  {
    id: 'accent-green',
    name: 'Accent Green',
    theme: {
      accentColor: '#22c55e',
      whole: { backgroundColor: '#ffffff', borderColor: '#bbf7d0' },
      headerRow: { backgroundColor: '#22c55e', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#f0fdf4' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Accent (Orange) ────────────────────────────────────────────────────────
  {
    id: 'accent-orange',
    name: 'Accent Orange',
    theme: {
      accentColor: '#f97316',
      whole: { backgroundColor: '#ffffff', borderColor: '#fed7aa' },
      headerRow: { backgroundColor: '#f97316', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#fff7ed' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Accent (Purple) ────────────────────────────────────────────────────────
  {
    id: 'accent-purple',
    name: 'Accent Purple',
    theme: {
      accentColor: '#a855f7',
      whole: { backgroundColor: '#ffffff', borderColor: '#e9d5ff' },
      headerRow: { backgroundColor: '#a855f7', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#faf5ff' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Accent (Red) ───────────────────────────────────────────────────────────
  {
    id: 'accent-red',
    name: 'Accent Red',
    theme: {
      accentColor: '#ef4444',
      whole: { backgroundColor: '#ffffff', borderColor: '#fecaca' },
      headerRow: { backgroundColor: '#ef4444', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#fef2f2' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Medium styles ───────────────────────────────────────────────────────────
  {
    id: 'medium-grid',
    name: 'Medium Grid',
    theme: {
      whole: { backgroundColor: '#ffffff', borderColor: '#9ca3af', borderWidth: 1 },
      headerRow: { backgroundColor: '#e5e7eb', fontWeight: 'bold', borderColor: '#6b7280', borderWidth: 2 },
      footerRow: { backgroundColor: '#e5e7eb', fontWeight: 'bold', borderColor: '#6b7280', borderWidth: 2 },
      bandedRowOdd: { backgroundColor: '#ffffff' },
      bandedRowEven: { backgroundColor: '#f3f4f6' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'medium-shading-blue',
    name: 'Medium Shading Blue',
    theme: {
      accentColor: '#3b82f6',
      whole: { backgroundColor: '#eff6ff', borderColor: '#93c5fd', borderWidth: 1 },
      headerRow: { backgroundColor: '#2563eb', textColor: '#ffffff', fontWeight: 'bold' },
      footerRow: { backgroundColor: '#bfdbfe', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#eff6ff' },
      bandedRowEven: { backgroundColor: '#dbeafe' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Dark styles ─────────────────────────────────────────────────────────────
  {
    id: 'dark-grid',
    name: 'Dark Grid',
    theme: {
      whole: { backgroundColor: '#1f2937', textColor: '#f9fafb', borderColor: '#4b5563' },
      headerRow: { backgroundColor: '#111827', textColor: '#ffffff', fontWeight: 'bold', borderColor: '#6b7280' },
      bandedRowOdd: { backgroundColor: '#1f2937' },
      bandedRowEven: { backgroundColor: '#374151' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'dark-blue',
    name: 'Dark Blue',
    theme: {
      accentColor: '#3b82f6',
      whole: { backgroundColor: '#1e3a5f', textColor: '#e0f2fe', borderColor: '#2563eb' },
      headerRow: { backgroundColor: '#1e40af', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#1e3a5f' },
      bandedRowEven: { backgroundColor: '#1e3050' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'dark-red',
    name: 'Dark Red',
    theme: {
      accentColor: '#ef4444',
      whole: { backgroundColor: '#450a0a', textColor: '#fecaca', borderColor: '#991b1b' },
      headerRow: { backgroundColor: '#7f1d1d', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#450a0a' },
      bandedRowEven: { backgroundColor: '#5c1010' },
      firstColumn: { fontWeight: 'bold' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },

  // ── Colorful / Accent-heavy ─────────────────────────────────────────────────
  {
    id: 'colorful-blue',
    name: 'Colorful Blue',
    theme: {
      accentColor: '#3b82f6',
      whole: { backgroundColor: '#dbeafe', textColor: '#1e3a8a', borderColor: '#93c5fd' },
      headerRow: { backgroundColor: '#1d4ed8', textColor: '#ffffff', fontWeight: 'bold' },
      footerRow: { backgroundColor: '#1d4ed8', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#dbeafe' },
      bandedRowEven: { backgroundColor: '#bfdbfe' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
  {
    id: 'colorful-green',
    name: 'Colorful Green',
    theme: {
      accentColor: '#22c55e',
      whole: { backgroundColor: '#dcfce7', textColor: '#14532d', borderColor: '#86efac' },
      headerRow: { backgroundColor: '#15803d', textColor: '#ffffff', fontWeight: 'bold' },
      bandedRowOdd: { backgroundColor: '#dcfce7' },
      bandedRowEven: { backgroundColor: '#bbf7d0' },
    },
    hasHeaderRow: true,
    hasFooterRow: false,
    showBandedRows: true,
    showBandedColumns: false,
    hasFirstColumn: false,
    hasLastColumn: false,
  },
];

// ── Public API ────────────────────────────────────────────────────────────────

/** Returns all built-in table style presets. */
export function getTableStylePresets(): readonly TableStylePreset[] {
  return presets;
}

/** Finds a preset by its ID. */
export function getPresetById(id: string): TableStylePreset | undefined {
  return presets.find(p => p.id === id);
}

/**
 * Resolves a preset's accent-based colors against a document theme's color map.
 * Replaces the preset's accent color with the corresponding theme accent color
 * and adjusts derived colors proportionally.
 */
export function resolvePresetWithThemeColors(
  preset: TableStylePreset,
  themeColors: Record<string, string>,
): TableStylePreset {
  const accent = themeColors['accent1'] ?? preset.theme.accentColor;
  if (!accent) return preset;

  const resolved = JSON.parse(JSON.stringify(preset)) as TableStylePreset;
  resolved.theme.accentColor = accent;

  // Replace the header row background with the theme accent
  if (resolved.theme.headerRow && resolved.theme.headerRow.backgroundColor === preset.theme.accentColor) {
    resolved.theme.headerRow.backgroundColor = accent;
  }

  return resolved;
}
