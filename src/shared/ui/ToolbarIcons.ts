// ToolbarIcons.ts — Shared inline SVG icon constants used across all app toolbars.
//
// Stroke-based, lightweight style at 18×18px. All icons use `currentColor` so
// they inherit colour from the button's CSS automatically.

/** Bold — lighter stroke-only variant so the button doesn't look too heavy. */
export const SVG_BOLD = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 4h7a4 4 0 0 1 0 8H6V4z"/><path d="M6 12h8a4.5 4.5 0 0 1 0 9H6V12z"/></svg>`;

/** Italic — stroke-only, subtle diagonal bar. */
export const SVG_ITALIC = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><line x1="19" y1="4" x2="10" y2="4"/><line x1="14" y1="20" x2="5" y2="20"/><line x1="15" y1="4" x2="9" y2="20"/></svg>`;

/** Border color — cell grid with a color-swatch bar below, indicating border color selection. */
export const SVG_BORDER_COLOR = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="14" rx="1.5"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="12" y1="3" x2="12" y2="17"/><rect x="3" y="19" width="18" height="3" rx="1" fill="currentColor" stroke="none" opacity="0.55"/></svg>`;

/** Border style — three stacked lines showing solid, dashed and dotted styles. */
export const SVG_BORDER_STYLE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-linecap="round"><line x1="3" y1="7" x2="21" y2="7" stroke-width="2.5"/><line x1="3" y1="13" x2="21" y2="13" stroke-width="1.5" stroke-dasharray="4 2.5"/><line x1="3" y1="19" x2="21" y2="19" stroke-width="1.5" stroke-dasharray="1.5 2.5"/></svg>`;

/** Underline — stroke-only. */
export const SVG_UNDERLINE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3v8a6 6 0 0 0 12 0V3"/><line x1="4" y1="21" x2="20" y2="21"/></svg>`;

/** Strikethrough — text with horizontal line through middle. */
export const SVG_STRIKETHROUGH = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 4H9a3 3 0 0 0-2.83 4"/><path d="M14 12a4 4 0 0 1 0 8H6"/><line x1="4" y1="12" x2="20" y2="12"/></svg>`;

/** Subscript — x with small 2 subscript. */
export const SVG_SUBSCRIPT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m4 5 8 8m0-8-8 8"/><path d="M20 19h-4c0-1.5.44-2 1.5-2.5S20 15.33 20 14c0-.47-.17-.93-.48-1.29a2.11 2.11 0 0 0-2.62-.44c-.42.24-.74.62-.9 1.07"/></svg>`;

/** Superscript — x with small 2 superscript. */
export const SVG_SUPERSCRIPT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m4 19 8-8m0 8-8-8"/><path d="M20 9h-4c0-1.5.44-2 1.5-2.5S20 5.33 20 4c0-.47-.17-.93-.48-1.29a2.11 2.11 0 0 0-2.62-.44c-.42.24-.74.62-.9 1.07"/></svg>`;

/** Undo — curved arrow. */
export const SVG_UNDO = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7h10a6 6 0 0 1 0 12H7"/><polyline points="7 3 3 7 7 11"/></svg>`;

/** Redo — curved arrow (mirrored). */
export const SVG_REDO = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 7H11a6 6 0 0 0 0 12h6"/><polyline points="17 3 21 7 17 11"/></svg>`;

/** Shapes picker — four basic shape outlines. */
export const SVG_SHAPES = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 20" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><rect x="1" y="1.5" width="7.5" height="5" rx="0.5"/><polygon points="12.5,1.5 17.5,7 7.5,7"/><circle cx="4.5" cy="15" r="3.5"/><polygon points="14.5,10 18,14 14.5,18 11,14"/></svg>`;

/** Align Left */
export const SVG_ALIGN_LEFT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="10" x2="15" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="3" y1="18" x2="13" y2="18"/></svg>`;

/** Align Center */
export const SVG_ALIGN_CENTER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="7" y1="10" x2="17" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="6" y1="18" x2="18" y2="18"/></svg>`;

/** Align Right */
export const SVG_ALIGN_RIGHT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="9" y1="10" x2="21" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="11" y1="18" x2="21" y2="18"/></svg>`;

/** Align Justify */
export const SVG_ALIGN_JUSTIFY = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="3" y1="6" x2="21" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="3" y1="14" x2="21" y2="14"/><line x1="3" y1="18" x2="21" y2="18"/></svg>`;

/** No list (remove list formatting) */
export const SVG_LIST_NONE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="8" y1="7" x2="21" y2="7"/><line x1="8" y1="12" x2="21" y2="12"/><line x1="8" y1="17" x2="21" y2="17"/><line x1="3" y1="7" x2="3" y2="7"/><line x1="3" y1="12" x2="3" y2="12"/><line x1="3" y1="17" x2="3" y2="17"/></svg>`;

/** Bullet list */
export const SVG_LIST_BULLET = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="9" y1="7" x2="21" y2="7"/><line x1="9" y1="12" x2="21" y2="12"/><line x1="9" y1="17" x2="21" y2="17"/><circle cx="4" cy="7" r="1.5" fill="currentColor" stroke="none"/><circle cx="4" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="4" cy="17" r="1.5" fill="currentColor" stroke="none"/></svg>`;

/** Numbered (decimal) list */
export const SVG_LIST_NUMBERED = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="10" y1="7" x2="21" y2="7"/><line x1="10" y1="12" x2="21" y2="12"/><line x1="10" y1="17" x2="21" y2="17"/><text x="2" y="9" font-size="6" fill="currentColor" stroke="none" font-family="sans-serif">1.</text><text x="2" y="14" font-size="6" fill="currentColor" stroke="none" font-family="sans-serif">2.</text><text x="2" y="19" font-size="6" fill="currentColor" stroke="none" font-family="sans-serif">3.</text></svg>`;

/** Indent (increase list level) */
export const SVG_INDENT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="3" y1="6" x2="21" y2="6"/><polyline points="3 12 7 9 7 15"/><line x1="11" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="21" y2="18"/></svg>`;

/** Outdent (decrease list level) */
export const SVG_OUTDENT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="3" y1="6" x2="21" y2="6"/><polyline points="7 12 3 9 3 15"/><line x1="11" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="21" y2="18"/></svg>`;

/** Print — classic printer outline icon. */
export const SVG_PRINT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>`;

/** Present — monitor/screen with a play triangle, used for slideshow/presentation mode. */
export const SVG_PRESENT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="3" width="20" height="14" rx="2"/><polygon points="10,7 16,10 10,13" fill="currentColor" stroke="none"/><line x1="12" y1="17" x2="12" y2="21"/><line x1="8" y1="21" x2="16" y2="21"/></svg>`;

/** Settings — gear/cog icon. */
export const SVG_SETTINGS = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83-2.83l.06-.06A1.65 1.65 0 0 0 4.68 15a1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 2.83-2.83l.06.06A1.65 1.65 0 0 0 9 4.68a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 2.83l-.06.06A1.65 1.65 0 0 0 19.4 9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>`;

/** Cast — wireless screen-share icon (signal arcs + monitor). */
export const SVG_CAST = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 8.5A12.5 12.5 0 0 1 14.5 21"/><path d="M2 13.5A7.5 7.5 0 0 1 9.5 21"/><circle cx="2" cy="20" r="1" fill="currentColor" stroke="none"/><rect x="10" y="3" width="12" height="9" rx="1"/></svg>`;

/** Image — landscape photo frame with mountain and sun. */
export const SVG_IMAGE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21,15 16,10 5,21"/></svg>`;

/** Video — film clapperboard / play button. */
export const SVG_VIDEO = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="4" width="15" height="16" rx="2"/><polygon points="22,7 17,10 17,14 22,17" fill="currentColor" stroke="none"/><polygon points="8,9 13,12 8,15" fill="currentColor" stroke="none"/></svg>`;

/** Fill color — paint bucket pouring fill. */
export const SVG_FILL_COLOR = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 14l6-6 6 6-6 6-6-6z"/><path d="M9 9l6 6"/><path d="M14 4l6 6"/><path d="M4 20h16"/></svg>`;

/** Format painter — paintbrush for copying formatting. */
export const SVG_FORMAT_PAINTER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 4v3a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2V4h12z"/><path d="M12 9v13"/><path d="M10 22h4"/><rect x="6" y="1" width="12" height="3" rx="0.5"/></svg>`;

/** Table insert — grid with add marker. */
export const SVG_TABLE_INSERT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="14" height="14" rx="1.5"/><path d="M3 8h14M3 12h14M8 3v14M12 3v14"/><path d="M19 13v8M15 17h8"/></svg>`;

/** Order before — move backward in stacking order. */
export const SVG_ORDER_BEFORE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="8" width="9" height="9" rx="1.5"/><rect x="11" y="4" width="9" height="9" rx="1.5"/><path d="M7 5l-3 3 3 3"/></svg>`;

/** Order after — move forward in stacking order. */
export const SVG_ORDER_AFTER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="8" width="9" height="9" rx="1.5"/><rect x="11" y="4" width="9" height="9" rx="1.5"/><path d="M17 5l3 3-3 3"/></svg>`;

/** Chart — bar chart icon for inserting charts. */
export const SVG_CHART = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M7 16V11"/><path d="M11 16V8"/><path d="M15 16V13"/><path d="M19 16H5"/></svg>`;

/** Animation timeline — sparkle with a progress line and keyframe marker. */
export const SVG_ANIMATION = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 18h16"/><circle cx="9" cy="18" r="1.8" fill="currentColor" stroke="none"/><path d="M16 4l1.4 2.8L20 8.2l-2.6 1.4L16 12.4l-1.4-2.8L12 8.2l2.6-1.4z"/><path d="M4 12h6"/></svg>`;

/** Chart Bar — horizontal bar chart type icon. */
export const SVG_CHART_BAR = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="5" width="9" height="3.5" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><rect x="3" y="10.2" width="14" height="3.5" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><rect x="3" y="15.5" width="6" height="3.5" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><line x1="3" y1="21" x2="3" y2="3" stroke="currentColor" stroke-width="1.5"/><line x1="3" y1="21" x2="21" y2="21" stroke="currentColor" stroke-width="1.5"/></svg>`;

/** Marker / text-highlight color — "A" outline with a filled highlight band behind it. */
export const SVG_MARKER_COLOR = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="15" width="20" height="5" rx="1" fill="currentColor" stroke="none" opacity="0.35"/><path d="M7 17l5-12 5 12"/><line x1="9" y1="12" x2="15" y2="12"/></svg>`;

/** Chart Column — vertical column chart type icon. */
export const SVG_CHART_COL = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="10" width="4" height="10" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><rect x="9.5" y="5" width="4" height="15" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><rect x="16" y="13" width="4" height="7" rx="1" fill="currentColor" stroke="none" opacity="0.7"/><line x1="2" y1="21" x2="22" y2="21" stroke="currentColor" stroke-width="1.5"/><line x1="2" y1="3" x2="2" y2="21" stroke="currentColor" stroke-width="1.5"/></svg>`;

/** Chart Line — line chart type icon. */
export const SVG_CHART_LINE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><polyline points="3,18 8,11 13,15 19,6" stroke="currentColor" stroke-width="2" fill="none"/><line x1="2" y1="21" x2="22" y2="21" stroke="currentColor" stroke-width="1.5"/><line x1="2" y1="3" x2="2" y2="21" stroke="currentColor" stroke-width="1.5"/></svg>`;

/** Chart Pie — pie/donut chart type icon. */
export const SVG_CHART_PIE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2a10 10 0 1 0 10 10H12V2z" fill="currentColor" opacity="0.3"/><path d="M12 2v10h10A10 10 0 0 0 12 2z" fill="currentColor" opacity="0.7"/></svg>`;

/** Chart Area — area chart type icon. */
export const SVG_CHART_AREA = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 18 L8 10 L13 14 L19 5 L21 5 L21 18 Z" fill="currentColor" opacity="0.3" stroke="none"/><polyline points="3,18 8,10 13,14 19,5" stroke="currentColor" stroke-width="2" fill="none"/><line x1="2" y1="21" x2="22" y2="21" stroke="currentColor" stroke-width="1.5"/><line x1="2" y1="3" x2="2" y2="21" stroke="currentColor" stroke-width="1.5"/></svg>`;

/** Chart Scatter — scatter/XY plot type icon. */
export const SVG_CHART_SCATTER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="7" cy="15" r="1.5" fill="currentColor"/><circle cx="11" cy="9" r="1.5" fill="currentColor"/><circle cx="15" cy="13" r="1.5" fill="currentColor"/><circle cx="18" cy="6" r="1.5" fill="currentColor"/><line x1="2" y1="21" x2="22" y2="21" stroke="currentColor" stroke-width="1.5"/><line x1="2" y1="3" x2="2" y2="21" stroke="currentColor" stroke-width="1.5"/></svg>`;

/** Hyperlink — two chain links joined together. */
export const SVG_LINK = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg>`;

/** Page Number — document page with a hash/number symbol. */
export const SVG_PAGE_NUMBER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="2" width="14" height="20" rx="1.5"/><path d="M9 18h6M9 8h6M7 11h4M7 13h4M13 11h4M13 13h4" stroke-width="1.3"/></svg>`;

/** Table of Contents — document with an ordered list. */
export const SVG_TOC = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="2" width="16" height="20" rx="1.5"/><line x1="8" y1="7" x2="16" y2="7"/><line x1="9" y1="11" x2="16" y2="11"/><line x1="10" y1="15" x2="16" y2="15"/><text x="7" y="11.5" font-size="5" fill="currentColor">1</text><text x="8" y="15.5" font-size="5" fill="currentColor">2</text></svg>`;

/** Comment — speech bubble. */
export const SVG_COMMENT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg>`;

/** Spelling / dictionary language — text lines with a check marker. */
export const SVG_SPELLING = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 6h10"/><path d="M4 10h7"/><path d="M4 14h6"/><path d="M14 16l2 2 4-4"/><circle cx="17" cy="16" r="5"/></svg>`;

/** Save / download — floppy disk icon. */
export const SVG_SAVE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>`;

/** Line break — return/enter key symbol. */
export const SVG_LINE_BREAK = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 10 4 15 9 20"/><path d="M20 4v7a4 4 0 0 1-4 4H4"/></svg>`;

/** Chart Doughnut — doughnut chart type icon. */
export const SVG_CHART_DOUGHNUT = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="5" stroke-dasharray="28 56" stroke-dashoffset="0" opacity="0.7"/><circle cx="12" cy="12" r="5" fill="var(--bg, #1e293b)"/></svg>`;

/** Table Merge Cells — two adjacent cells collapsing into one. */
export const SVG_TABLE_MERGE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M3 15h18"/><path d="M12 3v18"/><path d="M7 12l-2-2m0 0l2-2m-2 2h4"/><path d="M17 12l2-2m0 0l-2-2m2 2h-4"/></svg>`;

/** Table Unmerge Cell — one merged cell splitting back into separate cells. */
export const SVG_TABLE_UNMERGE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M3 15h18"/><path d="M3 12h18" stroke-dasharray="3 2"/><path d="M9 3v18" stroke-dasharray="3 2"/><path d="M7 10l2 2-2 2M17 10l-2 2 2 2"/></svg>`;

/** Table Row Add — table with a row being added at the bottom. */
export const SVG_TABLE_ROW_ADD = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="1.5"/><line x1="2" y1="12" x2="22" y2="12"/><line x1="18" y1="17" x2="18" y2="23"/><line x1="15" y1="20" x2="21" y2="20"/></svg>`;

/** Table Row Delete — table with a row being removed. */
export const SVG_TABLE_ROW_DELETE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="1.5"/><line x1="2" y1="12" x2="22" y2="12"/><line x1="15" y1="19" x2="21" y2="19"/></svg>`;

/** Table Column Add — table with a column being added on the right. */
export const SVG_TABLE_COL_ADD = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="1.5"/><line x1="12" y1="5" x2="12" y2="19"/><line x1="18" y1="17" x2="18" y2="23"/><line x1="15" y1="20" x2="21" y2="20"/></svg>`;

/** Table Column Delete — table with a column being removed. */
export const SVG_TABLE_COL_DELETE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="5" width="20" height="14" rx="1.5"/><line x1="12" y1="5" x2="12" y2="19"/><line x1="15" y1="19" x2="21" y2="19"/></svg>`;

/** Table Design — star/palette icon for table style picker. */
export const SVG_TABLE_DESIGN = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2L9 9H2l5.5 4-2 7L12 16l6.5 4-2-7L22 9h-7z"/></svg>`;

/** Merge Rows — two rows collapsing into one (horizontal merge arrows). */
export const SVG_TABLE_MERGE_ROWS = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 12h18"/><path d="M8 8l-2 4 2 4M16 8l2 4-2 4"/></svg>`;

/** Merge Columns — two columns collapsing into one (vertical merge arrows). */
export const SVG_TABLE_MERGE_COLS = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M12 3v18"/><path d="M8 8l4-2 4 2M8 16l4 2 4-2"/></svg>`;

/** Select Row — row highlighted in table. */
export const SVG_TABLE_SELECT_ROW = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M3 15h18M9 3v18M15 3v18"/><rect x="3" y="9" width="18" height="6" fill="currentColor" opacity="0.2" stroke="none"/></svg>`;

/** Select Column — column highlighted in table. */
export const SVG_TABLE_SELECT_COL = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M3 9h18M3 15h18M9 3v18M15 3v18"/><rect x="9" y="3" width="6" height="18" fill="currentColor" opacity="0.2" stroke="none"/></svg>`;

/** Pivot Table — grid with a highlighted header row and grouped rows icon. */
export const SVG_PIVOT_TABLE = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="2" width="20" height="20" rx="2"/><path d="M2 7h20"/><path d="M9 7v15"/><rect x="2" y="2" width="7" height="5" fill="currentColor" opacity="0.25" stroke="none" rx="2"/><rect x="9" y="2" width="13" height="5" fill="currentColor" opacity="0.15" stroke="none"/></svg>`;

/** AutoFilter — funnel icon for filtering data. */
export const SVG_FILTER = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="22,3 2,3 10,13 10,19 14,21 14,13"/></svg>`;

