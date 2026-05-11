import { ElementType, HeaderStyleLevel, IStyleProperties, InlineStyleCommand, ParagraphAlignment, ParagraphListType } from '../interfaces';
import { ParagraphElement, RunElement } from '../models';
import type { IToolbarSelectionState } from '../ui/DocumentViewer';

export function mergeToolbarSelectionState(base: IToolbarSelectionState, next: IToolbarSelectionState): IToolbarSelectionState {
  return {
    bold: base.bold && next.bold,
    italic: base.italic && next.italic,
    underline: base.underline && next.underline,
    strikethrough: base.strikethrough && next.strikethrough,
    subscript: base.subscript && next.subscript,
    superscript: base.superscript && next.superscript,
    hasShapeSelected: Boolean(base.hasShapeSelected) || Boolean(next.hasShapeSelected),
    shapeFillColor: base.shapeFillColor === next.shapeFillColor ? base.shapeFillColor : '',
    shapeStrokeColor: base.shapeStrokeColor === next.shapeStrokeColor ? base.shapeStrokeColor : '',
    shapeStrokeStyle: base.shapeStrokeStyle === next.shapeStrokeStyle ? base.shapeStrokeStyle : 'solid',
    fontFamily: base.fontFamily === next.fontFamily ? base.fontFamily : '',
    fontSize: base.fontSize === next.fontSize ? base.fontSize : '',
    color: base.color === next.color ? base.color : '',
    highlightColor: base.highlightColor === next.highlightColor ? base.highlightColor : '',
    headerLevel: base.headerLevel === next.headerLevel ? base.headerLevel : '',
    alignment: base.alignment === next.alignment ? base.alignment : '',
    listType: base.listType === next.listType ? base.listType : '',
    namedStyles: base.namedStyles ?? next.namedStyles,
    currentStyleId: base.currentStyleId === next.currentStyleId ? base.currentStyleId : undefined,
  };
}

export function resolveInlineStyleProperties(style: InlineStyleCommand, enabled: boolean): Partial<IStyleProperties> {
  switch (style) {
    case 'bold':
      return { fontWeight: enabled ? '700' : 'normal' };
    case 'italic':
      return { fontStyle: enabled ? 'italic' : 'normal' };
    case 'underline':
      return { textDecoration: enabled ? 'underline' : 'none' };
    case 'strikethrough':
      return { textDecoration: enabled ? 'line-through' : 'none' };
    case 'subscript':
      return { verticalAlign: enabled ? 'sub' : 'baseline' };
    case 'superscript':
      return { verticalAlign: enabled ? 'super' : 'baseline' };
  }
}

export function getFirstRun(paragraph: ParagraphElement): RunElement | null {
  const run = paragraph.children.find((child) => child.type === ElementType.Run);
  return run ? run as RunElement : null;
}

export function inferHeaderLevel(paragraph: ParagraphElement | null): HeaderStyleLevel {
  if (!paragraph) {
    return 'normal';
  }

  const firstRun = paragraph.children.find((child) => child.type === ElementType.Run) as RunElement | undefined;
  const size = firstRun?.style.fontSize;
  if (size === '24pt') {
    return 'heading1';
  }
  if (size === '18pt') {
    return 'heading2';
  }
  if (size === '14pt') {
    return 'heading3';
  }
  return 'normal';
}

export function normalizeFontFamily(fontFamily: string): string {
  const firstFont = fontFamily.split(',')[0]?.trim().replace(/^['"]|['"]$/g, '');
  return firstFont && firstFont.length > 0 ? firstFont : 'Calibri';
}

export function normalizeFontSize(fontSize: string): string {
  if (fontSize.endsWith('pt')) {
    return fontSize;
  }

  if (!fontSize.endsWith('px')) {
    return '11pt';
  }

  const pxValue = Number.parseFloat(fontSize);
  if (Number.isNaN(pxValue)) {
    return '11pt';
  }

  return `${Math.round(pxValue * 0.75)}pt`;
}

export function normalizeColor(color: string): string {
  if (/^#[0-9a-f]{6}$/i.test(color)) {
    return color;
  }

  const rgb = color.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!rgb) {
    return '#000000';
  }

  const toHex = (channel: string): string => Number.parseInt(channel, 10).toString(16).padStart(2, '0');
  return `#${toHex(rgb[1])}${toHex(rgb[2])}${toHex(rgb[3])}`;
}

export function isBoldStyleActive(styleWeight?: string, computedWeight?: string): boolean {
  if (styleWeight === '700' || styleWeight === 'bold') {
    return true;
  }

  if (!computedWeight) {
    return false;
  }

  const numeric = Number.parseInt(computedWeight, 10);
  return !Number.isNaN(numeric) ? numeric >= 600 : computedWeight === 'bold';
}

export function isItalicStyleActive(styleFontStyle?: string, computedFontStyle?: string): boolean {
  if (styleFontStyle === 'italic') {
    return true;
  }
  return computedFontStyle?.includes('italic') ?? false;
}

export function isUnderlineStyleActive(styleTextDecoration?: string, computedTextDecorationLine?: string): boolean {
  if (styleTextDecoration?.includes('underline')) {
    return true;
  }
  return computedTextDecorationLine?.includes('underline') ?? false;
}

export function isStrikethroughStyleActive(styleTextDecoration?: string, computedTextDecorationLine?: string): boolean {
  if (styleTextDecoration?.includes('line-through')) {
    return true;
  }
  return computedTextDecorationLine?.includes('line-through') ?? false;
}

export function isSubscriptStyleActive(styleVerticalAlign?: string, computedVerticalAlign?: string): boolean {
  if (styleVerticalAlign === 'sub') {
    return true;
  }
  return computedVerticalAlign === 'sub';
}

export function isSuperscriptStyleActive(styleVerticalAlign?: string, computedVerticalAlign?: string): boolean {
  if (styleVerticalAlign === 'super') {
    return true;
  }
  return computedVerticalAlign === 'super';
}

export function getParagraphListType(paragraph: ParagraphElement): ParagraphListType {
  if (paragraph.numberingFormat === 'decimal') {
    return 'decimal';
  }

  if (paragraph.numberingFormat === 'bullet') {
    return 'bullet';
  }

  return 'none';
}

export function resolveParagraphAlignment(paragraph: ParagraphElement): ParagraphAlignment {
  return (paragraph.style.textAlign as ParagraphAlignment) ?? 'left';
}
