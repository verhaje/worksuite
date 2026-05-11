import { IDocumentElement } from './IDocumentElement';
import { IStyleResolver } from './IStyleResolver';
import { IThemeFormatScheme } from './IThemeFormatScheme';
import type { ChartData } from '../../spreadsheet/types';

/**
 * Single Responsibility: parses a specific XML node into a document element.
 * Open/Closed: new element parsers can be added without modifying existing ones.
 */
export interface IElementParser {
  canParse(node: Element): boolean;
  parse(node: Element, context: IParseContext): IDocumentElement | null;
}

/**
 * Context passed through during parsing to share state (styles, images, etc.).
 */
export interface IParseContext {
  readonly styleMap: Map<string, Record<string, string>>;
  readonly styleResolver: IStyleResolver;
  readonly imageMap: Map<string, string>;
  /** Pre-resolved chart data keyed by relationship ID (e.g. "rId5"). */
  readonly chartMap?: ReadonlyMap<string, ChartData>;
  readonly themeColorMap?: Map<string, string>;
  readonly themeFontMap?: ReadonlyMap<string, string>;
  readonly themeFormatScheme?: IThemeFormatScheme;
  readonly numberingMap: Map<string, INumberingLevel[]>;
  readonly elementParsers: IElementParser[];
  readonly commentMap?: ReadonlyMap<string, IDocumentElement[]>;
  readonly footnoteMap?: ReadonlyMap<string, IDocumentElement[]>;
  readonly endnoteMap?: ReadonlyMap<string, IDocumentElement[]>;
  readonly footnoteCounter?: { value: number };
  readonly endnoteCounter?: { value: number };
  readonly commentCounter?: { value: number };
  readonly defaultParagraphStyleId?: string;
  parseChildren(parent: Element): IDocumentElement[];
}

export interface INumberingLevel {
  level: number;
  format: string;
  text: string;
  start: number;
  /** Font used for the bullet character (e.g. 'Wingdings') */
  bulletFont?: string;
}
