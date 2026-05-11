import type { IStyleProperties } from './IStyleProperties';

/**
 * Represents a named paragraph/character/table style parsed from styles.xml.
 * Provides enough information to display the style in a picker and
 * to re-apply it to a paragraph.
 */
export interface INamedStyle {
  /** w:styleId attribute value – stable key used in commands. */
  readonly id: string;
  /** Human-readable w:name/@w:val – shown in the Style picker UI. */
  readonly name: string;
  /** Style type: 'paragraph', 'character', 'table', or other. */
  readonly type: 'paragraph' | 'character' | 'table' | string;
  /** Parent style id (w:basedOn/@w:val) – optional. */
  readonly basedOn?: string;
  /** Resolved paragraph/text CSS properties for this style. */
  readonly paragraphProperties?: Partial<IStyleProperties>;
  /** Resolved run/character CSS properties for this style. */
  readonly runProperties?: Partial<IStyleProperties>;
}
