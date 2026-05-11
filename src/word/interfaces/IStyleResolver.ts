import type { ITableStyleDefinition } from './ITableStyleDefinition';
import type { INamedStyle } from './INamedStyle';

/**
 * Single Responsibility: resolves named styles from the styles.xml part,
 * supporting basedOn inheritance chains and docDefaults.
 */
export interface IStyleResolver {
  load(
    stylesXml: Document,
    themeColorMap?: ReadonlyMap<string, string>,
    themeFontMap?: ReadonlyMap<string, string>,
  ): void;
  resolveRunStyle(styleId: string): Record<string, string>;
  resolveParagraphStyle(styleId: string): Record<string, string>;
  getDocDefaultRunProps(): Record<string, string>;
  getDocDefaultParagraphProps(): Record<string, string>;
  getDefaultRunPropsForParagraphStyle(styleId: string): Record<string, string>;
  /** Resolves a named table style (w:tblStyle) from styles.xml, including basedOn inheritance.
   * Returns null if the style is unknown. */
  resolveTableStyle(styleId: string): ITableStyleDefinition | null;
  /** Returns all named styles parsed from styles.xml, ordered by document appearance. */
  getNamedStyles(): INamedStyle[];
}
