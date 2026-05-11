/**
 * Single Responsibility: parses XML strings into DOM Documents.
 */
export interface IXmlParser {
  parse(xml: string): Document;
}
