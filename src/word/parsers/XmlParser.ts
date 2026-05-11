import { IXmlParser } from '../interfaces';

/**
 * Single Responsibility: converts XML strings to DOM Documents.
 */
export class XmlParser implements IXmlParser {
  private readonly parser = new DOMParser();

  parse(xml: string): Document {
    const doc = this.parser.parseFromString(xml, 'application/xml');
    const errorNode = doc.querySelector('parsererror');
    if (errorNode) {
      throw new Error(`XML parse error: ${errorNode.textContent}`);
    }
    return doc;
  }
}
