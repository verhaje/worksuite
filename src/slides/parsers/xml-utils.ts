import type { Relationship } from '../types';
import type JSZip from 'jszip';

export class XMLUtils {
  static async getFileContent(zip: JSZip, path: string): Promise<string | null> {
    const file = zip.files[path];
    if (file) {
      return await file.async('string');
    }
    return null;
  }

  static parseRelationships(xmlContent: string | null | undefined): Relationship[] {
    if (!xmlContent) return [];

    const relationships: Relationship[] = [];
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlContent, 'text/xml');
    const rels = doc.getElementsByTagName('Relationship');

    for (const rel of rels) {
      relationships.push({
        id: rel.getAttribute('Id') ?? '',
        type: rel.getAttribute('Type') ?? '',
        target: rel.getAttribute('Target') ?? '',
        targetMode: rel.getAttribute('TargetMode') ?? undefined,
      });
    }

    return relationships;
  }

  static getSlideOrder(presentationXml: string | null | undefined): string[] {
    if (!presentationXml) return [];

    const slideIds: string[] = [];
    const parser = new DOMParser();
    const doc = parser.parseFromString(presentationXml, 'text/xml');

    const slideList = doc.getElementsByTagName('p:sldIdLst')[0];
    if (slideList) {
      const slides = slideList.getElementsByTagName('p:sldId');
      for (const slide of slides) {
        const rId = slide.getAttribute('r:id');
        if (rId) {
          slideIds.push(rId);
        }
      }
    }

    return slideIds;
  }

  static parseXML(xmlContent: string): Document {
    const parser = new DOMParser();
    return parser.parseFromString(xmlContent, 'text/xml');
  }
}
