/**
 * Common Open XML namespace URIs used throughout the parsers.
 */
export const NAMESPACES = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  wpg: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  dgm: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  v: 'urn:schemas-microsoft-com:vml',
  o: 'urn:schemas-microsoft-com:office:office',
} as const;

/**
 * Helper to query elements using Open XML namespaces.
 */
export function getElements(parent: Element, localName: string, ns: string = NAMESPACES.w): Element[] {
  return Array.from(parent.getElementsByTagNameNS(ns, localName));
}

export function getFirstElement(parent: Element, localName: string, ns: string = NAMESPACES.w): Element | null {
  return parent.getElementsByTagNameNS(ns, localName).item(0);
}

/**
 * Returns only direct child elements matching the given localName and namespace.
 * Use this instead of getElements() when nested structures must not be traversed
 * (e.g., table rows/cells where a nested table would pollute the result).
 */
export function getDirectChildElements(parent: Element, localName: string, ns: string = NAMESPACES.w): Element[] {
  const result: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child instanceof Element && child.localName === localName && child.namespaceURI === ns) {
      result.push(child);
    }
  }
  return result;
}

export function getAttributeNS(el: Element, localName: string, ns: string = NAMESPACES.w): string | null {
  return el.getAttributeNS(ns, localName);
}
