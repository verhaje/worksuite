import { IElementParser, IParseContext, IDocumentElement, IStyleProperties } from '../interfaces';
import { TrackedChangeElement, RunElement } from '../models';
import { NAMESPACES, getFirstElement, getAttributeNS, getElements } from './namespaces';

/**
 * Single Responsibility: parses <w:ins> (insertions) and <w:del> (deletions) tracked changes.
 */
export class TrackedChangeParser implements IElementParser {
  canParse(node: Element): boolean {
    return (node.localName === 'ins' || node.localName === 'del') && node.namespaceURI === NAMESPACES.w;
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    const isDelete = node.localName === 'del';
    const author = getAttributeNS(node, 'author') ?? '';
    const date = getAttributeNS(node, 'date') ?? '';

    const children = isDelete
      ? this.parseDeletedRuns(node, context)
      : context.parseChildren(node);

    if (children.length === 0) return null;

    return new TrackedChangeElement(isDelete ? 'delete' : 'insert', children, author, date);
  }

  /**
   * For deletions the text lives in <w:delText> instead of <w:t>.
   * Extract text and styling from each child <w:r> manually.
   */
  private parseDeletedRuns(delNode: Element, context: IParseContext): IDocumentElement[] {
    const results: IDocumentElement[] = [];
    const runs = Array.from(delNode.childNodes).filter(
      (n): n is Element => n instanceof Element && n.localName === 'r' && n.namespaceURI === NAMESPACES.w,
    );

    for (const run of runs) {
      const delText = getFirstElement(run, 'delText');
      if (!delText) continue;

      const text = delText.textContent ?? '';
      const style = this.extractRunStyle(run, context);
      results.push(new RunElement(text, style));
    }

    return results;
  }

  private extractRunStyle(run: Element, context: IParseContext): IStyleProperties {
    const style: IStyleProperties = {};
    const rPr = getFirstElement(run, 'rPr');
    if (!rPr) return style;

    const rStyleEl = getFirstElement(rPr, 'rStyle');
    if (rStyleEl) {
      const styleId = getAttributeNS(rStyleEl, 'val');
      if (styleId) Object.assign(style, context.styleResolver.resolveRunStyle(styleId));
    }

    const bold = getFirstElement(rPr, 'b');
    if (bold && getAttributeNS(bold, 'val') !== '0') style.fontWeight = 'bold';

    const italic = getFirstElement(rPr, 'i');
    if (italic && getAttributeNS(italic, 'val') !== '0') style.fontStyle = 'italic';

    const sz = getFirstElement(rPr, 'sz');
    if (sz) {
      const val = getAttributeNS(sz, 'val');
      if (val) style.fontSize = `${parseInt(val, 10) / 2}pt`;
    }

    const color = getFirstElement(rPr, 'color');
    if (color) {
      const val = getAttributeNS(color, 'val');
      if (val && val !== 'auto') style.color = `#${val}`;
    }

    return style;
  }
}
