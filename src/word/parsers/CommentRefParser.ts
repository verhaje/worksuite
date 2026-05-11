import { IElementParser, IParseContext, IDocumentElement } from '../interfaces';
import { CommentRefElement } from '../models';
import { NAMESPACES, getAttributeNS } from './namespaces';

/**
 * Single Responsibility: parses <w:commentReference> run children into CommentRefElements.
 * Loaded comment content is provided via IParseContext.commentMap.
 * <w:commentRangeStart> and <w:commentRangeEnd> bookmarks are intentionally ignored —
 * only the reference anchor (inside a run) triggers element creation.
 */
export class CommentRefParser implements IElementParser {
  canParse(node: Element): boolean {
    return (
      (node.localName === 'commentReference' || node.localName === 'commentRangeStart' || node.localName === 'commentRangeEnd')
      && node.namespaceURI === NAMESPACES.w
    );
  }

  parse(node: Element, context: IParseContext): IDocumentElement | null {
    // Only the reference marker creates an element; range markers are structural only.
    if (node.localName !== 'commentReference') return null;

    const commentId = getAttributeNS(node, 'id') ?? '';
    const content = context.commentMap?.get(commentId) ?? [];

    const counter = context.commentCounter;
    const index = counter ? ++counter.value : 0;

    const commentEl = node.closest ? node.closest('[w\\:author],[w:author]') : null;
    const author = (commentEl ? getAttributeNS(commentEl as Element, 'author') : null) ?? '';
    const date = (commentEl ? getAttributeNS(commentEl as Element, 'date') : null) ?? '';

    return new CommentRefElement(commentId, index, content, author, date);
  }
}
