import { IElementRenderer, IDocumentElement, ElementType, IStyleProperties } from '../interfaces';
import { ParagraphElement, ITabStop } from '../models';

/**
 * Single Responsibility: renders ParagraphElement to <p> or list items.
 */
export class ParagraphRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Paragraph;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const paragraph = element as ParagraphElement;

    if (paragraph.numberingId !== undefined) {
      return this.renderListItem(paragraph, renderChild);
    }

    const el = document.createElement('p');

    this.applyStyles(el, paragraph.style);

    if (paragraph.keepNext) {
      el.style.pageBreakAfter = 'avoid';
      el.style.breakAfter = 'avoid';
    }
    if (paragraph.keepLines) {
      el.style.pageBreakInside = 'avoid';
      el.style.breakInside = 'avoid';
    }

    if (paragraph.styleId) {
      el.dataset.wordStyleId = paragraph.styleId;
    }

    // Expose bookmark names as id attribute so TOC anchor links can scroll to them
    if (paragraph.bookmarkNames && paragraph.bookmarkNames.length > 0) {
      // Use the first bookmark as the element id; add extras as data attributes
      el.id = paragraph.bookmarkNames[0];
      if (paragraph.bookmarkNames.length > 1) {
        el.dataset.bookmarkAliases = paragraph.bookmarkNames.slice(1).join(' ');
      }
    }

    paragraph.children.forEach((child, childIndex) => {
      const rendered = renderChild(child, childIndex);
      el.appendChild(rendered);
    });

    // If paragraph is empty, add a non-breaking space for consistent spacing
    if (paragraph.children.length === 0) {
      el.innerHTML = '&nbsp;';
    }

    const hasDotLeader = paragraph.tabStops?.some((t) => t.leader === 'dot') ?? false;
    if (hasDotLeader) {
      this.applyDotLeaderLayout(el);
    } else if (paragraph.tabStops && paragraph.tabStops.length > 0) {
      this.applyTabStopPositioning(el, paragraph.tabStops);
    }

    return el;
  }

  /**
   * Positions tab spans to their declared column using CSS.
   *
   * Each tab stop has an absolute position (in twips from the page margin).
   * We convert these to pt and apply them as `display:inline-block` elements
   * that expand the horizontal position to the next declared stop.
   *
   * Limitation: because CSS cannot know the width of preceding inline content,
   * we embed the absolute stop position as a CSS custom property and use a
   * trick: make each tab span a flex-grow spacer between the preceding text
   * and the next stop by setting its left offset via `text-indent` reset.
   *
   * Practical approach: set each tab's CSS `min-width` to the stop position,
   * and let the browser clip if the text before it already exceeds the stop.
   */
  private applyTabStopPositioning(el: HTMLElement, tabStops: ITabStop[]): void {
    const sortedStops = [...tabStops].sort((a, b) => a.position - b.position);
    const tabSpans = Array.from(el.querySelectorAll<HTMLElement>('[data-docx-tab]'));

    tabSpans.forEach((span, idx) => {
      const stop = sortedStops[idx] ?? sortedStops[sortedStops.length - 1];
      if (!stop) return;

      // Word tab stop positions are absolute from the paragraph start. Convert
      // each tab width to the delta from the previous tab stop so sequential
      // tabs create stable columns instead of cumulative oversized gaps.
      const prevStop = idx > 0
        ? (sortedStops[Math.min(idx - 1, sortedStops.length - 1)] ?? null)
        : null;
      const stopPt = stop.position / 20;
      const prevStopPt = prevStop ? prevStop.position / 20 : 0;
      const widthPt = Math.max(0, stopPt - prevStopPt);

      span.style.display = 'inline-block';
      span.style.minWidth = `${widthPt}pt`;
      span.style.overflow = 'hidden';
      span.innerHTML = '';

      if (stop.alignment === 'right') {
        span.style.textAlign = 'right';
      } else if (stop.alignment === 'center') {
        span.style.textAlign = 'center';
      } else if (stop.alignment === 'decimal') {
        span.style.textAlign = 'right';
      }
    });
  }

  private renderListItem(
    paragraph: ParagraphElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const listTag = this.isOrderedListFormat(paragraph.numberingFormat) ? 'ol' : 'ul';
    const list = document.createElement(listTag);
    list.className = 'docx-list';

    const indentLevel = paragraph.numberingLevel ?? 0;
    list.style.paddingLeft = `${Math.max(24, 24 + indentLevel * 16)}px`;

    if (listTag === 'ol' && paragraph.numberingStart && paragraph.numberingStart > 1) {
      list.setAttribute('start', String(paragraph.numberingStart));
    }

    // Tag the list wrapper so HtmlDocumentRenderer can group consecutive items
    // from the same numbering sequence into a single <ol>/<ul>.
    const listKey = `${paragraph.numberingId ?? ''}\x00${indentLevel}`;
    list.dataset.listKey = listKey;

    const item = document.createElement('li');
    item.className = 'docx-list-item';
    this.applyStyles(item, paragraph.style);

    paragraph.children.forEach((child, childIndex) => {
      const rendered = renderChild(child, childIndex);
      item.appendChild(rendered);
    });

    if (paragraph.children.length === 0) {
      item.innerHTML = '&nbsp;';
    }

    if (paragraph.numberingFont && ParagraphRenderer.isSymbolFont(paragraph.numberingFont)) {
      // Custom-font bullet (e.g. Wingdings arrow) — CSS list-style-type cannot
      // render private-use-area characters with the correct font, so we suppress
      // the native bullet and prepend an explicit styled span.
      list.style.listStyleType = 'none';
      const bulletSpan = document.createElement('span');
      bulletSpan.className = 'docx-bullet';
      bulletSpan.style.fontFamily = paragraph.numberingFont;
      bulletSpan.style.marginRight = '4px';
      bulletSpan.textContent = paragraph.numberingText ?? '';
      item.insertBefore(bulletSpan, item.firstChild);
    } else {
      const listStyleType = this.mapListStyleType(paragraph.numberingFormat, paragraph.numberingText);
      if (listStyleType) {
        list.style.listStyleType = listStyleType;
      }
    }

    list.appendChild(item);
    return list;
  }

  private applyDotLeaderLayout(el: HTMLElement): void {
    // Make all <a> children transparent flex containers so their inline
    // children become direct flex participants at the paragraph level.
    el.querySelectorAll('a').forEach((anchor) => {
      anchor.style.display = 'contents';
    });

    // Replace each tab span with a flex-grow dot-leader spacer.
    el.querySelectorAll('[data-docx-tab]').forEach((tabSpan) => {
      const leader = document.createElement('span');
      leader.className = 'docx-tab-leader-dot';
      leader.style.flex = '1';
      leader.style.borderBottom = '1px dotted currentColor';
      leader.style.margin = '0 2px 3px';
      leader.style.display = 'inline-block';
      leader.style.minWidth = '1em';
      tabSpan.replaceWith(leader);
    });

    el.style.display = 'flex';
    el.style.alignItems = 'baseline';
  }

  private applyStyles(el: HTMLElement, style: IStyleProperties): void {
    if (style.textAlign) el.style.textAlign = style.textAlign;
    if (style.marginTop) el.style.marginTop = style.marginTop;
    if (style.marginBottom) el.style.marginBottom = style.marginBottom;
    if (style.marginLeft) el.style.marginLeft = style.marginLeft;
    if (style.marginRight) el.style.marginRight = style.marginRight;
    if (style.paddingTop) el.style.paddingTop = style.paddingTop;
    if (style.paddingRight) el.style.paddingRight = style.paddingRight;
    if (style.paddingBottom) el.style.paddingBottom = style.paddingBottom;
    if (style.paddingLeft) el.style.paddingLeft = style.paddingLeft;
    if (style.borderTop) el.style.borderTop = style.borderTop;
    if (style.borderRight) el.style.borderRight = style.borderRight;
    if (style.borderBottom) el.style.borderBottom = style.borderBottom;
    if (style.borderLeft) el.style.borderLeft = style.borderLeft;
    if (style.lineHeight) el.style.lineHeight = style.lineHeight;
    if (style.textIndent) el.style.textIndent = style.textIndent;
    if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
    if (style.direction) el.style.direction = style.direction;
  }

  private isOrderedListFormat(format?: string): boolean {
    if (!format) {
      return false;
    }

    const orderedFormats = new Set(['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter']);
    return orderedFormats.has(format);
  }

  private mapListStyleType(format?: string, text?: string): string {
    if (format === 'decimal') return 'decimal';
    if (format === 'upperRoman') return 'upper-roman';
    if (format === 'lowerRoman') return 'lower-roman';
    if (format === 'upperLetter') return 'upper-alpha';
    if (format === 'lowerLetter') return 'lower-alpha';

    if (format === 'bullet') {
      if (text?.includes('o')) return 'circle';
      if (text?.includes('■') || text?.includes('▪')) return 'square';
      return 'disc';
    }

    return 'disc';
  }

  private static readonly SYMBOL_FONTS = new Set([
    'wingdings', 'wingdings 2', 'wingdings 3',
    'symbol', 'webdings', 'zapfdingbats',
  ]);

  private static isSymbolFont(font: string): boolean {
    return ParagraphRenderer.SYMBOL_FONTS.has(font.toLowerCase());
  }
}
