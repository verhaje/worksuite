import { IDocumentRenderer, IDocumentModel, IElementRenderer, IDocumentElement, IHeaderFooterSet, IDocumentSection, ElementType } from '../interfaces';
import { ParagraphRenderer } from './ParagraphRenderer';
import { RunRenderer } from './RunRenderer';
import { TableRenderer } from './TableRenderer';
import { ImageRenderer } from './ImageRenderer';
import { ShapeRenderer } from './ShapeRenderer';
import { ShapeGroupRenderer } from './ShapeGroupRenderer';
import { DiagramRenderer } from './DiagramRenderer';
import { WordChartRenderer } from './WordChartRenderer';
import { HyperlinkRenderer } from './HyperlinkRenderer';
import { InlineRenderer } from './InlineRenderer';
import { PageNumberRenderer } from './PageNumberRenderer';
import { TrackedChangeRenderer } from './TrackedChangeRenderer';
import { CommentRenderer } from './CommentRenderer';
import { FootnoteRenderer } from './FootnoteRenderer';
import { TextBoxRenderer } from './TextBoxRenderer';
import { MathRenderer } from './MathRenderer';

/**
 * Single Responsibility: renders the full document model to an HTML element.
 * Open/Closed: add new IElementRenderer instances without modifying this class.
 * Dependency Inversion: depends on IElementRenderer abstractions.
 */
export class HtmlDocumentRenderer implements IDocumentRenderer {
  private static readonly DEFAULT_LAYOUT = {
    pageWidthPx: 816,
    pageHeightPx: 1056,
    marginTopPx: 0,
    marginRightPx: 0,
    marginBottomPx: 0,
    marginLeftPx: 0,
    paddingTopPx: 96,
    paddingRightPx: 96,
    paddingBottomPx: 96,
    paddingLeftPx: 96,
    columnCount: 1,
    columnGapPx: 48,
    columnSeparator: false,
    headerDistancePx: 48,
    footerDistancePx: 48,
  };

  private readonly renderers: IElementRenderer[];
  private bodyElementPaths = new WeakMap<IDocumentElement, string>();
  private readonly mergedListChildren = new WeakMap<HTMLElement, { target: HTMLElement; children: ChildNode[] }>();

  constructor(renderers?: IElementRenderer[]) {
    this.renderers = renderers ?? [
      new ParagraphRenderer(),
      new RunRenderer(),
      new TableRenderer(),
      new ImageRenderer(),
      new TextBoxRenderer(),
      new ShapeRenderer(),
      new ShapeGroupRenderer(),
      new DiagramRenderer(),
      new WordChartRenderer(),
      new HyperlinkRenderer(),
      new InlineRenderer(),
      new PageNumberRenderer(),
      new TrackedChangeRenderer(),
      new CommentRenderer(),
      new FootnoteRenderer(),
      new MathRenderer(),
    ];
  }

  render(model: IDocumentModel): HTMLElement {
    this.buildBodyElementPaths(model.body);

    const pagesContainer = document.createElement('div');
    pagesContainer.className = 'docx-pages';

    const measurementHost = document.createElement('div');
    measurementHost.style.position = 'absolute';
    measurementHost.style.visibility = 'hidden';
    measurementHost.style.pointerEvents = 'none';
    measurementHost.style.left = '-10000px';
    measurementHost.style.top = '0';
    document.body.appendChild(measurementHost);

    let pageIndex = 0;
    let activeSection = this.getSectionForBodyIndex(model, 0);
    let sectionPageIndex = 0;
    let { page: currentPage, body: currentBody } = this.createPage(model, pageIndex, activeSection, sectionPageIndex);
    measurementHost.appendChild(currentPage);

    // Tracks an optional column wrapper active within the current page body.
    // Used for continuous section breaks that only change column layout.
    let activeColumnWrapper: HTMLDivElement | null = null;
    let activeColumnCount = this.resolveLayout(model, activeSection?.layout).columnCount;

    // Helper: returns the element to which new rendered children are appended.
    // When a column wrapper is active, children go inside it; otherwise directly in the body.
    const getTargetContainer = (): HTMLDivElement => activeColumnWrapper ?? currentBody;

    model.body.forEach((element, bodyIndex) => {
      const targetSection = this.getSectionForBodyIndex(model, bodyIndex);
      if (bodyIndex > 0 && targetSection !== activeSection) {
        const targetLayout = this.resolveLayout(model, targetSection?.layout);
        const isContinuous = targetSection?.layout?.sectionType === 'continuous';

        if (isContinuous) {
          // Close any existing column wrapper
          activeColumnWrapper = null;

          // For a continuous section break, stay on the same page but update the column layout.
          if (targetLayout.columnCount > 1) {
            const wrapper = document.createElement('div');
            wrapper.className = 'docx-column-section';
            wrapper.style.columnCount = String(targetLayout.columnCount);
            wrapper.style.columnGap = `${targetLayout.columnGapPx}px`;
            if (targetLayout.columnSeparator) {
              wrapper.style.columnRule = '1px solid #d1d5db';
            }
            currentBody.appendChild(wrapper);
            activeColumnWrapper = wrapper;
          }

          activeSection = targetSection;
          activeColumnCount = targetLayout.columnCount;
        } else {
          // Non-continuous: start a new page as before.
          activeColumnWrapper = null;
          pageIndex++;
          activeSection = targetSection;
          sectionPageIndex = 0;
          activeColumnCount = targetLayout.columnCount;
          const nextSectionPage = this.createPage(model, pageIndex, activeSection, sectionPageIndex);
          measurementHost.appendChild(nextSectionPage.page);
          currentPage = nextSectionPage.page;
          currentBody = nextSectionPage.body;
        }
      }

      const rendered = this.renderElement(element, [bodyIndex]);

      // Measure overflow BEFORE adding the new element.  If the current page is
      // already overflowing (e.g. a tall table that spans more than one page was
      // placed here), we must not evict the new element — that would cascade into
      // each subsequent paragraph getting its own page.
      const alreadyOverflowing = this.isPageBodyOverflowed(currentBody, activeColumnCount, activeColumnWrapper !== null);

      const targetContainer = getTargetContainer();
      this.appendToContainer(targetContainer, rendered);

      if (this.containsPageBreak(element)) {
        activeColumnWrapper = null;
        pageIndex++;
        sectionPageIndex++;
        const nextPageParts = this.createPage(model, pageIndex, activeSection, sectionPageIndex);
        measurementHost.appendChild(nextPageParts.page);
        currentPage = nextPageParts.page;
        currentBody = nextPageParts.body;
        return;
      }

      if (alreadyOverflowing) {
        // Only suppress pagination when a single tall element (e.g. a large
        // table) caused the overflow.  When the body already has multiple
        // children, the overflow comes from accumulated content and we should
        // paginate normally instead of piling everything onto one page.
        if (currentBody.children.length <= 2) {
          return;
        }
        // Fall through to normal overflow handling below.
      }

      const pageOverflowed = this.isPageBodyOverflowed(currentBody, activeColumnCount, activeColumnWrapper !== null);
      if (!pageOverflowed) {
        return;
      }

      const paginatedTable = this.tryPaginateOverflowingTable({
        model,
        section: activeSection,
        measurementHost,
        currentPage,
        currentBody,
        pageIndex,
        sectionPageIndex,
        rendered,
        targetContainer,
        elementType: element.type,
      });
      if (paginatedTable) {
        activeColumnWrapper = null;
        currentPage = paginatedTable.currentPage;
        currentBody = paginatedTable.currentBody;
        pageIndex = paginatedTable.pageIndex;
        sectionPageIndex = paginatedTable.sectionPageIndex;
        return;
      }

      this.detachFromContainer(targetContainer, rendered);
      activeColumnWrapper = null;
      pageIndex++;
      sectionPageIndex++;
      const nextPageParts = this.createPage(model, pageIndex, activeSection, sectionPageIndex);
      measurementHost.appendChild(nextPageParts.page);
      this.appendToContainer(nextPageParts.body, rendered);
      currentPage = nextPageParts.page;
      currentBody = nextPageParts.body;
    });

    // Inject page numbers into all pages
    const pages = measurementHost.querySelectorAll('.docx-document');

    // Hoist page-relative elements (shapes, groups, text boxes with data-page-anchor)
    // from body/header/footer to be direct children of the page container.
    // This prevents clipping by overflow:hidden on intermediate containers (e.g. docx-page-body)
    // while keeping correct absolute positioning relative to the page.
    pages.forEach((page) => {
      const anchors = Array.from(page.querySelectorAll<HTMLElement>('[data-page-anchor]'));
      for (const el of anchors) {
        if (el.closest('.docx-page-footer')) {
          el.classList.add('docx-origin-footer');
          // Keep footer-anchored shapes behind page body content.
          el.style.zIndex = '-1';
        }
        if (el.parentElement !== page) {
          page.appendChild(el);
        }
      }
    });

    const totalPages = pages.length;
    pages.forEach((page, idx) => {
      page.querySelectorAll('[data-page-number]').forEach((span) => {
        span.textContent = String(idx + 1);
      });
      page.querySelectorAll('[data-total-pages]').forEach((span) => {
        span.textContent = String(totalPages);
      });
    });

    // Hoist footnote / endnote content from inline positions to page-bottom zones
    pages.forEach((page) => {
      const footnoteNodes = Array.from(page.querySelectorAll('.docx-footnote-content'));
      if (footnoteNodes.length === 0) return;

      const zone = document.createElement('div');
      zone.className = 'docx-footnotes-zone';

      const separator = document.createElement('hr');
      separator.className = 'docx-footnotes-separator';
      zone.appendChild(separator);

      for (const node of footnoteNodes) {
        const entry = document.createElement('div');
        entry.className = 'docx-footnotes-entry';
        entry.dataset.noteId = (node as HTMLElement).dataset.noteId;
        entry.dataset.noteType = (node as HTMLElement).dataset.noteType;
        // Move all children from the hidden node into the entry
        while (node.firstChild) {
          entry.appendChild(node.firstChild);
        }
        zone.appendChild(entry);
        node.remove();
      }

      const pageBody = page.querySelector('.docx-page-body');
      if (pageBody) pageBody.appendChild(zone);
    });

    while (measurementHost.firstChild) {
      pagesContainer.appendChild(measurementHost.firstChild);
    }

    document.body.removeChild(measurementHost);
    return pagesContainer;
  }

  private createPage(
    model: IDocumentModel,
    pageIndex: number,
    section: IDocumentSection | undefined,
    sectionPageIndex: number,
  ): { page: HTMLDivElement; body: HTMLDivElement } {
    const layout = this.resolveLayout(model, section?.layout);
    const page = document.createElement('div');
    page.className = 'docx-document';
    page.style.width = `${layout.pageWidthPx}px`;
    page.style.height = `${layout.pageHeightPx}px`;
    page.style.marginTop = `${layout.pageMarginTopPx}px`;
    page.style.marginRight = `${layout.pageMarginRightPx}px`;
    page.style.marginBottom = `${layout.pageMarginBottomPx}px`;
    page.style.marginLeft = `${layout.pageMarginLeftPx}px`;

    const headerSet = section?.headers ?? model.headers;
    const footerSet = section?.footers ?? model.footers;
    const hasFirstPageHeaderFooter = section?.hasFirstPageHeaderFooter ?? model.hasFirstPageHeaderFooter;

    const headerElements = this.selectHeaderFooter(
      headerSet, sectionPageIndex, hasFirstPageHeaderFooter, model.hasEvenOddHeaderFooter,
    );
    const footerElements = this.selectHeaderFooter(
      footerSet, sectionPageIndex, hasFirstPageHeaderFooter, model.hasEvenOddHeaderFooter,
    );

    const header = document.createElement('div');
    header.className = 'docx-page-header';
    header.style.flexBasis = `${layout.pagePaddingTopPx}px`;
    header.style.paddingTop = `${layout.headerDistancePx}px`;
    header.style.paddingRight = `${layout.pagePaddingRightPx}px`;
    header.style.paddingLeft = `${layout.pagePaddingLeftPx}px`;
    this.appendRenderedElements(header, headerElements);

    const body = document.createElement('div');
    body.className = 'docx-page-body';
    body.style.height = `${layout.bodyHeightPx}px`;
    body.style.paddingRight = `${layout.pagePaddingRightPx}px`;
    body.style.paddingLeft = `${layout.pagePaddingLeftPx}px`;
    if (layout.columnCount > 1) {
      body.style.columnCount = String(layout.columnCount);
      body.style.columnGap = `${layout.columnGapPx}px`;
      if (layout.columnSeparator) {
        body.style.columnRule = '1px solid #d1d5db';
      }
    }

    const footer = document.createElement('div');
    footer.className = 'docx-page-footer';
    footer.style.flexBasis = `${layout.pagePaddingBottomPx}px`;
    footer.style.paddingBottom = `${layout.footerDistancePx}px`;
    footer.style.paddingRight = `${layout.pagePaddingRightPx}px`;
    footer.style.paddingLeft = `${layout.pagePaddingLeftPx}px`;
    this.appendRenderedElements(footer, footerElements);

    page.appendChild(header);
    page.appendChild(body);
    page.appendChild(footer);

    return { page, body };
  }

  private selectHeaderFooter(
    set: IHeaderFooterSet,
    pageIndex: number,
    hasFirstPage: boolean,
    hasEvenOdd: boolean,
  ): IDocumentElement[] {
    // First page (index 0) uses the 'first' variant when titlePg is set
    if (pageIndex === 0 && hasFirstPage) {
      return set.first ?? [];
    }

    // Even/odd: page numbers are 1-based, so pageIndex 1 = page 2 (even)
    if (hasEvenOdd) {
      const pageNumber = pageIndex + 1;
      if (pageNumber % 2 === 0) {
        return set.even ?? set.default;
      }
    }

    return set.default;
  }

  private resolveLayout(model: IDocumentModel, sectionLayout?: IDocumentModel['layout']): {
    pageWidthPx: number;
    pageHeightPx: number;
    pageMarginTopPx: number;
    pageMarginRightPx: number;
    pageMarginBottomPx: number;
    pageMarginLeftPx: number;
    pagePaddingTopPx: number;
    pagePaddingRightPx: number;
    pagePaddingBottomPx: number;
    pagePaddingLeftPx: number;
    columnCount: number;
    columnGapPx: number;
    columnSeparator: boolean;
    headerDistancePx: number;
    footerDistancePx: number;
    bodyHeightPx: number;
  } {
    const layout = sectionLayout ?? model.layout ?? HtmlDocumentRenderer.DEFAULT_LAYOUT;

    const usesExplicitPagePadding = this.hasExplicitPagePadding(layout);
    const pagePaddingTopPx = usesExplicitPagePadding
      ? this.normalizeNonNegative(layout.paddingTopPx ?? HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingTopPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingTopPx)
      : this.normalizeNonNegative(layout.marginTopPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingTopPx);
    const pagePaddingRightPx = usesExplicitPagePadding
      ? this.normalizeNonNegative(layout.paddingRightPx ?? HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingRightPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingRightPx)
      : this.normalizeNonNegative(layout.marginRightPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingRightPx);
    const pagePaddingBottomPx = usesExplicitPagePadding
      ? this.normalizeNonNegative(layout.paddingBottomPx ?? HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingBottomPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingBottomPx)
      : this.normalizeNonNegative(layout.marginBottomPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingBottomPx);
    const pagePaddingLeftPx = usesExplicitPagePadding
      ? this.normalizeNonNegative(layout.paddingLeftPx ?? HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingLeftPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingLeftPx)
      : this.normalizeNonNegative(layout.marginLeftPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.paddingLeftPx);
    const pageHeightPx = this.normalizePositive(layout.pageHeightPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.pageHeightPx);
    const bodyHeightPx = Math.max(0, pageHeightPx - pagePaddingTopPx - pagePaddingBottomPx);
    const columnCount = this.normalizePositive(layout.columnCount ?? 1, HtmlDocumentRenderer.DEFAULT_LAYOUT.columnCount);
    const columnGapPx = this.normalizeNonNegative(
      layout.columnGapPx ?? HtmlDocumentRenderer.DEFAULT_LAYOUT.columnGapPx,
      HtmlDocumentRenderer.DEFAULT_LAYOUT.columnGapPx,
    );

    return {
      pageWidthPx: this.normalizePositive(layout.pageWidthPx, HtmlDocumentRenderer.DEFAULT_LAYOUT.pageWidthPx),
      pageHeightPx,
      pageMarginTopPx: usesExplicitPagePadding ? this.normalizeNonNegative(layout.marginTopPx, 0) : 0,
      pageMarginRightPx: usesExplicitPagePadding ? this.normalizeNonNegative(layout.marginRightPx, 0) : 0,
      pageMarginBottomPx: usesExplicitPagePadding ? this.normalizeNonNegative(layout.marginBottomPx, 0) : 0,
      pageMarginLeftPx: usesExplicitPagePadding ? this.normalizeNonNegative(layout.marginLeftPx, 0) : 0,
      pagePaddingTopPx,
      pagePaddingRightPx,
      pagePaddingBottomPx,
      pagePaddingLeftPx,
      columnCount,
      columnGapPx,
      columnSeparator: Boolean(layout.columnSeparator),
      headerDistancePx: this.normalizeNonNegative(layout.headerDistancePx, HtmlDocumentRenderer.DEFAULT_LAYOUT.headerDistancePx),
      footerDistancePx: this.normalizeNonNegative(layout.footerDistancePx, HtmlDocumentRenderer.DEFAULT_LAYOUT.footerDistancePx),
      bodyHeightPx,
    };
  }

  private getSectionForBodyIndex(model: IDocumentModel, bodyIndex: number): IDocumentSection | undefined {
    if (!model.sections || model.sections.length === 0) {
      return undefined;
    }

    return model.sections.find((section) => bodyIndex >= section.startBodyIndex && bodyIndex <= section.endBodyIndex)
      ?? model.sections[model.sections.length - 1];
  }

  private containsPageBreak(element: IDocumentElement): boolean {
    if (element.type === ElementType.PageBreak) {
      return true;
    }

    if (element.children.length === 0) {
      return false;
    }

    return element.children.some((child) => this.containsPageBreak(child));
  }

  private tryPaginateOverflowingTable(args: {
    model: IDocumentModel;
    section: IDocumentSection | undefined;
    measurementHost: HTMLElement;
    currentPage: HTMLDivElement;
    currentBody: HTMLDivElement;
    pageIndex: number;
    sectionPageIndex: number;
    rendered: HTMLElement | Text;
    targetContainer: HTMLDivElement;
    elementType: ElementType;
  }): {
    currentPage: HTMLDivElement;
    currentBody: HTMLDivElement;
    pageIndex: number;
    sectionPageIndex: number;
  } | null {
    if (args.elementType !== ElementType.Table) {
      return null;
    }

    if (!(args.rendered instanceof HTMLElement)) {
      return null;
    }

    if (args.targetContainer !== args.currentBody) {
      return null;
    }

    let currentPage = args.currentPage;
    let currentBody = args.currentBody;
    let pageIndex = args.pageIndex;
    let sectionPageIndex = args.sectionPageIndex;
    let currentWrapper: HTMLElement = args.rendered;

    while (currentBody.scrollHeight > currentBody.clientHeight) {
      const overflowWrapper = this.splitTableWrapperByVisibleRows(currentBody, currentWrapper);
      if (!overflowWrapper) {
        return null;
      }

      pageIndex++;
      sectionPageIndex++;
      const nextPage = this.createPage(args.model, pageIndex, args.section, sectionPageIndex);
      args.measurementHost.appendChild(nextPage.page);
      nextPage.body.appendChild(overflowWrapper);

      currentPage = nextPage.page;
      currentBody = nextPage.body;
      currentWrapper = overflowWrapper;
    }

    return {
      currentPage,
      currentBody,
      pageIndex,
      sectionPageIndex,
    };
  }

  private splitTableWrapperByVisibleRows(pageBody: HTMLDivElement, tableWrapper: HTMLElement): HTMLElement | null {
    const table = tableWrapper.querySelector('table');
    const tableBody = table?.querySelector('tbody');
    if (!table || !tableBody) {
      return null;
    }

    const rows = Array.from(tableBody.querySelectorAll(':scope > tr'));
    if (rows.length < 2) {
      return null;
    }

    const overflowRows: HTMLTableRowElement[] = [];

    while (pageBody.scrollHeight > pageBody.clientHeight) {
      const currentRows = Array.from(tableBody.querySelectorAll(':scope > tr'));
      if (currentRows.length < 2) {
        break;
      }

      const rowToMove = currentRows[currentRows.length - 1] as HTMLTableRowElement;
      tableBody.removeChild(rowToMove);
      overflowRows.unshift(rowToMove);
    }

    if (overflowRows.length === 0) {
      return null;
    }

    if (pageBody.scrollHeight > pageBody.clientHeight) {
      for (const row of overflowRows) {
        tableBody.appendChild(row);
      }
      return null;
    }

    const overflowWrapper = tableWrapper.cloneNode(true) as HTMLElement;
    const overflowBody = overflowWrapper.querySelector('table tbody');
    if (!overflowBody) {
      return null;
    }

    while (overflowBody.firstChild) {
      overflowBody.removeChild(overflowBody.firstChild);
    }

    for (const row of overflowRows) {
      overflowBody.appendChild(row);
    }

    return overflowWrapper;
  }

  /**
   * Detects whether the page body has overflowed its visible area.
   *
   * For single-column bodies and continuous-section column wrappers (which have
   * height: auto), the standard scrollHeight > clientHeight check works fine.
   *
   * For page-level multi-column bodies (column-count applied to a fixed-height
   * element), CSS columns overflow horizontally into virtual extra columns rather
   * than vertically, so scrollHeight never exceeds clientHeight.  We detect this
   * case via getBoundingClientRect: an element in the virtual overflow column
   * (beyond columnCount) will have its left edge past the body's content-right
   * boundary (right edge minus paddingRight).
   *
   * In environments without a CSS layout engine (JSDOM, tests) getBoundingClientRect
   * returns all-zeros, so we fall back to the standard scrollHeight check.
   */
  private isPageBodyOverflowed(body: HTMLDivElement, columnCount: number, hasColumnWrapper: boolean): boolean {
    // Standard check works when: single column, or a column wrapper with auto-height is in use.
    if (hasColumnWrapper || columnCount <= 1) {
      return body.scrollHeight > body.clientHeight;
    }

    const bodyRect = body.getBoundingClientRect();
    if (bodyRect.width === 0) {
      // No layout engine available (e.g. JSDOM in tests) — fall back to standard check.
      return body.scrollHeight > body.clientHeight;
    }

    // For page-level multi-column with a real layout engine: detect overflow into
    // the virtual column beyond columnCount by checking the last element's position.
    const lastChild = body.lastElementChild as HTMLElement | null;
    if (!lastChild) return false;

    const paddingRight = parseFloat(body.style.paddingRight) || 0;
    const contentRight = bodyRect.right - paddingRight;
    const childRect = lastChild.getBoundingClientRect();
    // The child is in the overflow column if its left edge is at or past the
    // rightmost content boundary.
    return childRect.left >= contentRight - 1;
  }

  private hasExplicitPagePadding(layout: IDocumentModel['layout']): boolean {
    return Boolean(
      layout
      && (
        typeof layout.paddingTopPx === 'number'
        || typeof layout.paddingRightPx === 'number'
        || typeof layout.paddingBottomPx === 'number'
        || typeof layout.paddingLeftPx === 'number'
      ),
    );
  }

  private normalizePositive(value: number, fallback: number): number {
    return Number.isFinite(value) && value > 0 ? value : fallback;
  }

  private normalizeNonNegative(value: number, fallback: number): number {
    return Number.isFinite(value) && value >= 0 ? value : fallback;
  }

  private appendRenderedElements(target: HTMLElement, elements: IDocumentElement[]): void {
    for (const element of elements) {
      this.appendToContainer(target, this.renderElement(element));
    }
  }

  /**
   * Appends a rendered element to a container.
   *
   * When the element is a list wrapper (tagged with data-list-key by ParagraphRenderer),
   * and the container's last child is a list with the same key and tag, the new list's
   * <li> items are merged into the existing list instead of creating a new wrapper.
   * This ensures consecutive list paragraphs share a single <ol>/<ul> so CSS counters
   * work correctly across items.
   */
  private appendToContainer(container: HTMLElement, rendered: HTMLElement | Text): void {
    if (rendered instanceof HTMLElement) {
      const listKey = rendered.dataset.listKey;
      if (listKey !== undefined) {
        const lastChild = container.lastElementChild as HTMLElement | null;
        if (
          lastChild &&
          lastChild.tagName === rendered.tagName &&
          lastChild.dataset.listKey === listKey
        ) {
          const movedChildren: ChildNode[] = [];
          // Move all <li> children from the new wrapper into the existing list
          while (rendered.firstChild) {
            const child = rendered.firstChild;
            movedChildren.push(child);
            lastChild.appendChild(child);
          }
          this.mergedListChildren.set(rendered, { target: lastChild, children: movedChildren });
          return;
        }
      }
      this.mergedListChildren.delete(rendered);
    }
    container.appendChild(rendered);
  }

  private detachFromContainer(container: HTMLElement, rendered: HTMLElement | Text): void {
    if (rendered instanceof HTMLElement) {
      const mergedChildren = this.mergedListChildren.get(rendered);
      if (mergedChildren) {
        for (let index = mergedChildren.children.length - 1; index >= 0; index--) {
          const child = mergedChildren.children[index];
          if (child.parentNode === mergedChildren.target) {
            mergedChildren.target.removeChild(child);
            rendered.insertBefore(child, rendered.firstChild);
          }
        }
        this.mergedListChildren.delete(rendered);
      }
    }

    if (rendered.parentNode === container) {
      container.removeChild(rendered);
    }
  }

  private renderElement = (element: IDocumentElement, path?: number[]): HTMLElement | Text => {
    for (const renderer of this.renderers) {
      if (renderer.canRender(element)) {
        const rendered = renderer.render(
          element,
          (child, childIndex) => this.renderElement(child, path ? [...path, childIndex] : undefined),
        );
        this.decorateEditableMetadata(rendered, element, path);
        return rendered;
      }
    }

    // Fallback: render as a div with children
    const div = document.createElement('div');
    element.children.forEach((child, childIndex) => {
      div.appendChild(this.renderElement(child, path ? [...path, childIndex] : undefined));
    });
    this.decorateEditableMetadata(div, element, path);
    return div;
  };

  private decorateEditableMetadata(rendered: HTMLElement | Text, element: IDocumentElement, path?: number[]): void {
    if (!(rendered instanceof HTMLElement)) {
      return;
    }

    const resolvedPath = path ? path.join('.') : this.bodyElementPaths.get(element);
    if (!resolvedPath) {
      return;
    }

    rendered.dataset.docPath = resolvedPath;
    rendered.dataset.docType = element.type;
  }

  private buildBodyElementPaths(bodyElements: IDocumentElement[]): void {
    this.bodyElementPaths = new WeakMap<IDocumentElement, string>();
    bodyElements.forEach((element, bodyIndex) => {
      this.assignPathRecursive(element, [bodyIndex]);
    });
  }

  private assignPathRecursive(element: IDocumentElement, path: number[]): void {
    this.bodyElementPaths.set(element, path.join('.'));
    element.children.forEach((child, childIndex) => {
      this.assignPathRecursive(child, [...path, childIndex]);
    });
  }
}
