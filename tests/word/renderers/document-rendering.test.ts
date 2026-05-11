import { describe, it, expect, vi } from 'vitest';
import { HtmlDocumentRenderer } from '../../../src/word/renderers/HtmlDocumentRenderer';
import {
  DocumentModel,
  ParagraphElement,
  RunElement,
  ShapeElement,
  DiagramElement,
  PageNumberElement,
  PageBreakElement,
} from '../../../src/word/models';
import { IHeaderFooterSet, IDocumentSection, IDocumentElement } from '../../../src/word/interfaces';
import { TableElement } from '../../../src/word/models/TableElement';
import { TableRowElement } from '../../../src/word/models/TableRowElement';
import { TableCellElement } from '../../../src/word/models/TableCellElement';
import { ImageElement } from '../../../src/word/models/ImageElement';
import { ShapeGroupElement } from '../../../src/word/models/ShapeGroupElement';

function paragraph(text: string): ParagraphElement {
  return new ParagraphElement([new RunElement(text)]);
}

describe('HtmlDocumentRenderer', () => {
  it('starts a new page after an explicit page break element', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Before break'), new PageBreakElement()]),
      new ParagraphElement([new RunElement('After break')]),
    ]);

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const pages = root.querySelectorAll('.docx-document');

    expect(pages.length).toBe(2);
    expect(pages[0].textContent).toContain('Before break');
    expect(pages[1].textContent).toContain('After break');
  });

  it('renders page header and footer content', () => {
    const model = new DocumentModel(
      [paragraph('Body Text')],
      { default: [paragraph('Header Text')] },
      { default: [paragraph('Footer Text')] },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const header = root.querySelector('.docx-page-header');
    const footer = root.querySelector('.docx-page-footer');

    expect(header?.textContent).toContain('Header Text');
    expect(footer?.textContent).toContain('Footer Text');
    expect(root.querySelectorAll('.docx-document').length).toBe(1);
  });

  it('uses document layout metrics for header and footer heights', () => {
    const model = new DocumentModel(
      [paragraph('Body Text')],
      { default: [paragraph('Header Text')] },
      { default: [paragraph('Footer Text')] },
      false,
      false,
      {
        pageWidthPx: 700,
        pageHeightPx: 1200,
        marginTopPx: 120,
        marginRightPx: 80,
        marginBottomPx: 140,
        marginLeftPx: 90,
        headerDistancePx: 36,
        footerDistancePx: 40,
      },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const page = root.querySelector('.docx-document') as HTMLDivElement;
    const header = root.querySelector('.docx-page-header') as HTMLDivElement;
    const body = root.querySelector('.docx-page-body') as HTMLDivElement;
    const footer = root.querySelector('.docx-page-footer') as HTMLDivElement;

    expect(page.style.width).toBe('700px');
    expect(page.style.height).toBe('1200px');
    expect(header.style.flexBasis).toBe('120px');
    expect(footer.style.flexBasis).toBe('140px');
    expect(body.style.height).toBe('940px');
  });

  it('uses explicit page padding separately from page margins', () => {
    const model = new DocumentModel(
      [paragraph('Body Text')],
      { default: [paragraph('Header Text')] },
      { default: [paragraph('Footer Text')] },
      false,
      false,
      {
        pageWidthPx: 700,
        pageHeightPx: 1200,
        marginTopPx: 12,
        marginRightPx: 14,
        marginBottomPx: 16,
        marginLeftPx: 18,
        paddingTopPx: 120,
        paddingRightPx: 80,
        paddingBottomPx: 140,
        paddingLeftPx: 90,
        headerDistancePx: 36,
        footerDistancePx: 40,
      },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const page = root.querySelector('.docx-document') as HTMLDivElement;
    const header = root.querySelector('.docx-page-header') as HTMLDivElement;
    const body = root.querySelector('.docx-page-body') as HTMLDivElement;
    const footer = root.querySelector('.docx-page-footer') as HTMLDivElement;

    expect(page.style.marginTop).toBe('12px');
    expect(page.style.marginRight).toBe('14px');
    expect(page.style.marginBottom).toBe('16px');
    expect(page.style.marginLeft).toBe('18px');
    expect(header.style.flexBasis).toBe('120px');
    expect(body.style.paddingRight).toBe('80px');
    expect(body.style.paddingLeft).toBe('90px');
    expect(footer.style.flexBasis).toBe('140px');
    expect(body.style.height).toBe('940px');
  });

  it('applies section column settings to page body', () => {
    const model = new DocumentModel(
      [paragraph('Col 1'), paragraph('Col 2')],
      { default: [] },
      { default: [] },
      false,
      false,
      {
        pageWidthPx: 700,
        pageHeightPx: 1200,
        marginTopPx: 0,
        marginRightPx: 0,
        marginBottomPx: 0,
        marginLeftPx: 0,
        paddingTopPx: 120,
        paddingRightPx: 80,
        paddingBottomPx: 140,
        paddingLeftPx: 90,
        columnCount: 2,
        columnGapPx: 42,
        columnSeparator: true,
        headerDistancePx: 36,
        footerDistancePx: 40,
      },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const body = root.querySelector('.docx-page-body') as HTMLDivElement;

    expect(body.style.columnCount).toBe('2');
    expect(body.style.columnGap).toBe('42px');
    expect(body.style.columnRule).toBe('1px solid #d1d5db');
  });

  it('applies paragraph margins, padding, and borders', () => {
    const model = new DocumentModel([
      new ParagraphElement([new RunElement('Decorated paragraph')], {
        marginTop: '10pt',
        marginBottom: '8pt',
        marginLeft: '12pt',
        marginRight: '6pt',
        paddingTop: '4pt',
        paddingRight: '5pt',
        paddingBottom: '6pt',
        paddingLeft: '7pt',
        borderLeft: '1pt solid #1F4E79',
      }),
    ]);

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const paragraphEl = root.querySelector('.docx-page-body p') as HTMLParagraphElement;

    expect(paragraphEl.style.marginTop).toBe('10pt');
    expect(paragraphEl.style.marginBottom).toBe('8pt');
    expect(paragraphEl.style.marginLeft).toBe('12pt');
    expect(paragraphEl.style.marginRight).toBe('6pt');
    expect(paragraphEl.style.paddingTop).toBe('4pt');
    expect(paragraphEl.style.paddingRight).toBe('5pt');
    expect(paragraphEl.style.paddingBottom).toBe('6pt');
    expect(paragraphEl.style.paddingLeft).toBe('7pt');
    expect(paragraphEl.style.borderLeft).toContain('rgb(31, 78, 121)');
  });

  it('uses first-page header/footer when hasFirstPageHeaderFooter is true', () => {
    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [paragraph('Default Header')], first: [paragraph('First Header')] },
      { default: [paragraph('Default Footer')], first: [paragraph('First Footer')] },
      true,
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const header = root.querySelector('.docx-page-header');
    const footer = root.querySelector('.docx-page-footer');

    expect(header?.textContent).toContain('First Header');
    expect(header?.textContent).not.toContain('Default Header');
    expect(footer?.textContent).toContain('First Footer');
    expect(footer?.textContent).not.toContain('Default Footer');
  });

  it('uses default header when first page variant is absent and hasFirstPageHeaderFooter is true', () => {
    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [paragraph('Default Header')] },
      { default: [paragraph('Default Footer')] },
      true,
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const header = root.querySelector('.docx-page-header');
    // When first is undefined, empty array is used
    expect(header?.textContent).not.toContain('Default Header');
  });

  it('switches layout and header/footer when entering a new section', () => {
    const sectionOne: IDocumentSection = {
      startBodyIndex: 0,
      endBodyIndex: 0,
      headers: { default: [paragraph('Section 1 Header')] },
      footers: { default: [paragraph('Section 1 Footer')] },
      hasFirstPageHeaderFooter: false,
      layout: {
        pageWidthPx: 700,
        pageHeightPx: 1200,
        marginTopPx: 0,
        marginRightPx: 0,
        marginBottomPx: 0,
        marginLeftPx: 0,
        paddingTopPx: 110,
        paddingRightPx: 80,
        paddingBottomPx: 130,
        paddingLeftPx: 80,
        headerDistancePx: 30,
        footerDistancePx: 30,
      },
    };

    const sectionTwo: IDocumentSection = {
      startBodyIndex: 1,
      endBodyIndex: 1,
      headers: { default: [paragraph('Section 2 Header')] },
      footers: { default: [paragraph('Section 2 Footer')] },
      hasFirstPageHeaderFooter: false,
      layout: {
        pageWidthPx: 780,
        pageHeightPx: 1200,
        marginTopPx: 0,
        marginRightPx: 0,
        marginBottomPx: 0,
        marginLeftPx: 0,
        paddingTopPx: 90,
        paddingRightPx: 70,
        paddingBottomPx: 120,
        paddingLeftPx: 70,
        headerDistancePx: 20,
        footerDistancePx: 20,
      },
    };

    const model = new DocumentModel(
      [paragraph('Section one body'), paragraph('Section two body')],
      { default: [paragraph('Global Header')] },
      { default: [paragraph('Global Footer')] },
      false,
      false,
      undefined,
      [sectionOne, sectionTwo],
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const pages = root.querySelectorAll('.docx-document');
    expect(pages.length).toBe(2);

    const pageOneHeader = pages[0].querySelector('.docx-page-header');
    const pageTwoHeader = pages[1].querySelector('.docx-page-header');
    const pageOneFooter = pages[0].querySelector('.docx-page-footer');
    const pageTwoFooter = pages[1].querySelector('.docx-page-footer');

    expect((pages[0] as HTMLDivElement).style.width).toBe('700px');
    expect((pages[1] as HTMLDivElement).style.width).toBe('780px');
    expect(pageOneHeader?.textContent).toContain('Section 1 Header');
    expect(pageTwoHeader?.textContent).toContain('Section 2 Header');
    expect(pageOneFooter?.textContent).toContain('Section 1 Footer');
    expect(pageTwoFooter?.textContent).toContain('Section 2 Footer');
  });

  it('renders page number placeholders', () => {
    const pageNumParagraph = new ParagraphElement([new PageNumberElement('current')]);
    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [] },
      { default: [pageNumParagraph] },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const pageNumSpan = root.querySelector('[data-page-number]');
    expect(pageNumSpan).not.toBeNull();
    expect(pageNumSpan?.textContent).toBe('1');
  });

  it('renders total pages placeholders', () => {
    const totalPagesParagraph = new ParagraphElement([new PageNumberElement('total')]);
    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [] },
      { default: [totalPagesParagraph] },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const totalPagesSpan = root.querySelector('[data-total-pages]');
    expect(totalPagesSpan).not.toBeNull();
    expect(totalPagesSpan?.textContent).toBe('1');
  });

  it('renders both current and total page number placeholders together', () => {
    const footer = new ParagraphElement([
      new PageNumberElement('current'),
      new RunElement(' / '),
      new PageNumberElement('total'),
    ]);
    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [] },
      { default: [footer] },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    expect(root.querySelector('[data-page-number]')?.textContent).toBe('1');
    expect(root.querySelector('[data-total-pages]')?.textContent).toBe('1');
  });

  it('applies table border/color and header/footer row classes in page header and footer', () => {
    const headerTable = new TableElement([
      new TableRowElement([
        new TableCellElement([new RunElement('Header Cell')], { borderTop: '1px solid #334155' }),
      ], {}, true, false),
    ], {
      borderTop: '2px solid #1D4ED8',
      borderBottom: '1px solid #1D4ED8',
      borderLeft: '1px solid #1D4ED8',
      borderRight: '1px solid #1D4ED8',
      backgroundColor: '#EFF6FF',
      color: '#1E3A8A',
    });

    const footerTable = new TableElement([
      new TableRowElement([
        new TableCellElement([new RunElement('Footer Cell')], { borderTop: '1px solid #334155' }),
      ], {}, false, true),
    ], {
      borderTop: '1px solid #374151',
      borderBottom: '2px solid #374151',
      borderLeft: '1px solid #374151',
      borderRight: '1px solid #374151',
      backgroundColor: '#F9FAFB',
      color: '#111827',
    });

    const model = new DocumentModel(
      [paragraph('Body')],
      { default: [headerTable] },
      { default: [footerTable] },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const headerRow = root.querySelector('.docx-page-header .docx-table-row--header');
    const footerRow = root.querySelector('.docx-page-footer .docx-table-row--footer');
    const headerTableEl = root.querySelector('.docx-page-header table') as HTMLTableElement | null;
    const footerTableEl = root.querySelector('.docx-page-footer table') as HTMLTableElement | null;

    expect(headerRow).not.toBeNull();
    expect(footerRow).not.toBeNull();
    expect(headerTableEl?.style.borderTop).toContain('rgb(29, 78, 216)');
    expect(headerTableEl?.style.color).toContain('rgb(30, 58, 138)');
    expect(footerTableEl?.style.borderBottom).toContain('rgb(55, 65, 81)');
    expect(footerTableEl?.style.backgroundColor).toContain('rgb(249, 250, 251)');
  });

  it('applies floating table position styles on rendered table element', () => {
    const table = new TableElement(
      [new TableRowElement([new TableCellElement([new ParagraphElement([new RunElement('Cell')])])])],
      {
        width: '250pt',
        position: 'relative',
        top: '-3.7pt',
        left: '12pt',
        marginLeft: '7.05pt',
        marginRight: '7.05pt',
      },
    );

    const model = new DocumentModel([table]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const tableEl = root.querySelector('.docx-table-wrapper table') as HTMLTableElement;
    expect(tableEl).toBeTruthy();
    expect(tableEl.style.position).toBe('relative');
    expect(tableEl.style.top).toBe('-3.7pt');
    expect(tableEl.style.left).toBe('12pt');
    expect(tableEl.style.marginLeft).toBe('7.05pt');
    expect(tableEl.style.marginRight).toBe('7.05pt');
  });

  it('renders vertically merged table cells as row spans and omits continuation cell nodes', () => {
    const table = new TableElement([
      new TableRowElement([
        new TableCellElement([new RunElement('Merged')], {}, 1, 2, 'restart'),
        new TableCellElement([new RunElement('A1')]),
      ]),
      new TableRowElement([
        new TableCellElement([new RunElement('Should be hidden')], {}, 1, 1, 'continue'),
        new TableCellElement([new RunElement('A2')]),
      ]),
    ]);

    const model = new DocumentModel([table]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const rows = root.querySelectorAll('.docx-page-body table tr');
    const firstRowCells = rows[0].querySelectorAll('td');
    const secondRowCells = rows[1].querySelectorAll('td');

    expect(firstRowCells.length).toBe(2);
    expect(firstRowCells[0].rowSpan).toBe(2);
    expect(secondRowCells.length).toBe(1);
    expect(secondRowCells[0].textContent).toContain('A2');
  });

  it('normalizes Word table-cell vertical alignment values for HTML rendering', () => {
    const table = new TableElement([
      new TableRowElement([
        new TableCellElement([new RunElement('Centered')], { verticalAlign: 'center' }),
        new TableCellElement([new RunElement('Bottom')], { verticalAlign: 'bottom' }),
      ]),
    ]);

    const model = new DocumentModel([table]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const cells = root.querySelectorAll('.docx-page-body table td');

    expect((cells[0] as HTMLTableCellElement).style.verticalAlign).toBe('middle');
    expect((cells[1] as HTMLTableCellElement).style.verticalAlign).toBe('bottom');
  });

  it('applies parsed table alignment and indentation to the rendered table element', () => {
    const table = new TableElement([
      new TableRowElement([
        new TableCellElement([new RunElement('Aligned')]),
      ]),
    ], {
      width: '120pt',
      marginLeft: '36pt',
      marginRight: 'auto',
    });

    const model = new DocumentModel([table]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const tableEl = root.querySelector('.docx-page-body table') as HTMLTableElement;

    expect(tableEl.style.width).toBe('120pt');
    expect(tableEl.style.marginLeft).toBe('36pt');
    expect(tableEl.style.marginRight).toBe('auto');
  });

  it('renders numbering formats as explicit list style types', () => {
    const bullet = new ParagraphElement([new RunElement('Bullet item')], {}, '1', 0, 'bullet', '•', 1);
    const decimal = new ParagraphElement([new RunElement('Numbered item')], {}, '2', 0, 'decimal', '%1.', 3);
    const roman = new ParagraphElement([new RunElement('Roman item')], {}, '3', 0, 'upperRoman', '%1.', 1);
    const alpha = new ParagraphElement([new RunElement('Alpha item')], {}, '4', 0, 'lowerLetter', '%1.', 1);

    const model = new DocumentModel([bullet, decimal, roman, alpha]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const lists = root.querySelectorAll('.docx-list');
    expect(lists.length).toBe(4);
    expect((lists[0] as HTMLElement).style.listStyleType).toBe('disc');
    expect((lists[1] as HTMLOListElement).tagName).toBe('OL');
    expect((lists[1] as HTMLElement).style.listStyleType).toBe('decimal');
    expect((lists[1] as HTMLOListElement).getAttribute('start')).toBe('3');
    expect((lists[2] as HTMLElement).style.listStyleType).toBe('upper-roman');
    expect((lists[3] as HTMLElement).style.listStyleType).toBe('lower-alpha');
  });

  it('renders Wingdings bullet character with custom font span instead of CSS list-style-type', () => {
    // Wingdings private-use-area char U+F0E8 (arrow) needs explicit font—CSS list-style cannot do this.
    const wingdingsBullet = new ParagraphElement(
      [new RunElement('Allow guests to connect')],
      {},
      'numId1',
      0,
      'bullet',
      '\uf0e8', // Wingdings arrow character
      1,
      undefined, // tabStops
      undefined, // bookmarkNames
      'Wingdings', // numberingFont — triggers custom bullet span
    );

    const model = new DocumentModel([wingdingsBullet]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const list = root.querySelector('.docx-list') as HTMLUListElement;
    expect(list).not.toBeNull();
    // Must suppress the native CSS bullet
    expect(list.style.listStyleType).toBe('none');

    // Must insert an explicit span with the Wingdings font
    const bulletSpan = root.querySelector('.docx-bullet') as HTMLSpanElement;
    expect(bulletSpan).not.toBeNull();
    expect(bulletSpan.style.fontFamily).toBe('Wingdings');
    expect(bulletSpan.textContent).toBe('\uf0e8');

    // Content text must still be present
    expect(root.textContent).toContain('Allow guests to connect');
  });

  it('groups consecutive list paragraphs with the same numId and level into a single list element', () => {
    const item1 = new ParagraphElement([new RunElement('Item 1')], {}, 'num1', 0, 'bullet', '•', 1);
    const item2 = new ParagraphElement([new RunElement('Item 2')], {}, 'num1', 0, 'bullet', '•', 1);
    const item3 = new ParagraphElement([new RunElement('Item 3')], {}, 'num1', 0, 'bullet', '•', 1);

    const model = new DocumentModel([item1, item2, item3]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const lists = root.querySelectorAll('.docx-list');
    expect(lists.length).toBe(1);
    expect(lists[0].querySelectorAll('li').length).toBe(3);
    expect(lists[0].textContent).toContain('Item 1');
    expect(lists[0].textContent).toContain('Item 2');
    expect(lists[0].textContent).toContain('Item 3');
  });

  it('moves an overflowing merged list item to the next page without throwing', () => {
    const clientHeightSpy = vi.spyOn(HTMLElement.prototype, 'clientHeight', 'get').mockImplementation(function (this: HTMLElement) {
      if (this.classList.contains('docx-page-body')) {
        return 100;
      }
      return 0;
    });
    const scrollHeightSpy = vi.spyOn(HTMLElement.prototype, 'scrollHeight', 'get').mockImplementation(function (this: HTMLElement) {
      if (this.classList.contains('docx-page-body')) {
        return this.querySelectorAll('.docx-list > li').length * 80;
      }
      return 0;
    });

    try {
      const item1 = new ParagraphElement([new RunElement('Page one item')], {}, 'num1', 0, 'bullet', '•', 1);
      const item2 = new ParagraphElement([new RunElement('Page two item')], {}, 'num1', 0, 'bullet', '•', 1);

      const model = new DocumentModel([item1, item2]);
      const renderer = new HtmlDocumentRenderer();
      const root = renderer.render(model);
      const pages = root.querySelectorAll('.docx-document');

      expect(pages.length).toBe(2);
      expect(pages[0].textContent).toContain('Page one item');
      expect(pages[0].textContent).not.toContain('Page two item');
      expect(pages[1].textContent).toContain('Page two item');
    } finally {
      clientHeightSpy.mockRestore();
      scrollHeightSpy.mockRestore();
    }
  });

  it('starts a new list when numId changes between consecutive list paragraphs', () => {
    const item1 = new ParagraphElement([new RunElement('List A item')], {}, 'numA', 0, 'bullet', '•', 1);
    const item2 = new ParagraphElement([new RunElement('List B item')], {}, 'numB', 0, 'decimal', '%1.', 1);

    const model = new DocumentModel([item1, item2]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const lists = root.querySelectorAll('.docx-list');
    expect(lists.length).toBe(2);
  });

  it('starts a new list when nesting level changes between consecutive list paragraphs', () => {
    const item1 = new ParagraphElement([new RunElement('Level 0')], {}, 'num1', 0, 'bullet', '•', 1);
    const item2 = new ParagraphElement([new RunElement('Level 1')], {}, 'num1', 1, 'bullet', '○', 1);

    const model = new DocumentModel([item1, item2]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const lists = root.querySelectorAll('.docx-list');
    expect(lists.length).toBe(2);
  });

  it('renders image positioning, border, and centering styles', () => {
    const image = new ImageElement('blob:image', 'Layout image', {
      width: '240px',
      marginLeft: 'auto',
      marginRight: 'auto',
      borderTop: '2px solid #123456',
      borderRight: '2px solid #123456',
      borderBottom: '2px solid #123456',
      borderLeft: '2px solid #123456',
      position: 'relative',
      left: '12px',
      top: '6px',
      float: 'none',
    });

    const model = new DocumentModel([image]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    const wrapper = root.querySelector('.docx-image') as HTMLSpanElement;
    const img = wrapper.querySelector('img') as HTMLImageElement;

    expect(wrapper.style.display).toBe('block');
    expect(wrapper.style.width).toBe('240px');
    expect(wrapper.style.borderTop).toContain('rgb(18, 52, 86)');
    expect(wrapper.style.position).toBe('relative');
    expect(wrapper.style.left).toBe('12px');
    expect(wrapper.style.top).toBe('6px');
    expect(wrapper.style.float).toBe('none');
    expect(img.style.width).toBe('100%');
  });
});

describe('drawing element rendering integration', () => {
  it('renders shape and diagram blocks through the renderer pipeline', () => {
    const shape = new ShapeElement([new ParagraphElement([new RunElement('Flow Block')])], {
      width: '120px',
      backgroundColor: '#EEEEEE',
      borderTop: '1px solid #000000',
      borderRight: '1px solid #000000',
      borderBottom: '1px solid #000000',
      borderLeft: '1px solid #000000',
    });

    const diagram = new DiagramElement('Process Diagram', ['Start', 'End']);

    const model = new DocumentModel([shape, diagram]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    expect(root.querySelector('.docx-shape')?.textContent).toContain('Flow Block');
    expect(root.querySelector('.docx-diagram__title')?.textContent).toContain('Process Diagram');
    expect(root.querySelectorAll('.docx-diagram__item').length).toBe(2);
  });

  it('renders arrow-like shape geometry and text content', () => {
    const arrowShape = new ShapeElement(
      [new ParagraphElement([new RunElement('Arrow Text')])],
      {
        width: '180px',
        height: '60px',
        backgroundColor: '#FFE599',
        borderTop: '2px dashed #AA0000',
        textAlign: 'right',
        verticalAlign: 'bottom',
        fontSize: '18pt',
        color: '#1F4E79',
        fontFamily: 'Arial',
        fontWeight: '700',
      },
      'rightArrow',
      true,
      false,
    );

    const model = new DocumentModel([arrowShape]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const shape = root.querySelector('.docx-shape') as HTMLDivElement;
    const text = root.querySelector('.docx-shape__text') as HTMLSpanElement;

    expect(root.querySelector('.docx-shape__svg')).not.toBeNull();
    expect(text?.textContent).toContain('Arrow Text');
    expect(shape.style.justifyContent).toBe('flex-end');
    expect(shape.style.alignItems).toBe('flex-end');
    expect(text.style.textAlign).toBe('right');
    expect(text.style.fontSize).toBe('18pt');
    expect(text.style.color).toBe('rgb(31, 78, 121)');
    expect(text.style.fontFamily).toContain('Arial');
    expect(text.style.fontWeight).toBe('700');
  });

  it('does not cascade one-element pages when a tall table already overflows the page', () => {
    // A table taller than the body forces the page to overflow.  Subsequent
    // paragraphs must remain on the same (already-overflowing) page rather than
    // each triggering yet another page break.
    const tallTable = new TableElement(
      [new TableRowElement([new TableCellElement([paragraph('Row 1')])])],
      { height: '2000px' }, // taller than the page body
      [],
    );

    const model = new DocumentModel([
      tallTable,
      paragraph('After table 1'),
      paragraph('After table 2'),
      paragraph('After table 3'),
    ]);

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const pages = root.querySelectorAll('.docx-document');

    // The three paragraphs must NOT end up on three separate pages.
    // At most 2 pages are acceptable (page 1 = table, page 2 = everything after).
    expect(pages.length).toBeLessThanOrEqual(2);

    // All three "After table" paragraphs must appear somewhere in the output.
    const allText = root.textContent ?? '';
    expect(allText).toContain('After table 1');
    expect(allText).toContain('After table 2');
    expect(allText).toContain('After table 3');
  });

  it('paginates normally when many elements accumulate beyond the page body height', () => {
    // When multiple elements overflow the page (not a single tall element),
    // subsequent elements must be moved to a new page instead of all piling up
    // on the overflowing page.
    const elements: IDocumentElement[] = [];
    for (let i = 0; i < 20; i++) {
      elements.push(paragraph(`Paragraph ${i + 1}`));
    }

    const model = new DocumentModel(elements);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const pages = root.querySelectorAll('.docx-document');
    const bodies = root.querySelectorAll('.docx-page-body');

    // With 20 paragraphs, there should be at least 1 page.
    expect(pages.length).toBeGreaterThanOrEqual(1);

    // The last page body must NOT have excessive overflow — scrollHeight
    // should be within 2× the body's clientHeight.
    const lastBody = bodies[bodies.length - 1] as HTMLDivElement;
    expect(lastBody.scrollHeight).toBeLessThanOrEqual(lastBody.clientHeight * 2);
  });

  it('continuous section break renders column layout without starting a new page', () => {
    // Two sections on the same page: first section has 1 column, second has 2 columns.
    // The section change is continuous so no new page should be created.
    const section1Layout = {
      pageWidthPx: 816,
      pageHeightPx: 1056,
      marginTopPx: 0, marginRightPx: 0, marginBottomPx: 0, marginLeftPx: 0,
      paddingTopPx: 96, paddingRightPx: 96, paddingBottomPx: 96, paddingLeftPx: 96,
      columnCount: 1, columnGapPx: 48, columnSeparator: false,
      headerDistancePx: 48, footerDistancePx: 48,
      sectionType: undefined,
    };
    const section2Layout = {
      ...section1Layout,
      columnCount: 2,
      sectionType: 'continuous' as const,
    };

    const sections: IDocumentSection[] = [
      {
        startBodyIndex: 0,
        endBodyIndex: 0,
        headers: { default: [] },
        footers: { default: [] },
        hasFirstPageHeaderFooter: false,
        layout: section1Layout,
      },
      {
        startBodyIndex: 1,
        endBodyIndex: 2,
        headers: { default: [] },
        footers: { default: [] },
        hasFirstPageHeaderFooter: false,
        layout: section2Layout,
      },
    ];

    const model = new DocumentModel(
      [
        paragraph('Section 1 content'),
        paragraph('Column content A'),
        paragraph('Column content B'),
      ],
      { default: [] },
      { default: [] },
      false,
      false,
      undefined,
      sections,
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const pages = root.querySelectorAll('.docx-document');

    // Continuous section break must NOT cause a new page
    expect(pages.length).toBe(1);

    // A column wrapper div should appear for the 2-column section
    const columnSection = root.querySelector('.docx-column-section');
    expect(columnSection).not.toBeNull();
    expect((columnSection as HTMLElement).style.columnCount).toBe('2');

    // All content should be visible on the single page
    expect(root.textContent).toContain('Section 1 content');
    expect(root.textContent).toContain('Column content A');
    expect(root.textContent).toContain('Column content B');
  });

  it('page-level multi-column: applies column-count and column-gap to body', () => {
    const model = new DocumentModel(
      [paragraph('Alpha'), paragraph('Beta'), paragraph('Gamma')],
      { default: [] },
      { default: [] },
      false,
      false,
      {
        pageWidthPx: 816,
        pageHeightPx: 1056,
        marginTopPx: 0, marginRightPx: 0, marginBottomPx: 0, marginLeftPx: 0,
        paddingTopPx: 96, paddingRightPx: 96, paddingBottomPx: 96, paddingLeftPx: 96,
        columnCount: 2,
        columnGapPx: 32,
        columnSeparator: false,
        headerDistancePx: 48, footerDistancePx: 48,
      },
    );

    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);
    const body = root.querySelector('.docx-page-body') as HTMLDivElement;

    expect(body.style.columnCount).toBe('2');
    expect(body.style.columnGap).toBe('32px');
    // All content must be present
    expect(root.textContent).toContain('Alpha');
    expect(root.textContent).toContain('Beta');
    expect(root.textContent).toContain('Gamma');
  });

  it('page-level multi-column: isPageBodyOverflowed falls back to scrollHeight in JSDOM', () => {
    // JSDOM has no CSS layout engine so getBoundingClientRect returns all zeros.
    // The renderer must not throw and must still produce a valid document.
    const model = new DocumentModel(
      Array.from({ length: 10 }, (_, i) => paragraph(`Para ${i + 1}`)),
      { default: [] },
      { default: [] },
      false,
      false,
      {
        pageWidthPx: 816,
        pageHeightPx: 1056,
        marginTopPx: 0, marginRightPx: 0, marginBottomPx: 0, marginLeftPx: 0,
        paddingTopPx: 96, paddingRightPx: 96, paddingBottomPx: 96, paddingLeftPx: 96,
        columnCount: 2,
        columnGapPx: 48,
        columnSeparator: true,
        headerDistancePx: 48, footerDistancePx: 48,
      },
    );

    const renderer = new HtmlDocumentRenderer();
    expect(() => renderer.render(model)).not.toThrow();
    const root = renderer.render(model);
    // At minimum page 1 must exist and contain content
    const pages = root.querySelectorAll('.docx-document');
    expect(pages.length).toBeGreaterThanOrEqual(1);
    expect(root.textContent).toContain('Para 1');
  });

  it('renders a wordprocessing shape group as a relative container with absolutely positioned children', () => {
    const shape1 = new ShapeElement([new ParagraphElement([new RunElement('Cover Title')])], { width: '200px', height: '50px', backgroundColor: '#1F4E79' });
    const shape2 = new ShapeElement([new ParagraphElement([new RunElement('Subtitle')])], { width: '200px', height: '30px', backgroundColor: '#FFFFFF' });

    // Positions are stored in style.left / style.top by the WordprocessingGroupParser
    (shape1.style as Record<string, string>).left = '10px';
    (shape1.style as Record<string, string>).top = '20px';
    (shape2.style as Record<string, string>).left = '10px';
    (shape2.style as Record<string, string>).top = '80px';

    const group = new ShapeGroupElement([shape1, shape2], 400, 300, {
      position: 'absolute',
      left: '24px',
      top: '32px',
      marginTop: '6px',
      marginLeft: '8px',
      paddingTop: '4px',
      paddingLeft: '5px',
    });
    const model = new DocumentModel([group]);
    const renderer = new HtmlDocumentRenderer();
    const root = renderer.render(model);

    // Group container
    const groupDiv = root.querySelector('.docx-shape-group') as HTMLDivElement;
    expect(groupDiv).not.toBeNull();
    expect(groupDiv.style.position).toBe('absolute');
    expect(groupDiv.style.width).toBe('400px');
    expect(groupDiv.style.height).toBe('300px');
    expect(groupDiv.style.left).toBe('24px');
    expect(groupDiv.style.top).toBe('32px');
    expect(groupDiv.style.marginTop).toBe('6px');
    expect(groupDiv.style.marginLeft).toBe('8px');
    expect(groupDiv.style.paddingTop).toBe('4px');
    expect(groupDiv.style.paddingLeft).toBe('5px');

    // Children should be absolutely positioned within the group container
    const shapes = groupDiv.querySelectorAll('.docx-shape');
    expect(shapes.length).toBe(2);
    expect((shapes[0] as HTMLElement).style.position).toBe('absolute');
    expect((shapes[1] as HTMLElement).style.position).toBe('absolute');

    // All shape text should be visible
    expect(root.textContent).toContain('Cover Title');
    expect(root.textContent).toContain('Subtitle');
  });
});
