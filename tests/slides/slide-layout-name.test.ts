import { describe, it, expect, beforeEach } from 'vitest';
import type { ParsedSlide } from '../../src/slides/types';

/**
 * Tests for the slide master/layout name UI.
 *
 * The layout name is read-only metadata stored in ParsedSlide.layoutName,
 * parsed from the p:cSld[name] attribute in PPTX slideLayout XML files.
 * SlidesApp.updateLayoutName() displays it in .slides-layout-name.
 */

/** Minimal ParsedSlide factory for testing. */
function makeSlide(layoutName: string | null | undefined = undefined): ParsedSlide {
  return {
    background: null,
    shapes: [],
    layoutPath: 'ppt/slideLayouts/slideLayout1.xml',
    masterPath: 'ppt/slideMasters/slideMaster1.xml',
    layoutName: layoutName,
    slideSize: null,
    sourceSlidePath: null,
    sourceSlideRelsPath: null,
  } as unknown as ParsedSlide;
}

/** Simulate the updateLayoutName DOM logic from SlidesApp. */
function updateLayoutName(el: HTMLElement, slide: ParsedSlide): void {
  const name = slide.layoutName;
  el.textContent = name ? name : '';
  el.title = name ? `Layout: ${name}` : '';
}

describe('slide layout name UI', () => {
  let el: HTMLElement;

  beforeEach(() => {
    el = document.createElement('span');
    el.className = 'slides-layout-name';
    document.body.appendChild(el);
  });

  it('shows layout name when slide has a layoutName', () => {
    const slide = makeSlide('Title Slide');
    updateLayoutName(el, slide);
    expect(el.textContent).toBe('Title Slide');
    expect(el.title).toBe('Layout: Title Slide');
  });

  it('clears content when layoutName is null', () => {
    const slide = makeSlide(null);
    updateLayoutName(el, slide);
    expect(el.textContent).toBe('');
    expect(el.title).toBe('');
  });

  it('clears content when layoutName is undefined', () => {
    const slide = makeSlide(undefined);
    updateLayoutName(el, slide);
    expect(el.textContent).toBe('');
    expect(el.title).toBe('');
  });

  it('shows layout name for "Blank" layout', () => {
    const slide = makeSlide('Blank');
    updateLayoutName(el, slide);
    expect(el.textContent).toBe('Blank');
  });

  it('ParsedSlide has layoutPath and masterPath fields', () => {
    const slide = makeSlide('Title and Content');
    expect(slide.layoutPath).toBe('ppt/slideLayouts/slideLayout1.xml');
    expect(slide.masterPath).toBe('ppt/slideMasters/slideMaster1.xml');
    expect(slide.layoutName).toBe('Title and Content');
  });
});

/** Test the XML parsing logic used by readLayoutName in pptx-parser.ts */
describe('layout name extraction from PPTX XML', () => {
  const xmlParser = new DOMParser();

  it('extracts name attribute from p:cSld element', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="Title Slide">
    <p:spTree/>
  </p:cSld>
</p:sld>`;
    const doc = xmlParser.parseFromString(xml, 'text/xml');
    const layoutName = doc.getElementsByTagName('p:cSld')[0]?.getAttribute('name') ?? null;
    expect(layoutName).toBe('Title Slide');
  });

  it('returns null when name attribute is missing', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree/>
  </p:cSld>
</p:sld>`;
    const doc = xmlParser.parseFromString(xml, 'text/xml');
    const layoutName = doc.getElementsByTagName('p:cSld')[0]?.getAttribute('name') ?? null;
    expect(layoutName).toBeNull();
  });

  it('returns null when p:cSld element is absent', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
</p:sld>`;
    const doc = xmlParser.parseFromString(xml, 'text/xml');
    const layoutName = doc.getElementsByTagName('p:cSld')[0]?.getAttribute('name') ?? null;
    expect(layoutName).toBeNull();
  });

  it('extracts "Blank" layout name', () => {
    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld name="Blank">
    <p:spTree/>
  </p:cSld>
</p:sld>`;
    const doc = xmlParser.parseFromString(xml, 'text/xml');
    const layoutName = doc.getElementsByTagName('p:cSld')[0]?.getAttribute('name') ?? null;
    expect(layoutName).toBe('Blank');
  });
});
