import { describe, it, expect } from 'vitest';
import { ImageRenderer } from '../../../src/word/renderers/ImageRenderer';
import { ImageElement } from '../../../src/word/models/ImageElement';

describe('ImageRenderer', () => {
  it('preserves page-relative anchor styles and marks wrapper for page hoisting', () => {
    const renderer = new ImageRenderer();
    const image = new ImageElement('blob:test', 'alt', {
      position: 'absolute',
      right: '0',
      bottom: '0',
      zIndex: '2',
      width: '120px',
      isPageRelative: true,
    });

    const result = renderer.render(image, () => document.createElement('span'));
    const img = result.querySelector('img') as HTMLImageElement;

    expect(result.dataset.pageAnchor).toBe('true');
    expect(result.style.position).toBe('absolute');
    expect(result.style.right).toBe('0px');
    expect(result.style.bottom).toBe('0px');
    expect(result.style.zIndex).toBe('2');
    expect(img.style.maxWidth).toBe('none');
  });

  it('applies box-shadow from shadow style properties', () => {
    const renderer = new ImageRenderer();
    const image = new ImageElement('blob:shadow', 'alt', {
      shadowColor: '#000000',
      shadowOffsetX: '2px',
      shadowOffsetY: '3px',
      shadowBlur: '4px',
      shadowOpacity: '0.25',
    });

    const result = renderer.render(image, () => document.createElement('span'));
    expect(result.style.boxShadow).toContain('rgba(0,0,0,0.25)');
    expect(result.style.boxShadow).toContain('2px');
    expect(result.style.boxShadow).toContain('4px');
  });

  it('applies clip-path for crop values', () => {
    const renderer = new ImageRenderer();
    const image = new ImageElement('blob:crop', 'alt', {
      cropLeft: 10,
      cropTop: 5,
      cropRight: 15,
      cropBottom: 20,
    });

    const result = renderer.render(image, () => document.createElement('span'));
    const img = result.querySelector('img') as HTMLImageElement;
    expect(img.style.clipPath).toBe('inset(5% 15% 20% 10%)');
  });

  it('applies opacity for transparency', () => {
    const renderer = new ImageRenderer();
    const image = new ImageElement('blob:transp', 'alt', { opacity: '0.70' });

    const result = renderer.render(image, () => document.createElement('span'));
    const img = result.querySelector('img') as HTMLImageElement;
    expect(img.style.opacity).toBe('0.7');
  });

  it('wraps image in an anchor element when hyperlinkHref is set', () => {
    const renderer = new ImageRenderer();
    const image = new ImageElement('blob:link', 'alt', { hyperlinkHref: 'https://example.com' });

    const result = renderer.render(image, () => document.createElement('span'));
    expect(result.tagName.toLowerCase()).toBe('a');
    expect((result as unknown as HTMLAnchorElement).href).toBe('https://example.com/');
    expect((result as unknown as HTMLAnchorElement).rel).toBe('noopener noreferrer');
    const wrapper = result.querySelector('.docx-image');
    expect(wrapper).not.toBeNull();
  });
});
