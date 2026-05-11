import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { ImageElement } from '../models';

/**
 * Single Responsibility: renders ImageElement to <img>.
 */
export class ImageRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Image;
  }

  render(
    element: IDocumentElement,
    _renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const image = element as ImageElement;
    const wrapper = document.createElement('span');
    wrapper.className = 'docx-image';
    const img = document.createElement('img');
    img.src = image.src;
    img.alt = image.alt;

    const style = image.style;

    wrapper.style.display = 'inline-block';

    if (style.display) wrapper.style.display = style.display;
    if (style.position) wrapper.style.position = style.position;
    if (style.float) wrapper.style.float = style.float;
    if (style.left) wrapper.style.left = style.left;
    if (style.top) wrapper.style.top = style.top;
    if (style.right) wrapper.style.right = style.right;
    if (style.bottom) wrapper.style.bottom = style.bottom;
    if (style.transform) wrapper.style.transform = style.transform;
    if (style.zIndex) wrapper.style.zIndex = style.zIndex;
    if (style.marginTop) wrapper.style.marginTop = style.marginTop;
    if (style.marginBottom) wrapper.style.marginBottom = style.marginBottom;
    if (style.marginLeft) wrapper.style.marginLeft = style.marginLeft;
    if (style.marginRight) wrapper.style.marginRight = style.marginRight;
    if (style.backgroundColor) wrapper.style.backgroundColor = style.backgroundColor;
    if (style.borderTop) wrapper.style.borderTop = style.borderTop;
    if (style.borderRight) wrapper.style.borderRight = style.borderRight;
    if (style.borderBottom) wrapper.style.borderBottom = style.borderBottom;
    if (style.borderLeft) wrapper.style.borderLeft = style.borderLeft;
    if (style.paddingTop) wrapper.style.paddingTop = style.paddingTop;
    if (style.paddingBottom) wrapper.style.paddingBottom = style.paddingBottom;
    if (style.paddingLeft) wrapper.style.paddingLeft = style.paddingLeft;
    if (style.paddingRight) wrapper.style.paddingRight = style.paddingRight;

    if (style.width) {
      wrapper.style.width = style.width;
      img.style.width = '100%';
    }
    if (style.height) img.style.height = style.height;
    if (style.verticalAlign) img.style.verticalAlign = style.verticalAlign;

    if ((style.marginLeft === 'auto' || style.marginRight === 'auto') && !style.display) {
      wrapper.style.display = 'block';
    }

    if (image.rotation !== 0) {
      wrapper.style.transform = `rotate(${image.rotation}deg)`;
      wrapper.style.transformOrigin = 'center center';
    }

    if (style.isPageRelative) {
      wrapper.dataset.pageAnchor = 'true';
      img.style.maxWidth = 'none';
    } else {
      img.style.maxWidth = '100%';
    }
    img.style.display = 'block';

    if (style.opacity) {
      img.style.opacity = style.opacity;
    }

    const hasCrop = style.cropLeft || style.cropTop || style.cropRight || style.cropBottom;
    if (hasCrop) {
      const t = style.cropTop ?? 0;
      const r = style.cropRight ?? 0;
      const b = style.cropBottom ?? 0;
      const l = style.cropLeft ?? 0;
      img.style.clipPath = `inset(${t}% ${r}% ${b}% ${l}%)`;
    }

    if (style.shadowColor) {
      const ox = style.shadowOffsetX ?? '2px';
      const oy = style.shadowOffsetY ?? '2px';
      const blur = style.shadowBlur ?? '4px';
      const opacity = style.shadowOpacity ? parseFloat(style.shadowOpacity) : 0.25;
      const hex = style.shadowColor.replace('#', '');
      const r = parseInt(hex.slice(0, 2), 16) || 0;
      const g = parseInt(hex.slice(2, 4), 16) || 0;
      const b = parseInt(hex.slice(4, 6), 16) || 0;
      wrapper.style.boxShadow = `${ox} ${oy} ${blur} rgba(${r},${g},${b},${opacity})`;
    }

    wrapper.appendChild(img);

    if (style.hyperlinkHref) {
      const anchor = document.createElement('a');
      anchor.href = style.hyperlinkHref;
      anchor.target = '_blank';
      anchor.rel = 'noopener noreferrer';
      anchor.style.display = wrapper.style.display || 'inline-block';
      anchor.appendChild(wrapper);
      return anchor as unknown as HTMLElement;
    }

    return wrapper;
  }
}
