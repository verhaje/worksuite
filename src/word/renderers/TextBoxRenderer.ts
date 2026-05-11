import { IElementRenderer, IDocumentElement, ElementType, IStyleProperties } from '../interfaces';
import { TextBoxElement } from '../models';

/**
 * Single Responsibility: renders TextBoxElement as a relatively-positioned
 * inline-block container with explicit size and optional border / background.
 */
export class TextBoxRenderer implements IElementRenderer {
  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.TextBox;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const textBox = element as TextBoxElement;

    const container = document.createElement('div');
    container.className = 'docx-textbox';

    this.applyStyles(container, textBox.style);

    // Mark page-relative text boxes so HtmlDocumentRenderer can hoist them to the page
    // container, preventing clipping by intermediate overflow:hidden elements.
    if (textBox.style.isPageRelative) {
      container.dataset.pageAnchor = 'true';
    }

    textBox.children.forEach((child, childIndex) => {
      container.appendChild(renderChild(child, childIndex));
    });

    return container;
  }

  private applyStyles(el: HTMLElement, style: IStyleProperties): void {
    if (style.position) el.style.position = style.position;
    if (style.width) el.style.width = style.width;
    if (style.height) el.style.height = style.height;
    if (style.left) el.style.left = style.left;
    if (style.top) el.style.top = style.top;
    if (style.right) el.style.right = style.right;
    if (style.bottom) el.style.bottom = style.bottom;
    if (style.transform) el.style.transform = style.transform;
    if (style.display) el.style.display = style.display;
    if (style.flexDirection) el.style.flexDirection = style.flexDirection;
    if (style.justifyContent) el.style.justifyContent = style.justifyContent;
    if (style.backgroundColor && style.backgroundColor !== 'transparent') {
      el.style.backgroundColor = style.backgroundColor;
    }
    if (style.borderStyle) el.style.borderStyle = style.borderStyle;
    if (style.borderWidth) el.style.borderWidth = style.borderWidth;
    if (style.borderColor) el.style.borderColor = style.borderColor;
    if (style.paddingTop) el.style.paddingTop = style.paddingTop;
    if (style.paddingRight) el.style.paddingRight = style.paddingRight;
    if (style.paddingBottom) el.style.paddingBottom = style.paddingBottom;
    if (style.paddingLeft) el.style.paddingLeft = style.paddingLeft;
    if (style.marginTop) el.style.marginTop = style.marginTop;
    if (style.marginRight) el.style.marginRight = style.marginRight;
    if (style.marginBottom) el.style.marginBottom = style.marginBottom;
    if (style.marginLeft) el.style.marginLeft = style.marginLeft;
    if (style.zIndex) el.style.zIndex = style.zIndex;
  }
}
