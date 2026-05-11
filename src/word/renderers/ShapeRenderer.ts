import { IElementRenderer, IDocumentElement, ElementType } from '../interfaces';
import { ShapeElement } from '../models';

export class ShapeRenderer implements IElementRenderer {
  private static markerCounter = 0;
  private static gradientCounter = 0;

  canRender(element: IDocumentElement): boolean {
    return element.type === ElementType.Shape;
  }

  render(
    element: IDocumentElement,
    renderChild: (el: IDocumentElement, childIndex: number) => HTMLElement | Text,
  ): HTMLElement {
    const shape = element as ShapeElement;
    const container = document.createElement('div');
    container.className = 'docx-shape';
    container.style.position = 'relative';
    container.style.display = 'flex';

    const horizontalAlignment = this.resolveHorizontalAlignment(shape.style.textAlign);
    const verticalAlignment = this.resolveVerticalAlignment(shape.style.verticalAlign);
    container.style.justifyContent = horizontalAlignment;
    container.style.alignItems = verticalAlignment;

    // Override position for page-anchored shapes (absolute by default relative)
    if (shape.style.position) container.style.position = shape.style.position;
    if (shape.style.width) container.style.width = shape.style.width;
    if (shape.style.height) container.style.height = shape.style.height;
    if (shape.style.left) container.style.left = shape.style.left;
    if (shape.style.top) container.style.top = shape.style.top;
    if (shape.style.right) container.style.right = shape.style.right;
    if (shape.style.bottom) container.style.bottom = shape.style.bottom;
    if (shape.style.marginTop) container.style.marginTop = shape.style.marginTop;
    if (shape.style.marginRight) container.style.marginRight = shape.style.marginRight;
    if (shape.style.marginBottom) container.style.marginBottom = shape.style.marginBottom;
    if (shape.style.marginLeft) container.style.marginLeft = shape.style.marginLeft;
    if (shape.style.paddingTop) container.style.paddingTop = shape.style.paddingTop;
    if (shape.style.paddingRight) container.style.paddingRight = shape.style.paddingRight;
    if (shape.style.paddingBottom) container.style.paddingBottom = shape.style.paddingBottom;
    if (shape.style.paddingLeft) container.style.paddingLeft = shape.style.paddingLeft;
    if (shape.style.zIndex) container.style.zIndex = shape.style.zIndex;

    // Mark page-relative shapes so HtmlDocumentRenderer can hoist them to the page container,
    // preventing clipping by intermediate overflow:hidden elements (e.g. docx-page-body).
    if (shape.style.isPageRelative) {
      container.dataset.pageAnchor = 'true';
    }

    if (shape.rotation !== 0 || shape.flipH || shape.flipV) {
      const transforms: string[] = [];
      if (shape.style.transform) transforms.push(shape.style.transform);
      if (shape.rotation !== 0) transforms.push(`rotate(${shape.rotation}deg)`);
      if (shape.flipH) transforms.push('scaleX(-1)');
      if (shape.flipV) transforms.push('scaleY(-1)');
      container.style.transform = transforms.join(' ');
      container.style.transformOrigin = 'center center';
    } else if (shape.style.transform) {
      container.style.transform = shape.style.transform;
    }

    const shadow = this.resolveShadow(shape.style);

    const svg = this.createShapeSvg(shape);
    const overlaysSvg = Boolean(svg && shape.richText.length > 0);
    if (svg) {
      if (shadow) {
        svg.style.filter = `drop-shadow(${shadow.offsetX}px ${shadow.offsetY}px ${shadow.blur}px ${shadow.color})`;
      }
      container.appendChild(svg);
      container.style.border = 'none';
      container.style.backgroundColor = 'transparent';
    } else {
      const gradient = this.resolveGradient(shape.style);
      if (gradient) {
        container.style.backgroundImage = `linear-gradient(${gradient.angle}deg, ${gradient.startColor}, ${gradient.endColor})`;
      } else if (shape.style.backgroundImage) {
        container.style.backgroundImage = `url(${shape.style.backgroundImage})`;
        container.style.backgroundSize = 'cover';
        container.style.backgroundPosition = 'center';
      } else if (shape.style.backgroundColor) {
        container.style.backgroundColor = shape.style.backgroundColor;
      }
      if (shape.style.borderTop) container.style.borderTop = shape.style.borderTop;
      if (shape.style.borderRight) container.style.borderRight = shape.style.borderRight;
      if (shape.style.borderBottom) container.style.borderBottom = shape.style.borderBottom;
      if (shape.style.borderLeft) container.style.borderLeft = shape.style.borderLeft;
      if (shadow) {
        container.style.boxShadow = `${shadow.offsetX}px ${shadow.offsetY}px ${shadow.blur}px ${shadow.color}`;
      }
    }

    // For SVG shapes with image fill, set as background on the container behind the SVG
    if (svg && shape.style.backgroundImage) {
      container.style.backgroundImage = `url(${shape.style.backgroundImage})`;
      container.style.backgroundSize = 'cover';
      container.style.backgroundPosition = 'center';
    }

    if (shape.richText.length > 0) {
      const textBox = document.createElement('div');
      textBox.className = 'docx-shape__text';
      textBox.style.width = '100%';
      textBox.style.height = '100%';
      textBox.style.display = 'flex';
      textBox.style.flexDirection = 'column';
      textBox.style.justifyContent = verticalAlignment;
      textBox.style.alignItems = horizontalAlignment;
      textBox.style.overflow = overlaysSvg ? 'visible' : 'hidden';

      if (overlaysSvg) {
        textBox.style.position = 'absolute';
        textBox.style.inset = '0';
        textBox.style.zIndex = '1';
      }

      if (shape.style.textAlign) textBox.style.textAlign = shape.style.textAlign;
      if (shape.style.fontSize) textBox.style.fontSize = shape.style.fontSize;
      if (shape.style.color) textBox.style.color = shape.style.color;
      if (shape.style.fontFamily) textBox.style.fontFamily = shape.style.fontFamily;
      if (shape.style.fontWeight) textBox.style.fontWeight = shape.style.fontWeight;
      shape.richText.forEach((child, idx) => {
        textBox.appendChild(renderChild(child, idx));
      });
      container.appendChild(textBox);
    }

    return container;
  }

  private createShapeSvg(shape: ShapeElement): SVGSVGElement | null {
    const geometry = shape.geometry.toLowerCase();
    const isLine = this.isLineGeometry(geometry);
    const needsSvg = geometry === 'custom' || (geometry !== 'rect' && geometry !== 'roundrect');

    if (!needsSvg && !shape.hasArrowHead && !shape.hasArrowTail) {
      return null;
    }

    const width = this.asPx(shape.style.width, 140);
    const height = this.asPx(shape.style.height, isLine ? 8 : 50);

    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('class', 'docx-shape__svg');
    // Custom geometry uses normalised [0,1] coordinates; others use pixel coords.
    if (geometry === 'custom' && shape.customPath) {
      svg.setAttribute('viewBox', '0 0 1 1');
      svg.setAttribute('preserveAspectRatio', 'none');
    } else {
      svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
    }
    svg.setAttribute('width', `${width}`);
    svg.setAttribute('height', `${height}`);
    svg.setAttribute('aria-hidden', 'true');

    const border = this.parseBorder(shape.style.borderTop);
    const strokeColor = border.color;
    const strokeWidth = border.width;
    const gradient = this.resolveGradient(shape.style);
    let fillColor = isLine
      ? 'none'
      : (shape.style.backgroundColor && shape.style.backgroundColor !== 'transparent'
        ? shape.style.backgroundColor
        : 'none');

    if (!isLine && gradient) {
      const gradientId = this.appendLinearGradient(svg, gradient.startColor, gradient.endColor, gradient.angle);
      fillColor = `url(#${gradientId})`;
    }

    let headMarkerId: string | null = null;
    let tailMarkerId: string | null = null;
    if (isLine && (shape.hasArrowHead || shape.hasArrowTail)) {
      const uid = ++ShapeRenderer.markerCounter;
      const defs = document.createElementNS('http://www.w3.org/2000/svg', 'defs');
      if (shape.hasArrowHead) {
        headMarkerId = `arrow-end-${uid}`;
        defs.appendChild(this.createArrowMarker(headMarkerId, strokeColor, false, shape.arrowHeadType));
      }
      if (shape.hasArrowTail) {
        tailMarkerId = `arrow-start-${uid}`;
        defs.appendChild(this.createArrowMarker(tailMarkerId, strokeColor, true, shape.arrowTailType));
      }
      svg.appendChild(defs);
    }

    const shapeNode = this.createGeometryNode(geometry, width, height, shape.customPath, shape.adjustValues);
    shapeNode.setAttribute('fill', fillColor);
    shapeNode.setAttribute('stroke', strokeColor);
    shapeNode.setAttribute('stroke-width', `${strokeWidth}`);

    const dashArray = this.borderStyleToDashArray(shape.style.borderDash, border.style, strokeWidth);
    if (dashArray) {
      shapeNode.setAttribute('stroke-dasharray', dashArray);
    }
    if (headMarkerId) shapeNode.setAttribute('marker-end', `url(#${headMarkerId})`);
    if (tailMarkerId) shapeNode.setAttribute('marker-start', `url(#${tailMarkerId})`);

    svg.appendChild(shapeNode);
    return svg;
  }

  private isLineGeometry(geometry: string): boolean {
    return geometry === 'line' ||
      geometry === 'straightconnector1' ||
      geometry.startsWith('bentconnector') ||
      geometry.startsWith('curvedconnector');
  }

  private createArrowMarker(id: string, color: string, reverse: boolean, markerType: string | null): SVGElement {
    const ns = 'http://www.w3.org/2000/svg';
    const marker = document.createElementNS(ns, 'marker');
    const normalizedType = (markerType ?? 'triangle').toLowerCase();
    marker.setAttribute('id', id);
    marker.setAttribute('markerWidth', '8');
    marker.setAttribute('markerHeight', '6');
    marker.setAttribute('refX', reverse ? '0' : '8');
    marker.setAttribute('refY', '3');
    marker.setAttribute('orient', 'auto');
    marker.setAttribute('markerUnits', 'strokeWidth');
    marker.appendChild(this.createArrowMarkerNode(normalizedType, color, reverse));
    return marker;
  }

  private createArrowMarkerNode(type: string, color: string, reverse: boolean): SVGElement {
    const ns = 'http://www.w3.org/2000/svg';

    if (type === 'diamond') {
      const polygon = document.createElementNS(ns, 'polygon');
      polygon.setAttribute('points', reverse ? '8,3 4,0 0,3 4,6' : '0,3 4,0 8,3 4,6');
      polygon.setAttribute('fill', color);
      return polygon;
    }

    if (type === 'oval') {
      const ellipse = document.createElementNS(ns, 'ellipse');
      ellipse.setAttribute('cx', '4');
      ellipse.setAttribute('cy', '3');
      ellipse.setAttribute('rx', '3');
      ellipse.setAttribute('ry', '2');
      ellipse.setAttribute('fill', color);
      return ellipse;
    }

    if (type === 'stealth') {
      const polygon = document.createElementNS(ns, 'polygon');
      polygon.setAttribute('points', reverse ? '8,0 2,3 8,6 6,3' : '0,0 6,3 0,6 2,3');
      polygon.setAttribute('fill', color);
      return polygon;
    }

    // Default marker type: triangle/arrow and other unknown values.
    const polygon = document.createElementNS(ns, 'polygon');
    polygon.setAttribute('points', reverse ? '8,0 0,3 8,6' : '0,0 8,3 0,6');
    polygon.setAttribute('fill', color);
    return polygon;
  }

  private appendLinearGradient(svg: SVGSVGElement, startColor: string, endColor: string, angle: number): string {
    const ns = 'http://www.w3.org/2000/svg';
    const radians = (angle * Math.PI) / 180;
    const x1 = 0.5 - (Math.cos(radians) / 2);
    const y1 = 0.5 - (Math.sin(radians) / 2);
    const x2 = 0.5 + (Math.cos(radians) / 2);
    const y2 = 0.5 + (Math.sin(radians) / 2);

    const defs = svg.querySelector('defs') ?? document.createElementNS(ns, 'defs');
    if (!defs.parentNode) {
      svg.appendChild(defs);
    }

    const gradientId = `shape-gradient-${++ShapeRenderer.gradientCounter}`;
    const gradient = document.createElementNS(ns, 'linearGradient');
    gradient.setAttribute('id', gradientId);
    gradient.setAttribute('x1', `${(x1 * 100).toFixed(2)}%`);
    gradient.setAttribute('y1', `${(y1 * 100).toFixed(2)}%`);
    gradient.setAttribute('x2', `${(x2 * 100).toFixed(2)}%`);
    gradient.setAttribute('y2', `${(y2 * 100).toFixed(2)}%`);

    const start = document.createElementNS(ns, 'stop');
    start.setAttribute('offset', '0%');
    start.setAttribute('stop-color', startColor);
    gradient.appendChild(start);

    const end = document.createElementNS(ns, 'stop');
    end.setAttribute('offset', '100%');
    end.setAttribute('stop-color', endColor);
    gradient.appendChild(end);

    defs.appendChild(gradient);
    return gradientId;
  }

  private createGeometryNode(geometry: string, width: number, height: number, customPath?: string | null, adjustValues?: Record<string, number>): SVGElement {
    const ns = 'http://www.w3.org/2000/svg';

    // Custom geometry — the path is already normalised to [0,1] by the parser.
    // The SVG viewBox is set to "0 0 1 1" so coordinates map directly.
    if (geometry === 'custom' && customPath) {
      const path = document.createElementNS(ns, 'path');
      path.setAttribute('d', customPath);
      return path;
    }

    switch (geometry) {
      case 'line': {
        const line = document.createElementNS(ns, 'line');
        line.setAttribute('x1', '0');
        line.setAttribute('y1', `${height / 2}`);
        line.setAttribute('x2', `${width}`);
        line.setAttribute('y2', `${height / 2}`);
        return line;
      }
      case 'straightconnector1': {
        const line = document.createElementNS(ns, 'line');
        line.setAttribute('x1', '0');
        line.setAttribute('y1', '0');
        line.setAttribute('x2', `${width}`);
        line.setAttribute('y2', `${height}`);
        return line;
      }
      case 'bentconnector2':
      case 'bentconnector3':
      case 'bentconnector4':
      case 'bentconnector5': {
        const path = document.createElementNS(ns, 'path');
        const mid = width / 2;
        path.setAttribute('d', `M 0,0 L ${mid},0 L ${mid},${height} L ${width},${height}`);
        path.setAttribute('fill', 'none');
        return path;
      }
      case 'curvedconnector2':
      case 'curvedconnector3':
      case 'curvedconnector4':
      case 'curvedconnector5': {
        const path = document.createElementNS(ns, 'path');
        path.setAttribute('d', `M 0,0 C ${width * 0.5},0 ${width * 0.5},${height} ${width},${height}`);
        path.setAttribute('fill', 'none');
        return path;
      }
      case 'ellipse':
      case 'circle': {
        const ellipse = document.createElementNS(ns, 'ellipse');
        ellipse.setAttribute('cx', `${width / 2}`);
        ellipse.setAttribute('cy', `${height / 2}`);
        ellipse.setAttribute('rx', `${width / 2}`);
        ellipse.setAttribute('ry', `${height / 2}`);
        return ellipse;
      }
      case 'triangle':
      case 'rttriangle':
      case 'diamond':
      case 'parallelogram':
      case 'trapezoid':
      case 'hexagon':
      case 'octagon':
      case 'pentagon':
      case 'heptagon':
      case 'decagon':
      case 'dodecagon':
      case 'chevron':
      case 'rightarrow':
      case 'leftarrow':
      case 'uparrow':
      case 'downarrow':
      case 'leftrightarrow':
      case 'updownarrow': {
        const polygon = document.createElementNS(ns, 'polygon');
        polygon.setAttribute('points', this.getPolygonPoints(geometry, width, height, adjustValues));
        return polygon;
      }
      case 'star4':
      case 'star5':
      case 'star6':
      case 'star7':
      case 'star8':
      case 'star10':
      case 'star12':
      case 'star16':
      case 'star24':
      case 'star32': {
        const n = Number.parseInt(geometry.replace('star', ''), 10);
        const polygon = document.createElementNS(ns, 'polygon');
        polygon.setAttribute('points', this.getStarPoints(n, width, height));
        return polygon;
      }
      case 'plus':
      case 'mathplus': {
        const t = Math.round(Math.min(width, height) * 0.3);
        const cx = width / 2;
        const cy = height / 2;
        const path = document.createElementNS(ns, 'path');
        path.setAttribute('d', [
          `M ${cx - t / 2},0`, `L ${cx + t / 2},0`,
          `L ${cx + t / 2},${cy - t / 2}`, `L ${width},${cy - t / 2}`,
          `L ${width},${cy + t / 2}`, `L ${cx + t / 2},${cy + t / 2}`,
          `L ${cx + t / 2},${height}`, `L ${cx - t / 2},${height}`,
          `L ${cx - t / 2},${cy + t / 2}`, `L 0,${cy + t / 2}`,
          `L 0,${cy - t / 2}`, `L ${cx - t / 2},${cy - t / 2}`, 'Z',
        ].join(' '));
        return path;
      }
      case 'moon': {
        const rx = width / 2;
        const ry = height / 2;
        const path = document.createElementNS(ns, 'path');
        path.setAttribute('d', [
          `M ${rx},0`,
          `A ${rx},${ry} 0 1,1 ${rx},${height}`,
          `A ${rx * 0.6},${ry} 0 1,0 ${rx},0`,
          'Z',
        ].join(' '));
        return path;
      }
      default: {
        const rect = document.createElementNS(ns, 'rect');
        rect.setAttribute('x', '0');
        rect.setAttribute('y', '0');
        rect.setAttribute('width', `${width}`);
        rect.setAttribute('height', `${height}`);
        if (geometry === 'roundrect') {
          const radius = Math.max(2, Math.round(Math.min(width, height) * 0.14));
          rect.setAttribute('rx', `${radius}`);
          rect.setAttribute('ry', `${radius}`);
        }
        return rect;
      }
    }
  }

  private getPolygonPoints(geometry: string, width: number, height: number, adjustValues?: Record<string, number>): string {
    const head = Math.max(8, Math.round(Math.min(width, height) * 0.35));
    const shaft = Math.max(4, Math.round(height * 0.32));
    const half = Math.round(height / 2);

    switch (geometry) {
      case 'triangle': {
        // adj controls the horizontal position of the apex (0=left, 50000=center, 100000=right)
        const adj = adjustValues?.adj ?? 50000;
        const apexX = (adj / 100000) * width;
        return `${apexX},0 ${width},${height} 0,${height}`;
      }
      case 'rttriangle':
        return `0,0 ${width},${height} 0,${height}`;
      case 'diamond':
        return `${width / 2},0 ${width},${height / 2} ${width / 2},${height} 0,${height / 2}`;
      case 'parallelogram': {
        const offset = Math.round(width * 0.18);
        return `${offset},0 ${width},0 ${width - offset},${height} 0,${height}`;
      }
      case 'trapezoid': {
        const inset = Math.round(width * 0.16);
        return `${inset},0 ${width - inset},0 ${width},${height} 0,${height}`;
      }
      case 'hexagon': {
        const inset = Math.round(width * 0.2);
        return `${inset},0 ${width - inset},0 ${width},${height / 2} ${width - inset},${height} ${inset},${height} 0,${height / 2}`;
      }
      case 'octagon': {
        const inset = Math.round(Math.min(width, height) * 0.2);
        return `${inset},0 ${width - inset},0 ${width},${inset} ${width},${height - inset} ${width - inset},${height} ${inset},${height} 0,${height - inset} 0,${inset}`;
      }
      case 'pentagon':
        return this.getRegularPolygonPoints(5, width, height);
      case 'heptagon':
        return this.getRegularPolygonPoints(7, width, height);
      case 'decagon':
        return this.getRegularPolygonPoints(10, width, height);
      case 'dodecagon':
        return this.getRegularPolygonPoints(12, width, height);
      case 'chevron': {
        const notch = Math.round(Math.min(width, height) * 0.3);
        return `0,0 ${width - notch},0 ${width},${half} ${width - notch},${height} 0,${height} ${notch},${half}`;
      }
      case 'leftarrow':
        return `${head},0 ${width},0 ${width},${half - shaft / 2} ${width - head},${half - shaft / 2} ${width - head},${half + shaft / 2} ${width},${half + shaft / 2} ${width},${height} ${head},${height} 0,${half}`;
      case 'uparrow': {
        const vShaft = Math.max(4, Math.round(width * 0.32));
        const center = Math.round(width / 2);
        return `0,${head} ${center - vShaft / 2},${head} ${center - vShaft / 2},${height} ${center + vShaft / 2},${height} ${center + vShaft / 2},${head} ${width},${head} ${center},0`;
      }
      case 'downarrow': {
        const vShaft = Math.max(4, Math.round(width * 0.32));
        const center = Math.round(width / 2);
        return `0,${height - head} ${center - vShaft / 2},${height - head} ${center - vShaft / 2},0 ${center + vShaft / 2},0 ${center + vShaft / 2},${height - head} ${width},${height - head} ${center},${height}`;
      }
      case 'leftrightarrow':
        return `${head},0 ${width - head},0 ${width - head},${half - shaft / 2} ${width},${half} ${width - head},${half + shaft / 2} ${width - head},${height} ${head},${height} ${head},${half + shaft / 2} 0,${half} ${head},${half - shaft / 2}`;
      case 'updownarrow': {
        const vShaft = Math.max(4, Math.round(width * 0.3));
        const center = Math.round(width / 2);
        return `${center},0 ${width},${head} ${center + vShaft / 2},${head} ${center + vShaft / 2},${height - head} ${width},${height - head} ${center},${height} 0,${height - head} ${center - vShaft / 2},${height - head} ${center - vShaft / 2},${head} 0,${head}`;
      }
      case 'rightarrow':
      default:
        return `0,0 ${width - head},0 ${width - head},${half - shaft / 2} ${width},${half} ${width - head},${half + shaft / 2} ${width - head},${height} 0,${height} 0,${half + shaft / 2} ${head},${half + shaft / 2} ${head},${half - shaft / 2} 0,${half - shaft / 2}`;
    }
  }

  private getRegularPolygonPoints(n: number, width: number, height: number): string {
    const cx = width / 2;
    const cy = height / 2;
    const rx = width / 2;
    const ry = height / 2;
    const startAngle = -Math.PI / 2;
    const points: string[] = [];
    for (let i = 0; i < n; i++) {
      const angle = startAngle + (2 * Math.PI * i) / n;
      points.push(`${(cx + rx * Math.cos(angle)).toFixed(2)},${(cy + ry * Math.sin(angle)).toFixed(2)}`);
    }
    return points.join(' ');
  }

  private getStarPoints(n: number, width: number, height: number): string {
    const cx = width / 2;
    const cy = height / 2;
    const outerRx = width / 2;
    const outerRy = height / 2;
    const innerRx = outerRx * 0.382;
    const innerRy = outerRy * 0.382;
    const startAngle = -Math.PI / 2;
    const points: string[] = [];
    for (let i = 0; i < n * 2; i++) {
      const angle = startAngle + (Math.PI * i) / n;
      const rx = i % 2 === 0 ? outerRx : innerRx;
      const ry = i % 2 === 0 ? outerRy : innerRy;
      points.push(`${(cx + rx * Math.cos(angle)).toFixed(2)},${(cy + ry * Math.sin(angle)).toFixed(2)}`);
    }
    return points.join(' ');
  }

  private asPx(value: string | undefined, fallback: number): number {
    if (!value) {
      return fallback;
    }

    const parsed = Number.parseFloat(value.replace('px', ''));
    return Number.isFinite(parsed) && parsed > 0 ? parsed : fallback;
  }

  private parseBorder(border: string | undefined): { width: number; style: string; color: string } {
    if (!border) {
      return { width: 1, style: 'solid', color: '#000000' };
    }

    const widthMatch = border.match(/(\d+(?:\.\d+)?)px/);
    const width = widthMatch ? Number.parseFloat(widthMatch[1]) : 1;
    const styleMatch = border.match(/\b(solid|dashed|dotted|double)\b/);
    const style = styleMatch?.[1] ?? 'solid';
    // Match rgba(...) / rgb(...) first, then fall back to #hex
    const colorMatch = border.match(/rgba\([^)]+\)|rgb\([^)]+\)|#[0-9a-fA-F]+/);
    const color = colorMatch?.[0] ?? '#000000';

    return {
      width: Number.isFinite(width) ? Math.max(0.25, width) : 1,
      style,
      color,
    };
  }

  private borderStyleToDashArray(dashPreset: string | undefined, style: string, strokeWidth: number): string | null {
    switch ((dashPreset ?? 'solid').toLowerCase()) {
      case 'dot':
      case 'sysdot':
        return `${strokeWidth} ${strokeWidth * 3}`;
      case 'dash':
      case 'sysdash':
        return `${strokeWidth * 5} ${strokeWidth * 3}`;
      case 'dashdot':
      case 'sysdashdot':
        return `${strokeWidth * 5} ${strokeWidth * 3} ${strokeWidth} ${strokeWidth * 3}`;
      case 'lgdash':
        return `${strokeWidth * 10} ${strokeWidth * 4}`;
      case 'lgdashdot':
        return `${strokeWidth * 10} ${strokeWidth * 4} ${strokeWidth} ${strokeWidth * 4}`;
      case 'lgdashdotdot':
        return `${strokeWidth * 10} ${strokeWidth * 4} ${strokeWidth} ${strokeWidth * 4} ${strokeWidth} ${strokeWidth * 4}`;
      default:
        break;
    }

    if (style === 'dotted') {
      return `${strokeWidth} ${strokeWidth * 1.8}`;
    }

    if (style === 'dashed') {
      return `${strokeWidth * 4} ${strokeWidth * 2.5}`;
    }

    return null;
  }

  private resolveShadow(style: ShapeElement['style']): { offsetX: number; offsetY: number; blur: number; color: string } | null {
    if (!style.shadowColor) {
      return null;
    }

    const offsetX = this.asPx(style.shadowOffsetX, 0);
    const offsetY = this.asPx(style.shadowOffsetY, 0);
    const blur = this.asPx(style.shadowBlur, 0);
    const opacity = Number.parseFloat(style.shadowOpacity ?? '1');

    return {
      offsetX,
      offsetY,
      blur,
      color: this.hexToRgba(style.shadowColor, Number.isFinite(opacity) ? opacity : 1),
    };
  }

  private hexToRgba(color: string, opacity: number): string {
    const hex = color.replace('#', '').trim();
    if (!/^[0-9a-fA-F]{6}$/.test(hex)) {
      return color;
    }

    const red = Number.parseInt(hex.slice(0, 2), 16);
    const green = Number.parseInt(hex.slice(2, 4), 16);
    const blue = Number.parseInt(hex.slice(4, 6), 16);
    const alpha = Math.max(0, Math.min(1, opacity));
    return `rgba(${red}, ${green}, ${blue}, ${alpha})`;
  }

  private resolveGradient(style: ShapeElement['style']): { startColor: string; endColor: string; angle: number } | null {
    if (!style.gradientStartColor || !style.gradientEndColor) {
      return null;
    }

    const parsedAngle = Number.parseFloat(style.gradientAngle ?? '0');
    return {
      startColor: style.gradientStartColor,
      endColor: style.gradientEndColor,
      angle: Number.isFinite(parsedAngle) ? parsedAngle : 0,
    };
  }

  private resolveHorizontalAlignment(textAlign: string | undefined): 'flex-start' | 'center' | 'flex-end' {
    if (!textAlign) {
      return 'center';
    }

    switch (textAlign) {
      case 'right':
        return 'flex-end';
      case 'left':
      case 'justify':
        return 'flex-start';
      case 'center':
      default:
        return 'center';
    }
  }

  private resolveVerticalAlignment(verticalAlign: string | undefined): 'flex-start' | 'center' | 'flex-end' {
    if (!verticalAlign) {
      return 'center';
    }

    switch (verticalAlign) {
      case 'top':
        return 'flex-start';
      case 'bottom':
        return 'flex-end';
      case 'middle':
      default:
        return 'center';
    }
  }
}