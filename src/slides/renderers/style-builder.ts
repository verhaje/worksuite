import type { Background, GradientFill } from '../types';

/** CSS style generation for backgrounds and gradients. */
export class StyleBuilder {
    createBackgroundStyle(background: Background | null): string {
        if (!background) return '';

        switch (background.type) {
            case 'solid':
                return background.color ? `background-color: ${background.color};` : '';

            case 'gradient':
                return this.createGradientStyle((background as { gradient?: GradientFill }).gradient ?? null);

            case 'image':
                return (background as { image?: string }).image
                    ? `background-image: url('${(background as { image: string }).image}'); background-size: cover; background-position: center;`
                    : '';

            case 'pattern':
                return background.color ? `background-color: ${background.color};` : '';

            default:
                return '';
        }
    }

    createGradientStyle(gradient: GradientFill | null): string {
        if (!gradient || !gradient.stops || gradient.stops.length === 0) return '';

        const stopsStr = gradient.stops
            .map(stop => {
                let colorStr = stop.color;
                if (stop.opacity !== undefined && stop.opacity < 1) {
                    colorStr = this.hexToRgbaForGradient(stop.color, stop.opacity);
                }
                return `${colorStr} ${stop.position}%`;
            })
            .join(', ');

        if (gradient.type === 'linear' || !gradient.type) {
            const cssAngle = ((gradient.angle ?? 0) + 90) % 360;
            return `background: linear-gradient(${cssAngle}deg, ${stopsStr});`;
        } else if (gradient.type === 'radial') {
            return `background: radial-gradient(circle, ${stopsStr});`;
        }

        return '';
    }

    hexToRgbaForGradient(hex: string, alpha = 1): string {
        const clean = hex.replace('#', '');
        const r = parseInt(clean.substring(0, 2), 16);
        const g = parseInt(clean.substring(2, 4), 16);
        const b = parseInt(clean.substring(4, 6), 16);
        return `rgba(${r}, ${g}, ${b}, ${alpha})`;
    }

    applyBackgroundToElement(element: HTMLElement, background: Background | null): void {
        if (!background) return;

        switch (background.type) {
            case 'solid':
                if (background.color) element.style.backgroundColor = background.color;
                break;

            case 'gradient': {
                const grad = (background as { gradient?: GradientFill }).gradient;
                if (grad) {
                    element.style.background = this.createGradientStyle(grad)
                        .replace('background: ', '').replace(';', '');
                }
                break;
            }

            case 'image': {
                const img = (background as { image?: string }).image;
                if (img) {
                    element.style.backgroundImage = `url('${img}')`;
                    element.style.backgroundSize = 'cover';
                    element.style.backgroundPosition = 'center';
                }
                break;
            }

            case 'pattern':
                if (background.color) element.style.backgroundColor = background.color;
                break;
        }
    }

    buildImageStyle(img: { x?: number; y?: number; width?: number; height?: number }): string {
        let style = '';
        if (img.x !== undefined && img.y !== undefined) {
            style += `position: absolute; left: ${img.x}px; top: ${img.y}px;`;
        }
        if (img.width) style += `width: ${img.width}px;`;
        if (img.height) style += `height: ${img.height}px;`;
        return style;
    }
}
