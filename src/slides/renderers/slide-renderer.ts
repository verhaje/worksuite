import { StyleBuilder } from './style-builder';
import { TextFormatter } from './text-formatter';
import { ShapeRenderer } from './shape-renderer';
import type { ParsedSlide, Background, GradientFill } from '../types';

/** Orchestrates rendering of slides to HTML */
export class SlideRenderer {
    private readonly styleBuilder: StyleBuilder;
    private readonly textFormatter: TextFormatter;
    private readonly shapeRenderer: ShapeRenderer;

    constructor() {
        this.styleBuilder = new StyleBuilder();
        this.textFormatter = new TextFormatter();
        this.shapeRenderer = new ShapeRenderer(this.styleBuilder, this.textFormatter);
    }

    createSlideHTML(slide: ParsedSlide, editMode = false): string {
        if (!slide || !slide.shapes) {
            return '<div class="slide" style="background: white;"></div>';
        }

        const bgStyle = this.buildBackgroundStyle(slide.background);
        const ratio = slide.slideSize?.ratio ?? (16 / 9);
        const invRatio = slide.slideSize?.invRatio ?? (9 / 16);
        const aspectRatio = slide.slideSize?.cx && slide.slideSize?.cy
            ? `${slide.slideSize.cx} / ${slide.slideSize.cy}`
            : '16 / 9';

        const shapesHTML = slide.shapes.length > 0
            ? this.shapeRenderer.renderShapes(slide.shapes, editMode)
            : '';

        return `
            <div class="slide-wrapper">
                <div class="slide" style="${bgStyle} --slide-ratio: ${ratio}; --slide-inv-ratio: ${invRatio}; aspect-ratio: ${aspectRatio};">
                    <div class="slide-shapes-container">
                        ${shapesHTML}
                    </div>
                </div>
            </div>
        `;
    }

    createThumbnail(slide: ParsedSlide, index: number, onThumbnailClick: (index: number) => void): HTMLElement {
        const thumbnail = document.createElement('div');
        thumbnail.className = 'thumbnail';
        thumbnail.dataset.slide = String(index);

        const bgStyle = this.buildBackgroundStyle(slide.background);
        const ratio = slide.slideSize?.ratio ?? (16 / 9);
        const invRatio = slide.slideSize?.invRatio ?? (9 / 16);
        const aspectRatio = slide.slideSize?.cx && slide.slideSize?.cy
            ? `${slide.slideSize.cx} / ${slide.slideSize.cy}`
            : '16 / 9';

        thumbnail.style.setProperty('--slide-ratio', String(ratio));
        thumbnail.style.setProperty('--slide-inv-ratio', String(invRatio));
        thumbnail.style.aspectRatio = aspectRatio;

        const shapesHTML = slide.shapes && slide.shapes.length > 0
            ? this.shapeRenderer.renderShapes(slide.shapes)
            : '';

        const slidePreview = document.createElement('div');
        slidePreview.className = 'thumbnail-slide';
        slidePreview.style.cssText = `${bgStyle} --slide-ratio: ${ratio}; --slide-inv-ratio: ${invRatio}; aspect-ratio: ${aspectRatio};`;
        slidePreview.innerHTML = `<div class="slide-shapes-container">${shapesHTML}</div>`;

        thumbnail.appendChild(slidePreview);

        const slideNumber = document.createElement('div');
        slideNumber.className = 'thumbnail-number';
        slideNumber.textContent = String(index + 1);
        thumbnail.appendChild(slideNumber);

        thumbnail.addEventListener('click', () => onThumbnailClick(index));
        return thumbnail;
    }

    buildBackgroundStyle(background: Background | null): string {
        if (!background) return 'background: white;';

        switch (background.type) {
            case 'solid':
                return background.color ? `background: ${background.color};` : 'background: white;';

            case 'gradient':
                return background.gradient
                    ? this.buildGradientStyle(background.gradient)
                    : 'background: white;';

            case 'image':
                return background.image
                    ? `background-image: url(${background.image}); background-size: cover; background-position: center;`
                    : 'background: white;';

            case 'pattern':
                return background.color ? `background: ${background.color};` : 'background: white;';

            default:
                return 'background: white;';
        }
    }

    buildGradientStyle(gradient: GradientFill): string {
        if (!gradient || !gradient.stops || gradient.stops.length === 0) return 'background: white;';

        try {
            const angle = gradient.angle ?? 90;
            const colorStops = gradient.stops
                .map(stop => `${stop.color} ${stop.position * 100}%`)
                .join(', ');
            return `background: linear-gradient(${angle}deg, ${colorStops});`;
        } catch {
            return 'background: white;';
        }
    }
}
