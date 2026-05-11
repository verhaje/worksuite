import type { SlideRenderer } from '../renderers/slide-renderer';
import type { ParsedSlide } from '../types';

/** Manages slide display, thumbnail rendering, and navigation controls */
export class SlideNavigator {
    private slides: ParsedSlide[] = [];
    private currentSlideIndex = 0;
    private readonly renderer: SlideRenderer;

    private readonly thumbnailList: HTMLElement | null;
    private readonly slideContent: HTMLElement | null;
    private readonly slideCounter: HTMLElement | null;
    private readonly slideNumberInput: HTMLInputElement | null;
    private readonly prevBtn: HTMLButtonElement | null;
    private readonly nextBtn: HTMLButtonElement | null;
    private readonly firstBtn: HTMLButtonElement | null;
    private readonly lastBtn: HTMLButtonElement | null;

    constructor(renderer: SlideRenderer) {
        this.renderer = renderer;

        this.thumbnailList = document.getElementById('thumbnail-list');
        this.slideContent = document.getElementById('slide-content');
        this.slideCounter = document.getElementById('slide-counter');
        this.slideNumberInput = document.getElementById('slide-number-input') as HTMLInputElement | null;

        this.prevBtn = document.getElementById('prev-btn') as HTMLButtonElement | null;
        this.nextBtn = document.getElementById('next-btn') as HTMLButtonElement | null;
        this.firstBtn = document.getElementById('first-btn') as HTMLButtonElement | null;
        this.lastBtn = document.getElementById('last-btn') as HTMLButtonElement | null;

        this.bindEvents();
    }

    private bindEvents(): void {
        this.prevBtn?.addEventListener('click', () => this.navigate(-1));
        this.nextBtn?.addEventListener('click', () => this.navigate(1));
        this.firstBtn?.addEventListener('click', () => this.displaySlide(0));
        this.lastBtn?.addEventListener('click', () => this.displaySlide(this.slides.length - 1));

        this.slideNumberInput?.addEventListener('change', (e) => {
            const input = e.target as HTMLInputElement;
            const num = parseInt(input.value, 10);
            if (num >= 1 && num <= this.slides.length) {
                this.displaySlide(num - 1);
            } else {
                input.value = String(this.currentSlideIndex + 1);
            }
        });

        this.slideNumberInput?.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
                (e.target as HTMLInputElement).blur();
            }
        });
    }

    setSlides(slides: ParsedSlide[]): void {
        this.slides = slides;
        this.currentSlideIndex = 0;
    }

    displaySlide(index: number): void {
        if (index < 0 || index >= this.slides.length) return;

        this.currentSlideIndex = index;
        const slide = this.slides[index];

        const thumbnails = this.thumbnailList?.querySelectorAll('.thumbnail');
        thumbnails?.forEach((thumb, i) => {
            thumb.classList.toggle('active', i === index);
        });

        if (thumbnails?.[index]) {
            thumbnails[index].scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }

        if (this.slideContent) {
            this.slideContent.innerHTML = this.renderer.createSlideHTML(slide);
        }

        this.updateNavigation();
    }

    navigate(direction: number): void {
        const newIndex = this.currentSlideIndex + direction;
        if (newIndex >= 0 && newIndex < this.slides.length) {
            this.displaySlide(newIndex);
        }
    }

    renderThumbnails(): void {
        if (!this.thumbnailList) return;

        this.thumbnailList.innerHTML = '';

        this.slides.forEach((slide, index) => {
            const thumbnail = this.renderer.createThumbnail(slide, index, (i) => this.displaySlide(i));
            this.thumbnailList!.appendChild(thumbnail);
        });

        if (this.slides.length > 0) {
            (this.thumbnailList.children[0] as HTMLElement).classList.add('active');
        }

        if (this.slideNumberInput) {
            this.slideNumberInput.max = String(this.slides.length);
        }
    }

    updateNavigation(): void {
        const total = this.slides.length;
        const current = this.currentSlideIndex + 1;

        if (this.slideCounter) {
            this.slideCounter.textContent = `Slide ${current} of ${total}`;
        }

        if (this.slideNumberInput) {
            this.slideNumberInput.value = String(current);
        }

        if (this.prevBtn) this.prevBtn.disabled = this.currentSlideIndex === 0;
        if (this.nextBtn) this.nextBtn.disabled = this.currentSlideIndex === total - 1;
        if (this.firstBtn) this.firstBtn.disabled = this.currentSlideIndex === 0;
        if (this.lastBtn) this.lastBtn.disabled = this.currentSlideIndex === total - 1;
    }

    getCurrentSlideIndex(): number {
        return this.currentSlideIndex;
    }

    getSlideCount(): number {
        return this.slides.length;
    }
}
