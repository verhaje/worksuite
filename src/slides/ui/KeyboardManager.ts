import type { SlideNavigator } from './SlideNavigator';

/** Handles keyboard navigation for the slide viewer */
export class KeyboardManager {
    private readonly navigator: SlideNavigator;

    constructor(navigator: SlideNavigator) {
        this.navigator = navigator;
        this.bindKeyboardEvents();
    }

    private bindKeyboardEvents(): void {
        document.addEventListener('keydown', (e) => this.handleKeyDown(e));
    }

    private handleKeyDown(e: KeyboardEvent): void {
        if (this.navigator.getSlideCount() === 0) return;

        if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', ' '].includes(e.key)) {
            e.preventDefault();
        }

        switch (e.key) {
            case 'ArrowLeft':
            case 'ArrowUp':
                this.navigator.navigate(-1);
                break;
            case 'ArrowRight':
            case 'ArrowDown':
            case ' ':
                this.navigator.navigate(1);
                break;
            case 'Home':
                this.navigator.displaySlide(0);
                break;
            case 'End':
                this.navigator.displaySlide(this.navigator.getSlideCount() - 1);
                break;
        }
    }
}
