import type { ParsedSlide, SlideTransition } from '../types';
import type { SlideRenderer } from '../renderers/slide-renderer';
import { AnimationPlayer } from '../renderers/AnimationPlayer';

/**
 * PresentationMode — fullscreen slideshow viewer with presenter tools.
 *
 * Keyboard shortcuts (mirrors PowerPoint):
 *   F5 / Shift+F5       — start (handled by SlidesApp before opening)
 *   ArrowRight/Down / Space / PageDown / N — next slide / play next animation
 *   ArrowLeft/Up / Shift+Space / PageUp / P — previous slide
 *   Home / End          — first / last slide
 *   Escape              — exit
 *   S                   — toggle speaker notes
 *   Ctrl+P              — pen tool
 *   Ctrl+H              — highlighter tool
 *   Ctrl+E              — eraser (clear all drawings on current slide)
 *   Ctrl+L              — laser pointer
 *   Ctrl+T              — toggle timer
 *
 * Mobile: swipe left → next, swipe right → previous.
 */
export class PresentationMode {
  private overlay: HTMLElement | null = null;
  private slideArea: HTMLElement | null = null;
  private counterEl: HTMLElement | null = null;
  private currentIndex: number;

  private keydownHandler: ((e: KeyboardEvent) => void) | null = null;
  private fullscreenChangeHandler: (() => void) | null = null;

  /** Currently active animation player for the visible slide. */
  private animPlayer: AnimationPlayer | null = null;
  /** The entrance animation click-step that was most recently triggered (0 = auto-play on entry). */
  private animStepCurrent = 0;
  /** The emphasis animation click-step that was most recently triggered. */
  private emphasisStepCurrent = 0;
  /** Pending transition cleanup timer. */
  private transitionTimeout: ReturnType<typeof setTimeout> | null = null;

  private touchStartX = 0;
  private touchStartY = 0;
  /** Minimum horizontal swipe distance (px) to trigger navigation. */
  private static readonly SWIPE_THRESHOLD = 40;

  private notesOverlay: HTMLElement | null = null;
  private notesVisible = false;

  // ── Presenter Tools ──────────────────────────────────────────────────────
  private drawingCanvas: HTMLCanvasElement | null = null;
  private drawingContext: CanvasRenderingContext2D | null = null;
  private isDrawing = false;
  private currentTool: 'none' | 'pen' | 'highlighter' | 'laser' = 'none';
  private penColor = '#e74c3c'; // Red pen
  private highlighterColor = 'rgba(255, 235, 59, 0.4)'; // Semi-transparent yellow
  private penWidth = 3;
  private highlighterWidth = 20;
  private drawingsBySlide = new Map<number, ImageData>();
  private laserPointer: HTMLElement | null = null;
  private timerDisplay: HTMLElement | null = null;
  private toolbar: HTMLElement | null = null;
  private timerStartTime: number | null = null;
  private timerInterval: ReturnType<typeof setInterval> | null = null;
  private timerVisible = false;

  constructor(
    private readonly slides: ParsedSlide[],
    private readonly renderer: SlideRenderer,
    startIndex: number,
  ) {
    this.currentIndex = Math.max(0, Math.min(startIndex, slides.length - 1));
  }

  open(): void {
    if (this.overlay) return;

    this.overlay = document.createElement('div');
    this.overlay.className = 'presentation-overlay';
    this.overlay.setAttribute('role', 'dialog');
    this.overlay.setAttribute('aria-modal', 'true');
    this.overlay.setAttribute('aria-label', 'Presentation mode');
    this.overlay.tabIndex = -1;

    // Slide display area — container-type: size makes .slide use cq units
    this.slideArea = document.createElement('div');
    this.slideArea.className = 'presentation-slide-area';

    // Slide counter
    this.counterEl = document.createElement('div');
    this.counterEl.className = 'presentation-counter';
    this.counterEl.setAttribute('aria-live', 'polite');

    // Exit button
    const exitBtn = document.createElement('button');
    exitBtn.className = 'presentation-exit-btn';
    exitBtn.title = 'Exit presentation (Esc)';
    exitBtn.setAttribute('aria-label', 'Exit presentation');
    exitBtn.textContent = '✕';
    exitBtn.addEventListener('click', () => this.close());

    this.notesOverlay = document.createElement('div');
    this.notesOverlay.className = 'presentation-notes-overlay';
    this.notesOverlay.setAttribute('aria-live', 'polite');
    this.notesOverlay.hidden = true;

    // Drawing canvas for pen/highlighter
    this.drawingCanvas = document.createElement('canvas');
    this.drawingCanvas.className = 'presentation-drawing-canvas';
    this.drawingContext = this.drawingCanvas.getContext('2d');

    // Laser pointer
    this.laserPointer = document.createElement('div');
    this.laserPointer.className = 'presentation-laser-pointer';
    this.laserPointer.hidden = true;

    // Timer display
    this.timerDisplay = document.createElement('div');
    this.timerDisplay.className = 'presentation-timer';
    this.timerDisplay.hidden = true;

    // Presenter toolbar
    this.toolbar = this.createToolbar();

    this.overlay.appendChild(this.slideArea);
    this.overlay.appendChild(this.drawingCanvas);
    this.overlay.appendChild(this.laserPointer);
    this.overlay.appendChild(this.counterEl);
    this.overlay.appendChild(this.timerDisplay);
    this.overlay.appendChild(this.toolbar);
    this.overlay.appendChild(exitBtn);
    this.overlay.appendChild(this.notesOverlay);
    document.body.appendChild(this.overlay);

    this.renderCurrentSlide();
    this.setupDrawingCanvas();
    this.bindKeyboard();
    this.bindTouch();
    this.bindFullscreenChange();
    this.bindDrawingEvents();
    this.bindLaserPointer();

    document.documentElement.requestFullscreen?.().catch(() => {
      // Fullscreen may be blocked by the browser; presentation still works windowed.
    });

    // Focus the overlay so keyboard events are captured immediately
    this.overlay.focus();
  }

  close(): void {
    if (!this.overlay) return;
    const wasFullscreen = Boolean(document.fullscreenElement);
    this.stopTimer();
    this.cleanup();
    if (wasFullscreen) {
      document.exitFullscreen?.().catch(() => {});
    }
  }

  // ── Private helpers ────────────────────────────────────────────────────────

  private cleanup(): void {
    if (this.transitionTimeout) {
      clearTimeout(this.transitionTimeout);
      this.transitionTimeout = null;
    }
    if (this.timerInterval) {
      clearInterval(this.timerInterval);
      this.timerInterval = null;
    }
    if (this.keydownHandler) {
      document.removeEventListener('keydown', this.keydownHandler);
      this.keydownHandler = null;
    }
    if (this.fullscreenChangeHandler) {
      document.removeEventListener('fullscreenchange', this.fullscreenChangeHandler);
      this.fullscreenChangeHandler = null;
    }
    this.overlay?.remove();
    this.overlay = null;
    this.slideArea = null;
    this.counterEl = null;
    this.animPlayer = null;
    this.notesOverlay = null;
    this.notesVisible = false;
    this.drawingCanvas = null;
    this.drawingContext = null;
    this.laserPointer = null;
    this.timerDisplay = null;
    this.toolbar = null;
    this.drawingsBySlide.clear();
  }

  /** Renders the current slide on first open, without a transition. */
  private renderCurrentSlide(): void {
    if (!this.slideArea || !this.counterEl) return;
    const slide = this.slides[this.currentIndex];
    if (!slide) return;
    this.slideArea.innerHTML = this.renderer.createSlideHTML(slide, false);
    this.counterEl.textContent = `${this.currentIndex + 1} / ${this.slides.length}`;
    this.setupAnimations(slide);
    this.updateNotesOverlay();
  }

  private updateNotesOverlay(): void {
    if (!this.notesOverlay) return;
    const slide = this.slides[this.currentIndex];
    const notes = slide?.speakerNotes ?? '';
    this.notesOverlay.textContent = notes;
    if (!notes) {
      this.notesOverlay.hidden = true;
    } else {
      this.notesOverlay.hidden = !this.notesVisible;
    }
  }

  private toggleNotes(): void {
    if (!this.notesOverlay) return;
    const slide = this.slides[this.currentIndex];
    if (!(slide?.speakerNotes)) return;
    this.notesVisible = !this.notesVisible;
    this.notesOverlay.hidden = !this.notesVisible;
  }

  /**
   * Advance forward:
   * 1. Play the next entrance animation step if more remain.
   * 2. Then play the next emphasis animation step if more remain.
   * 3. Otherwise trigger exit animations and navigate to the next slide.
   */
  private advanceForward(): void {
    // 1. Entrance animations take priority
    if (this.animPlayer && this.animStepCurrent < this.animPlayer.totalClickSteps) {
      this.animStepCurrent++;
      if (this.slideArea) this.animPlayer.playStep(this.animStepCurrent);
      return;
    }
    // 2. Emphasis animations
    if (this.animPlayer?.hasEmphasisAnimations &&
        this.emphasisStepCurrent < this.animPlayer.totalEmphasisSteps) {
      this.emphasisStepCurrent++;
      if (this.slideArea) this.animPlayer.playEmphasis(this.emphasisStepCurrent);
      return;
    }
    // 3. Navigate to next slide — play exit animations first if any
    if (this.currentIndex + 1 < this.slides.length) {
      if (this.animPlayer?.hasExitAnimations && this.slideArea) {
        const exitDur = this.animPlayer.playExit();
        setTimeout(() => {
          this.currentIndex++;
          this.renderWithTransition('forward');
        }, exitDur > 0 ? exitDur : 0);
      } else {
        this.currentIndex++;
        this.renderWithTransition('forward');
      }
    }
  }

  /** Navigate backward, always jumping a full slide (skip animation steps). */
  private advanceBackward(): void {
    if (this.currentIndex - 1 >= 0) {
      this.currentIndex--;
      this.renderWithTransition('backward');
    }
  }

  private jumpTo(index: number): void {
    const clamped = Math.max(0, Math.min(this.slides.length - 1, index));
    this.currentIndex = clamped;
    this.renderWithTransition('forward');
  }

  /**
   * Render the current slide, applying a CSS slide-transition animation to make
   * the outgoing slide leave and the incoming slide enter.
   */
  private renderWithTransition(direction: 'forward' | 'backward'): void {
    if (!this.slideArea || !this.counterEl) return;
    
    // Save current slide's drawings before transitioning
    this.saveCurrentDrawing();
    
    const slide = this.slides[this.currentIndex];
    if (!slide) return;

    this.counterEl.textContent = `${this.currentIndex + 1} / ${this.slides.length}`;

    // Cancel any in-flight transition first
    if (this.transitionTimeout) {
      clearTimeout(this.transitionTimeout);
      this.transitionTimeout = null;
      const pending = this.slideArea.querySelector('.ppt-slide-in');
      if (pending) this.slideArea.innerHTML = pending.innerHTML;
    }

    const newHTML = this.renderer.createSlideHTML(slide, false);
    const transition = slide.transition;
    const hasExistingContent = this.slideArea.children.length > 0;

    if (!transition || transition.type === 'none' || !hasExistingContent) {
      this.slideArea.innerHTML = newHTML;
      this.setupAnimations(slide);
      this.updateNotesOverlay();
      this.restoreCurrentDrawing();
      return;
    }

    const dur = Math.max(150, Math.min(transition.duration, 1500));

    const outgoing = document.createElement('div');
    outgoing.className = 'ppt-slide-out';
    outgoing.innerHTML = this.slideArea.innerHTML;

    const incoming = document.createElement('div');
    incoming.className = 'ppt-slide-in';
    incoming.innerHTML = newHTML;

    this.slideArea.innerHTML = '';
    this.slideArea.appendChild(outgoing);
    this.slideArea.appendChild(incoming);

    const [outAnim, inAnim] = this.getTransitionAnims(transition, direction);
    outgoing.style.animation = `${outAnim} ${dur}ms ease-in-out both`;
    incoming.style.animation = `${inAnim} ${dur}ms ease-in-out both`;

    this.transitionTimeout = setTimeout(() => {
      if (this.slideArea) {
        this.slideArea.innerHTML = newHTML;
        this.setupAnimations(slide);
      }
      this.transitionTimeout = null;
      this.updateNotesOverlay();
      this.restoreCurrentDrawing();
    }, dur + 50); // +50 ms to buffer the final frame
  }

  /**
   * Returns [outgoing-animation-name, incoming-animation-name] for a given
   * transition type and navigation direction.
   */
  private getTransitionAnims(
    t: SlideTransition,
    dir: 'forward' | 'backward',
  ): [string, string] {
    const d = t.direction ?? (dir === 'forward' ? 'l' : 'r');

    switch (t.type) {
      case 'push':
      case 'cover': {
        const map: Record<string, [string, string]> = {
          l: ['ppt-slide-out-left',  'ppt-slide-in-right'],
          r: ['ppt-slide-out-right', 'ppt-slide-in-left'],
          u: ['ppt-slide-out-up',    'ppt-slide-in-down'],
          d: ['ppt-slide-out-down',  'ppt-slide-in-up'],
        };
        return map[d] ?? ['ppt-fade-out', 'ppt-fade-in'];
      }
      case 'zoom':
        return dir === 'forward'
          ? ['ppt-fade-out', 'ppt-zoom-in']
          : ['ppt-zoom-out', 'ppt-fade-in'];
      case 'fade':
      default:
        return ['ppt-fade-out', 'ppt-fade-in'];
    }
  }

  /**
   * Creates an AnimationPlayer for the current slide, hides entrance-animated
   * shapes, and immediately plays step 0 (auto-play on slide entry).
   */
  private setupAnimations(slide: ParsedSlide): void {
    const anims = slide.animations ?? [];
    this.animPlayer = anims.length > 0 ? new AnimationPlayer(anims) : null;
    this.animStepCurrent = 0;
    this.emphasisStepCurrent = 0;

    if (this.animPlayer && this.slideArea) {
      this.animPlayer.prepare(this.slideArea);
      // Step 0 = plays automatically as the slide enters
      this.animPlayer.playStep(0);
    }
  }

  private navigateTo(index: number): void {
    const clamped = Math.max(0, Math.min(this.slides.length - 1, index));
    if (clamped === this.currentIndex) return;
    this.currentIndex = clamped;
    this.renderWithTransition('forward');
  }

  private bindKeyboard(): void {
    this.keydownHandler = (e: KeyboardEvent) => {
      // Presenter tools (with Ctrl modifier)
      if (e.ctrlKey || e.metaKey) {
        switch (e.key.toLowerCase()) {
          case 'p':
            e.preventDefault();
            this.setTool('pen');
            return;
          case 'h':
            e.preventDefault();
            this.setTool('highlighter');
            return;
          case 'e':
            e.preventDefault();
            this.clearDrawing();
            return;
          case 'l':
            e.preventDefault();
            this.setTool('laser');
            return;
          case 't':
            e.preventDefault();
            this.toggleTimer();
            return;
        }
      }

      // Navigation and other shortcuts
      switch (e.key) {
        case 'ArrowRight':
        case 'ArrowDown':
        case 'PageDown':
        case 'n':
        case 'N':
          e.preventDefault();
          this.advanceForward();
          break;

        case 'ArrowLeft':
        case 'ArrowUp':
        case 'PageUp':
        case 'p':
        case 'P':
          e.preventDefault();
          this.advanceBackward();
          break;

        case ' ':
          e.preventDefault();
          if (e.shiftKey) {
            this.advanceBackward();
          } else {
            this.advanceForward();
          }
          break;

        case 'Home':
          e.preventDefault();
          this.jumpTo(0);
          break;

        case 'End':
          e.preventDefault();
          this.jumpTo(this.slides.length - 1);
          break;

        case 's':
        case 'S':
          e.preventDefault();
          this.toggleNotes();
          break;

        case 'Escape':
          e.preventDefault();
          if (this.currentTool !== 'none') {
            this.setTool('none');
          } else {
            this.close();
          }
          break;
      }
    };
    document.addEventListener('keydown', this.keydownHandler);
  }

  private bindTouch(): void {
    if (!this.overlay) return;

    this.overlay.addEventListener('touchstart', (e: TouchEvent) => {
      if (e.touches.length !== 1) return;
      this.touchStartX = e.touches[0].clientX;
      this.touchStartY = e.touches[0].clientY;
    }, { passive: true });

    this.overlay.addEventListener('touchend', (e: TouchEvent) => {
      if (e.changedTouches.length !== 1) return;
      const dx = e.changedTouches[0].clientX - this.touchStartX;
      const dy = e.changedTouches[0].clientY - this.touchStartY;

      // Ignore small or mostly-vertical movements
      if (Math.abs(dx) < PresentationMode.SWIPE_THRESHOLD || Math.abs(dy) > Math.abs(dx)) return;

      if (dx < 0) {
        this.advanceForward(); // swipe left → next
      } else {
        this.advanceBackward(); // swipe right → previous
      }
    }, { passive: true });
  }

  private bindFullscreenChange(): void {
    this.fullscreenChangeHandler = () => {
      // User exited fullscreen via browser UI (e.g. pressing Escape in some browsers)
      if (!document.fullscreenElement && this.overlay) {
        this.cleanup();
      }
    };
    document.addEventListener('fullscreenchange', this.fullscreenChangeHandler);
  }

  // ── Presenter Tools ────────────────────────────────────────────────────────

  private createToolbar(): HTMLElement {
    const toolbar = document.createElement('div');
    toolbar.className = 'presentation-toolbar';

    const tools = [
      { icon: '🖊️', title: 'Pen (Ctrl+P)', action: () => this.setTool('pen'), id: 'pen' },
      { icon: '🖍️', title: 'Highlighter (Ctrl+H)', action: () => this.setTool('highlighter'), id: 'highlighter' },
      { icon: '🔴', title: 'Laser Pointer (Ctrl+L)', action: () => this.setTool('laser'), id: 'laser' },
      { icon: '🧹', title: 'Clear Drawings (Ctrl+E)', action: () => this.clearDrawing(), id: 'eraser' },
      { icon: '⏱️', title: 'Toggle Timer (Ctrl+T)', action: () => this.toggleTimer(), id: 'timer' },
    ];

    tools.forEach(tool => {
      const btn = document.createElement('button');
      btn.className = 'presentation-tool-btn';
      btn.dataset.tool = tool.id;
      btn.textContent = tool.icon;
      btn.title = tool.title;
      btn.setAttribute('aria-label', tool.title);
      btn.addEventListener('click', tool.action);
      toolbar.appendChild(btn);
    });

    return toolbar;
  }

  private setTool(tool: 'none' | 'pen' | 'highlighter' | 'laser'): void {
    this.currentTool = tool;
    
    // Update cursor
    if (this.overlay) {
      this.overlay.style.cursor = tool === 'none' ? 'none' : 
                                   tool === 'laser' ? 'none' : 'crosshair';
    }

    // Show/hide laser pointer
    if (this.laserPointer) {
      this.laserPointer.hidden = tool !== 'laser';
    }

    // Update toolbar button states
    if (this.toolbar) {
      this.toolbar.querySelectorAll('.presentation-tool-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tool === tool);
      });
    }
  }

  private setupDrawingCanvas(): void {
    if (!this.drawingCanvas || !this.overlay) return;

    // Match canvas size to overlay
    const resizeCanvas = () => {
      if (!this.drawingCanvas || !this.overlay) return;
      const rect = this.overlay.getBoundingClientRect();
      this.drawingCanvas.width = rect.width;
      this.drawingCanvas.height = rect.height;
      this.restoreCurrentDrawing();
    };

    resizeCanvas();
    window.addEventListener('resize', resizeCanvas);
  }

  private bindDrawingEvents(): void {
    if (!this.drawingCanvas) return;

    const startDrawing = (x: number, y: number) => {
      if (this.currentTool !== 'pen' && this.currentTool !== 'highlighter') return;
      this.isDrawing = true;
      if (this.drawingContext) {
        this.drawingContext.beginPath();
        this.drawingContext.moveTo(x, y);
      }
    };

    const draw = (x: number, y: number) => {
      if (!this.isDrawing || !this.drawingContext) return;
      
      const ctx = this.drawingContext;
      ctx.lineTo(x, y);
      ctx.strokeStyle = this.currentTool === 'pen' ? this.penColor : this.highlighterColor;
      ctx.lineWidth = this.currentTool === 'pen' ? this.penWidth : this.highlighterWidth;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      
      if (this.currentTool === 'highlighter') {
        ctx.globalAlpha = 0.4;
      } else {
        ctx.globalAlpha = 1;
      }
      
      ctx.stroke();
    };

    const stopDrawing = () => {
      if (this.isDrawing) {
        this.isDrawing = false;
        this.saveCurrentDrawing();
      }
    };

    // Mouse events
    this.drawingCanvas.addEventListener('mousedown', (e: MouseEvent) => {
      startDrawing(e.clientX, e.clientY);
    });

    this.drawingCanvas.addEventListener('mousemove', (e: MouseEvent) => {
      draw(e.clientX, e.clientY);
    });

    this.drawingCanvas.addEventListener('mouseup', stopDrawing);
    this.drawingCanvas.addEventListener('mouseleave', stopDrawing);

    // Touch events
    this.drawingCanvas.addEventListener('touchstart', (e: TouchEvent) => {
      if (e.touches.length === 1) {
        e.preventDefault();
        const touch = e.touches[0];
        startDrawing(touch.clientX, touch.clientY);
      }
    });

    this.drawingCanvas.addEventListener('touchmove', (e: TouchEvent) => {
      if (e.touches.length === 1) {
        e.preventDefault();
        const touch = e.touches[0];
        draw(touch.clientX, touch.clientY);
      }
    });

    this.drawingCanvas.addEventListener('touchend', (e: TouchEvent) => {
      e.preventDefault();
      stopDrawing();
    });
  }

  private bindLaserPointer(): void {
    if (!this.overlay || !this.laserPointer) return;

    this.overlay.addEventListener('mousemove', (e: MouseEvent) => {
      if (this.currentTool === 'laser' && this.laserPointer) {
        this.laserPointer.style.left = e.clientX + 'px';
        this.laserPointer.style.top = e.clientY + 'px';
      }
    });
  }

  private saveCurrentDrawing(): void {
    if (!this.drawingContext || !this.drawingCanvas) return;
    const imageData = this.drawingContext.getImageData(
      0, 0, this.drawingCanvas.width, this.drawingCanvas.height
    );
    
    // Only save if there's actual drawing content
    const hasContent = imageData.data.some(byte => byte !== 0);
    if (hasContent) {
      this.drawingsBySlide.set(this.currentIndex, imageData);
    }
  }

  private restoreCurrentDrawing(): void {
    if (!this.drawingContext || !this.drawingCanvas) return;
    
    // Clear the canvas first
    this.drawingContext.clearRect(0, 0, this.drawingCanvas.width, this.drawingCanvas.height);
    
    // Restore drawing if it exists
    const saved = this.drawingsBySlide.get(this.currentIndex);
    if (saved) {
      this.drawingContext.putImageData(saved, 0, 0);
    }
  }

  private clearDrawing(): void {
    if (!this.drawingContext || !this.drawingCanvas) return;
    this.drawingContext.clearRect(0, 0, this.drawingCanvas.width, this.drawingCanvas.height);
    this.drawingsBySlide.delete(this.currentIndex);
    this.setTool('none');
  }

  private toggleTimer(): void {
    this.timerVisible = !this.timerVisible;
    
    if (this.timerDisplay) {
      this.timerDisplay.hidden = !this.timerVisible;
    }

    if (this.timerVisible && !this.timerStartTime) {
      this.startTimer();
    } else if (!this.timerVisible) {
      this.stopTimer();
    }
  }

  private startTimer(): void {
    this.timerStartTime = Date.now();
    this.updateTimerDisplay();
    
    this.timerInterval = setInterval(() => {
      this.updateTimerDisplay();
    }, 1000);
  }

  private stopTimer(): void {
    if (this.timerInterval) {
      clearInterval(this.timerInterval);
      this.timerInterval = null;
    }
    this.timerStartTime = null;
  }

  private updateTimerDisplay(): void {
    if (!this.timerDisplay || !this.timerStartTime) return;

    const elapsed = Date.now() - this.timerStartTime;
    const seconds = Math.floor(elapsed / 1000) % 60;
    const minutes = Math.floor(elapsed / 60000);
    
    const now = new Date();
    const hours = now.getHours();
    const mins = now.getMinutes();
    const ampm = hours >= 12 ? 'PM' : 'AM';
    const displayHours = hours % 12 || 12;
    
    this.timerDisplay.innerHTML = `
      <div class="timer-elapsed">${minutes.toString().padStart(2, '0')}:${seconds.toString().padStart(2, '0')}</div>
      <div class="timer-clock">${displayHours}:${mins.toString().padStart(2, '0')} ${ampm}</div>
    `;
  }
}
