import { ThemeManager } from './ThemeManager';
import { FileUploader, FileType } from './FileUploader';
import { StatusOverlay } from './StatusOverlay';
import { ViewportProfileManager } from './ViewportProfileManager';
import { HamburgerMenu } from './HamburgerMenu';

/**
 * Hooks passed to each viewer after mount so it can wire itself into the
 * app-header hamburger menu (edit toggle + save).
 */
export interface AppShellHooks {
  /**
   * Register viewer capabilities and action handlers.
   * Call this once inside `attachShell`.
   */
  register(opts: {
    hasEdit?: boolean;
    hasSave?: boolean;
    hasPrint?: boolean;
    hasPresent?: boolean;
    onEditToggle?: () => void;
    onSave?: () => void;
    onUndo?: () => void;
    onRedo?: () => void;
    onPrint?: () => void;
    onPresent?: () => void;
  }): void;
  /** Sync the hamburger menu's edit-mode indicator from the viewer side. */
  syncEditMode(enabled: boolean): void;
}

export interface ViewerModule {
  mount(container: HTMLElement, file: File): Promise<void>;
  mountNewDocument?(container: HTMLElement): Promise<void>;
  unmount(): void;
  /** Called after mount/mountNewDocument to inject shell interop hooks. */
  attachShell?(hooks: AppShellHooks): void;
}

export type ViewerFactory = (statusOverlay: StatusOverlay) => ViewerModule;

/**
 * AppShell is the top-level UI: header, welcome/upload screen, and viewer container.
 * It routes to the correct viewer module based on file type.
 */
export class AppShell {
  private readonly rootElement: HTMLElement;
  private readonly themeManager: ThemeManager;
  private readonly viewportManager: ViewportProfileManager;
  private readonly statusOverlay: StatusOverlay;

  private headerEl!: HTMLElement;
  private fileNameEl!: HTMLElement;
  private fileTypeEl!: HTMLElement;
  private viewerContainer!: HTMLElement;
  private welcomeWrapper!: HTMLElement;
  private backButton!: HTMLElement;
  private openFileInput!: HTMLInputElement;
  private hamburgerMenu!: HamburgerMenu;

  private fileUploader!: FileUploader;
  private activeViewer: ViewerModule | null = null;
  private viewerEditHandler: (() => void) | null = null;
  private viewerSaveHandler: (() => void) | null = null;
  private viewerUndoHandler: (() => void) | null = null;
  private viewerRedoHandler: (() => void) | null = null;
  private viewerPrintHandler: (() => void) | null = null;
  private viewerPresentHandler: (() => void) | null = null;
  private mobileFilenameBar!: HTMLElement;
  private mobileFileTypeEl!: HTMLElement;
  private mobileFileNameEl!: HTMLElement;

  private viewerFactories = new Map<string, ViewerFactory>();

  constructor(rootElement: HTMLElement) {
    this.rootElement = rootElement;
    this.themeManager = new ThemeManager();
    this.statusOverlay = new StatusOverlay();
    this.viewportManager = new ViewportProfileManager(rootElement);

    this.buildLayout();
    this.themeManager.initialize(this.rootElement.querySelector('.theme-toggle') as HTMLElement);
    this.viewportManager.start();
  }

  registerViewer(extensions: string[], factory: ViewerFactory): void {
    for (const ext of extensions) {
      this.viewerFactories.set(ext.toLowerCase(), factory);
    }
  }

  private buildLayout(): void {
    this.rootElement.className = 'app-container';
    this.rootElement.innerHTML = '';

    // Header
    this.headerEl = document.createElement('header');
    this.headerEl.className = 'app-header';
    this.headerEl.innerHTML = `
      <div class="header-left">
        <button class="btn-icon back-btn hidden" title="Back to home">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
            <polyline points="15 18 9 12 15 6"/>
          </svg>
        </button>
        <div class="header-logo">
          <div class="logo-icon">W</div>
          <span class="logo-text">WorkSuite</span>
        </div>
      </div>
      <div class="header-center">
        <span class="header-filetype hidden" data-type=""></span>
        <span class="header-filename"></span>
      </div>
      <div class="header-right">
        <input type="file" class="open-file-input" style="display:none" accept=".docx,.dotx,.pptx,.xlsx,.xls,.csv">
        <button class="theme-toggle btn-icon" title="Toggle theme"></button>
      </div>
    `;
    this.rootElement.appendChild(this.headerEl);

    this.backButton = this.headerEl.querySelector('.back-btn') as HTMLElement;
    this.openFileInput = this.headerEl.querySelector('.open-file-input') as HTMLInputElement;
    this.fileNameEl = this.headerEl.querySelector('.header-filename') as HTMLElement;
    this.fileTypeEl = this.headerEl.querySelector('.header-filetype') as HTMLElement;

    // Hamburger menu — inserted into header-right before the theme toggle
    this.hamburgerMenu = new HamburgerMenu();
    const headerRight = this.headerEl.querySelector('.header-right') as HTMLElement;
    headerRight.insertBefore(this.hamburgerMenu.element, headerRight.querySelector('.theme-toggle'));

    // Main content area
    const main = document.createElement('main');
    main.style.flex = '1';
    main.style.display = 'flex';
    main.style.flexDirection = 'column';
    main.style.overflow = 'hidden';
    main.style.minHeight = '0';

    // Mobile filename bar — shown below header on small screens when a file is open
    this.mobileFilenameBar = document.createElement('div');
    this.mobileFilenameBar.className = 'mobile-filename-bar hidden';
    this.mobileFileTypeEl = document.createElement('span');
    this.mobileFileTypeEl.className = 'header-filetype';
    this.mobileFileNameEl = document.createElement('span');
    this.mobileFileNameEl.className = 'header-filename';
    this.mobileFilenameBar.appendChild(this.mobileFileTypeEl);
    this.mobileFilenameBar.appendChild(this.mobileFileNameEl);
    main.appendChild(this.mobileFilenameBar);

    // Welcome wrapper (holds the FileUploader)
    this.welcomeWrapper = document.createElement('div');
    this.welcomeWrapper.style.flex = '1';
    this.welcomeWrapper.style.display = 'flex';
    this.welcomeWrapper.style.flexDirection = 'column';
    main.appendChild(this.welcomeWrapper);

    // Viewer container (hidden initially)
    this.viewerContainer = document.createElement('div');
    this.viewerContainer.className = 'viewer-container hidden';
    main.appendChild(this.viewerContainer);

    this.rootElement.appendChild(main);

    // FileUploader
    this.fileUploader = new FileUploader(
      this.welcomeWrapper,
      (file, type) => this.handleFileOpen(file, type),
      (type) => this.handleCreateNew(type),
    );

    this.bindEvents();
  }

  private bindEvents(): void {
    this.backButton.addEventListener('click', () => this.navigateHome());

    this.openFileInput.addEventListener('change', () => {
      const file = this.openFileInput.files?.[0];
      if (file) {
        const ext = file.name.toLowerCase().split('.').pop() as FileType;
        this.handleFileOpen(file, ext);
      }
      this.openFileInput.value = '';
    });

    // Global keyboard shortcuts
    document.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === 'o') {
        e.preventDefault();
        this.openFileInput.click();
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'z' && !e.shiftKey) {
        if (this.viewerUndoHandler) {
          e.preventDefault();
          this.viewerUndoHandler();
        }
      }
      if ((e.ctrlKey || e.metaKey) && (e.key === 'y' || (e.key === 'z' && e.shiftKey))) {
        if (this.viewerRedoHandler) {
          e.preventDefault();
          this.viewerRedoHandler();
        }
      }
    });
  }

  /** Open a file programmatically (e.g. from the Electron desktop layer). */
  async openFile(file: File): Promise<void> {
    const ext = file.name.toLowerCase().split('.').pop() as FileType;
    await this.handleFileOpen(file, ext);
  }

  private async handleFileOpen(file: File, type: FileType): Promise<void> {
    const factory = this.viewerFactories.get(type);
    if (!factory) {
      alert(`No viewer registered for .${type} files.`);
      return;
    }

    // Cleanup existing viewer
    if (this.activeViewer) {
      this.activeViewer.unmount();
      this.activeViewer = null;
    }
    this.viewerContainer.innerHTML = '';

    // Show viewer state
    this.showViewerMode(file.name, type);

    // Create and mount viewer
    const viewer = factory(this.statusOverlay);
    this.activeViewer = viewer;

    try {
      this.statusOverlay.show(`Opening ${file.name}...`);
      await viewer.mount(this.viewerContainer, file);
      viewer.attachShell?.(this.createShellHooks());
    } catch (err) {
      console.error('Failed to open file:', err);
      alert(`Failed to open file: ${(err as Error).message}`);
      this.navigateHome();
    } finally {
      this.statusOverlay.hide();
    }
  }

  private async handleCreateNew(type: 'docx' | 'xlsx' | 'pptx'): Promise<void> {
    const ext = type;
    const factory = this.viewerFactories.get(ext);
    if (!factory) return;

    if (this.activeViewer) {
      this.activeViewer.unmount();
      this.activeViewer = null;
    }
    this.viewerContainer.innerHTML = '';

    const defaultName = type === 'docx' ? 'Untitled.docx' : type === 'pptx' ? 'New Presentation.pptx' : 'New Workbook.xlsx';
    this.showViewerMode(defaultName, type);

    const viewer = factory(this.statusOverlay);
    this.activeViewer = viewer;

    try {
      if (viewer.mountNewDocument) {
        await viewer.mountNewDocument(this.viewerContainer);
        viewer.attachShell?.(this.createShellHooks());
      }
    } catch (err) {
      console.error('Failed to create new document:', err);
      this.navigateHome();
    }
  }

  private createShellHooks(): AppShellHooks {
    // Reset viewer handlers whenever a new file is mounted
    this.viewerEditHandler = null;
    this.viewerSaveHandler = null;
    this.viewerUndoHandler = null;
    this.viewerRedoHandler = null;
    this.viewerPrintHandler = null;
    this.viewerPresentHandler = null;

    return {
      register: ({ hasEdit = false, hasSave = false, hasPrint = false, hasPresent = false, onEditToggle, onSave, onUndo, onRedo, onPrint, onPresent } = {}) => {
        this.viewerEditHandler = onEditToggle ?? null;
        this.viewerSaveHandler = onSave ?? null;
        this.viewerUndoHandler = onUndo ?? null;
        this.viewerRedoHandler = onRedo ?? null;
        this.viewerPrintHandler = onPrint ?? null;
        this.viewerPresentHandler = onPresent ?? null;
        this.hamburgerMenu.configure({
          hasEdit,
          hasSave,
          hasPrint,
          hasPresent,
          onEditToggle: () => this.viewerEditHandler?.(),
          onSave: () => this.viewerSaveHandler?.(),
          onOpen: () => this.openFileInput.click(),
          onPrint: () => this.viewerPrintHandler?.(),
          onPresent: () => this.viewerPresentHandler?.(),
        });
      },
      syncEditMode: (enabled) => {
        this.hamburgerMenu.setEditMode(enabled);
      },
    };
  }

  private showViewerMode(filename: string, type: string): void {
    this.fileUploader.hide();
    this.welcomeWrapper.classList.add('hidden');
    this.viewerContainer.classList.remove('hidden');
    this.backButton.classList.remove('hidden');

    // Desktop header center
    this.fileNameEl.textContent = filename;
    this.fileTypeEl.textContent = `.${type}`;
    this.fileTypeEl.setAttribute('data-type', type);
    this.fileTypeEl.classList.remove('hidden');

    // Mobile filename bar (visible via CSS on ≤767px)
    this.mobileFileNameEl.textContent = filename;
    this.mobileFileTypeEl.textContent = `.${type}`;
    this.mobileFileTypeEl.setAttribute('data-type', type);
    this.mobileFilenameBar.classList.remove('hidden');
  }

  navigateHome(): void {
    if (this.activeViewer) {
      this.activeViewer.unmount();
      this.activeViewer = null;
    }
    this.viewerEditHandler = null;
    this.viewerSaveHandler = null;
    this.viewerUndoHandler = null;
    this.viewerRedoHandler = null;
    this.viewerPrintHandler = null;
    this.viewerPresentHandler = null;
    this.hamburgerMenu.clearConfig();
    this.viewerContainer.innerHTML = '';
    this.viewerContainer.classList.add('hidden');
    this.welcomeWrapper.classList.remove('hidden');
    this.backButton.classList.add('hidden');
    this.fileNameEl.textContent = '';
    this.fileTypeEl.classList.add('hidden');
    this.mobileFilenameBar.classList.add('hidden');
    this.mobileFileNameEl.textContent = '';
    this.fileUploader.show();
  }

  getStatusOverlay(): StatusOverlay {
    return this.statusOverlay;
  }
}
