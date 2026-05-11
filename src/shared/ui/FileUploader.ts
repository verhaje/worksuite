export type FileType = 'docx' | 'dotx' | 'pptx' | 'xlsx' | 'xls' | 'csv';

const ACCEPTED_EXTENSIONS: FileType[] = ['docx', 'dotx', 'pptx', 'xlsx', 'xls', 'csv'];

const ACCEPT_STRING = ACCEPTED_EXTENSIONS.map(ext => `.${ext}`).join(',');

/**
 * Unified file uploader with drag-drop and browse support for all Office formats.
 */
export class FileUploader {
  private readonly container: HTMLElement;
  private readonly dropZone: HTMLElement;
  private readonly fileInput: HTMLInputElement;

  constructor(
    parentElement: HTMLElement,
    private readonly onFileSelected: (file: File, type: FileType) => void,
    private readonly onCreateNew?: (type: 'docx' | 'xlsx' | 'pptx') => void,
  ) {
    this.container = document.createElement('div');
    this.container.className = 'welcome-screen';

    this.fileInput = document.createElement('input');
    this.fileInput.type = 'file';
    this.fileInput.accept = ACCEPT_STRING;
    this.fileInput.style.display = 'none';

    this.dropZone = document.createElement('div');
    this.dropZone.className = 'upload-zone';

    this.container.innerHTML = `
      <div class="welcome-container">
        <h1 class="welcome-title">Welcome to WorkSuite</h1>
        <p class="welcome-subtitle">Open or create Office documents in your browser</p>

        <div class="upload-zone">
          <div class="upload-zone-inner">
            <div class="upload-icon">
              <svg viewBox="0 0 24 24" fill="none" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                <polyline points="17 8 12 3 7 8"/>
                <line x1="12" y1="3" x2="12" y2="15"/>
              </svg>
            </div>
            <p class="upload-text">Drag &amp; drop a file here</p>
            <p class="upload-formats">or click to browse your device</p>
            <div class="upload-formats-icons">
              <span class="format-badge docx">.docx</span>
              <span class="format-badge docx">.dotx</span>
              <span class="format-badge pptx">.pptx</span>
              <span class="format-badge xlsx">.xlsx</span>
            </div>
            <div class="upload-actions">
              <button class="btn btn-primary" data-action="browse">Browse Files</button>
            </div>
          </div>
        </div>

        <div class="create-new-section">
          <p class="create-new-label">Or start from scratch</p>
          <div class="create-new-actions">
            <button class="btn btn-secondary" data-action="new-docx">📄 New Document</button>
            <button class="btn btn-secondary" data-action="new-pptx">📑 New Presentation</button>
            <button class="btn btn-secondary" data-action="new-xlsx">📊 New Spreadsheet</button>
          </div>
        </div>
      </div>
    `;

    this.container.appendChild(this.fileInput);
    parentElement.appendChild(this.container);

    // re-assign dropZone to the actual element in the rendered HTML
    const uploadZone = this.container.querySelector('.upload-zone') as HTMLElement;
    if (uploadZone) {
      (this as unknown as { dropZone: HTMLElement }).dropZone = uploadZone;
    }

    this.bindEvents();
  }

  private bindEvents(): void {
    // Browse button
    const browseBtn = this.container.querySelector('[data-action="browse"]');
    browseBtn?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.fileInput.click();
    });

    // Click on upload zone
    this.dropZone.addEventListener('click', (e) => {
      if ((e.target as HTMLElement).closest('button')) return;
      this.fileInput.click();
    });

    // File input change
    this.fileInput.addEventListener('change', () => {
      const file = this.fileInput.files?.[0];
      if (file) this.handleFile(file);
      this.fileInput.value = '';
    });

    // Drag events on upload zone
    this.dropZone.addEventListener('dragover', (e) => {
      e.preventDefault();
      this.dropZone.classList.add('dragover');
    });

    this.dropZone.addEventListener('dragleave', () => {
      this.dropZone.classList.remove('dragover');
    });

    this.dropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      this.dropZone.classList.remove('dragover');
      const file = e.dataTransfer?.files[0];
      if (file) this.handleFile(file);
    });

    // Also accept drops on the entire welcome screen
    this.container.addEventListener('dragover', (e) => e.preventDefault());
    this.container.addEventListener('drop', (e) => {
      e.preventDefault();
      const file = e.dataTransfer?.files[0];
      if (file) this.handleFile(file);
    });

    // Create new buttons
    const newDocxBtn = this.container.querySelector('[data-action="new-docx"]');
    const newPptxBtn = this.container.querySelector('[data-action="new-pptx"]');
    const newXlsxBtn = this.container.querySelector('[data-action="new-xlsx"]');
    newDocxBtn?.addEventListener('click', () => this.onCreateNew?.('docx'));
    newPptxBtn?.addEventListener('click', () => this.onCreateNew?.('pptx'));
    newXlsxBtn?.addEventListener('click', () => this.onCreateNew?.('xlsx'));
  }

  private handleFile(file: File): void {
    const ext = this.getExtension(file.name);
    if (!ext) {
      alert(`Unsupported file type. Please select a ${ACCEPTED_EXTENSIONS.join(', ')} file.`);
      return;
    }
    this.onFileSelected(file, ext);
  }

  private getExtension(filename: string): FileType | null {
    const parts = filename.toLowerCase().split('.');
    const ext = parts[parts.length - 1] as FileType;
    return ACCEPTED_EXTENSIONS.includes(ext) ? ext : null;
  }

  show(): void {
    this.fileInput.value = '';
    this.container.classList.remove('hidden');
  }

  hide(): void {
    this.container.classList.add('hidden');
  }
}
