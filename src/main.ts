import { AppShell, type ViewerModule, type AppShellHooks } from './shared/ui/AppShell';
import type { StatusOverlay } from './shared/ui/StatusOverlay';

// CSS imports — unified design system (one source of truth)
import './shared/css/variables.css';    // design tokens + legacy aliases
import './shared/css/reset.css';        // single box-model reset
import './shared/css/components.css';   // shared buttons, layout, overlays
import './shared/css/responsive.css';   // shared breakpoints
import './shared/css/toolbar.css';      // shared toolbar component
import './shared/css/color-picker.css'; // shared color picker dropdown

// App-specific CSS — moved to shared/css/apps/ for full-app-level control
import './shared/css/apps/slides.css';
import './shared/css/apps/spreadsheet.css';
import './shared/css/apps/word.css';

// Shared component CSS
import './shared/css/shapes.css';
import './shared/css/print-dialog.css';
import './shared/css/cast-overlay.css';
import './shared/css/table-grid.css';
import './shared/css/image-settings-dialog.css';
import './shared/css/windows-ml-dialog.css';
import './spreadsheet/css/FilterDropdown.css';

const app = new AppShell(document.getElementById('app')!);

// ---- Word Viewer ----
app.registerViewer(['docx', 'dotx'], (statusOverlay: StatusOverlay): ViewerModule => {
  let innerApp: any = null;

  return {
    async mount(container: HTMLElement, file: File): Promise<void> {
      const { ZipExtractor, XmlParser, DocumentParser } = await import('./word/parsers');
      const { HtmlDocumentRenderer } = await import('./word/renderers');
      const { DocumentService, WordDocumentSaver } = await import('./word/services');
      const { WordApp } = await import('./word/WordApp');

      const zipExtractor = new ZipExtractor();
      const xmlParser = new XmlParser();
      const documentParser = new DocumentParser(zipExtractor, xmlParser);
      const documentRenderer = new HtmlDocumentRenderer();
      const documentSaver = new WordDocumentSaver(zipExtractor, xmlParser);
      const documentService = new DocumentService(documentParser, documentRenderer, documentSaver);

      innerApp = new WordApp(container, documentService, statusOverlay);
      await innerApp.mount(file);
    },
    async mountNewDocument(container: HTMLElement): Promise<void> {
      const { ZipExtractor, XmlParser, DocumentParser } = await import('./word/parsers');
      const { HtmlDocumentRenderer } = await import('./word/renderers');
      const { DocumentService, WordDocumentSaver } = await import('./word/services');
      const { WordApp } = await import('./word/WordApp');

      const zipExtractor = new ZipExtractor();
      const xmlParser = new XmlParser();
      const documentParser = new DocumentParser(zipExtractor, xmlParser);
      const documentRenderer = new HtmlDocumentRenderer();
      const documentSaver = new WordDocumentSaver(zipExtractor, xmlParser);
      const documentService = new DocumentService(documentParser, documentRenderer, documentSaver);

      innerApp = new WordApp(container, documentService, statusOverlay);
      await innerApp.mountNewDocument();
    },
    attachShell(hooks: AppShellHooks): void {
      innerApp?.attachShell?.(hooks);
    },
    unmount(): void {
      if (innerApp) {
        innerApp.unmount();
        innerApp = null;
      }
    },
  };
});

// ---- Slides Viewer ----
app.registerViewer(['pptx'], (statusOverlay: StatusOverlay): ViewerModule => {
  let innerApp: any = null;

  return {
    async mount(container: HTMLElement, file: File): Promise<void> {
      const { SlidesApp } = await import('./slides/SlidesApp');
      innerApp = new SlidesApp(statusOverlay);
      await innerApp.mount(container, file);
    },
    async mountNewDocument(container: HTMLElement): Promise<void> {
      const { SlidesApp } = await import('./slides/SlidesApp');
      innerApp = new SlidesApp(statusOverlay);
      await innerApp.mountNewDocument(container);
    },
    attachShell(hooks: AppShellHooks): void {
      innerApp?.attachShell?.(hooks);
    },
    unmount(): void {
      if (innerApp) {
        innerApp.unmount();
        innerApp = null;
      }
    },
  };
});

// ---- Spreadsheet Viewer ----
app.registerViewer(['xlsx', 'xls', 'csv'], (statusOverlay: StatusOverlay): ViewerModule => {
  let innerApp: any = null;

  return {
    async mount(container: HTMLElement, file: File): Promise<void> {
      const { SpreadsheetApp } = await import('./spreadsheet/SpreadsheetApp');
      innerApp = new SpreadsheetApp(statusOverlay);
      await innerApp.mount(container, file);
    },
    async mountNewDocument(container: HTMLElement): Promise<void> {
      const { SpreadsheetApp } = await import('./spreadsheet/SpreadsheetApp');
      innerApp = new SpreadsheetApp(statusOverlay);
      await innerApp.mountNewDocument(container);
    },
    attachShell(hooks: AppShellHooks): void {
      innerApp?.attachShell?.(hooks);
    },
    unmount(): void {
      if (innerApp) {
        innerApp.unmount();
        innerApp = null;
      }
    },
  };
});

// ---- Electron desktop integration ------------------------------------------
// When running inside the desktop app the preload script exposes electronAPI.
// The main process sends 'open-file' when the OS opens a document via file
// association or CLI argument.
if (window.electronAPI) {
  const applySpellcheckToEditableNodes = (): void => {
    const nodes = document.querySelectorAll<HTMLElement>(
      'textarea, [contenteditable=""], [contenteditable="true"], [contenteditable="plaintext-only"], input:not([type]), input[type="text"], input[type="search"], input[type="email"], input[type="url"], input[type="tel"]',
    );
    for (const node of nodes) {
      if ((node as HTMLInputElement).type === 'password') continue;
      node.spellcheck = true;
    }
  };

  const ensureDesktopSpellcheck = async (): Promise<void> => {
    try {
      const info = await window.electronAPI!.getSpellcheckLanguages();
      if (info.current.length === 0 && info.available.length > 0) {
        const preferred = info.available.includes(navigator.language)
          ? navigator.language
          : (info.available.includes('en-US') ? 'en-US' : info.available[0]);
        if (preferred) {
          await window.electronAPI!.setSpellcheckLanguages([preferred]);
        }
      }
    } catch (error) {
      console.warn('[Electron] Spellcheck initialization failed:', error);
    }

    applySpellcheckToEditableNodes();
  };

  const spellcheckObserver = new MutationObserver(() => {
    applySpellcheckToEditableNodes();
  });
  spellcheckObserver.observe(document.body, { subtree: true, childList: true });

  void ensureDesktopSpellcheck();

  window.electronAPI.onOpenFile(async (filePath: string) => {
    const fileName = filePath.replace(/.*[\\/]/, '');
    try {
      const bytes = await window.electronAPI!.readFile(filePath);
      const arrayBuffer = new ArrayBuffer(bytes.byteLength);
      new Uint8Array(arrayBuffer).set(bytes);
      const file = new File([arrayBuffer], fileName);
      await app.openFile(file);
      await ensureDesktopSpellcheck();
    } catch (err) {
      console.error('[Electron] Failed to open file:', filePath, err);
    }
  });

  window.electronAPI.onWindowsMlRewriteRequested((selectedText: string) => {
    window.dispatchEvent(new CustomEvent('worksuite:windows-ml-rewrite-requested', {
      detail: { selectedText },
    }));
  });
}
