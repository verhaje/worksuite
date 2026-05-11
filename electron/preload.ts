import { contextBridge, ipcRenderer } from 'electron';

contextBridge.exposeInMainWorld('electronAPI', {
  /** True when running inside the desktop app. */
  isDesktop: true as const,

  /** Current platform, e.g. "win32". */
  platform: process.platform as string,

  /**
   * Register a callback that is invoked whenever the OS asks the app to open
   * a document file (via file association or CLI argument).
   */
  onOpenFile(callback: (filePath: string) => void): void {
    ipcRenderer.on('open-file', (_event, filePath: string) => callback(filePath));
  },

  /**
   * Ask the main process to read a file and return its bytes.
   * Only .docx, .xlsx, and .pptx paths are allowed.
   */
  async readFile(filePath: string): Promise<Uint8Array> {
    const buffer: Buffer = await ipcRenderer.invoke('read-file', filePath);
    return new Uint8Array(buffer);
  },

  /** Returns available and currently active spellcheck languages. */
  async getSpellcheckLanguages(): Promise<{ available: string[]; current: string[] }> {
    return ipcRenderer.invoke('spellcheck:get-languages');
  },

  /** Sets spellcheck languages, e.g. ['en-US'] or ['nl-NL']. */
  async setSpellcheckLanguages(languages: string[]): Promise<string[]> {
    return ipcRenderer.invoke('spellcheck:set-languages', languages);
  },

  /** Opens the native Save As dialog and returns the selected file path. */
  async showSaveDialog(options: {
    defaultPath?: string;
    title?: string;
    filters?: Array<{ name: string; extensions: string[] }>;
  }): Promise<string | null> {
    return ipcRenderer.invoke('file:show-save-dialog', options);
  },

  /** Writes bytes to a local file path selected via Save As dialog. */
  async writeFile(filePath: string, bytes: Uint8Array): Promise<boolean> {
    return ipcRenderer.invoke('file:write-bytes', filePath, bytes);
  },

  /** Returns Windows ML support and availability status. */
  async getWindowsMlStatus(): Promise<{ supported: boolean; available: boolean }> {
    return ipcRenderer.invoke('windows-ml:get-status');
  },

  /** Summarize text using Windows ML on supported systems. */
  async summarizeWithWindowsMl(text: string): Promise<string> {
    return ipcRenderer.invoke('windows-ml:summarize', text);
  },

  /** Rewrite text using Windows ML on supported systems. */
  async rewriteWithWindowsMl(text: string): Promise<string> {
    return ipcRenderer.invoke('windows-ml:rewrite', text);
  },

  /** Invoked when the native context-menu Rewrite item is clicked. */
  onWindowsMlRewriteRequested(callback: (selectedText: string) => void): void {
    ipcRenderer.on('windows-ml:rewrite-requested', (_event, selectedText: string) => callback(selectedText));
  },
});
