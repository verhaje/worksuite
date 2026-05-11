/**
 * Type declarations for APIs exposed by the Electron preload script.
 * These are available on `window.electronAPI` when running inside the desktop
 * app and undefined in the browser.
 */

interface ElectronAPI {
  /** Always `true` — use to detect desktop vs. web context. */
  readonly isDesktop: true;
  /** Underlying OS platform, e.g. `"win32"`. */
  readonly platform: string;
  /**
   * Subscribe to file-open events sent by the main process when the user
   * opens a document via the OS file association or CLI argument.
   */
  onOpenFile(callback: (filePath: string) => void): void;
  /**
   * Ask the main process to read a document file and return its raw bytes.
   * Only .docx, .xlsx, and .pptx paths are accepted.
   */
  readFile(filePath: string): Promise<Uint8Array>;
  /** Gets available spellcheck dictionaries and active language(s). */
  getSpellcheckLanguages(): Promise<{ available: string[]; current: string[] }>;
  /** Sets active spellcheck language(s). */
  setSpellcheckLanguages(languages: string[]): Promise<string[]>;
  /** Shows a native Save As dialog and returns the selected path, or null when canceled. */
  showSaveDialog(options: {
    defaultPath?: string;
    title?: string;
    filters?: Array<{ name: string; extensions: string[] }>;
  }): Promise<string | null>;
  /** Writes bytes to a local file path. */
  writeFile(filePath: string, bytes: Uint8Array): Promise<boolean>;
  /** Returns Windows ML support and availability status. */
  getWindowsMlStatus(): Promise<{ supported: boolean; available: boolean }>;
  /** Summarize text using Windows ML when available. */
  summarizeWithWindowsMl(text: string): Promise<string>;
  /** Rewrite text using Windows ML when available. */
  rewriteWithWindowsMl(text: string): Promise<string>;
  /** Invoked when native context-menu rewrite is requested. */
  onWindowsMlRewriteRequested(callback: (selectedText: string) => void): void;
}

declare global {
  interface Window {
    electronAPI?: ElectronAPI;
  }
}

export {};
