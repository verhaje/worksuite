"use strict";
const electron = require("electron");
electron.contextBridge.exposeInMainWorld("electronAPI", {
  /** True when running inside the desktop app. */
  isDesktop: true,
  /** Current platform, e.g. "win32". */
  platform: process.platform,
  /**
   * Register a callback that is invoked whenever the OS asks the app to open
   * a document file (via file association or CLI argument).
   */
  onOpenFile(callback) {
    electron.ipcRenderer.on("open-file", (_event, filePath) => callback(filePath));
  },
  /**
   * Ask the main process to read a file and return its bytes.
   * Only .docx, .xlsx, and .pptx paths are allowed.
   */
  async readFile(filePath) {
    const buffer = await electron.ipcRenderer.invoke("read-file", filePath);
    return new Uint8Array(buffer);
  },
  /** Returns available and currently active spellcheck languages. */
  async getSpellcheckLanguages() {
    return electron.ipcRenderer.invoke("spellcheck:get-languages");
  },
  /** Sets spellcheck languages, e.g. ['en-US'] or ['nl-NL']. */
  async setSpellcheckLanguages(languages) {
    return electron.ipcRenderer.invoke("spellcheck:set-languages", languages);
  },
  /** Opens the native Save As dialog and returns the selected file path. */
  async showSaveDialog(options) {
    return electron.ipcRenderer.invoke("file:show-save-dialog", options);
  },
  /** Writes bytes to a local file path selected via Save As dialog. */
  async writeFile(filePath, bytes) {
    return electron.ipcRenderer.invoke("file:write-bytes", filePath, bytes);
  },
  /** Returns Windows ML support and availability status. */
  async getWindowsMlStatus() {
    return electron.ipcRenderer.invoke("windows-ml:get-status");
  },
  /** Summarize text using Windows ML on supported systems. */
  async summarizeWithWindowsMl(text) {
    return electron.ipcRenderer.invoke("windows-ml:summarize", text);
  },
  /** Rewrite text using Windows ML on supported systems. */
  async rewriteWithWindowsMl(text) {
    return electron.ipcRenderer.invoke("windows-ml:rewrite", text);
  },
  /** Invoked when the native context-menu Rewrite item is clicked. */
  onWindowsMlRewriteRequested(callback) {
    electron.ipcRenderer.on("windows-ml:rewrite-requested", (_event, selectedText) => callback(selectedText));
  }
});
//# sourceMappingURL=preload.cjs.map
