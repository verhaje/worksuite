import { app, BrowserWindow, clipboard, dialog, ipcMain, Menu, MenuItem, session } from 'electron';
import type { SaveDialogOptions } from 'electron';
import { join } from 'path';
import { existsSync, readFileSync, writeFileSync } from 'fs';

const isDev = process.env.NODE_ENV === 'development';
const isWindows = process.platform === 'win32';
const ALLOWED_EXTENSIONS = /\.(docx|xlsx|pptx)$/i;

let mainWindow: BrowserWindow | null = null;

function resolvePreferredSpellcheckLanguage(available: readonly string[]): string | null {
  if (!available.length) return null;

  const locale = (app.getLocale?.() ?? '').replace('_', '-').trim();
  const localeLower = locale.toLowerCase();
  if (localeLower.length > 0) {
    const exact = available.find((lang) => lang.toLowerCase() === localeLower);
    if (exact) return exact;

    const base = localeLower.split('-')[0];
    if (base) {
      const sameBase = available.find((lang) => lang.toLowerCase().startsWith(`${base}-`));
      if (sameBase) return sameBase;
    }
  }

  const english = available.find((lang) => lang.toLowerCase() === 'en-us');
  return english ?? available[0] ?? null;
}

function initializeSpellcheckForSession(targetSession: Electron.Session): void {
  try {
    targetSession.setSpellCheckerEnabled(true);
  } catch {
    return;
  }

  try {
    const current = targetSession.getSpellCheckerLanguages();
    if (Array.isArray(current) && current.length > 0) return;

    const available = targetSession.availableSpellCheckerLanguages;
    const preferred = resolvePreferredSpellcheckLanguage(available);
    if (preferred) {
      targetSession.setSpellCheckerLanguages([preferred]);
    }
  } catch {
    // Some platforms/sessions may not expose language APIs; spellcheck can still work with defaults.
  }
}

// ---- Window ----------------------------------------------------------------

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    minWidth: 900,
    minHeight: 600,
    webPreferences: {
      preload: join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: true,
    },
    show: false,
  });

  initializeSpellcheckForSession(mainWindow.webContents.session);

  if (isDev) {
    mainWindow.loadURL('http://localhost:5173');
  } else {
    mainWindow.loadFile(join(__dirname, '..', '..', 'dist', 'index.html'));
  }

  mainWindow.once('ready-to-show', () => {
    mainWindow!.show();
    // Open file passed as CLI argument (e.g. `worksuite.exe document.docx`)
    openFileFromArgs(process.argv.slice(1));
  });

  setupSpellCheckContextMenu();

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

// ---- Windows native spell-check context menu --------------------------------

function setupSpellCheckContextMenu(): void {
  if (!isWindows || !mainWindow) return;

  mainWindow.webContents.on('context-menu', (_event, params) => {
    const win = mainWindow;
    if (!win || win.isDestroyed()) return;

    const menu = new Menu();

    if (params.misspelledWord) {
      const correctionsSubmenu = new Menu();
      const suggestions = Array.isArray(params.dictionarySuggestions)
        ? params.dictionarySuggestions
        : [];

      for (const suggestion of suggestions) {
        correctionsSubmenu.append(new MenuItem({
          label: suggestion,
          click: () => win.webContents.replaceMisspelling(suggestion),
        }));
      }

      if (suggestions.length === 0) {
        correctionsSubmenu.append(new MenuItem({
          label: 'No suggestions',
          enabled: false,
        }));
      }

      correctionsSubmenu.append(new MenuItem({ type: 'separator' }));
      correctionsSubmenu.append(new MenuItem({
        label: 'Add to dictionary',
        click: () => win.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord),
      }));

      menu.append(new MenuItem({ label: 'Corrections', submenu: correctionsSubmenu }));
      menu.append(new MenuItem({ type: 'separator' }));
    }

    if (params.editFlags.canCut) {
      menu.append(new MenuItem({ role: 'cut' }));
    }
    if (params.editFlags.canCopy) {
      menu.append(new MenuItem({ role: 'copy' }));
    }
    if (params.editFlags.canPaste) {
      menu.append(new MenuItem({ role: 'paste' }));
    }
    if (params.linkURL) {
      menu.append(new MenuItem({ type: 'separator' }));
      menu.append(new MenuItem({
        label: 'Copy Link',
        click: () => clipboard.writeText(params.linkURL),
      }));
    }

    if (menu.items.length === 0) return;

    menu.popup({ window: win });
  });
}

// ---- File opening ----------------------------------------------------------

function openFileFromArgs(argv: string[]): void {
  if (!mainWindow) return;
  const filePath = argv.find((arg) => ALLOWED_EXTENSIONS.test(arg) && existsSync(arg));
  if (filePath) {
    mainWindow.webContents.send('open-file', filePath);
  }
}

// ---- IPC handlers ----------------------------------------------------------

function registerIpcHandlers(): void {
  /**
   * Read a document file requested by the renderer after receiving an
   * `open-file` event. Only the three office extensions are permitted to
   * prevent a compromised renderer from reading arbitrary files.
   */
  ipcMain.handle('read-file', (_event, filePath: unknown) => {
    if (typeof filePath !== 'string') throw new Error('Invalid argument');
    if (!ALLOWED_EXTENSIONS.test(filePath)) throw new Error('Unsupported file type');
    if (!existsSync(filePath)) throw new Error('File not found');
    return readFileSync(filePath);
  });

  ipcMain.handle('spellcheck:get-languages', () => {
    const sess = mainWindow?.webContents.session ?? session.defaultSession;
    initializeSpellcheckForSession(sess);
    return {
      available: sess.availableSpellCheckerLanguages,
      current: sess.getSpellCheckerLanguages(),
    };
  });

  ipcMain.handle('spellcheck:set-languages', (_event, languages: unknown) => {
    if (!Array.isArray(languages) || !languages.every((l) => typeof l === 'string')) {
      throw new Error('Invalid languages payload');
    }
    const sess = mainWindow?.webContents.session ?? session.defaultSession;
    sess.setSpellCheckerEnabled(true);
    sess.setSpellCheckerLanguages(languages);
    return sess.getSpellCheckerLanguages();
  });

  ipcMain.handle('file:show-save-dialog', async (_event, payload: unknown) => {
    const request = (payload ?? {}) as {
      defaultPath?: string;
      title?: string;
      filters?: Array<{ name: string; extensions: string[] }>;
    };

    const options: SaveDialogOptions = {
      title: typeof request.title === 'string' && request.title.length > 0
        ? request.title
        : 'Save File',
      defaultPath: typeof request.defaultPath === 'string' && request.defaultPath.length > 0
        ? request.defaultPath
        : undefined,
      filters: Array.isArray(request.filters) ? request.filters : undefined,
      properties: ['createDirectory', 'showOverwriteConfirmation'],
    };

    const result = mainWindow
      ? await dialog.showSaveDialog(mainWindow, options)
      : await dialog.showSaveDialog(options);

    if (result.canceled || !result.filePath) {
      return null;
    }

    return result.filePath;
  });

  ipcMain.handle('file:write-bytes', (_event, filePath: unknown, bytes: unknown) => {
    if (typeof filePath !== 'string' || filePath.length === 0) {
      throw new Error('Invalid save path');
    }

    if (!(bytes instanceof Uint8Array)) {
      throw new Error('Invalid file bytes');
    }

    writeFileSync(filePath, bytes);
    return true;
  });

  // Register handler for 'windows-ml:get-status'
  ipcMain.handle('windows-ml:get-status', async () => {
    return { supported: true, available: true }; // Replace with actual logic
  });
}

// ---- App lifecycle ---------------------------------------------------------

// Acquire single-instance lock so a second launch just focuses the existing
// window (and opens the file passed as argument).
const gotLock = app.requestSingleInstanceLock();

if (!gotLock) {
  app.quit();
} else {
  registerIpcHandlers();

  app.on('second-instance', (_event, argv) => {
    const win = BrowserWindow.getAllWindows()[0];
    if (!win) return;
    if (win.isMinimized()) win.restore();
    win.focus();
    openFileFromArgs(argv.slice(1));
  });

  app.whenReady().then(() => {
    initializeSpellcheckForSession(session.defaultSession);

    createWindow();

    app.on('activate', () => {
      if (BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });
}
