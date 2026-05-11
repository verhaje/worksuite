"use strict";
const electron = require("electron");
const path = require("path");
const fs = require("fs");
const isWindows = process.platform === "win32";
const ALLOWED_EXTENSIONS = /\.(docx|xlsx|pptx)$/i;
let mainWindow = null;
function resolvePreferredSpellcheckLanguage(available) {
  if (!available.length) return null;
  const locale = (electron.app.getLocale?.() ?? "").replace("_", "-").trim();
  const localeLower = locale.toLowerCase();
  if (localeLower.length > 0) {
    const exact = available.find((lang) => lang.toLowerCase() === localeLower);
    if (exact) return exact;
    const base = localeLower.split("-")[0];
    if (base) {
      const sameBase = available.find((lang) => lang.toLowerCase().startsWith(`${base}-`));
      if (sameBase) return sameBase;
    }
  }
  const english = available.find((lang) => lang.toLowerCase() === "en-us");
  return english ?? available[0] ?? null;
}
function initializeSpellcheckForSession(targetSession) {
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
  }
}
function createWindow() {
  mainWindow = new electron.BrowserWindow({
    width: 1280,
    height: 800,
    minWidth: 900,
    minHeight: 600,
    webPreferences: {
      preload: path.join(__dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: true
    },
    show: false
  });
  initializeSpellcheckForSession(mainWindow.webContents.session);
  {
    mainWindow.loadFile(path.join(__dirname, "..", "..", "dist", "index.html"));
  }
  mainWindow.once("ready-to-show", () => {
    mainWindow.show();
    openFileFromArgs(process.argv.slice(1));
  });
  setupSpellCheckContextMenu();
  mainWindow.on("closed", () => {
    mainWindow = null;
  });
}
function setupSpellCheckContextMenu() {
  if (!isWindows || !mainWindow) return;
  mainWindow.webContents.on("context-menu", (_event, params) => {
    const win = mainWindow;
    if (!win || win.isDestroyed()) return;
    const menu = new electron.Menu();
    if (params.misspelledWord) {
      const correctionsSubmenu = new electron.Menu();
      const suggestions = Array.isArray(params.dictionarySuggestions) ? params.dictionarySuggestions : [];
      for (const suggestion of suggestions) {
        correctionsSubmenu.append(new electron.MenuItem({
          label: suggestion,
          click: () => win.webContents.replaceMisspelling(suggestion)
        }));
      }
      if (suggestions.length === 0) {
        correctionsSubmenu.append(new electron.MenuItem({
          label: "No suggestions",
          enabled: false
        }));
      }
      correctionsSubmenu.append(new electron.MenuItem({ type: "separator" }));
      correctionsSubmenu.append(new electron.MenuItem({
        label: "Add to dictionary",
        click: () => win.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord)
      }));
      menu.append(new electron.MenuItem({ label: "Corrections", submenu: correctionsSubmenu }));
      menu.append(new electron.MenuItem({ type: "separator" }));
    }
    if (params.editFlags.canCut) {
      menu.append(new electron.MenuItem({ role: "cut" }));
    }
    if (params.editFlags.canCopy) {
      menu.append(new electron.MenuItem({ role: "copy" }));
    }
    if (params.editFlags.canPaste) {
      menu.append(new electron.MenuItem({ role: "paste" }));
    }
    if (params.linkURL) {
      menu.append(new electron.MenuItem({ type: "separator" }));
      menu.append(new electron.MenuItem({
        label: "Copy Link",
        click: () => electron.clipboard.writeText(params.linkURL)
      }));
    }
    if (menu.items.length === 0) return;
    menu.popup({ window: win });
  });
}
function openFileFromArgs(argv) {
  if (!mainWindow) return;
  const filePath = argv.find((arg) => ALLOWED_EXTENSIONS.test(arg) && fs.existsSync(arg));
  if (filePath) {
    mainWindow.webContents.send("open-file", filePath);
  }
}
function registerIpcHandlers() {
  electron.ipcMain.handle("read-file", (_event, filePath) => {
    if (typeof filePath !== "string") throw new Error("Invalid argument");
    if (!ALLOWED_EXTENSIONS.test(filePath)) throw new Error("Unsupported file type");
    if (!fs.existsSync(filePath)) throw new Error("File not found");
    return fs.readFileSync(filePath);
  });
  electron.ipcMain.handle("spellcheck:get-languages", () => {
    const sess = mainWindow?.webContents.session ?? electron.session.defaultSession;
    initializeSpellcheckForSession(sess);
    return {
      available: sess.availableSpellCheckerLanguages,
      current: sess.getSpellCheckerLanguages()
    };
  });
  electron.ipcMain.handle("spellcheck:set-languages", (_event, languages) => {
    if (!Array.isArray(languages) || !languages.every((l) => typeof l === "string")) {
      throw new Error("Invalid languages payload");
    }
    const sess = mainWindow?.webContents.session ?? electron.session.defaultSession;
    sess.setSpellCheckerEnabled(true);
    sess.setSpellCheckerLanguages(languages);
    return sess.getSpellCheckerLanguages();
  });
  electron.ipcMain.handle("file:show-save-dialog", async (_event, payload) => {
    const request = payload ?? {};
    const options = {
      title: typeof request.title === "string" && request.title.length > 0 ? request.title : "Save File",
      defaultPath: typeof request.defaultPath === "string" && request.defaultPath.length > 0 ? request.defaultPath : void 0,
      filters: Array.isArray(request.filters) ? request.filters : void 0,
      properties: ["createDirectory", "showOverwriteConfirmation"]
    };
    const result = mainWindow ? await electron.dialog.showSaveDialog(mainWindow, options) : await electron.dialog.showSaveDialog(options);
    if (result.canceled || !result.filePath) {
      return null;
    }
    return result.filePath;
  });
  electron.ipcMain.handle("file:write-bytes", (_event, filePath, bytes) => {
    if (typeof filePath !== "string" || filePath.length === 0) {
      throw new Error("Invalid save path");
    }
    if (!(bytes instanceof Uint8Array)) {
      throw new Error("Invalid file bytes");
    }
    fs.writeFileSync(filePath, bytes);
    return true;
  });
  electron.ipcMain.handle("windows-ml:get-status", async () => {
    return { supported: true, available: true };
  });
}
const gotLock = electron.app.requestSingleInstanceLock();
if (!gotLock) {
  electron.app.quit();
} else {
  registerIpcHandlers();
  electron.app.on("second-instance", (_event, argv) => {
    const win = electron.BrowserWindow.getAllWindows()[0];
    if (!win) return;
    if (win.isMinimized()) win.restore();
    win.focus();
    openFileFromArgs(argv.slice(1));
  });
  electron.app.whenReady().then(() => {
    initializeSpellcheckForSession(electron.session.defaultSession);
    createWindow();
    electron.app.on("activate", () => {
      if (electron.BrowserWindow.getAllWindows().length === 0) createWindow();
    });
  });
  electron.app.on("window-all-closed", () => {
    if (process.platform !== "darwin") electron.app.quit();
  });
}
//# sourceMappingURL=main.cjs.map
