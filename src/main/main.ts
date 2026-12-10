import { app, BrowserWindow, Tray, Menu, nativeImage, ipcMain, screen, globalShortcut, nativeTheme, dialog } from 'electron';
import { basename, extname, join, resolve } from 'node:path';
import { appendFileSync, watch } from 'node:fs';
import type { FSWatcher } from 'node:fs';
import { readFile, stat, writeFile } from 'node:fs/promises';
import { loadSettings, saveSettings, flushSettings } from './store';
import { Settings } from '../shared/types';
import { autoUpdater } from 'electron-updater';

const isDev = !app.isPackaged;
const startedHidden = process.argv.includes('--hidden');

let tray: Tray | null = null;
let popupWindow: BrowserWindow | null = null;
let settingsWindow: BrowserWindow | null = null;
let helpWindow: BrowserWindow | null = null;

type UpdatePhase =
  | 'idle'
  | 'checking'
  | 'available'
  | 'downloading'
  | 'downloaded'
  | 'not-available'
  | 'error';

interface UpdateState {
  phase: UpdatePhase;
  percent?: number;
  error?: string;
  version?: string;
}

let updateState: UpdateState = { phase: 'idle' };

interface ObsidianNotePayload {
  path: string;
  title: string;
  content: string;
  mtimeMs: number;
}

interface ObsidianWatchEntry {
  watcher: FSWatcher;
  timer: NodeJS.Timeout | null;
}

const OBSIDIAN_CHANGE_DEBOUNCE_MS = 300;
const SELF_WRITE_SUPPRESS_MS = 2500;
const obsidianWatchers = new Map<string, ObsidianWatchEntry>();
const obsidianSelfWrites = new Map<string, { content: string; expiresAt: number }>();

const UPDATE_CHECK_INTERVAL_MS = 4 * 60 * 60 * 1000; // 4 hours
const INITIAL_UPDATE_DELAY_MS = 30 * 1000; // 30 seconds after launch

const ICON_PATH = join(__dirname, '..', 'assets', 'icon.png');
const PRELOAD_PATH = join(__dirname, 'preload.js');
const POPUP_HTML = join(__dirname, '..', 'renderer', 'popup.html');
const SETTINGS_HTML = join(__dirname, '..', 'renderer', 'settings.html');
const HELP_HTML = join(__dirname, '..', 'renderer', 'help.html');

const LIGHT_BG = '#fafafa';
const DARK_BG = '#0f1115';

function normalizeMarkdownPath(input: unknown): string | null {
  if (typeof input !== 'string' || !input.trim()) return null;
  const fullPath = resolve(input);
  const ext = extname(fullPath).toLowerCase();
  return ext === '.md' || ext === '.markdown' ? fullPath : null;
}

function noteTitleFromPath(notePath: string): string {
  const ext = extname(notePath);
  return basename(notePath, ext) || 'Obsidian note';
}

async function readObsidianNote(inputPath: unknown): Promise<ObsidianNotePayload> {
  const notePath = normalizeMarkdownPath(inputPath);
  if (!notePath) throw new Error('Choose a Markdown note (.md).');
  const [content, info] = await Promise.all([
    readFile(notePath, 'utf8'),
    stat(notePath)
  ]);
  if (!info.isFile()) throw new Error('The selected path is not a file.');
  return {
    path: notePath,
    title: noteTitleFromPath(notePath),
    content,
    mtimeMs: info.mtimeMs
  };
}

async function writeObsidianNote(inputPath: unknown, content: unknown): Promise<ObsidianNotePayload> {
  const notePath = normalizeMarkdownPath(inputPath);
  if (!notePath) throw new Error('Choose a Markdown note (.md).');
  const text = typeof content === 'string' ? content : '';
  obsidianSelfWrites.set(notePath, {
    content: text,
    expiresAt: Date.now() + SELF_WRITE_SUPPRESS_MS
  });
  setTimeout(() => pruneSelfWrite(notePath), SELF_WRITE_SUPPRESS_MS + 100);
  await writeFile(notePath, text, 'utf8');
  return readObsidianNote(notePath);
}

function pruneSelfWrite(notePath: string) {
  const selfWrite = obsidianSelfWrites.get(notePath);
  if (selfWrite && selfWrite.expiresAt <= Date.now()) {
    obsidianSelfWrites.delete(notePath);
  }
}

function scheduleObsidianRead(notePath: string) {
  const entry = obsidianWatchers.get(notePath);
  if (!entry) return;
  if (entry.timer) clearTimeout(entry.timer);
  entry.timer = setTimeout(() => {
    entry.timer = null;
    emitObsidianChange(notePath);
  }, OBSIDIAN_CHANGE_DEBOUNCE_MS);
}

async function emitObsidianChange(notePath: string) {
  if (!popupWindow || popupWindow.isDestroyed()) return;
  try {
    const note = await readObsidianNote(notePath);
    pruneSelfWrite(notePath);
    const selfWrite = obsidianSelfWrites.get(notePath);
    if (selfWrite && selfWrite.content === note.content) return;
    popupWindow.webContents.send('obsidian:fileChanged', note);
  } catch (err) {
    popupWindow.webContents.send('obsidian:fileChanged', {
      path: notePath,
      error: err instanceof Error ? err.message : String(err)
    });
  }
}

function stopObsidianWatcher(notePath: string) {
  const entry = obsidianWatchers.get(notePath);
  if (!entry) return;
  if (entry.timer) clearTimeout(entry.timer);
  entry.watcher.close();
  obsidianWatchers.delete(notePath);
}

function updateObsidianWatchers(paths: unknown): string[] {
  const requested = new Set<string>();
  if (Array.isArray(paths)) {
    for (const p of paths) {
      const notePath = normalizeMarkdownPath(p);
      if (notePath) requested.add(notePath);
    }
  }

  for (const notePath of Array.from(obsidianWatchers.keys())) {
    if (!requested.has(notePath)) stopObsidianWatcher(notePath);
  }

  for (const notePath of requested) {
    if (obsidianWatchers.has(notePath)) continue;
    try {
      const watcher = watch(notePath, { persistent: false }, () => scheduleObsidianRead(notePath));
      watcher.on('error', () => stopObsidianWatcher(notePath));
      obsidianWatchers.set(notePath, { watcher, timer: null });
    } catch {
      // Invalid/deleted files are skipped; the renderer can still request a
      // read and surface the error when the user opens the note.
    }
  }

  return Array.from(obsidianWatchers.keys());
}

function currentBg(): string {
  return nativeTheme.shouldUseDarkColors ? DARK_BG : LIGHT_BG;
}

function applyThemeSource(theme: Settings['theme']) {
  nativeTheme.themeSource = theme;
}

function broadcastTheme() {
  for (const w of [popupWindow, settingsWindow, helpWindow]) {
    if (w && !w.isDestroyed()) {
      w.webContents.send('theme:changed', nativeTheme.shouldUseDarkColors ? 'dark' : 'light');
      w.setBackgroundColor(currentBg());
    }
  }
}

function broadcastSettingsChanged(settings: Settings) {
  for (const w of [popupWindow, settingsWindow, helpWindow]) {
    if (w && !w.isDestroyed()) {
      w.webContents.send('settings:changed', settings);
    }
  }
}

// ---- Pin (always on top) and taskbar button ----
// Windows: pin at the 'screen-saver' level, NOT Electron's default 'floating'.
// 'floating' also re-slots the window just under the taskbar every time it gains
// focus (Electron's NativeWindowViews::MoveBehindTaskBarIfNeeded). When the
// taskbar isn't topmost at that moment — Windows drops it out of the topmost
// band while a full-screen window is in front, and it's briefly missing while
// Explorer restarts — the popup lands among normal windows and silently stops
// being on top, while the pin button still reads "on". 'screen-saver' is plain
// HWND_TOPMOST with no re-slot. (Electron 41+ fixed only the missing-taskbar case.)
const PIN_LEVEL = process.platform === 'win32' ? 'screen-saver' : 'floating';

function applyPin(win: BrowserWindow, on: boolean) {
  if (on) win.setAlwaysOnTop(true, PIN_LEVEL);
  else win.setAlwaysOnTop(false);
}

// One line per anomaly in userData/window.log (next to settings.json), so a lost
// pin can be confirmed after the fact instead of guessed at.
function logWindow(message: string) {
  try {
    appendFileSync(join(app.getPath('userData'), 'window.log'), `[${new Date().toISOString()}] ${message}\n`);
  } catch { /* logging must never break the window */ }
}

// Safety net: if Windows dropped the popup out of the always-on-top band behind
// Electron's back, put it back. isAlwaysOnTop() reads the window's real
// WS_EX_TOPMOST style, not a cached flag, so this sees external changes.
function ensurePinned(reason: string) {
  if (!popupWindow || popupWindow.isDestroyed() || !popupWindow.isVisible()) return;
  if (!loadSettings().alwaysOnTop || popupWindow.isAlwaysOnTop()) return;
  logWindow(`pin was lost (noticed on ${reason}); re-pinned`);
  applyPin(popupWindow, true);
}

function showsTaskbarIcon(s: Settings): boolean {
  return s.taskbarIcon === 'always' || (s.taskbarIcon === 'unpinned' && !s.alwaysOnTop);
}

// Live-apply the taskbar button (no restart): on a setting change and on every
// pin toggle, which matters for the 'unpinned' mode.
function applyTaskbarIcon() {
  if (popupWindow && !popupWindow.isDestroyed()) {
    popupWindow.setSkipTaskbar(!showsTaskbarIcon(loadSettings()));
  }
}

function createPopup() {
  if (popupWindow && !popupWindow.isDestroyed()) {
    showPopup();
    return;
  }

  const settings = loadSettings();
  const display = screen.getPrimaryDisplay();
  const defaultBounds = {
    width: 460,
    height: 560,
    x: display.workArea.x + display.workArea.width - 480,
    y: display.workArea.y + display.workArea.height - 600
  };
  const bounds = settings.windowBounds ?? defaultBounds;

  popupWindow = new BrowserWindow({
    width: bounds.width,
    height: bounds.height,
    x: bounds.x,
    y: bounds.y,
    minWidth: 280,
    minHeight: 200,
    frame: false,
    transparent: false,
    backgroundColor: currentBg(),
    show: false,
    resizable: true,
    skipTaskbar: !showsTaskbarIcon(settings),
    // Pinned by applyPin() in showPopup(), before the first show: the
    // constructor option would use the 'floating' level (see PIN_LEVEL).
    alwaysOnTop: false,
    icon: ICON_PATH,
    webPreferences: {
      preload: PRELOAD_PATH,
      contextIsolation: true,
      sandbox: false,
      nodeIntegration: false
    }
  });

  // On Windows/Chromium, Ctrl+Shift+B's B keydown is consumed before Electron
  // exposes it, but the matching B keyup arrives with both modifiers intact.
  // Toggle on that keyup so the shortcut works exactly once. Ctrl+T/W remain in
  // their existing renderer handler and are not affected by this listener.
  popupWindow.webContents.on('before-input-event', (event, input) => {
    if (input.type === 'keyUp' && input.control && input.shift &&
        !input.alt && !input.meta && input.key.toLowerCase() === 'b') {
      event.preventDefault();
      popupWindow?.webContents.send('tabs:toggle');
    }
  });

  popupWindow.loadFile(POPUP_HTML);

  popupWindow.once('ready-to-show', () => {
    showPopup();
  });

  const persistBounds = () => {
    if (!popupWindow || popupWindow.isDestroyed()) return;
    const b = popupWindow.getBounds();
    saveSettings({ windowBounds: b });
  };

  popupWindow.on('move', persistBounds);
  popupWindow.on('resize', persistBounds);

  popupWindow.on('focus', () => ensurePinned('focus'));
  popupWindow.on('blur', () => ensurePinned('blur'));
  popupWindow.on('restore', () => ensurePinned('restore'));

  popupWindow.on('closed', () => {
    updateObsidianWatchers([]);
    popupWindow = null;
  });
}

// If the saved position lands off every connected display — e.g. a secondary
// monitor (the bounds can be negative) was unplugged or went to sleep — the
// window would open invisibly and look like it "disappeared". Re-center it on the
// primary display in that case. Called on every show, so a monitor change between
// summons can't strand it off-screen. No-op while the saved monitor is present.
function placeOnVisibleScreen(win: BrowserWindow) {
  const b = win.getBounds();
  const onScreen = screen.getAllDisplays().some(d => {
    const a = d.workArea;
    return b.x < a.x + a.width && b.x + b.width > a.x &&
           b.y < a.y + a.height && b.y + b.height > a.y;
  });
  if (onScreen) return;
  const wa = screen.getPrimaryDisplay().workArea;
  const width = Math.min(b.width, wa.width);
  const height = Math.min(b.height, wa.height);
  win.setBounds({
    x: Math.round(wa.x + (wa.width - width) / 2),
    y: Math.round(wa.y + (wa.height - height) / 2),
    width,
    height,
  });
}

// Bring the popup on-screen and re-apply the pin before showing. Re-asserting
// always-on-top on every show guards against Electron dropping the flag across a
// hide/show cycle on Windows.
function showPopup() {
  if (!popupWindow || popupWindow.isDestroyed()) return;
  placeOnVisibleScreen(popupWindow);
  applyPin(popupWindow, loadSettings().alwaysOnTop);
  popupWindow.show();
  popupWindow.focus();
}

function togglePopup() {
  if (popupWindow && !popupWindow.isDestroyed()) {
    if (popupWindow.isVisible() && popupWindow.isFocused()) {
      popupWindow.hide();
    } else {
      showPopup();
    }
  } else {
    createPopup();
  }
}

// Compute the final position before constructing an auxiliary native window.
// On Windows, letting the OS choose an initial position can briefly expose a
// DWM frame at that location even when the BrowserWindow starts hidden.
function auxiliaryWindowBounds(width: number, height: number) {
  const anchor = popupWindow && !popupWindow.isDestroyed()
    ? popupWindow.getBounds()
    : screen.getPrimaryDisplay().workArea;
  const display = screen.getDisplayMatching(anchor);
  const area = display.workArea;
  const centerX = anchor.x + anchor.width / 2;
  const centerY = anchor.y + anchor.height / 2;
  return {
    x: Math.round(Math.max(area.x, Math.min(centerX - width / 2, area.x + area.width - width))),
    y: Math.round(Math.max(area.y, Math.min(centerY - height / 2, area.y + area.height - height)))
  };
}

function openSettings() {
  if (settingsWindow && !settingsWindow.isDestroyed()) {
    settingsWindow.show();
    settingsWindow.focus();
    return;
  }
  const size = { width: 540, height: 680 };
  const position = auxiliaryWindowBounds(size.width, size.height);
  settingsWindow = new BrowserWindow({
    show: false,
    opacity: 0,
    ...size,
    ...position,
    title: 'Math Popup — Settings',
    backgroundColor: currentBg(),
    autoHideMenuBar: true,
    icon: ICON_PATH,
    webPreferences: {
      preload: PRELOAD_PATH,
      contextIsolation: true,
      sandbox: false,
      nodeIntegration: false
    }
  });
  settingsWindow.once('ready-to-show', () => {
    if (!settingsWindow || settingsWindow.isDestroyed()) return;
    settingsWindow.show();
    settingsWindow.setOpacity(1);
    settingsWindow.focus();
  });
  settingsWindow.loadFile(SETTINGS_HTML);
  settingsWindow.on('closed', () => { settingsWindow = null; });
}

function openHelp() {
  if (helpWindow && !helpWindow.isDestroyed()) {
    helpWindow.show();
    helpWindow.focus();
    return;
  }
  const size = { width: 720, height: 760 };
  const position = auxiliaryWindowBounds(size.width, size.height);
  helpWindow = new BrowserWindow({
    show: false,
    opacity: 0,
    ...size,
    ...position,
    title: 'Math Popup — Help',
    backgroundColor: currentBg(),
    autoHideMenuBar: true,
    icon: ICON_PATH,
    webPreferences: {
      preload: PRELOAD_PATH,
      contextIsolation: true,
      sandbox: false,
      nodeIntegration: false
    }
  });
  helpWindow.once('ready-to-show', () => {
    if (!helpWindow || helpWindow.isDestroyed()) return;
    helpWindow.show();
    helpWindow.setOpacity(1);
    helpWindow.focus();
  });
  helpWindow.loadFile(HELP_HTML);
  helpWindow.on('closed', () => { helpWindow = null; });
}

function buildTray() {
  const image = nativeImage.createFromPath(ICON_PATH);
  // On Windows, the system tray expects a small icon; resize if necessary.
  const trayImg = image.isEmpty() ? nativeImage.createEmpty() : image.resize({ width: 16, height: 16 });
  tray = new Tray(trayImg);
  tray.setToolTip('Math Popup');
  tray.on('click', togglePopup);
  tray.on('double-click', togglePopup);
  tray.setContextMenu(Menu.buildFromTemplate([
    { label: 'Open', click: togglePopup },
    { label: 'Settings…', click: openSettings },
    { type: 'separator' },
    { label: 'Quit', click: () => { app.quit(); } }
  ]));
}

function applyStartup(enabled: boolean) {
  // Skip on Linux: setLoginItemSettings is a no-op there in stock Electron.
  if (process.platform === 'linux') return;
  const opts: Electron.Settings = { openAtLogin: enabled };
  if (process.platform === 'win32') {
    opts.path = process.execPath;
    if (app.isPackaged) {
      // Packaged: process.execPath is the app's exe; Electron resolves the
      // bundled app from there, so only --hidden is needed.
      opts.args = ['--hidden'];
    } else {
      // Dev: pass the app path so the electron binary knows what to load.
      // Windows' Run registry key joins args with spaces *without* quoting
      // them, so any space in the project path (e.g. "OneDrive\General
      // Projects") would chop the path at the first space and produce a
      // "Cannot find module" error on boot. Wrap it in quotes ourselves.
      opts.args = [`"${app.getAppPath()}"`, '--hidden'];
    }
  }
  app.setLoginItemSettings(opts);
}

function registerIPC() {
  ipcMain.handle('settings:get', () => loadSettings());
  ipcMain.handle('settings:set', (_e, partial: Partial<Settings>) => {
    const updated = saveSettings(partial);
    if (Object.prototype.hasOwnProperty.call(partial, 'launchAtStartup')) {
      applyStartup(updated.launchAtStartup);
    }
    if (Object.prototype.hasOwnProperty.call(partial, 'theme')) {
      applyThemeSource(updated.theme);
      broadcastTheme();
    }
    if (Object.prototype.hasOwnProperty.call(partial, 'taskbarIcon')) {
      applyTaskbarIcon();
    }
    broadcastSettingsChanged(updated);
    return updated;
  });
  ipcMain.handle('window:hide', () => {
    if (popupWindow && !popupWindow.isDestroyed()) popupWindow.hide();
  });
  ipcMain.handle('window:setAlwaysOnTop', (_e, on: boolean) => {
    saveSettings({ alwaysOnTop: on });
    if (popupWindow && !popupWindow.isDestroyed()) applyPin(popupWindow, on);
    applyTaskbarIcon();   // 'unpinned' mode: icon appears on unpin, goes on pin
  });
  ipcMain.handle('settings:open', () => openSettings());
  ipcMain.handle('help:open', () => openHelp());
  // Open a note's markdown link in the user's default browser. Only safe web /
  // mail schemes — never file:// or arbitrary protocol handlers from note text.
  ipcMain.handle('shell:openExternal', (_e, url: string) => {
    if (typeof url === 'string' && /^(https?:|mailto:)/i.test(url.trim())) {
      return require('electron').shell.openExternal(url.trim());
    }
  });

  ipcMain.handle('obsidian:chooseNote', async () => {
    const options: Electron.OpenDialogOptions = {
      title: 'Connect to Obsidian',
      properties: ['openFile'],
      filters: [
        { name: 'Markdown notes', extensions: ['md', 'markdown'] },
        { name: 'All files', extensions: ['*'] }
      ]
    };
    const result = popupWindow && !popupWindow.isDestroyed()
      ? await dialog.showOpenDialog(popupWindow, options)
      : await dialog.showOpenDialog(options);
    if (result.canceled || result.filePaths.length === 0) return null;
    return readObsidianNote(result.filePaths[0]);
  });
  ipcMain.handle('obsidian:readNote', (_e, notePath: string) => readObsidianNote(notePath));
  ipcMain.handle('obsidian:writeNote', (_e, notePath: string, content: string) => writeObsidianNote(notePath, content));
  ipcMain.handle('obsidian:watchNotes', (_e, paths: string[]) => updateObsidianWatchers(paths));

  ipcMain.handle('app:getVersion', () => app.getVersion());
  ipcMain.handle('update:getState', () => updateState);
  ipcMain.handle('update:check', () => triggerUpdateCheck());
  ipcMain.handle('update:install', () => {
    if (app.isPackaged) {
      // Show the NSIS installer so the user sees installation progress instead
      // of watching the app disappear with no explanation. Relaunch afterward.
      autoUpdater.quitAndInstall(false, true);
    }
  });

  // Route electron-updater diagnostics to a file (userData/update.log) so an
  // update failure — e.g. a locked file during the old-version uninstall — can
  // be inspected after the fact instead of guessing.
  const updateLogPath = join(app.getPath('userData'), 'update.log');
  const logUpdate = (level: string, message: unknown) => {
    try {
      const text = typeof message === 'string' ? message : JSON.stringify(message);
      appendFileSync(updateLogPath, `[${new Date().toISOString()}] ${level} ${text}\n`);
    } catch { /* logging must never break an update */ }
  };
  autoUpdater.logger = {
    info: (m: unknown) => logUpdate('INFO', m),
    warn: (m: unknown) => logUpdate('WARN', m),
    error: (m: unknown) => logUpdate('ERROR', m),
    debug: (m: unknown) => logUpdate('DEBUG', m)
  };

  autoUpdater.autoDownload = true;
  autoUpdater.autoInstallOnAppQuit = false;

  autoUpdater.on('checking-for-update', () => setUpdateState({ phase: 'checking' }));
  autoUpdater.on('update-available', (info) => setUpdateState({ phase: 'available', version: info?.version }));
  autoUpdater.on('update-not-available', () => setUpdateState({ phase: 'not-available' }));
  autoUpdater.on('error', (err) => setUpdateState({ phase: 'error', error: err.message }));
  autoUpdater.on('download-progress', (progressObj) => {
    setUpdateState({ phase: 'downloading', percent: Math.round(progressObj.percent) });
  });
  autoUpdater.on('update-downloaded', (info) => setUpdateState({ phase: 'downloaded', version: info?.version }));
}

function setUpdateState(next: UpdateState) {
  updateState = next;
  for (const w of [popupWindow, settingsWindow]) {
    if (w && !w.isDestroyed()) {
      w.webContents.send('update:state', updateState);
    }
  }
}

function triggerUpdateCheck() {
  if (!app.isPackaged) {
    setUpdateState({ phase: 'not-available' });
    return;
  }
  autoUpdater.checkForUpdates().catch(err => {
    setUpdateState({ phase: 'error', error: err.message });
  });
}

app.whenReady().then(() => {
  // Match the installer's appId so a taskbar button (when the user enables the
  // taskbar icon) groups under the app's identity and pins to the right target.
  if (process.platform === 'win32') app.setAppUserModelId('com.zalmanlevy.mathpopup');
  registerIPC();
  const initial = loadSettings();
  applyThemeSource(initial.theme);
  // Push theme to all open windows whenever the OS or themeSource changes.
  nativeTheme.on('updated', broadcastTheme);
  buildTray();
  // Sync the OS auto-launch entry with the saved setting on every boot, so
  // toggling the setting takes effect from then on (including any path
  // changes if the project was moved).
  applyStartup(initial.launchAtStartup);
  // When launched at OS login, start hidden — tray icon only, no popup.
  if (!startedHidden) createPopup();

  // Optional global shortcut to toggle the popup. Ctrl+Alt+M.
  globalShortcut.register('Control+Alt+M', togglePopup);

  // Update checks: a delayed first check (so launch isn't slowed) plus a
  // recurring 4h interval. Gated to packaged builds — autoUpdater can't pull
  // releases from the dev tree.
  if (app.isPackaged) {
    setTimeout(triggerUpdateCheck, INITIAL_UPDATE_DELAY_MS);
    setInterval(triggerUpdateCheck, UPDATE_CHECK_INTERVAL_MS);
  }

  // Ensure any target="_blank" links open in the user's default web browser
  app.on('web-contents-created', (_, contents) => {
    contents.setWindowOpenHandler(({ url }) => {
      if (url.startsWith('http')) {
        require('electron').shell.openExternal(url);
      }
      return { action: 'deny' };
    });
  });
});

app.on('window-all-closed', (e: Electron.Event) => {
  // Keep the app alive in the tray even when all windows are closed.
  e.preventDefault();
});

app.on('before-quit', () => {
  flushSettings();
  updateObsidianWatchers([]);
  // Guard: when a second instance loses the single-instance lock it calls
  // app.quit() before whenReady fires, and globalShortcut throws if used
  // before the app is ready.
  if (app.isReady()) globalShortcut.unregisterAll();
});

// Single-instance lock so a second launch focuses the existing popup.
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    togglePopup();
  });
}
