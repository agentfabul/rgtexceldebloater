/**
 * Excel Debloater desktop app (Electron main process).
 *
 * Runs the same local server as `npm start` on 127.0.0.1 and shows it in a window. Workbooks
 * never leave the computer. The server only answers this window (per-launch secret, see
 * src/server/http/access.ts). Temp files are deleted when the app quits.
 */
import { BrowserWindow, Menu, app, dialog, nativeTheme, session, type MenuItemConstructorOptions } from 'electron';
import { randomBytes } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { extname, join } from 'node:path';
import { loadConfig } from '../server/config.js';
import { startServer, type RunningServer } from '../server/start.js';

/**
 * The window's origin includes the port, and the history lives in that origin's localStorage,
 * so the app reuses the same port on every launch (saved in the user data folder).
 */
const DEFAULT_PORT = 47615;
const SETTINGS_FILE = 'desktop-settings.json';

let server: RunningServer | undefined;
let mainWindow: BrowserWindow | undefined;
let quitting = false;

async function savedPort(): Promise<number> {
  try {
    const data = JSON.parse(await readFile(join(app.getPath('userData'), SETTINGS_FILE), 'utf8')) as { port?: unknown };
    return typeof data.port === 'number' && Number.isInteger(data.port) && data.port > 1024 && data.port < 65536 ? data.port : DEFAULT_PORT;
  } catch {
    return DEFAULT_PORT;
  }
}

async function savePort(port: number): Promise<void> {
  await mkdir(app.getPath('userData'), { recursive: true });
  await writeFile(join(app.getPath('userData'), SETTINGS_FILE), JSON.stringify({ port }));
}

function hardenSession(origin: string): void {
  const ses = session.defaultSession;
  ses.setPermissionRequestHandler((_wc, _permission, callback) => callback(false));
  ses.setPermissionCheckHandler(() => false);
  ses.on('will-download', (_event, item) => {
    const name = item.getFilename();
    // Test hook: the end-to-end test saves without a dialog.
    const testDir = process.env.DEBLOATER_E2E_DOWNLOAD_DIR;
    if (testDir) {
      item.setSavePath(join(testDir, name));
      return;
    }
    const ext = extname(name).slice(1) || 'xlsx';
    item.setSaveDialogOptions({
      title: 'Save the debloated workbook',
      defaultPath: join(app.getPath('downloads'), name),
      filters: [{ name: 'Excel workbook', extensions: [ext] }],
    });
  });
  // Nothing outside the app's own origin may load in the window.
  app.on('web-contents-created', (_e, contents) => {
    contents.setWindowOpenHandler(() => ({ action: 'deny' }));
    contents.on('will-navigate', (event, url) => {
      if (!url.startsWith(`${origin}/`)) event.preventDefault();
    });
  });
}

function buildMenu(): Menu {
  const view: MenuItemConstructorOptions[] = [
    { role: 'reload' },
    { type: 'separator' },
    { role: 'resetZoom' },
    { role: 'zoomIn' },
    { role: 'zoomOut' },
    { type: 'separator' },
    { role: 'togglefullscreen' },
  ];
  if (!app.isPackaged) view.push({ type: 'separator' }, { role: 'toggleDevTools' });
  return Menu.buildFromTemplate([
    { label: 'File', submenu: [{ role: 'quit', label: 'Exit' }] },
    { label: 'View', submenu: view },
    {
      label: 'Help',
      submenu: [
        {
          label: 'About Excel Debloater',
          click: () =>
            void dialog.showMessageBox({
              type: 'info',
              title: 'About Excel Debloater',
              message: `Excel Debloater ${app.getVersion()}`,
              detail:
                'Shrinks bloated .xlsx and .xlsm workbooks. Every value, formula and format is kept and verified.\n\n' +
                'Your files stay on this computer. Temporary copies are deleted when you close the app.',
            }),
        },
      ],
    },
  ]);
}

function createWindow(): BrowserWindow {
  const win = new BrowserWindow({
    width: 1120,
    height: 860,
    minWidth: 420,
    minHeight: 480,
    show: false,
    title: 'Excel Debloater',
    autoHideMenuBar: true,
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#101513' : '#f4f6f5',
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: false },
  });
  win.once('ready-to-show', () => win.show());
  win.on('closed', () => {
    mainWindow = undefined;
  });
  return win;
}

async function start(): Promise<void> {
  const port = await savedPort();
  const accessToken = randomBytes(32).toString('hex');
  const config = loadConfig({
    ...process.env,
    HOST: '127.0.0.1',
    PORT: String(port),
    DATA_DIR: join(app.getPath('temp'), 'excel-debloater-desktop'),
  });
  server = await startServer({ config, fallbackToRandomPort: true, desktop: { accessToken } });
  if (server.port !== port) await savePort(server.port);

  hardenSession(server.url);
  Menu.setApplicationMenu(buildMenu());
  mainWindow = createWindow();
  await mainWindow.loadURL(`${server.url}/?token=${accessToken}`);
}

function fail(err: unknown): void {
  dialog.showErrorBox('Excel Debloater could not start', err instanceof Error ? err.message : String(err));
  app.exit(1);
}

// Test hook: end-to-end tests run with their own settings, history and single-instance lock.
if (process.env.DEBLOATER_USER_DATA_DIR) app.setPath('userData', process.env.DEBLOATER_USER_DATA_DIR);

if (!app.requestSingleInstanceLock()) {
  // Another copy is already running; it brings its window forward (see 'second-instance').
  app.quit();
} else {
  app.on('second-instance', () => {
    if (!mainWindow) return;
    if (mainWindow.isMinimized()) mainWindow.restore();
    mainWindow.focus();
  });
  app.on('window-all-closed', () => app.quit());
  app.on('before-quit', (event) => {
    if (quitting || !server) return;
    // Cancel running jobs and delete temp files before exiting.
    event.preventDefault();
    quitting = true;
    void server.stop().finally(() => app.exit(0));
  });
  app.whenReady().then(start).catch(fail);
}
