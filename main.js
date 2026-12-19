const { app, BrowserWindow, shell, Menu, session, dialog, Tray, nativeImage } = require('electron');
const path = require('path');

let mainWindow;
let tray, quitting = false;
app.on('web-contents-created', (_, contents) => {
  contents.on('will-prevent-unload', event => {
    // Ignore a page's beforeunload veto only during an explicit app quit.
    if (quitting) event.preventDefault();
  });
});
app.on('before-quit', () => {
  if (quitting) return;
  quitting = true;
  // A hung background renderer may never answer the close request.
  setTimeout(() => app.exit(0), 5000).unref();
});
app.on('will-quit', () => tray?.destroy());
function showTeams() {
  if (quitting || !mainWindow || mainWindow.isDestroyed()) return;
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.show();
  mainWindow.focus();
}
// Avoid duplicate notifications and contention for the same Chromium profile.
if (!app.requestSingleInstanceLock()) {
  app.exit(0);
} else {
  app.on('second-instance', showTeams);
}

let notificationSource;
const presenceMenu = require('./presence')(() => notificationSource, dialog);

function statusSubmenu() {
  return { label: 'ステータス', submenu: presenceMenu.bindMenu(Menu.buildFromTemplate(presenceMenu())) };
}

function installTray() {
  // A monochrome T for the macOS menu bar.
  const pixels = Buffer.alloc(32 * 32 * 4);
  for (let y = 4; y < 28; y++) {
    for (let x = 4; x < 28; x++) {
      if (y < 9 || (x >= 13 && x < 19)) {
        pixels.writeUInt32LE(process.platform === 'darwin' ? 0xff000000 : 0xffffffff, (y * 32 + x) * 4);
      }
    }
  }
  const icon = nativeImage.createFromBitmap(pixels, { width: 32, height: 32, scaleFactor: 2 });
  if (process.platform === 'darwin') icon.setTemplateImage(true);
  tray = new Tray(icon);
  tray.setToolTip('Teams');
  tray.setContextMenu(Menu.buildFromTemplate([
    { label: 'Teams を開く', click: showTeams },
    { type: 'separator' },
    statusSubmenu(),
    { type: 'separator' },
    { label: 'Teams を終了', click: () => setImmediate(() => app.quit()) }
  ]));
}

function installMacMenu() {
  const menu = Menu.buildFromTemplate([
    { role: 'appMenu' },
    { label: 'Teams', submenu: [statusSubmenu(), {
      label: 'パスキーで開く（別ブラウザ）',
      click() {
        try {
          require('./passkey')();
        } catch (error) {
          dialog.showErrorBox('Teams', error.message);
        }
      }
    }] },
    { role: 'editMenu' }, { role: 'viewMenu' }, { role: 'windowMenu' }
  ]);
  Menu.setApplicationMenu(menu);
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'offscreen/owner.js'),
      backgroundThrottling: false,
      contextIsolation: true,
      nodeIntegration: false,
      // セッション(ログイン状態)を永続化するための専用パーティション
      partition: 'persist:teams'
    }
  });

  mainWindow.on('close', event => {
    if (quitting) return;
    event.preventDefault();
    mainWindow.hide();
  });

  // Teams Web はブラウザのUser-Agentをチェックして警告を出すことがあるため、
  // Electron特有の文字列を除去してEdgeっぽく見せる
  const ua = mainWindow.webContents
    .getUserAgent()
    .replace(/\sElectron\/[\d.]+/, '') + ' Edg/120.0.0.0';
  mainWindow.webContents.setUserAgent(ua);

  require('./offscreen/zoom')(mainWindow.webContents);
  notificationSource = require('./offscreen/controller')(mainWindow, ua).source;
  mainWindow.loadURL('https://teams.microsoft.com/v2/');


  // Teams内から開かれる外部リンク(招待URLなど)はOSのデフォルトブラウザで開く
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });
}

app.whenReady().then(() => {
  const { configureTouchId, installAccountPicker } = require('./webauthn');
  if (process.platform === 'darwin') {
    // macOS のパスキー選択は、端末専用 Touch ID の権限とは別に設定する。
    try {
      app.configureWebAuthn({ platformPasskeys: true });
      console.info('[WebAuthn] macOS のパスキー認証を設定しました');
    } catch (error) {
      console.error('[WebAuthn] macOS のパスキー設定に失敗しました', error.message);
    }
    configureTouchId(app);
  }
  const teamsSession = session.fromPartition('persist:teams');
  installAccountPicker(teamsSession, dialog);

  // 分離通知との二重表示を防ぐ。
  const allow = (contents, permission) => permission !== 'notifications' &&
    mainWindow && !mainWindow.isDestroyed() && contents === mainWindow.webContents;
  teamsSession.setPermissionCheckHandler(allow);
  teamsSession.setPermissionRequestHandler((contents, permission, callback) => callback(!!allow(contents, permission)));
  if (process.platform === 'darwin') installMacMenu();
  createWindow();
  installTray();
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
  if (quitting) return;
  if (!mainWindow || mainWindow.isDestroyed()) createWindow();
  else showTeams();
});
