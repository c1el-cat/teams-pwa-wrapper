const { app, BrowserWindow, shell, Menu, session, dialog, Tray, nativeImage, ipcMain, Notification } = require('electron');
const path = require('path');

// Keep Teams ringtones out of OS Now Playing without muting call audio.
// Chromium initializes media integration before app.whenReady().
const disabledFeatures = new Set(app.commandLine.getSwitchValue('disable-features').split(',').filter(Boolean));
disabledFeatures.add('HardwareMediaKeyHandling');
disabledFeatures.add('MediaSessionService');
app.commandLine.appendSwitch('disable-features', [...disabledFeatures].join(','));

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
let lastPopout = 0, chatTimer, chatAlert;
function popoutShown() {
  lastPopout = Date.now();
  clearTimeout(chatTimer);
  chatAlert?.close();
  chatAlert = null;
}
ipcMain.on('osr-owner-toast', event => {
  if (quitting || !mainWindow || mainWindow.isDestroyed() ||
      event.sender !== mainWindow.webContents || event.senderFrame !== event.sender.mainFrame ||
      !isTeams(event.sender.getURL()) || Date.now() - lastPopout < 1200) return;
  clearTimeout(chatTimer);
  chatTimer = setTimeout(() => {
    if (quitting || mainWindow.isDestroyed() || activeCall || !Notification.isSupported()) return;
    console.warn('[offscreen] Main window received a toast without a popout');
    chatAlert?.close();
    chatAlert = new Notification({ title: 'Teams', body: '新しい通知があります', silent: true });
    chatAlert.on('click', showTeams);
    chatAlert.show();
  }, 1200);
});
const callWindows = new WeakSet();
const isTeams = url => ['https://teams.microsoft.com', 'https://teams.live.com',
  'https://teams.cloud.microsoft'].includes(URL.parse(url || '')?.origin);
let answerUntil = 0;
ipcMain.on('osr-answer-gesture', event => {
  if (!mainWindow || mainWindow.isDestroyed() || event.sender !== mainWindow.webContents ||
      event.senderFrame !== event.sender.mainFrame || !isTeams(event.sender.getURL())) return;
  answerUntil = Date.now() + 10000;
  restoreRingAudio?.();
  clearCallAlert();
});
let callAlert;
let activeCall = 0;
let restoreRingAudio;
ipcMain.on('osr-dismiss-call', event => {
  if (!activeCall || quitting || !notificationSource || notificationSource.isDestroyed() ||
      event.sender !== notificationSource.webContents || event.senderFrame !== event.sender.mainFrame ||
      !isTeams(event.sender.getURL()) || !mainWindow || mainWindow.isDestroyed()) return;
  const owner = mainWindow.webContents;
  if (!isTeams(owner.getURL())) return;
  clearCallAlert();
  owner.send('osr-dismiss-call', activeCall);
  // Some Teams builds keep ringing after dismissing the card. Limit the
  // fallback mute to this ring and preserve an existing user mute.
  if (owner.isAudioMuted() || !owner.isCurrentlyAudible()) return;
  owner.setAudioMuted(true);
  const timer = setTimeout(() => restoreRingAudio?.(), 60000);
  restoreRingAudio = () => {
    clearTimeout(timer);
    owner.removeListener('audio-state-changed', onAudioChange);
    if (!owner.isDestroyed()) owner.setAudioMuted(false);
    restoreRingAudio = null;
  };
  function onAudioChange({ audible }) {
    if (audible === false) restoreRingAudio?.();
  }
  owner.on('audio-state-changed', onAudioChange);
});
let pendingAnswer = false;
function answerInTeams(action) {
  if (pendingAnswer) return;
  restoreRingAudio?.();
  pendingAnswer = true;
  showTeams();
  mainWindow.webContents.send('osr-answer-call', activeCall, action);
}
ipcMain.on('osr-forward-answer', (event, action) => {
  if (quitting || !notificationSource || notificationSource.isDestroyed() ||
      event.sender !== notificationSource.webContents || event.senderFrame !== event.sender.mainFrame ||
      !isTeams(event.sender.getURL()) || !mainWindow || mainWindow.isDestroyed() ||
      !isTeams(mainWindow.webContents.getURL()) || !['audio','video'].includes(action)) return;
  answerInTeams(action);
});
ipcMain.on('osr-answer-point', (event, sequence, x, y) => {
  if (!pendingAnswer || quitting || !mainWindow || mainWindow.isDestroyed() ||
      event.sender !== mainWindow.webContents || event.senderFrame !== event.sender.mainFrame ||
      !isTeams(event.sender.getURL())) return;
  pendingAnswer = false;
  if (!Number.isFinite(x) || !Number.isFinite(y)) {
    console.warn('[Teams] Answer failed: owner call button unavailable');
    dialog.showMessageBox(mainWindow, { message: 'メイン画面で着信の応答ボタンを確認できませんでした。', type: 'warning' });
    return;
  }
  if (!activeCall || activeCall !== sequence || !mainWindow.isFocused()) return;
  const zoom = event.sender.getZoomFactor();
  const point = { x: Math.round(x * zoom), y: Math.round(y * zoom) };
  answerUntil = Date.now() + 10000;
  for (const type of ['mouseDown', 'mouseUp']) {
    event.sender.sendInputEvent({ type, ...point, button: 'left', clickCount: 1 });
  }
});
function clearCallAlert() {
  const alert = callAlert;
  callAlert = null;
  alert?.close();
}
ipcMain.on('osr-incoming-call', (event, sequence) => {
  if (quitting || !mainWindow || mainWindow.isDestroyed() ||
      event.sender !== mainWindow.webContents || event.senderFrame !== event.sender.mainFrame ||
      !['https://teams.microsoft.com', 'https://teams.live.com', 'https://teams.cloud.microsoft']
        .includes(URL.parse(event.sender.getURL())?.origin)) return;
  clearCallAlert();
  restoreRingAudio?.();
  activeCall = sequence;
  if (!sequence) return;
  // The offscreen card remains available if the OS cannot post a banner.
  // Only an explicit click or answer action should activate the main window.
  if (!Notification.isSupported()) return;
  const alert = new Notification({ title: 'Teams に着信があります',
    body: 'クリックして応答画面を開く', silent: true, timeoutType: 'never',
    actions: [{ type: 'button', text: '音声で応答' }] });
  callAlert = alert;
  alert.on('action', (_, index) => {
    if (index !== 0 || alert !== callAlert || quitting || mainWindow.isDestroyed()) return;
    answerInTeams('audio');
  });
  alert.on('click', () => { if (alert === callAlert) showTeams(); });
  alert.on('failed', () => {
    if (alert === callAlert) callAlert = null;
  });
  alert.show();
});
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
  mainWindow.on('closed', () => {
    restoreRingAudio?.();
    clearCallAlert();
  });
  mainWindow.webContents.on('did-start-navigation', event => {
    if (event.isMainFrame && !event.isSameDocument) {
      restoreRingAudio?.();
      activeCall = 0;
      pendingAnswer = false;
      clearCallAlert();
    }
  });
  mainWindow.webContents.on('render-process-gone', () => {
    restoreRingAudio?.();
    clearCallAlert();
  });

  // Teams Web はブラウザのUser-Agentをチェックして警告を出すことがあるため、
  // Electron特有の文字列を除去してEdgeっぽく見せる
  const ua = mainWindow.webContents
    .getUserAgent()
    .replace(/\sElectron\/[\d.]+/, '') + ' Edg/120.0.0.0';
  mainWindow.webContents.setUserAgent(ua);

  require('./offscreen/zoom')(mainWindow.webContents);
  notificationSource = require('./offscreen/controller')(mainWindow, ua, null, popoutShown).source;
  mainWindow.loadURL('https://teams.microsoft.com/v2/');


  // Teams may open a blank window synchronously and populate it after answering.
  const owner = mainWindow.webContents;
  owner.setWindowOpenHandler(({ url }) => {
    if (Date.now() < answerUntil && isTeams(owner.getURL()) &&
        (url === 'about:blank' || isTeams(url))) {
      answerUntil = 0;
      return { action: 'allow', overrideBrowserWindowOptions: {
        show: true, webPreferences: { partition: 'persist:teams', sandbox: true,
          contextIsolation: true, nodeIntegration: false, backgroundThrottling: false }
      } };
    }
    if (url !== 'about:blank') shell.openExternal(url);
    return { action: 'deny' };
  });
  owner.on('did-create-window', win => {
    const contents = win.webContents;
    callWindows.add(contents);
    contents.setUserAgent(ua);
    contents.setWindowOpenHandler(() => ({ action: 'deny' }));
    win.show();
    win.focus();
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
  function allow(contents, permission, origin) {
    if (permission === 'notifications' || !mainWindow || mainWindow.isDestroyed()) return false;
    if (contents === mainWindow.webContents) return true;
    if (!callWindows.has(contents) || permission !== 'media') return false;
    const url = contents.getURL();
    return isTeams(origin) && (url === 'about:blank' || isTeams(url));
  }
  teamsSession.setPermissionCheckHandler(allow);
  teamsSession.setPermissionRequestHandler((contents, permission, callback, details) =>
    callback(allow(contents, permission, details.securityOrigin || details.requestingUrl)));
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
