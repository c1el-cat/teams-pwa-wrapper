const { app, BrowserWindow, ipcMain, shell, screen, Menu, session, dialog, Tray, nativeImage } = require('electron');
const path = require('path');

const useOffscreen = process.argv.includes('--teams-offscreen');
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
// Both rendering modes share one profile. A second process would open its
// own notifications and contend for the same Chromium storage.
if (!app.requestSingleInstanceLock()) {
  app.exit(0);
} else {
  app.on('second-instance', showTeams);
}
const notificationWindows = [];

const NOTIF_WIDTH_FALLBACK = 340; // 実測幅が取れなかった時のデフォルト
const NOTIF_MIN_WIDTH = 260;
const NOTIF_MAX_WIDTH = 480;
const NOTIF_MIN_HEIGHT = 60;
const NOTIF_MAX_HEIGHT = 360; // リアクションピッカー等のサブメニューを追加表示できるよう余裕を持たせる
const NOTIF_MARGIN = 12;
// 通知は基本的に「Teams側の元のトースト要素が消えたタイミング」で閉じる
// (preload.jsが検知して'notification-source-removed'を送ってくる)。
// これは、その仕組みが何らかの理由で働かなかった場合の保険的な上限であり、
// 通常はここまで待たずにもっと早く閉じる。
const NOTIF_FALLBACK_CLOSE_MS = 5 * 60 * 1000; // 5分
const NOTIF_SIZE_FALLBACK_MS = 800; // レンダラーからの高さ報告が来なかった時の保険

let notificationSource;
async function getPresenceWindow() {
  if (notificationSource && !notificationSource.isDestroyed()) return notificationSource;
  if (useOffscreen) throw new Error('Notification renderer unavailable');
  // Classic notifications have no Teams page of their own.
  const url = new URL(mainWindow.webContents.getURL());
  if (!['https://teams.microsoft.com', 'https://teams.live.com', 'https://teams.cloud.microsoft'].includes(url.origin)) {
    throw new Error('Teams sign-in required');
  }
  const win = new BrowserWindow({ show: false, width: 1280, height: 800,
    webPreferences: { partition: 'persist:teams', backgroundThrottling: false, sandbox: true } });
  notificationSource = win;
  win.webContents.setAudioMuted(true);
  win.webContents.setUserAgent(mainWindow.webContents.getUserAgent());
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  try {
    await win.loadURL(url.origin + '/v2/');
    return win;
  } catch (error) {
    if (!win.isDestroyed()) win.destroy();
    throw error;
  }
}
const presenceMenu = require('./presence')(getPresenceWindow, dialog,
  () => useOffscreen ? notificationSource : mainWindow);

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
      preload: path.join(__dirname, useOffscreen ? 'offscreen/owner.js' : 'preload.js'),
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
  if (useOffscreen) notificationSource = require('./offscreen/controller')(mainWindow, ua).source;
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
    (!useOffscreen || (mainWindow && !mainWindow.isDestroyed() && contents === mainWindow.webContents));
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

function clamp(value, min, max) {
  return Math.min(Math.max(value, min), max);
}

// 通知を画面右下に、下から上へ積み上げる形で配置する
function repositionNotificationWindows() {
  const { workArea } = screen.getPrimaryDisplay();
  let offsetFromBottom = NOTIF_MARGIN;

  // 新しい通知ほど下に来るよう、配列の末尾(最新)から積む
  for (let i = notificationWindows.length - 1; i >= 0; i--) {
    const win = notificationWindows[i];
    if (win.isDestroyed()) continue;
    const [w, h] = win.getSize();
    // 画面の右端 (workArea.x + workArea.width) から
    // ウィンドウ幅(w)とマージン(NOTIF_MARGIN)を引いた位置に計算
    const x = workArea.x + workArea.width - w - NOTIF_MARGIN;
    const y = workArea.y + workArea.height - offsetFromBottom - h;
    win.setPosition(x, y);
    offsetFromBottom += h + NOTIF_MARGIN;
  }
}

function showNotificationWindow(payload) {
  const targetWidth = clamp(
    Math.ceil(payload.width || NOTIF_WIDTH_FALLBACK),
    NOTIF_MIN_WIDTH,
    NOTIF_MAX_WIDTH
  );

  const notifWin = new BrowserWindow({
    width: targetWidth,
    height: NOTIF_MIN_HEIGHT,
    frame: false,
    transparent: true,
    alwaysOnTop: true,
    skipTaskbar: true,
    resizable: false,
    focusable: true,
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'notification-preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  notifWin.__id = payload.id;
  notifWin.__pendingPayload = payload;
  notificationWindows.push(notifWin);

  notifWin.loadFile(path.join(__dirname, 'notification.html'));

  notifWin.webContents.once('did-finish-load', () => {
    notifWin.webContents.send('notification-payload', notifWin.__pendingPayload);
    delete notifWin.__pendingPayload;
  });

  let revealed = false;
  const revealOnce = (height) => {
    if (revealed || notifWin.isDestroyed()) return;
    revealed = true;
    const h = clamp(Math.ceil(height || NOTIF_MIN_HEIGHT), NOTIF_MIN_HEIGHT, NOTIF_MAX_HEIGHT);
    notifWin.setContentSize(targetWidth, h);
    repositionNotificationWindows();
    notifWin.showInactive();
  };

  // サブメニュー(リアクションピッカー等)の追加表示で内容の高さが変わった時にも
  // 追従してリサイズできるよう、初回表示後もこのチャンネルは生かしたままにする
  // (.onceではなく.onで登録)。
  const resizeToContent = (height) => {
    if (notifWin.isDestroyed()) return;
    const h = clamp(Math.ceil(height || NOTIF_MIN_HEIGHT), NOTIF_MIN_HEIGHT, NOTIF_MAX_HEIGHT);
    notifWin.setContentSize(targetWidth, h);
    repositionNotificationWindows();
  };

  const sizeChannel = `notification-content-size:${payload.id}`;
  const sizeListener = (event, size) => {
    if (!revealed) {
      revealOnce(size?.height);
    } else {
      resizeToContent(size?.height);
    }
  };
  ipcMain.on(sizeChannel, sizeListener);

  // レンダラーからの高さ報告が来ない場合に備えた保険(固定サイズで表示)
  const fallbackTimer = setTimeout(() => revealOnce(NOTIF_MIN_HEIGHT), NOTIF_SIZE_FALLBACK_MS);

  const closeThisWindow = () => {
    if (notifWin.isDestroyed()) return;
    notifWin.close();
  };

  // 元要素の消滅通知が何らかの理由で来なかった場合の保険。
  // 通常はこれより先に'notification-source-removed'で閉じられる。
  const fallbackCloseTimer = setTimeout(closeThisWindow, NOTIF_FALLBACK_CLOSE_MS);

  notifWin.on('closed', () => {
    clearTimeout(fallbackCloseTimer);
    clearTimeout(fallbackTimer);
    ipcMain.removeListener(sizeChannel, sizeListener);

    const idx = notificationWindows.indexOf(notifWin);
    if (idx !== -1) notificationWindows.splice(idx, 1);
    repositionNotificationWindows();

    // Teams側(ページ)へ、このNotificationインスタンスはもう閉じられたと伝える
    if (mainWindow && !mainWindow.isDestroyed()) {
      mainWindow.webContents.send('notification-window-closed', payload.id);
    }
  });

  // このウィンドウがクリックされたら、Teams本体を前面に出しつつ
  // 元のNotificationインスタンスのクリックハンドラも発火させてから閉じる
  notifWin.__onClickHandler = () => {
    if (mainWindow && !mainWindow.isDestroyed()) {
      showTeams();
      mainWindow.webContents.send('notification-click-callback', payload.id);
    }
    closeThisWindow();
  };
}

function closeNotificationById(id) {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) win.close();
}

ipcMain.on('notification-hover', (event, hovered) => {
  const win = notificationWindows.find(w => !w.isDestroyed() && w.webContents === event.sender);
  if (win && mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('notification-hover', { id: win.__id, hovered });
  }
});

ipcMain.on('notification-window-clicked', (event) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  if (win && win.__onClickHandler) win.__onClickHandler();
});

ipcMain.on('notification-detected', (event, payload) => {
  console.log('[notification-detected]', payload.id);
  showNotificationWindow(payload);
});

// ページ側でNotificationインスタンスの.close()が呼ばれた時、
// 対応する分離ウィンドウを閉じる
ipcMain.on('notification-instance-closed', (event, id) => {
  closeNotificationById(id);
});

// Teams側の元のトースト要素(DOM)が画面から消えたことをpreload.jsが検知した時、
// 対応する分離ウィンドウも同じタイミングで閉じる。
// これにより、固定秒数の自動クローズではなく「元の通知が表示されている間だけ
// こちらの通知も表示され続ける」動きになる(通話着信のような、Teams側が長く
// 出し続ける通知にもそのまま追従する)。
ipcMain.on('notification-source-removed', (event, id) => {
  closeNotificationById(id);
});

// 通知ウィンドウ上でのボタンクリックやクイック返信の送信を、
// Teams本体(mainWindow)側のpreload.jsへ中継する。
// 実際の操作(応答/拒否/送信)はpreload.js側で、対応する
// 「本物の(画面には出していないだけの)要素」に対して代理実行される。
ipcMain.on('notification-action', (event, action) => {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('notification-action', action);
  }
});

// 通知ウィンドウ上でリアクションボタン等にマウスが乗った/離れたことを
// Teams本体(mainWindow)側のpreload.jsへ中継する。本物の要素へのhover再現と
// ツールチップの取得はpreload.js側で行う。
ipcMain.on('notification-action-hover', (event, payload) => {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('notification-action-hover', payload);
  }
});

// リアクションボタン等のホバーで取得したツールチップの複製を、
// 該当する通知ウィンドウへ中継する。
ipcMain.on('notification-tooltip', (event, { id, actionId, html }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-tooltip', { actionId, html });
  }
});

ipcMain.on('notification-tooltip-clear', (event, { id, actionId }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-tooltip-clear', { actionId });
  }
});

ipcMain.on('notification-update', (event, payload) => {
  if (event.sender !== mainWindow?.webContents) return;
  const win = notificationWindows.find(w => w.__id === payload.id);
  if (!win || win.isDestroyed()) return;
  if (win.__pendingPayload) win.__pendingPayload = payload;
  else win.webContents.send('notification-payload', payload);
});

// 「…」メニューや絵文字リアクションピッカーなど、複製に成功したポップアップの
// HTMLを、対応する通知ウィンドウへ中継して表示させる。
ipcMain.on('notification-submenu', (event, { id, html, offset }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-submenu', { html, offset });
  }
});

// 「…」その他操作や絵文字リアクションなど、Teams本体側にメニュー/ピッカーが
// 新たに開いた場合、そのUIはmainWindow側にしか描画されないため、
// ユーザーが操作を続けられるようmainWindowを前面に出す。
// (通知ウィンドウ自体は閉じない。クイック返信など通知内で完結する操作には影響しない)
ipcMain.on('notification-action-opened-popup', (event) => {
  if (mainWindow && !mainWindow.isDestroyed()) {
    showTeams();
  }
});
