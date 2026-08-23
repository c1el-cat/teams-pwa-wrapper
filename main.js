const { app, BrowserWindow, ipcMain, shell, screen, Menu } = require('electron');
const path = require('path');

let mainWindow;
const notificationWindows = [];

const NOTIF_WIDTH_FALLBACK = 340; // 実測幅が取れなかった時のデフォルト
const NOTIF_MIN_WIDTH = 260;
const NOTIF_MAX_WIDTH = 480;
const NOTIF_MIN_HEIGHT = 60;
const NOTIF_MAX_HEIGHT = 260;
const NOTIF_MARGIN = 12;
const NOTIF_AUTO_CLOSE_MS = 6000;
const NOTIF_SIZE_FALLBACK_MS = 800; // レンダラーからの高さ報告が来なかった時の保険

// File / Edit / View などのデフォルトメニューバーを非表示にする
Menu.setApplicationMenu(null);

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      // セッション(ログイン状態)を永続化するための専用パーティション
      partition: 'persist:teams'
    }
  });

  // Teams Web はブラウザのUser-Agentをチェックして警告を出すことがあるため、
  // Electron特有の文字列を除去してEdgeっぽく見せる
  const ua = mainWindow.webContents
    .getUserAgent()
    .replace(/\sElectron\/[\d.]+/, '') + ' Edg/120.0.0.0';
  mainWindow.webContents.setUserAgent(ua);

  mainWindow.loadURL('https://teams.microsoft.com/v2/');


  // Teams内から開かれる外部リンク(招待URLなど)はOSのデフォルトブラウザで開く
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });
}

app.whenReady().then(createWindow);

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) createWindow();
});

// --- 通知の分離ウィンドウ表示 ---
//
// Teams Webは「見ていない会話」からのメッセージをWeb Notification API
// (new Notification(...))経由でOS通知として出す。preload.js側でこの
// コンストラクタをフックし、本物のOS通知は出さずにここへtitle/body/iconだけを
// 転送してもらい、独自の分離ウィンドウとして描画する。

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
    transparent: false,
    backgroundColor: '#2b2b2b',
    alwaysOnTop: true,
    skipTaskbar: true,
    resizable: false,
    focusable: false,
    show: false, // 実サイズが確定してから表示する
    webPreferences: {
      preload: path.join(__dirname, 'notification-preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  notifWin.__id = payload.id;
  notificationWindows.push(notifWin);

  notifWin.loadFile(path.join(__dirname, 'notification.html'));

  notifWin.webContents.once('did-finish-load', () => {
    notifWin.webContents.send('notification-payload', {
      id: payload.id,
      title: payload.title,
      html: payload.html
    });
  });

  let revealed = false;
  const revealOnce = (height) => {
    if (revealed || notifWin.isDestroyed()) return;
    revealed = true;
    const h = clamp(Math.ceil(height || NOTIF_MIN_HEIGHT), NOTIF_MIN_HEIGHT, NOTIF_MAX_HEIGHT);
    notifWin.setContentSize(targetWidth, h);
    repositionNotificationWindows();
    notifWin.show();
  };

  const sizeChannel = `notification-content-size:${payload.id}`;
  const sizeListener = (event, size) => revealOnce(size?.height);
  ipcMain.once(sizeChannel, sizeListener);

  // レンダラーからの高さ報告が来ない場合に備えた保険(固定サイズで表示)
  const fallbackTimer = setTimeout(() => revealOnce(NOTIF_MIN_HEIGHT), NOTIF_SIZE_FALLBACK_MS);

  const closeThisWindow = () => {
    if (notifWin.isDestroyed()) return;
    notifWin.close();
  };

  const autoCloseTimer = setTimeout(closeThisWindow, NOTIF_AUTO_CLOSE_MS);

  notifWin.on('closed', () => {
    clearTimeout(autoCloseTimer);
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
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      mainWindow.webContents.send('notification-click-callback', payload.id);
    }
    closeThisWindow();
  };
}

ipcMain.on('notification-window-clicked', (event) => {
  const win = BrowserWindow.fromWebContents(event.sender);
  if (win && win.__onClickHandler) win.__onClickHandler();
});

ipcMain.on('notification-detected', (event, payload) => {
  console.log('[notification-detected]', payload.id, payload.title);
  showNotificationWindow(payload);
});

// ページ側でNotificationインスタンスの.close()が呼ばれた時、
// 対応する分離ウィンドウを閉じる
ipcMain.on('notification-instance-closed', (event, id) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) win.close();
});
