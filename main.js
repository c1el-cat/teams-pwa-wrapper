const { app, BrowserWindow, ipcMain, shell, screen, Menu, session } = require('electron');
const path = require('path');

let mainWindow;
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

// File / Edit / View などのデフォルトメニューバーを非表示にする
// Menu.setApplicationMenu(null);

function createWindow() {
  // OS標準の通知(Web Notification API経由)は独自の通知ウィンドウと重複するため、
  // このパーティションでは notifications パーミッションを常に拒否し、
  // Chromium/Electronがnative OS通知を出さないようにする。
  // (Teams本体のJSには一切手を加えないので、preload.jsのDOM監視ベースの
  //  独自通知には影響しない)
  const teamsSession = session.fromPartition('persist:teams');

  teamsSession.setPermissionCheckHandler((webContents, permission) => {
    if (permission === 'notifications') return false;
    return true;
  });

  teamsSession.setPermissionRequestHandler((webContents, permission, callback) => {
    if (permission === 'notifications') return callback(false);
    callback(true);
  });

  mainWindow = new BrowserWindow({
    width: 1280,
    height: 800,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      // セッション(ログイン状態)を永続化するための専用パーティション
      partition: 'persist:teams',
      // ウィンドウが最小化/非表示になるとChromiumはrequestAnimationFrameや
      // タイマーを大きくスロットリングする(rAFは非表示中はほぼ発火しなくなる)。
      // preload.js の通知検知処理(waitForEntranceSettle内のnextAnimationFrame等)
      // はこれに依存しているため、falseにしてスロットリングを無効化しないと
      // 最小化中は通知の取得処理そのものが止まってしまう。
      backgroundThrottling: false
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
    // クイック返信欄への文字入力等を受け付けるにはフォーカス可能である必要がある。
    // ただし表示された瞬間に他アプリの操作を奪うのは避けたいので、
    // 初期表示はshowInactive()で行い、実際にクリックされた時だけOSが
    // 自然にフォーカスを移す形にする。
    focusable: true,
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
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      mainWindow.webContents.send('notification-click-callback', payload.id);
    }
    closeThisWindow();
  };
}

function closeNotificationById(id) {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) win.close();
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

// リアクション送信確認の演出など、role属性を持たないポップアップの複製を
// 該当する通知ウィンドウへ中継する。
ipcMain.on('notification-overlay', (event, { id, html }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-overlay', { html });
  }
});

ipcMain.on('notification-overlay-clear', (event, { id }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-overlay-clear');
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

// 「…」メニューや絵文字リアクションピッカーなど、複製に成功したポップアップの
// HTMLを、対応する通知ウィンドウへ中継して表示させる。
ipcMain.on('notification-submenu', (event, { id, html }) => {
  const win = notificationWindows.find((w) => w.__id === id);
  if (win && !win.isDestroyed()) {
    win.webContents.send('notification-submenu', { html });
  }
});

// 「…」その他操作や絵文字リアクションなど、Teams本体側にメニュー/ピッカーが
// 新たに開いた場合、そのUIはmainWindow側にしか描画されないため、
// ユーザーが操作を続けられるようmainWindowを前面に出す。
// (通知ウィンドウ自体は閉じない。クイック返信など通知内で完結する操作には影響しない)
ipcMain.on('notification-action-opened-popup', (event) => {
  if (mainWindow && !mainWindow.isDestroyed()) {
    if (mainWindow.isMinimized()) mainWindow.restore();
    mainWindow.focus();
  }
});