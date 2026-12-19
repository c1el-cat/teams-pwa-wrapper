const { BrowserWindow, ipcMain, screen } = require('electron');
const path = require('node:path');
const placement = require('./placement');

function contains(box, x, y) {
  return x >= box.x && y >= box.y && x < box.x + box.width && y < box.y + box.height;
}

// Paint only the toast and its related surfaces. Leave gaps transparent.
function crop(image, bounds, areas, scale) {
  const width = Math.round(bounds.width * scale);
  const height = Math.round(bounds.height * scale);
  const pixels = Buffer.alloc(width * height * 4);
  for (const area of areas) {
    const rect = { x: Math.round(area.x * scale), y: Math.round(area.y * scale),
      width: Math.round(area.width * scale), height: Math.round(area.height * scale) };
    const data = image.crop(rect).toBitmap();
    if (data.length !== rect.width * rect.height * 4) continue;
    const left = Math.round((area.x - bounds.x) * scale);
    const top = Math.round((area.y - bounds.y) * scale);
    const stride = rect.width * 4;
    for (let y = 0; y < rect.height && top + y < height; y++) {
      data.copy(pixels, ((top + y) * width + left) * 4, y * stride,
        y * stride + Math.min(width - left, rect.width) * 4);
    }
  }
  return { pixels, width, height, cssWidth: bounds.width, cssHeight: bounds.height };
}

function attach(owner, ua, fixture, onShown = () => {}) {
  const views = new Map();
  let preferredCorner = null;
  let latestItems = [];
  let focusedToast = null;
  const heldToasts = new Set();
  let holdTimer;
  let hoveredView, leaveTimer;

  function endHover(view) {
    if (hoveredView !== view) return;
    clearTimeout(leaveTimer);
    leaveTimer = null;
    hoveredView = null;
    if (valid() && !heldToasts.size && !view.menuOpen) wc.sendInputEvent({ type: 'mouseMove', x: 0, y: 0 });
  }

  function syncHover(view) {
    if (hoveredView !== view || !valid()) return;
    const cursor = screen.getCursorScreenPoint();
    const bounds = view.win.getContentBounds();
    const x = cursor.x - bounds.x + view.bounds.x;
    const y = cursor.y - bounds.y + view.bounds.y;
    if (view.frozen || !view.areas.some(r => contains(r, x, y))) {
      endHover(view);
      return;
    }
    const zoom = scaleGoal * wc.getZoomFactor();
    wc.sendInputEvent({ type: 'mouseMove', x: Math.round(x * zoom), y: Math.round(y * zoom) });
  }
  // The offscreen renderer can report DPR 1 even on a Retina screen.
  const scaleGoal = screen.getPrimaryDisplay().scaleFactor;
  const viewport = { width: 1280, height: 800 };
  const source = new BrowserWindow({
    width: Math.round(viewport.width * scaleGoal), height: Math.round(viewport.height * scaleGoal), useContentSize: true, show: false, transparent: true,
    webPreferences: { offscreen: true, backgroundThrottling: false, partition: 'persist:teams',
      contextIsolation: true, nodeIntegration: false, sandbox: true, preload: path.join(__dirname, 'source.js') }
  });
  const wc = source.webContents;
  // The visible Teams window remains responsible for notification sounds.
  // Mute only the hidden duplicate renderer used to paint popouts.
  wc.setAudioMuted(true);
  if (!fixture) require('./zoom')(wc);
  // Page zoom is shared across same-origin windows. Only emulate the device
  // on the hidden WebContents, leaving the owner's site zoom untouched.
  wc.on('dom-ready', () => {
    if (scaleGoal !== 1) wc.enableDeviceEmulation({
      screenPosition: 'desktop', screenSize: viewport, viewPosition: { x: 0, y: 0 },
      viewSize: viewport, deviceScaleFactor: scaleGoal, scale: scaleGoal
    });
  });
  wc.setUserAgent(ua);
  wc.setWindowOpenHandler(() => ({ action: 'deny' }));
  wc.setFrameRate(45);
  const valid = () => {
    if (wc.isDestroyed()) return false;
    if (fixture) return wc.getURL() === fixture;
    return ['https://teams.microsoft.com','https://teams.live.com','https://teams.cloud.microsoft'].includes(URL.parse(wc.getURL())?.origin);
  };

  function create(id) {
    const win = new BrowserWindow({
      show: false, width: 320, height: 100, frame: false, transparent: true,
      resizable: false, skipTaskbar: true, alwaysOnTop: true,
      webPreferences: { preload: path.join(__dirname, 'view.js'), sandbox: true,
        contextIsolation: true, nodeIntegration: false }
    });
    const view = { win, revision: 0 };
    console.info('[offscreen] Window opened', { id, window: win.id, scaleGoal });
    views.set(id, view);
    win.on('closed', () => {
      if (focusedToast === id) focusedToast = null;
      heldToasts.delete(id);
      endHover(view);
      views.delete(id);
      console.info('[offscreen] Window closed', { id });
    });
    win.webContents.once('did-finish-load', () => {
      view.ready = true;
      if (!wc.isDestroyed()) wc.invalidate();
    });
    win.loadFile(path.join(__dirname, 'view.html'));
    return view;
  }

  function applyLayout(items) {
    items = items.slice(-6);
    for (const [id, view] of views) if (!items.some(i => i.id === id)) {
      view.win.destroy();
      heldToasts.delete(id);
    }
    if (!heldToasts.size) {
      clearInterval(holdTimer);
      holdTimer = null;
    }
    const work = screen.getPrimaryDisplay().workArea;
    const positions = placement(items, viewport, work, preferredCorner);
    for (const { id, areas, anchor, menuOpen } of items.reverse()) {
      // Effects can extend a live notification, never create a window.
      if (anchor && !views.has(id)) continue;
      const view = views.get(id) || create(id);
      const menuClosed = view.menuOpen && !menuOpen;
      view.menuOpen = !!menuOpen;
      if (menuClosed && !hoveredView && !heldToasts.size) {
        wc.sendInputEvent({ type: 'mouseMove', x: 0, y: 0 });
      }
      const toast = anchor || areas[0];
      const boxes = anchor ? [anchor, ...areas] : areas;
      const x = Math.min(...boxes.map(r => r.x));
      const y = Math.min(...boxes.map(r => r.y));
      const width = Math.max(...boxes.map(r => r.x + r.width)) - x;
      const height = Math.max(...boxes.map(r => r.y + r.height)) - y;
      view.toast = toast;
      view.frozen = !!anchor;
      view.win.setIgnoreMouseEvents(view.frozen);
      if (view.bounds?.x !== x || view.bounds?.y !== y) view.revision++;
      view.bounds = { x, y, width, height };
      view.areas = areas;
      const position = positions.get(id);
      const left = Math.min(work.x + work.width - width, position.x + x - toast.x);
      const top = Math.min(work.y + work.height - height, position.y + y - toast.y);
      view.win.setBounds({ x: Math.max(work.x, left), y: Math.max(work.y, top), width, height });
      if (hoveredView === view && !leaveTimer) syncHover(view);
      if (view.frozen && focusedToast === id) resetFocus();
    }
    if (views.size) wc.invalidate();
  }

  function layout(event, items) {
    if (event.sender !== wc || event.senderFrame !== wc.mainFrame || !valid() || !Array.isArray(items)) return;
    latestItems = items;
    applyLayout(items);
  }

  function positionSetting(event, corner) {
    if (owner.isDestroyed() || event.sender !== owner.webContents || event.senderFrame !== owner.webContents.mainFrame) return;
    if (!['bottom-right', 'top-right', 'bottom-left', 'top-left'].includes(corner)) return;
    preferredCorner = corner;
    if (valid() && latestItems.length) applyLayout(latestItems);
  }

  function pointer(event, input) {
    const view = [...views.values()].find(v => v.win.webContents === event.sender);
    if (!view || view.frozen || !valid()) return;
    if (input.revision !== view.revision && input.type !== 'mouseLeave') {
      if (input.type === 'mouseMove') syncHover(view);
      return;
    }
    const x = Math.floor(view.bounds.x + input.x), y = Math.floor(view.bounds.y + input.y);
    if (input.type === 'mouseLeave' || !view.areas.some(r => contains(r, x, y))) {
      // Window resizing and the gap to a menu can both produce a transient exit.
      if (hoveredView === view && !leaveTimer) leaveTimer = setTimeout(() => {
        leaveTimer = null;
        syncHover(view);
      }, 100);
      return;
    }
    clearTimeout(leaveTimer);
    leaveTimer = null;
    hoveredView = view;
    const zoom = scaleGoal * wc.getZoomFactor();
    const mouse = { type: input.type, x: Math.round(x * zoom), y: Math.round(y * zoom) };
    if (input.type === 'mouseWheel') {
      mouse.deltaX = Math.round(input.deltaX * zoom);
      mouse.deltaY = Math.round(input.deltaY * zoom);
    } else if (input.type === 'mouseDown' || input.type === 'mouseUp') {
      mouse.button = 'left';
      mouse.clickCount = input.count || 1;
      if (input.type === 'mouseDown') {
        resetFocus();
        wc.sendInputEvent({ type: 'mouseMove', x: mouse.x, y: mouse.y });
      }
    } else if (input.type !== 'mouseMove') return;
    wc.sendInputEvent(mouse);
  }

  wc.on('paint', (_, dirty, image) => {
    if (!views.size || image.isEmpty() || !valid()) return;
    // Electron input coordinates are DIPs; bitmap crops use backing pixels.
    const scale = image.getSize().width * wc.getZoomFactor() / viewport.width;
    for (const view of views.values()) {
      if (!view.ready || !view.bounds) continue;
      const frame = crop(image, view.bounds, view.areas, scale);
      const toast = {
        x: Math.round((view.toast.x - view.bounds.x) * scale),
        y: Math.round((view.toast.y - view.bounds.y) * scale),
        width: Math.round(view.toast.width * scale), height: Math.round(view.toast.height * scale)
      };
      view.win.webContents.send('osr-frame', { ...frame, revision: view.revision,
        toast, frozen: view.frozen, remember: !view.frozen && view.areas.length === 1 });
      if (!view.win.isVisible()) {
        view.win.showInactive();
        onShown();
      }
    }
  });
  function settingsStatus(event, stage) {
    if (owner.isDestroyed() || event.sender !== owner.webContents || event.senderFrame !== owner.webContents.mainFrame) return;
    if (['received','missing-trigger','missing-entry','opening-settings','missing-tab','opened','selection-unconfirmed'].includes(stage)) {
      console.info('[offscreen] Notification settings:', stage);
    }
  }
  function openSettings(event, id) {
    if (event.sender !== wc || event.senderFrame !== wc.mainFrame || !valid() || owner.isDestroyed()) return;
    const url = URL.parse(owner.webContents.getURL());
    if (!url || (fixture ? url.href !== fixture : !['https://teams.microsoft.com',
      'https://teams.live.com', 'https://teams.cloud.microsoft'].includes(url.origin))) return;
    const view = views.get(id);
    if (view) {
      heldToasts.add(id);
      const zoom = scaleGoal * wc.getZoomFactor();
      wc.sendInputEvent({
        type: 'mouseMove',
        x: Math.round((view.toast.x + Math.min(24, view.toast.width / 2)) * zoom),
        y: Math.round((view.toast.y + Math.min(24, view.toast.height / 2)) * zoom)
      });
      if (!holdTimer) holdTimer = setInterval(() => {
        if (hoveredView) return;
        const current = [...heldToasts].map(key => views.get(key)).find(Boolean);
        if (!current || wc.isDestroyed()) return;
        const factor = scaleGoal * wc.getZoomFactor();
        wc.sendInputEvent({
          type: 'mouseMove',
          x: Math.round((current.toast.x + Math.min(24, current.toast.width / 2)) * factor),
          y: Math.round((current.toast.y + Math.min(24, current.toast.height / 2)) * factor)
        });
      }, 1000);
    }
    console.info('[offscreen] Notification settings: routed');
    if (owner.isMinimized()) owner.restore();
    owner.show();
    owner.focus();
    owner.webContents.send('osr-open-notification-settings');
  }
  function resetFocus() {
    const view = views.get(focusedToast);
    if (view && !view.win.isDestroyed()) view.win.webContents.send('osr-editor', null);
    focusedToast = null;
  }
  function focus(event, id, box) {
    if (event.sender !== wc || event.senderFrame !== wc.mainFrame || !valid()) return;
    if (focusedToast !== id) resetFocus();
    const view = views.get(id);
    if (!view || view.frozen || !box) return;
    focusedToast = id;
    view.win.webContents.send('osr-editor', {
      x: box.x - view.bounds.x, y: box.y - view.bounds.y, width: box.width, height: box.height
    });
  }
  function reply(event, action) {
    const view = views.get(focusedToast);
    if (!view || view.frozen || event.sender !== view.win.webContents || !valid()) return;
    if (typeof action.text === 'string' && action.text.length) {
      wc.insertText(action.text);
    } else if (['Enter','Escape','Backspace','Delete','Left','Right','Up','Down','Home','End'].includes(action.key)) {
      for (const type of ['keyDown', 'keyUp']) {
        wc.sendInputEvent({ type, keyCode: action.key, modifiers: action.shift ? ['shift'] : [] });
      }
    }
  }
  function clear() {
    clearTimeout(leaveTimer);
    leaveTimer = hoveredView = null;
    latestItems = [];
    focusedToast = null;
    clearInterval(holdTimer);
    holdTimer = null;
    heldToasts.clear();
    for (const view of [...views.values()]) view.win.destroy();
  }
  wc.on('did-start-navigation', event => { if (event.isMainFrame && !event.isSameDocument) clear(); });
  wc.on('render-process-gone', clear);
  ipcMain.on('osr-settings-status', settingsStatus);
  ipcMain.on('osr-open-notification-settings', openSettings);
  ipcMain.on('osr-focus', focus);
  ipcMain.on('osr-reply', reply);
  ipcMain.on('osr-layout', layout);
  ipcMain.on('osr-position-setting', positionSetting);
  ipcMain.on('osr-pointer', pointer);
  source.on('closed', () => {
    ipcMain.removeListener('osr-settings-status', settingsStatus);
    ipcMain.removeListener('osr-open-notification-settings', openSettings);
    ipcMain.removeListener('osr-focus', focus);
    ipcMain.removeListener('osr-reply', reply);
    ipcMain.removeListener('osr-layout', layout);
    ipcMain.removeListener('osr-position-setting', positionSetting);
    ipcMain.removeListener('osr-pointer', pointer);
    clear();
  });
  owner.once('closed', () => { if (!source.isDestroyed()) source.destroy(); });
  if (fixture) source.loadURL(fixture);
  else {
    console.info('[offscreen] Waiting for Teams in the main window');
    wc.on('did-finish-load', () => {
      console.info(valid() ? '[offscreen] Teams origin loaded' : '[offscreen] Waiting for sign-in');
    });
    // Start the second renderer only after the visible session reaches Teams.
    let retry, failures = 0;
    function retryLoad() {
      if (retry || failures >= 4 || owner.isDestroyed() || wc.isDestroyed()) return;
      retry = setTimeout(() => {
        retry = null;
        loadTeams(true);
      }, 2000 * 2 ** failures++);
    }
    function loadTeams(force = false) {
      if (owner.isDestroyed() || wc.isDestroyed()) return;
      const url = URL.parse(owner.webContents.getURL());
      if (url?.protocol === 'https:' && ['teams.microsoft.com','teams.live.com','teams.cloud.microsoft'].includes(url.hostname)
          && (force === true || !valid()) && !wc.isLoadingMainFrame()) {
        wc.loadURL(url.origin + '/v2/').catch(error => {
          if (error.code !== 'ERR_ABORTED') retryLoad();
        });
      }
    }
    wc.on('render-process-gone', retryLoad);
    wc.on('preload-error', (_, __, error) => console.error('[offscreen] Preload failed:', error.message));
    wc.on('did-finish-load', () => {
      if (!valid()) return;
      clearTimeout(retry);
      retry = null;
      failures = 0;
    });
    source.once('closed', () => clearTimeout(retry));
    owner.webContents.on('did-finish-load', loadTeams);
    owner.webContents.on('did-navigate-in-page', loadTeams);
  }
  return { source, views };
}
module.exports = attach;
