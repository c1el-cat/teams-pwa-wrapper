const { contextBridge, ipcRenderer } = require('electron');

// preload.js側で既にscript/iframe/on*属性/javascript:スキームは除去済みだが、
// ここは「innerHTMLとして描画する」直前の最終防衛ラインなので、多層防御として
// もう一段サニタイズをかけてから notification.html へ渡す。
function sanitizeHtml(rawHtml) {
  if (typeof rawHtml !== 'string' || !rawHtml) return '';

  const doc = new DOMParser().parseFromString(rawHtml, 'text/html');

  doc.querySelectorAll('script, iframe, object, embed, link, noscript, meta').forEach((el) => {
    el.remove();
  });

  doc.querySelectorAll('*').forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      if (name.startsWith('on')) {
        el.removeAttribute(attr.name);
        continue;
      }
      if ((name === 'href' || name === 'src') && /^\s*javascript:/i.test(attr.value)) {
        el.removeAttribute(attr.name);
        continue;
      }
      if (name === 'style' && /javascript:/i.test(attr.value)) {
        el.removeAttribute('style');
      }
    }
  });

  return doc.body.innerHTML;
}

contextBridge.exposeInMainWorld('notificationBridge', {
  onPayload: (callback) => {
    ipcRenderer.on('notification-payload', (event, payload) => {
      callback({
        id: payload.id,
        title: typeof payload.title === 'string' ? payload.title : '',
        html: sanitizeHtml(payload.html)
      });
    });
  },
  // 「…」メニューや絵文字リアクションピッカーなど、後から複製されて
  // 届くポップアップのHTML。本体と同じくここでもサニタイズしてから渡す。
  onSubmenu: (callback) => {
    ipcRenderer.on('notification-submenu', (event, payload) => {
      callback(sanitizeHtml(payload?.html));
    });
  },
  // リアクション送信確認の演出など、role属性を持たないオーバーレイの複製。
  // 本体と同じくここでもサニタイズしてから渡す。
  onOverlay: (callback) => {
    ipcRenderer.on('notification-overlay', (event, payload) => {
      callback(sanitizeHtml(payload?.html));
    });
  },
  onOverlayClear: (callback) => {
    ipcRenderer.on('notification-overlay-clear', () => callback());
  },
  // リアクションボタン等をホバーした時に出るツールチップの複製。
  onTooltip: (callback) => {
    ipcRenderer.on('notification-tooltip', (event, payload) => {
      callback({ actionId: payload?.actionId, html: sanitizeHtml(payload?.html) });
    });
  },
  onTooltipClear: (callback) => {
    ipcRenderer.on('notification-tooltip-clear', (event, payload) => {
      callback(payload?.actionId);
    });
  },
  notifyClicked: () => ipcRenderer.send('notification-window-clicked'),
  reportSize: (id, height) => ipcRenderer.send(`notification-content-size:${id}`, { height }),
  sendAction: (id, actionId, type, value) => ipcRenderer.send('notification-action', { id, actionId, type, value }),
  hoverAction: (id, actionId, hovering) => ipcRenderer.send('notification-action-hover', { id, actionId, hovering })
});