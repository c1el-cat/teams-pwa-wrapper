// Runs in the signed-in Teams page. Only select a status in a presence menu.
async function selectPresence(index, names) {
  if (!['https://teams.microsoft.com', 'https://teams.live.com',
    'https://teams.cloud.microsoft'].includes(location.origin)) return 'Teams へのサインイン';

  const visible = selector => [...document.querySelectorAll(selector)]
    // OSR hides everything except toasts with visibility:hidden, preserving layout.
    .filter(el => el.getClientRects().length && !el.closest('[aria-hidden="true"],[inert]') &&
      !el.matches(':disabled,[aria-disabled="true"]'));
  // innerText omits text hidden by the notification renderer's stylesheet.
  function labels(el) {
    const refs = (el.getAttribute('aria-labelledby') || '').split(/\s+/)
      .map(id => id && document.getElementById(id)?.textContent);
    return [el.getAttribute('aria-label'), el.title, el.innerText, el.textContent, ...refs,
      ...Array.from(el.querySelectorAll('span,[dir="auto"]'), node => node.textContent)]
      .filter(Boolean).map(s => s.normalize('NFKC').replace(/[\u200b-\u200f\ufeff]/g, '').trim().toLowerCase());
  }
  function statusOf(el, badge = false) {
    for (const value of [el.dataset.presence, el.dataset.status, el.dataset.value, el.getAttribute('value')]) {
      if (!value) continue;
      const code = value.toLowerCase().replace(/[\s_-]/g, '');
      const state = ['available','busy','donotdisturb','berightback','away','offline'].indexOf(code);
      if (state >= 0) return state;
      if (code === 'dnd') return 2;
      if (code === 'appearaway') return 4;
      if (code === 'appearoffline') return 5;
    }
    for (const label of labels(el)) {
      const text = (badge ? label : label.split('\n')[0]).trim().replace(/\s+/g, ' ');
      const state = names.findIndex(group => group.some(name => {
        if (badge) return /[ぁ-龯]/.test(name) ? text.includes(name) :
          new RegExp('\\b' + name + '\\b').test(text);
        return text === name || (text.startsWith(name) && /^[,、:。]/.test(text.slice(name.length)));
      }));
      if (state >= 0) return state;
    }
    return -1;
  }
  async function waitFor(find) {
    for (let i = 0; i < 30; i++) {
      const result = find();
      if (result) return result;
      await new Promise(resolve => setTimeout(resolve, 100));
    }
  }
  const controls = 'button,[role="button"],[role="menuitem"],[role="menuitemradio"],[role="menuitemcheckbox"],[role="option"],[role="combobox"],[role="radio"]';
  const tid = el => [el.id, el.dataset.tid, el.dataset.testid].filter(Boolean).join(' ').toLowerCase();
  const findProfile = () => visible(controls).find(el =>
    /(?:^| )(?:mecontrol|me-control|me-control-avatar-trigger|me-control-trigger|me-control-button|profile-button|account-manager-button)(?: |$)/.test(tid(el))) ||
    visible(controls).find(el => el.getBoundingClientRect().top < 100 &&
      /アカウント\s*マネージャー|プロフィールとアカウント|プロファイルとアカウント|account manager|profile and accounts|profile picture/.test(
        (el.getAttribute('aria-label') || el.title || '').toLowerCase())) ||
    visible('[data-tid="me-control-avatar-trigger"],#meControl')[0];
  const surfaces = '[role="menu"],[role="listbox"],[role="radiogroup"],.fui-PopoverSurface,[data-tid*="presence-menu"]';
  function findOption() {
    for (const menu of visible(surfaces)) {
      const options = [...menu.querySelectorAll(controls)].filter(el => el.getClientRects().length);
      const states = options.map(el => statusOf(el));
      if (new Set(states.filter(state => state >= 0)).size < 2) continue;
      const target = states.indexOf(index);
      if (target >= 0) return options[target];
    }
  }
  const profile = index === -1 ? findProfile() : await waitFor(findProfile);
  if (index === -1) {
    if (!profile) return -1;
    const badges = profile.querySelectorAll('[data-presence],[data-status],[aria-label],[title],.fui-PresenceBadge');
    for (const node of [...badges, profile]) {
      const state = statusOf(node, true);
      if (state >= 0) return state;
    }
    return -1;
  }
  if (!profile) return 'プロフィールボタンの取得';
  const existing = new Set(visible(controls));
  function findStatus() {
    return visible(controls).find(el => {
      if (el === profile || el.closest('[data-testid="notification-wrapper"]')) return false;
      if (/status-message|statusmessage|set-note/.test(tid(el))) return false;
      if (/(?:me-control|profile).*(?:presence|availability|status)|(?:presence|availability|status)-(?:menu|trigger|button|dropdown|picker|toggle)/.test(tid(el))) return true;
      if (existing.has(el) && !el.closest('[data-tid*="me-control"],[data-tid*="profile-menu"],.fui-PopoverSurface')) return false;
      return statusOf(el) >= 0 ||
        labels(el).some(s => /現在の状態|状態の変更|ステータスの変更|現在のステータス|current status|change status|set presence|current presence/.test(s));
    });
  }
  let trigger;
  try {
    if (!findOption()) {
      trigger = findStatus();
      if (!trigger) {
        profile.click();
        trigger = await waitFor(findStatus);
        if (!trigger) return 'プロフィール内のステータスボタンの取得';
      }
      trigger.click();
    }
    const option = await waitFor(findOption);
    if (!option || option.matches(':disabled,[aria-disabled="true"]')) return '「' + names[index][0] + '」の取得';
    option.click();
    return true;
  } finally {
    for (const el of [trigger, profile]) {
      if (el?.isConnected && el.getAttribute('aria-expanded') === 'true') el.click();
    }
  }
}

module.exports = (getWindow, dialog) => {
  const names = [
    ['連絡可能', 'available'], ['取り込み中', 'busy'],
    ['応答不可', 'do not disturb'], ['一時退席中', 'すぐに戻ります', 'be right back'],
    ['退席中表示', '退席中として表示', '退席中', 'appear away', 'away'],
    ['オフライン表示', 'オフラインとして表示', 'オフライン', 'appear offline', 'offline']
  ];
  let pending = false;
  const menus = new Set();
  let current = -1, reading = false;
  function update() {
    for (const menu of menus) {
      for (let i = 0; i < 6; i++) {
        const item = menu.getMenuItemById('presence-' + i);
        if (item.checked !== (i === current)) item.checked = i === current;
      }
    }
  }
  async function refresh() {
    if (pending || reading) return;
    reading = true;
    try {
      const win = getWindow();
      const state = win && !win.isDestroyed() && !win.webContents.isLoadingMainFrame()
        ? await win.webContents.executeJavaScript(`(${selectPresence})(-1, ${JSON.stringify(names)})`) : -1;
      current = Number.isInteger(state) ? state : -1;
    } catch {
      current = -1;
    } finally {
      reading = false;
      update();
    }
  }
  async function change(index) {
    update();
    if (pending) return;
    pending = true;
    let stage = '通知用ウィンドウへの接続';
    try {
      const win = getWindow();
      if (!win || win.isDestroyed()) throw new Error('Notification renderer unavailable');
      const wc = win.webContents;
      stage = await wc.executeJavaScript(`(${selectPresence})(${index}, ${JSON.stringify(names)})`);
      if (stage === true) return;
    } catch (error) {
      console.warn('[Teams] Presence menu:', error.message);
    } finally {
      pending = false;
      setTimeout(refresh, 500);
    }
    dialog.showErrorBox('Teams', `${stage}に失敗しました。`);
  }
  function template() {
    return names.map(([label], index) => ({
      id: 'presence-' + index, label, type: index < 6 ? 'checkbox' : 'normal',
      click: () => change(index)
    }));
  }
  template.bindMenu = menu => {
    if (!menus.size) setInterval(refresh, 3000).unref();
    menus.add(menu);
    menu.on('menu-will-show', refresh);
    refresh();
    return menu;
  };
  return template;
};
