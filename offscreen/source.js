const { ipcRenderer } = require('electron');

// Never paint the surrounding chat into a notification, including between removal
// of a toast and delivery of its final geometry update.
const toastSelector = '[data-testid="notification-wrapper"]';
const popupSelector = '[role="menu"],[role="listbox"],[role="tooltip"],[role="dialog"],[role="toolbar"],.fui-PopoverSurface';
const mark = 'data-teams-osr-surface';
const shellMark = 'data-teams-osr-background';
const shells = new Set();
// A moving effect must not become a new notification when it crosses the
// initial proximity threshold, or when the click tracking timer expires.
const effectOwners = new WeakMap();
let effect;
const keys = new WeakMap();
const dismissed = new WeakMap();
let sequence = 0;
let previous = '';
let selected = new Set();
let active, before;

// Fluent renders the menu in a portal. Crossing into it must not restart
// the toast's dismissal timer while the user is choosing a command.
for (const type of ['pointerout', 'mouseout', 'pointerleave', 'mouseleave']) {
  window.addEventListener(type, event => {
    if (!active || !active.contains(event.target) || !(event.relatedTarget instanceof Element) ||
        active.contains(event.relatedTarget)) return;
    const menu = event.relatedTarget?.closest?.('[role="menu"],.fui-PopoverSurface');
    if (!menu || before?.has(menu)) return;
    const box = rect(menu), toast = rect(active);
    if (box && toast && near(box, toast, 48) &&
        (menu.matches('[role="menu"]') || menu.querySelector('[role="menuitem"]'))) {
      event.stopImmediatePropagation();
    }
  }, true);
}
function key(node) {
  if (!keys.has(node)) keys.set(node, ++sequence);
  return keys.get(node);
}
function rect(node) {
  const r = node.getBoundingClientRect();
  const x = Math.max(0, Math.floor(r.left)), y = Math.max(0, Math.floor(r.top));
  const width = Math.min(innerWidth, Math.ceil(r.right)) - x;
  const height = Math.min(innerHeight, Math.ceil(r.bottom)) - y;
  if (width > 0 && height > 0 && width <= 720 && height <= 640) return { x, y, width, height };
}

function near(a, b, gap) {
  return a.x <= b.x + b.width + gap && b.x <= a.x + a.width + gap &&
    a.y <= b.y + b.height + gap && b.y <= a.y + a.height + gap;
}

function expand(box, pad) {
  const x = Math.max(0, box.x - pad), y = Math.max(0, box.y - pad);
  return { x, y, width: Math.min(innerWidth, box.x + box.width + pad) - x,
    height: Math.min(innerHeight, box.y + box.height + pad) - y };
}

// Fluent UI often paints the fill and arrow on a parent of the menu.
// Reveal only the parent box and its pseudo-elements, never unrelated siblings.
function popupBox(node, box, backgrounds) {
  let surface = box;
  let pad = 0;
  for (let el = node; el && el !== document.body; el = el.parentElement) {
    const r = rect(el);
    if (!r || r.width > box.width + 96 || r.height > box.height + 96 ||
        r.x > box.x || r.y > box.y || r.x + r.width < box.x + box.width ||
        r.y + r.height < box.y + box.height || el.contains(active)) break;
    const style = getComputedStyle(el);
    const shadow = style.boxShadow !== 'none' || style.filter.includes('drop-shadow');
    const arrow = ['::before', '::after'].some(p => !['none','normal'].includes(getComputedStyle(el, p).content));
    if (shadow || arrow) pad = 16;
    if (el !== node && (shadow || arrow || style.backgroundColor !== 'rgba(0, 0, 0, 0)' ||
        style.backgroundImage !== 'none' || parseFloat(style.borderTopWidth))) {
      backgrounds.add(el);
      surface = r;
    }
  }
  return expand(surface, pad);
}

// The command can be a menu entry, a link, or an icon labelled by a tooltip.
function isSettingsCommand(el) {
  const command = /^(?:通知の?設定(?:を開く|[にへ]移動(?:する)?)?|(?:open |go to |manage )?notifications? settings|manage notifications)$/i;
  const labels = [el.getAttribute('aria-label'), el.title, el.innerText, el.textContent];
  for (const attr of ['aria-labelledby', 'aria-describedby']) {
    for (const id of (el.getAttribute(attr) || '').split(/\s+/)) {
      if (id) labels.push(document.getElementById(id)?.textContent);
    }
  }
  if (labels.some(text => text && command.test(text.normalize('NFKC')
      .replace(/[\u200b-\u200f\ufeff]/g, '').trim().replace(/[.。…]+$/, '')
      .replace(/\s+/g, ' ').replace(/(?<=[ぁ-ん一-龯]) (?=[ぁ-ん一-龯])/g, '')))) return true;
  return [el.dataset.tid, el.dataset.testid].some(value => value &&
    /^(?:(?:toast|open|go-to|notification)[-_])*notifications?[-_]settings(?:[-_](?:button|menu[-_]?item|link))?$/i.test(value));
}

function routeSettings(event) {
  if (!event.isTrusted || event.button !== 0) return;
  const surface = [...selected].find(node => node.contains(event.target));
  if (!surface) return;
  const control = event.target.closest('button,a,[role="button"],[role="menuitem"],[role="link"],[role="menuitemradio"],[tabindex],[data-tid*="notification-settings"]');
  if (!control || !surface.contains(control) || control === surface ||
      control.matches(':disabled,[aria-disabled="true"],input,textarea,[contenteditable="true"]')) return;
  if (!isSettingsCommand(control) &&
      ![...control.querySelectorAll('span,[aria-label],[data-tid],[data-testid]')].some(isSettingsCommand)) return;
  event.preventDefault();
  event.stopImmediatePropagation();
  if (event.type !== 'click') return;
  // We intercepted Teams' click, so its normal toast cleanup cannot run.
  // A portal lives outside the toast; active identifies its owning wrapper.
  const toast = control.closest(toastSelector) || active;
  if (toast) {
    const id = key(toast);
    // Opening settings should not cancel the toast lifetime. Keep its native
    // window and allow Teams to remove or replace the source DOM normally.
    if (effect?.id === id) effect = null;
  }
  ipcRenderer.send('osr-open-notification-settings', toast ? key(toast) : null);
  const menu = control.closest('[role="menu"], .fui-PopoverSurface');
  if (menu) control.dispatchEvent(new KeyboardEvent('keydown', {
    key: 'Escape', code: 'Escape', bubbles: true, cancelable: true
  }));
  sync();
}
function callAction(el) {
  const refs = ['aria-labelledby', 'aria-describedby'].flatMap(attr =>
    (el.getAttribute(attr) || '').split(/\s+/).map(id => document.getElementById(id)?.textContent));
  const label = [el.dataset.tid, el.dataset.testid, el.title, el.getAttribute('aria-label'),
    el.textContent, ...refs, el.querySelector('svg')?.getAttribute('data-icon-name')].join(' ');
  if (/拒否|辞退|断る|decline|reject|hang[-_ ]?up/i.test(label)) return 'decline';
  if (/閉じる|非表示にする|dismiss|\bclose\b|[×✕✖✗]/i.test(label)) return 'dismiss';
  if (!/応答|電話に出る|通話に出る|受ける|answer|accept|pick[-_ ]?up|call[-_ ]?audio|call[-_ ]?video/i.test(label)) return;
  if (/音声のみ|without video|audio only/i.test(label)) return 'audio';
  return /video|camera|ビデオ|カメラ|映像/i.test(label) ? 'video' : 'audio';
}

let pressedAnswer;
for (const type of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click']) {
  window.addEventListener(type, event => {
    if (!event.isTrusted || event.button !== 0) return;
    if (type === 'pointerdown') pressedAnswer = null;
    const button = event.target.closest?.('button,[role="button"]');
    const card = button?.closest(toastSelector);
    if (!card) return;
    const action = callAction(button);
    if (action === 'dismiss') {
      // Let Teams close the painted card and mirror only explicit call dismissals.
      if (type === 'click' && [...card.querySelectorAll('button,[role="button"]')]
          .some(el => ['audio', 'video'].includes(callAction(el)))) {
        ipcRenderer.send('osr-dismiss-call');
      }
      return;
    }
    if (!action || action === 'decline') return;
    const hasDecline = [...card.querySelectorAll('button,[role="button"]')].some(el => callAction(el) === 'decline');
    if (!hasDecline && !/着信|通話|電話|incoming[-_ ]?call|calling you|audio|video|call|音声|ビデオ/i.test(
      [button.getAttribute('aria-label'), button.dataset.tid, button.dataset.testid,
        card.getAttribute('aria-label'), card.textContent].join(' '))) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    if (type === 'pointerdown') pressedAnswer = button;
    if (type === 'pointerup' && pressedAnswer === button) {
      pressedAnswer = null;
      ipcRenderer.send('osr-forward-answer', action);
    }
  }, true);
  window.addEventListener(type, routeSettings, true);
}

// Limit short-lived, role-less reaction portals to the click and its toast.
function beginEffect(event) {
  if (!active || ![...selected].some(n => n.contains(event.target))) return;
  const trigger = event.target.closest('button,[role="button"]');
  if (trigger && active.contains(trigger) &&
      /その他|さらに表示|more[-_ ]?(?:options|actions)|…|\.\.\./i.test(
        [trigger.dataset.tid, trigger.dataset.testid, trigger.title,
          trigger.getAttribute('aria-label'), trigger.textContent].join(' '))) {
    effect = null;
    return;
  }
  if (event.target.closest('input,textarea,[contenteditable="true"]')) return;
  const toast = rect(active);
  if (!toast) return;
  const state = { id: key(active), toast, nodes: new Set(), click: { x: event.clientX, y: event.clientY, width: 1, height: 1 } };
  state.source = active;
  state.label = active.getAttribute('aria-labelledby');
  state.text = active.textContent.trim();
  state.existing = new Set(document.querySelectorAll(toastSelector));
  state.fromMenu = !active.contains(event.target) ||
    !!event.target.closest('[data-tid*="reaction" i],[data-testid*="reaction" i],[aria-haspopup]');
  effect = state;
  state.waiting = true;
  setTimeout(() => {
    state.waiting = false;
    if (effect === state) schedule();
  }, 650);
  setTimeout(() => {
    if (effect === state) { effect = null; schedule(); }
  }, 3000);
}

const effectSelector = '[data-tid*="reaction" i],[data-testid*="reaction" i],[class*="reaction" i]';
function trackEffects(records) {
  if (effect) {
    for (const record of records) {
      for (const node of record.addedNodes) {
        if (node.nodeType !== Node.ELEMENT_NODE || effect.nodes.size >= 32) continue;
        if (node.matches(effectSelector)) effect.nodes.add(node);
        for (const child of node.querySelectorAll(effectSelector)) {
          if (effect.nodes.size >= 32) break;
          effect.nodes.add(child);
        }
      }
    }
  }
  schedule();
}

// A decorative toast created by Teams after selection belongs to its source toast.
function effectWrapper(node) {
  const interactive = node.querySelector('button,input,textarea,[role="button"],[contenteditable]');
  const decorative = node.matches('[aria-hidden="true"],[data-tid*="reaction-animation" i]') ||
    node.querySelector('[data-tid*="reaction-animation" i],[data-testid*="reaction-animation" i]');
  if (interactive && !decorative) {
    effectOwners.delete(node);
    return false;
  }
  if (effectOwners.has(node)) return true;
  if (!effect || key(node) === effect.id || effect.existing.has(node)) return false;
  const box = rect(node);
  if (!box || (!near(box, effect.toast, 64) && !near(box, effect.click, 100))) return false;
  if (!node.matches(effectSelector) && !node.querySelector(effectSelector) &&
      ![...effect.nodes].some(child => node.contains(child))) return false;
  effectOwners.set(node, effect.id);
  return true;
}

function appendEffects(items, next) {
  if (!effect) return;
  let item = items.find(i => i.id === effect.id);
  let visible = false;
  if (!item && effect.waiting) {
    item = { id: effect.id, anchor: effect.toast, areas: [] };
    items.push(item);
  }
  for (const node of effect.nodes) {
    if (!node.isConnected) { effect.nodes.delete(node); continue; }
    const box = rect(node);
    if (!box || box.width > 240 || box.height > 240) continue;
    const wrapper = node.closest(toastSelector);
    if (node.closest('input,textarea,[contenteditable="true"],[role="dialog"]')) continue;
    if (wrapper && key(wrapper) !== effect.id) {
      if (effectOwners.get(wrapper) !== effect.id) continue;
    } else if (!near(box, effect.toast, 64) && !near(box, effect.click, 100)) continue;
    if (node.closest(popupSelector) && !node.closest(toastSelector)) continue;
    if (!item) {
      // Keep the original screen anchor if Teams removes the toast before the animation ends.
      item = { id: effect.id, anchor: effect.toast, areas: [] };
      items.push(item);
    }
    if (!wrapper || key(wrapper) !== effect.id) next.add(node);
    // Grow the capture envelope as the effect moves instead of jittering the
    // native window and invalidating pointer coordinates on every frame.
    const area = expand(box, 12);
    const previous = effect.bounds;
    if (previous) {
      const x = Math.min(area.x, previous.x), y = Math.min(area.y, previous.y);
      effect.bounds = { x, y,
        width: Math.max(area.x + area.width, previous.x + previous.width) - x,
        height: Math.max(area.y + area.height, previous.y + previous.height) - y };
    } else effect.bounds = area;
    visible = true;
  }
  if (visible) {
    effect.waiting = false;
    item.areas.push(effect.bounds);
  }
}

// React can mount a replacement before unmounting the original. Do not
// allocate a second native window just because the node identity changed.
function visibleToasts() {
  const nodes = [...document.querySelectorAll(toastSelector)].filter(node => {
    const box = rect(node);
    return box;
  });
  if (!effect) return nodes;
  const state = effect;
  const sameMessage = node => {
    const label = node.getAttribute('aria-labelledby');
    if (state.label && label && state.label === label) return true;
    const box = rect(node);
    return state.text && state.text === node.textContent.trim() &&
      near(box, state.toast, 32) && (!label || !state.label ||
        (Math.abs(box.x - state.toast.x) <= 4 && Math.abs(box.y - state.toast.y) <= 4));
  };
  return nodes.filter(node => {
    if (node === state.source) return true;
    if (keys.get(node) === state.id) return false;
    if (state.existing.has(node)) return true;
    if (!sameMessage(node)) return true;
    if (nodes.includes(state.source)) return false;
    keys.set(node, state.id);
    state.source = node;
    state.existing.add(node);
    active = node;
    return true;
  });
}

// Background elements can be siblings of the controls, outside the wrapper.
const backdrops = new Map();
function callBackdrop(node, box, next, backgrounds) {
  const actions = [...node.querySelectorAll('button,[role="button"]')].map(callAction);
  if (!actions.some(action => action === 'audio' || action === 'video') ||
      !(actions.includes('decline') || /着信|incoming call|calling you/i.test(node.textContent))) return false;
  let root = node;
  for (let el = node.parentElement; el && el !== document.body; el = el.parentElement) {
    const r = rect(el);
    if (!r || Math.abs(r.width - box.width) > 32 || Math.abs(r.height - box.height) > 32 ||
        el.querySelectorAll(toastSelector).length !== 1) break;
    backgrounds.add(el);
    root = el;
  }
  let native = false;
  for (const el of [root, ...root.querySelectorAll('*')]) {
    if (el.hasAttribute('data-osr-call-art')) continue;
    if (el.tagName === 'IMG' && el.loading === 'lazy') el.loading = 'eager';
    const r = el.getBoundingClientRect();
    if (r.width < box.width * 0.6 || r.height < box.height * 0.5) continue;
    const style = getComputedStyle(el);
    const image = el.tagName === 'IMG' && el.naturalWidth || style.backgroundImage.includes('url(');
    if (image || ['::before','::after'].some(p => getComputedStyle(el,p).backgroundImage.includes('url('))) {
      native = true;
      if (!node.contains(el) && !el.contains(node)) backgrounds.add(el);
    }
  }
  if (native) return true;
  const avatar = [...node.querySelectorAll('.fui-Avatar img,img.fui-Avatar__image,[data-tid*="avatar" i] img,img[data-tid*="avatar" i]')]
    .find(img => img.naturalWidth && img.naturalHeight);
  if (!avatar) return true;
  let art = backdrops.get(node);
  if (!art) {
    art = document.createElement('canvas');
    art.setAttribute('data-osr-call-art', '');
    art.setAttribute('aria-hidden', 'true');
    art.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;border-radius:inherit;pointer-events:none;opacity:.18;overflow:hidden';
    backdrops.set(node, art);
  }
  if (art.parentElement !== node) node.append(art);
  if (art.width !== box.width || art.height !== box.height || art.photo !== avatar.currentSrc) {
    art.width = box.width;
    art.height = box.height;
    const ctx = art.getContext('2d');
    const side = Math.max(box.width, box.height) + 96;
    ctx.filter = 'blur(16px)';
    ctx.drawImage(avatar, (box.width-side)/2, (box.height-side)/2, side, side);
    art.photo = avatar.currentSrc;
  }
  next.add(art);
  return true;
}

function sync() {
  const toasts = visibleToasts().filter(n => {
    if (!effectWrapper(n)) {
      // Unlabelled wrappers can appear a frame before their animation children.
      // Let them settle; an independently labelled message is never held back.
      if (effect?.fromMenu && !effect.existing.has(n) && !n.getAttribute('aria-labelledby') &&
          (effect.waiting || effect.bounds && [...effect.nodes].some(el => el.isConnected && rect(el))) &&
          near(rect(n), effect.toast, 64)) return false;
      return true;
    }
    if (effectOwners.get(n) === effect?.id) effect.nodes.add(n);
    return false;
  });
  const next = new Set(toasts);
  const backgrounds = new Set();
  const items = toasts.map(node => {
    const box = rect(node);
    try {
      if (box) callBackdrop(node, box, next, backgrounds);
    } catch (error) {
      console.warn('[offscreen] Call backdrop unavailable', error.name);
    }
    return { id: key(node), areas: [box] };
  });
  for (const [node, art] of backdrops) {
    if (!next.has(art)) {
      art.remove();
      backdrops.delete(node);
    }
  }
  if (!toasts.includes(active)) active = null;
  if (active) {
    const item = items.find(i => i.id === key(active));
    if (active.querySelector('[aria-haspopup="menu"][aria-expanded="true"]') ||
        [...active.querySelectorAll('[role="menu"]')].some(el => rect(el))) item.menuOpen = true;
    const linked = [...active.querySelectorAll('[aria-controls],[aria-describedby]')]
      .flatMap(el => [el.getAttribute('aria-controls'), el.getAttribute('aria-describedby')])
      .flatMap(ids => (ids || '').split(/\s+/)).map(id => document.getElementById(id));
    for (const node of document.querySelectorAll(popupSelector)) {
      if (node.closest(toastSelector) || node.contains(active) || node.closest('[aria-hidden="true"]')) continue;
      if (!linked.includes(node) && (before.has(node) || !node.matches('[role="tooltip"],[role="menu"],[role="listbox"],.fui-PopoverSurface'))) continue;
      const box = rect(node);
      const base = item.areas[0];
      if (!box || !near(box, base, 48)) continue;
      next.add(node);
      if (node.matches('[role="menu"]') || node.querySelector('[role="menuitem"]')) item.menuOpen = true;
      item.areas.push(popupBox(node, box, backgrounds));
    }
  }
  appendEffects(items, next);
  for (const node of shells) if (!backgrounds.has(node)) {
    node.removeAttribute(shellMark);
    shells.delete(node);
  }
  for (const node of backgrounds) if (!shells.has(node)) {
    node.setAttribute(shellMark, '');
    shells.add(node);
  }
  for (const node of selected) if (!next.has(node)) {
    node.removeAttribute(mark);
    resize.unobserve(node);
  }
  for (const node of next) if (!selected.has(node)) {
    node.setAttribute(mark, '');
    resize.observe(node);
  }
  selected = next;
  const geometry = JSON.stringify(items);
  if (previous !== geometry) {
    previous = geometry;
    ipcRenderer.send('osr-layout', items);
  }
}

let scheduled = false;
function schedule() {
  if (scheduled) return;
  scheduled = true;
  // An idle hidden renderer may not receive a frame until it has painted.
  const run = () => {
    if (!scheduled) return;
    scheduled = false;
    cancelAnimationFrame(frame);
    clearTimeout(timer);
    sync();
    if (effect?.nodes.size || [...selected].some(node =>
        node.getAnimations({ subtree: true }).some(a => a.playState === 'running'))) schedule();
  };
  const frame = requestAnimationFrame(run);
  const timer = setTimeout(run, 80);
}
const resize = new ResizeObserver(schedule);
window.addEventListener('DOMContentLoaded', () => {
  document.addEventListener('load', event => {
    if (event.target.tagName === 'IMG' && event.target.closest(toastSelector)) schedule();
  }, true);
  const sheet = new CSSStyleSheet();
  sheet.replaceSync(`
    html, body { background: transparent !important; }
    [data-testid="notification-wrapper"]:has(> [data-osr-call-art]) { isolation: isolate; }
    html body, html body * { visibility: hidden !important; }
    html body [${shellMark}], html body [${shellMark}]::before, html body [${shellMark}]::after,
    html body [${mark}], html body [${mark}] * { visibility: visible !important; }
  `);
  document.adoptedStyleSheets = [...document.adoptedStyleSheets, sheet];
  document.addEventListener('pointerdown', beginEffect, true);
  document.addEventListener('animationstart', event => {
    if (!effect || effect.nodes.size >= 32) return;
    const node = event.target;
    if (node.matches(effectSelector) || /reaction|emoji/i.test(event.animationName) ||
        (node.getAttribute('aria-hidden') === 'true' && node.querySelector('img,svg,canvas,video,[role="img"]'))) {
      effect.nodes.add(node);
      schedule();
    }
  }, true);
  new MutationObserver(trackEffects).observe(document.body, { subtree: true, attributes: true, childList: true });
  document.addEventListener('pointerover', event => {
    const toast = event.target.closest(toastSelector);
    if (toast && toast !== active) {
      active = toast;
      before = new Set([...document.querySelectorAll(popupSelector)].filter(n => rect(n)));
      schedule();
    }
  }, true);
  function reportFocus() {
    const element = document.activeElement;
    const toast = element?.closest(toastSelector);
    const editable = element?.matches('input:not([type]),input[type="text"],input[type="search"],textarea') || element?.isContentEditable;
    const box = toast && editable ? rect(element) : null;
    ipcRenderer.send('osr-focus', box ? key(toast) : null, box);
  }
  document.addEventListener('focusin', reportFocus, true);
  document.addEventListener('focusout', reportFocus, true);
  document.addEventListener('mouseup', reportFocus, true);
  document.addEventListener('scroll', schedule, true);
  window.addEventListener('resize', schedule);
  schedule();
});
