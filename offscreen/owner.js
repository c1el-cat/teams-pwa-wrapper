// The visible Teams renderer owns the user's notification-corner preference.
const { ipcRenderer } = require('electron');
const toastSelector = '[data-testid="notification-wrapper"],[data-tid="slot-measurer"][data-app-name="toasts"]';
const corners = new Map([
  ['右下','bottom-right'], ['右上','top-right'],
  ['左下','bottom-left'], ['左上','top-left']
]);
let lastCorner;

function readCorner() {
  const radios = [...document.querySelectorAll('[role="radio"],input[type="radio"]')];
  const selected = radios.find(el => el.getAttribute('aria-checked') === 'true' ||
    el.checked || el.matches('[data-checked="true"],[aria-pressed="true"]'));
  if (!selected) return;
  const labelledBy = (selected.getAttribute('aria-labelledby') || '').split(/\s+/)
    .map(id => document.getElementById(id)?.textContent || '').join(' ');
  const name = [selected.getAttribute('aria-label'), labelledBy, selected.innerText, selected.textContent,
    selected.getAttribute('title'), selected.getAttribute('value'), selected.closest('label')?.innerText]
    .filter(Boolean).join(' ').replace(/\s+/g, ' ');
  const corner = [...corners].find(([label]) => name.includes(label))?.[1];
  if (corner && corner !== lastCorner) {
    lastCorner = corner;
    ipcRenderer.send('osr-position-setting', corner);
  }
}

function scheduleRead() {
  requestAnimationFrame(readCorner);
}

const observer = new MutationObserver(scheduleRead);
function observe() {
  if (!document.body) return;
  // In OSR mode, only the separate native popout should show Teams toasts.
  // Keep the owner renderer mounted so Teams can still handle their lifetime
  // and play the original notification sound.
  if (!document.getElementById('teams-osr-hide-owner-toasts')) {
    const style = document.createElement('style');
    style.id = 'teams-osr-hide-owner-toasts';
    style.textContent = `${toastSelector} { visibility: hidden !important; pointer-events: none !important; }`;
    (document.head || document.documentElement).appendChild(style);
  }
  observer.observe(document.body, { subtree: true, childList: true, attributes: true, characterData: true });
  readCorner();
}

window.addEventListener('DOMContentLoaded', observe);
if (document.readyState !== 'loading') observe();

// The display-position panel can be mounted after Teams settings open.
setInterval(readCorner, 1000);
