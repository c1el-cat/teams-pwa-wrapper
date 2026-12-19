// The visible Teams renderer owns the user's notification-corner preference.
const { ipcRenderer } = require('electron');
const toastSelector = '[data-testid="notification-wrapper"],[data-tid="slot-measurer"][data-app-name="toasts"]';
const corners = new Map([
  ['右下','bottom-right'], ['右上','top-right'],
  ['左下','bottom-left'], ['左上','top-left']
]);
let lastCorner, currentCall, callSequence = 0;
const callSelector = [
  '[data-tid*="incoming-call" i]', '[data-testid*="incoming-call" i]',
  '[data-tid*="incomingcall" i]', '[data-tid*="call-toast" i]',
  '[data-tid*="call-notification" i]', '[data-testid="notification-wrapper"]',
  '[role="alertdialog"]', '[role="dialog"]', '[role="alert"]', '[data-app-name="toasts"]'
].join(',');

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

function readCall() {
  const candidates = document.querySelectorAll(callSelector);
  let call;
  for (const node of candidates) {
    if (!node.getClientRects().length || node.closest('[aria-hidden="true"],[inert]')) continue;
    const controls = [...node.querySelectorAll('button,[role="button"]')].filter(el => el.getClientRects().length);
    const answer = controls.find(el => ['audio', 'video'].includes(callAction(el)));
    if (!answer) continue;
    if (!controls.some(el => callAction(el) === 'decline') &&
        !/着信|incoming[-_ ]?call|calling you/i.test([node.dataset.tid, node.dataset.testid,
          node.getAttribute('aria-label'), node.textContent].join(' '))) continue;
    call = answer.closest(callSelector) || node;
    break;
  }
  if (currentCall === call) return;
  currentCall?.removeAttribute('data-teams-incoming');
  call?.setAttribute('data-teams-incoming', '');
  ipcRenderer.send('osr-incoming-call', call ? ++callSequence : 0);
  currentCall = call;
}

ipcRenderer.on('osr-dismiss-call', (_, sequence) => {
  readCall();
  if (!currentCall?.isConnected || sequence !== callSequence) return;
  const card = currentCall.closest('[data-testid="notification-wrapper"]') || currentCall;
  const close = [...card.querySelectorAll('button,[role="button"]')].filter(el =>
    el.getClientRects().length && !el.matches(':disabled,[aria-disabled="true"]') &&
    callAction(el) === 'dismiss');
  if (close.length === 1) close[0].click();
});

ipcRenderer.on('osr-answer-call', async (_, sequence, action = 'audio') => {
  // Teams may mount the owner card slightly later than the offscreen card.
  for (let attempt = 0; attempt < 15; attempt++) {
    readCall();
    if (sequence && sequence !== callSequence) break;
    if (currentCall?.isConnected && document.hasFocus()) {
      sequence = callSequence;
      const targets = [...currentCall.querySelectorAll('button,[role="button"]')].filter(el =>
        el.getClientRects().length && !el.matches(':disabled,[aria-disabled="true"]') &&
        !el.closest('[aria-hidden="true"],[inert]') && callAction(el) === action);
      if (targets.length === 1) {
        const button = targets[0];
        // Only the exact answer target participates in hit testing during dispatch.
        button.setAttribute('data-teams-answer-target', '');
        const box = button.getBoundingClientRect();
        const x = box.left + box.width / 2, y = box.top + box.height / 2;
        if (button.contains(document.elementFromPoint(x, y))) {
          const release = () => button.removeAttribute('data-teams-answer-target');
          button.addEventListener('click', release, { once: true });
          setTimeout(release, 500);
          ipcRenderer.send('osr-answer-point', callSequence, x, y);
          return;
        }
        button.removeAttribute('data-teams-answer-target');
      }
    }
    await new Promise(resolve => setTimeout(resolve, 100));
  }
  ipcRenderer.send('osr-answer-point', callSequence, null, null);
});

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

// Signal the actual user gesture before Teams handles the click. Teams may
// remove the ringing card before opening the call window.
function onAnswer(event) {
  if (!event.isTrusted || event.button !== 0) return;
  const button = event.target.closest?.('button,[role="button"]');
  if (!button || !button.closest(callSelector)) return;
  const label = [button.dataset.tid, button.dataset.testid, button.title,
    button.getAttribute('aria-label'), button.textContent].join(' ');
  if (/応答|電話に出る|通話に出る|answer|accept[-_ ]?(?:audio|video|call)/i.test(label)) {
    ipcRenderer.send('osr-answer-gesture');
  }
}
window.addEventListener('pointerdown', onAnswer, true);
window.addEventListener('click', onAnswer, true);

const reported = new WeakSet();
function reportToasts() {
  for (const node of document.querySelectorAll('[data-testid="notification-wrapper"]')) {
    if (reported.has(node) || !node.getClientRects().length || !node.textContent.trim()) continue;
    reported.add(node);
    if (currentCall && (currentCall.contains(node) || node.contains(currentCall))) continue;
    if (!node.matches('[aria-hidden="true"]') && !node.querySelector('[data-tid*="reaction-animation"]')) {
      ipcRenderer.send('osr-owner-toast');
    }
  }
}

let scheduled = false;
function scheduleRead() {
  if (scheduled) return;
  scheduled = true;
  setTimeout(() => {
    scheduled = false;
    readCall();
    reportToasts();
    readCorner();
  }, 50);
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
    style.textContent = `
      :is(${toastSelector}, [data-teams-incoming]) {
        opacity: 0 !important;
        visibility: hidden !important;
        pointer-events: none !important;
      }
      [data-teams-incoming] [data-teams-answer-target] {
        visibility: visible !important;
        pointer-events: auto !important;
      }
    `;
    (document.head || document.documentElement).appendChild(style);
  }
  observer.observe(document.body, { subtree: true, childList: true, attributes: true, characterData: true });
  readCorner();
  readCall();
  reportToasts();
}

window.addEventListener('DOMContentLoaded', observe);
if (document.readyState !== 'loading') observe();

// The display-position panel can be mounted after Teams settings open.
setInterval(readCorner, 1000);
