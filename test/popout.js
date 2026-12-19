const { app, BrowserWindow } = require('electron');
const assert = require('node:assert/strict');
const { setTimeout: delay } = require('node:timers/promises');
const fs = require('node:fs');
const path = require('node:path');
const profile = fs.mkdtempSync(path.join(app.getPath('temp'), 'teams-popout-'));
app.setPath('userData', profile);

const fixture = `<style>.selected { background-color: rgb(21, 32, 43); }
#picker { position: absolute; left: 48px; top: 58px; }
#picker button:hover { transform: scale(1.23); }
#picker button:hover + button { transform: translateX(7px); }
#picker button { transition: transform 80ms ease; }
</style><div data-tid="app-layout-area--in-app-notifications">
<div data-testid="notification-wrapper" style="width:340px;height:120px">
<button aria-controls="picker">React</button><button id="inline" aria-pressed="false">Like</button><input></div></div>
<div role="menu" id="picker" hidden><button aria-pressed="false">Like</button><button id="second">Love</button></div>
<script>
let picker = document.querySelector('#picker');
document.querySelector('[aria-controls]').onclick = () => picker.hidden = !picker.hidden;
document.querySelector('#inline').onclick = e => {
  e.target.textContent = 'Liked';
  e.target.setAttribute('aria-pressed', 'true');
};
let clicks = 0;
picker.firstChild.onclick = () => {
  clicks++;
  picker.firstChild.setAttribute('aria-pressed', 'true');
};
</script>`;

let source;
app.once('browser-window-created', (_, win) => {
  source = win;
  const load = win.loadURL.bind(win);
  win.loadURL = () => load('data:text/html;charset=utf-8,' + encodeURIComponent(fixture));
});
require('../main');

async function waitFor(check, label) {
  for (let i = 0; i < 100; i++) {
    const result = await check();
    if (result) return result;
    await delay(50);
  }
  throw new Error(label);
}

async function test() {
  const popup = await waitFor(() => BrowserWindow.getAllWindows().find(w => w !== source && w.isVisible()), 'popout');
  const run = js => popup.webContents.executeJavaScript(js);
  const original = js => source.webContents.executeJavaScript(js);
  await run("document.querySelector('input').value = 'draft'; document.querySelector('#inline').click()");
  await waitFor(() => run("document.querySelector('#inline').ariaPressed === 'true'"), 'inline selection');
  assert.equal(await run("document.querySelector('input').value"), 'draft');
  await run("document.querySelector('#container button').click()");
  await waitFor(() => run("!!document.querySelector('#notif-submenu button')"), 'open');
  await waitFor(() => run("document.querySelector('#notif-submenu').offsetLeft === 40 && document.querySelector('#notif-submenu').offsetTop === 50"), 'source placement');
  await original("let adjacent = false; picker.firstChild.onmouseout = e => adjacent = e.relatedTarget === picker.lastChild; void 0");
  await run("document.querySelector('#notif-submenu button').dispatchEvent(new MouseEvent('mouseover',{bubbles:true}))");
  await waitFor(() => run("getComputedStyle(document.querySelector('#notif-submenu button')).transform.includes('1.23')"), 'hover scale');
  await waitFor(() => run("getComputedStyle(document.querySelector('#second')).transform.includes('7, 0')"), 'neighbor');
  await run("document.querySelector('#second').dispatchEvent(new MouseEvent('mouseover',{bubbles:true}))");
  await waitFor(() => original('adjacent'), 'related target');
  await waitFor(() => run("getComputedStyle(document.querySelector('#notif-submenu button')).transform === 'none'"), 'hover reset');
  await run("document.querySelector('#second').dispatchEvent(new MouseEvent('mouseout',{bubbles:true}))");
  await waitFor(() => run("getComputedStyle(document.querySelector('#second')).transform === 'none'"), 'exit');
  await original("picker.onkeydown = e => { if (e.key === 'Escape') picker.hidden=true }; void 0");
  await run("document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true}))");
  await waitFor(() => run("!document.querySelector('#notif-submenu button')"), 'source Escape');
  await run("document.querySelector('#container button').click()");
  await waitFor(() => run("!!document.querySelector('#notif-submenu button')"), 'reopen after Escape');
  await run("document.querySelector('#notif-submenu button').click()");
  await waitFor(() => run("document.querySelector('#notif-submenu button')?.ariaPressed === 'true'"), 'selected');
  assert.equal(await original('clicks'), 1);
  await original("picker.firstChild.style.color = 'rgb(20, 30, 40)'");
  await waitFor(() => run("getComputedStyle(document.querySelector('#notif-submenu button')).color === 'rgb(20, 30, 40)'"), 'style');
  await original("picker.firstChild.classList.add('selected')");
  await waitFor(() => run("getComputedStyle(document.querySelector('#notif-submenu button')).backgroundColor === 'rgb(21, 32, 43)'"), 'class');
  await original("picker.firstChild.animate([{opacity:1},{opacity:0.4}],{duration:350,fill:'forwards'}); picker.firstChild.title='animating'");
  await waitFor(() => run("Number(getComputedStyle(document.querySelector('#notif-submenu button')).opacity) === 0.4"), 'animation end');
  await original("const updated = picker.cloneNode(true); updated.firstChild.textContent = 'New'; picker.replaceWith(updated); picker = updated; picker.firstChild.onclick = () => clicks++; void 0");
  await waitFor(() => run("document.querySelector('#notif-submenu button')?.textContent === 'New'"), 'replace portal');
  await run("document.querySelector('#notif-submenu button').click()");
  await waitFor(() => original('clicks === 2'), 'new click target');
  await original('picker.hidden = true');
  await waitFor(() => run("!document.querySelector('#notif-submenu button')"), 'hide');
  await run("document.querySelector('#container button').click()");
  await waitFor(() => run("!!document.querySelector('#notif-submenu button')"), 'reopen');
  await original('picker.remove()');
  await waitFor(() => run("!document.querySelector('#notif-submenu button')"), 'remove');
  await run("window.draft = document.querySelector('input'); draft.focus(); draft.setSelectionRange(1,3); document.querySelector('#inline').dispatchEvent(new MouseEvent('mouseover',{bubbles:true}))");
  await delay(250);
  await original("const tip = document.createElement('div'); tip.role='tooltip'; tip.id='help'; tip.textContent='Hello'; document.body.append(tip); document.querySelector('#inline').setAttribute('aria-describedby','help')");
  await waitFor(() => run("document.querySelector('#notif-tooltip').textContent === 'Hello'"), 'delayed tooltip');
  await original("tip.textContent='Updated'");
  await waitFor(() => run("document.querySelector('#notif-tooltip').textContent === 'Updated'"), 'tooltip update');
  await original("tip.remove(); const b = document.createElement('button'); b.id='replacement'; b.textContent='New action'; b.onclick=()=>clicks++; document.querySelector('#inline').replaceWith(b)");
  await waitFor(() => run("!!document.querySelector('#replacement') && !document.querySelector('#notif-tooltip').textContent"), 'replace button');
  assert.equal(await run("document.activeElement === draft && draft.value === 'draft' && draft.selectionStart === 1 && draft.selectionEnd === 3"), true);
  await run("document.querySelector('#replacement').click()");
  await waitFor(() => original('clicks === 3'), 'replaced inline action');
  await delay(400);
  assert.equal(BrowserWindow.getAllWindows().length, 2);
  await original("document.querySelector('[data-testid]').remove()");
  await waitFor(() => popup.isDestroyed(), 'close');
  console.log('PASS: popout, click, selection, hide, reopen, removal, close');
}
app.whenReady().then(test).then(() => app.exit(0), error => { console.error(error); app.exit(1); });
