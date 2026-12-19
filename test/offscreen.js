const { app, BrowserWindow, screen } = require('electron');
const { setTimeout: delay } = require('node:timers/promises');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
app.setPath('userData', fs.mkdtempSync(path.join(app.getPath('temp'), 'teams-osr-')));
const page = `
<style>
body{margin:0;background:magenta}
#toast{position:absolute;top:200px;left:300px;width:320px;height:120px;background:#ff0000}
button{width:80px;height:50px;border:0;background:#00ff00}
button:hover{background:#0000ff}
#shell{position:absolute;top:130px;left:340px;width:180px;height:60px;background:#abcdef}
#shell:has([hidden]){display:none}
#picker{width:160px;height:50px}
@keyframes reaction {from {transform:translateY(0)} to {transform:translateY(-20px)}}
.effect{position:absolute;left:380px;top:145px;width:36px;height:36px;background:#ffff00;animation:reaction 1s linear forwards}
</style>
<div id="toast" aria-labelledby="toast-message-42" data-testid="notification-wrapper"><button aria-controls="picker">React</button><input></div>
<div id="shell"><div role="menu" id="picker" hidden><button>Like</button><button role="menuitem" id="settingsCommand"><span>通知の設定に移動する</span></button></div><span style="position:absolute;left:155px;top:52px;background:purple;width:20px;height:7px"></span></div>
<button id="more" aria-label="設定など">…</button>
<div hidden id="appMenu"><button id="preferences"><span>設定</span><kbd>Ctrl+,</kbd></button></div>
<div hidden id="preferencesDialog"><button role="tab" id="notifications">通知とアクティビティ</button></div>
<script>
let settingsOpened=0, wrongWindow=0;
settingsCommand.onclick=()=>wrongWindow++;
picker.onkeydown=e=>{if(e.key==='Escape')picker.hidden=true};
more.onclick=()=>setTimeout(()=>appMenu.hidden=false,50);
preferences.onclick=()=>{appMenu.hidden=true;setTimeout(()=>preferencesDialog.hidden=false,50)};
notifications.onclick=()=>{ settingsOpened++; notifications.setAttribute('aria-selected','true') };
let count=0;
document.querySelector('#toast button').onclick=()=>picker.hidden=false;
document.querySelector('#picker button').onclick=()=>{ count++; picker.hidden=true;
  const fx = document.createElement('div');
  fx.className='effect';
  fx.setAttribute('aria-hidden','true');
  if (count === 2) {
    toast.remove();
    setTimeout(() => {
      fx.dataset.testid = 'notification-wrapper';
      fx.dataset.tid = 'reaction-animation';
      fx.style.top = '110px'; // Starts 54px above the toast, ends 74px above it.
      document.body.append(fx);
    }, 220);
  } else {
    // The outgoing and incoming React trees coexist for the animation.
    const repeat = toast.cloneNode(true);
    repeat.id = 'repeat';
    repeat.style.cssText = 'position:absolute;left:300px;top:330px;width:320px;height:120px;background:red';
    document.body.append(repeat,fx);
    setTimeout(()=>repeat.remove(), 500);
  }
  fx.onanimationend=()=>fx.remove(); };
</script>`;
async function until(check, label) {
  for (let i=0; i<90; i++) {
    if (await check()) return;
    await delay(50);
  }
  throw Error(label);
}
async function test() {
  const server = require('node:http').createServer((req, res) => {
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.end(page);
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const fixture = 'http://127.0.0.1:' + server.address().port + '/';
  const owner = new BrowserWindow({width: 960, height: 720, show:false, webPreferences: {
    partition: 'persist:teams',
    preload: path.join(__dirname, '../offscreen/owner.js')
  }});
  await owner.loadURL(fixture);
  const main = js => owner.webContents.executeJavaScript(js);
  assert.equal(await main("document.querySelector('#toast').getClientRects().length"), 0);
  await main("document.body.insertAdjacentHTML('beforeend', '<div data-testid=notification-wrapper>Later</div><button id=chat>Chat</button>')");
  assert.equal(await main("document.querySelector('[data-testid]:last-of-type').getClientRects().length"), 0);
  assert.ok(await main("document.querySelector('#chat').getClientRects().length"));
  console.log('PASS: main window hides initial and incoming toasts, chat remains visible');
  owner.webContents.setZoomFactor(2);
  assert.equal(Math.round(owner.webContents.getZoomFactor()), 2);
  require('../offscreen/zoom')(owner.webContents, new Set([new URL(fixture).origin]));
  await owner.loadURL(fixture);
  assert.equal(owner.webContents.getZoomFactor(), 1);
  console.log('PASS: saved 200% zoom restored to 100%');
  const beforeScale = await main('[innerWidth, innerHeight, devicePixelRatio]');
  const {source, views} = require('../offscreen/controller')(owner,'test',fixture);
  const wc = source.webContents;
  assert.equal(wc.isOffscreen(), true);
  wc.on('paint', function inspect(_, dirty, image) {
    if (image.isEmpty()) return;
    wc.off('paint', inspect);
    console.log('paint:',image.getSize(),image.getScaleFactors(),image.toBitmap().length);
  });
  await until(()=>views.get(1)?.win.isVisible(), 'popout');
  let current = 1;
  let win = views.get(current).win;
  let extraWindows = 0;
  app.on('browser-window-created', () => extraWindows++);
  assert.deepEqual(win.getContentSize(), [320, 120]);
  const rendered = js => win.webContents.executeJavaScript(js);
  const original = js => wc.executeJavaScript(js);
  const pixel = (x,y) => rendered(`(()=>{const c=document.querySelector('canvas'); if(!c)return '';const d=c.width/innerWidth;return c.getContext('2d').getImageData(${x}*d,${y}*d,1,1).data.join(',')})()`);
  await delay(200);
  assert.deepEqual(await main('[innerWidth, innerHeight, devicePixelRatio]'), beforeScale);
  assert.equal(owner.webContents.getZoomFactor(), 1);
  console.log('main viewport unchanged', beforeScale);
  console.log('source',await original('[innerWidth,devicePixelRatio]'),'canvas',await rendered('[innerWidth,devicePixelRatio,document.querySelector("canvas")?.width]'));
  assert.equal(await rendered("document.querySelector('canvas').width"), Math.round(320 * await rendered('devicePixelRatio')));
  await until(async()=>await pixel(300,110)==='255,0,0,255','toast pixels');
  const work = screen.getPrimaryDisplay().workArea;
  for (const left of [12, 948]) {
    for (const top of [12,668]) {
      await original(`toast.style.left='${left}px';toast.style.top='${top}px'`);
      const targetX = work.x + (left === 12 ? 12 : work.width-332);
      const targetY = work.y + (top === 12 ? 12 : work.height-132);
      await until(() => {
        const bounds = win.getBounds();
        return bounds.x === targetX && bounds.y === targetY;
      }, 'desktop position ' + left + ',' + top);
    }
  }
  await original("toast.style.left='';toast.style.top=''");
  await until(()=>views.get(current).toast.x===300 && views.get(current).toast.y===200, 'original location');
  console.log('PASS: Teams position changes mapped to four desktop corners');
  await delay(100);
  const sourcePixel = (x,y) => {
    const {bounds} = views.get(current);
    return pixel(x - bounds.x, y - bounds.y);
  };
  const mouse = (type,x,y)=>win.webContents.sendInputEvent({type,x,y,...(type==='mouseMove'?{}:{button:'left',clickCount:1})});
  const click=(x,y)=>{mouse('mouseMove',x,y);mouse('mouseDown',x,y);mouse('mouseUp',x,y)};
  mouse('mouseMove',10,10);
  await until(async()=>await pixel(10,10)==='0,0,255,255','native hover');
  click(10,10);
  await until(()=>views.get(current)?.areas.length===2, 'open menu');
  await until(async()=>await pixel(200,55)==='171,205,239,255','picker pixels');
  assert.equal(await pixel(20,55),'0,0,0,0');
  await original(`document.body.insertAdjacentHTML('beforeend',
    '<div id="other" data-testid="notification-wrapper" aria-labelledby="another" style="position:absolute;left:20px;top:420px;width:320px;height:80px">Other</div>')`);
  await until(()=>views.size === 2, 'another notification');
  const other = [...views.values()].find(v => v.win !== win).win;
  const stacked = other.getBounds();
  assert.equal(stacked.x, work.x + 12);
  assert.equal(stacked.y, work.y + 12 + 120 + 12);
  await delay(120);
  click(160,25);
  await delay(120);
  assert.equal(await original('wrongWindow'), 0, 'settings command reached hidden Teams');
  await until(()=>main('settingsOpened === 1'), 'notification settings in visible Teams');
  assert.equal(await main("notifications.getAttribute('aria-selected')"), 'true');
  assert.equal(await original('wrongWindow + settingsOpened'), 0);
  assert.equal(owner.isVisible(), true);
  assert.equal(win.isDestroyed(), false, 'settings does not close the toast');
  await delay(5600);
  assert.equal(win.isDestroyed(), false, 'held notification survives the normal timeout');
  assert.ok(await original("toast.matches(':hover')"), 'Teams source toast remains hovered');
  assert.equal(other.isDestroyed(), false, 'settings leaves other notifications open');
  await original("toast.classList.add('updated')");
  await delay(150);
  assert.equal(views.size, 2, 'settings keeps both notification windows');
  await original('toast.remove()');
  await until(()=>win.isDestroyed() && views.size === 1, 'settings toast closes when Teams removes it');
  await original('other.remove()');
  await until(()=>views.size === 0, 'other dismissed');
  async function nextToast(label) {
    await original("toast.setAttribute('aria-labelledby', '" + label + "')");
    await until(()=>views.size === 1 && [...views.values()][0].win.isVisible(), 'new toast');
    current = [...views.keys()][0];
    win = views.get(current).win;
    await until(async()=>await pixel(300,110)==='255,0,0,255','new toast pixels');
  }
  await nextToast('icon-toast');
  console.log('PASS: notification settings opened only in main window');
  await main("notifications.setAttribute('aria-selected','false')");
  await original(`settingsCommand.innerHTML='<svg width="10" height="10"></svg>';
    settingsCommand.setAttribute('aria-describedby','settings-help');
    document.body.insertAdjacentHTML('beforeend','<div id="settings-help" hidden>通知設定へ移動する</div>')`);
  await delay(120);
  click(10,10);
  await until(async()=>await pixel(200,55)==='171,205,239,255','icon menu');
  click(160,25);
  await until(()=>main("settingsOpened === 2 && notifications.getAttribute('aria-selected') === 'true'"), 'icon settings');
  assert.equal(await original('wrongWindow + settingsOpened'), 0);
  assert.equal(win.isDestroyed(), false, 'icon settings does not close toast');
  await original('toast.remove()');
  await until(()=>win.isDestroyed() && views.size === 0, 'icon toast closes on source removal');
  await nextToast('reaction-toast');
  extraWindows = 0;
  owner.hide();
  await delay(120);
  click(10,10);
  await until(async()=>await pixel(200,55)==='171,205,239,255','picker after settings');
  click(55,10);
  await until(async()=>await original('count') === 1,'reaction');
  await delay(120);
  assert.equal(extraWindows, 0, 'duplicate wrapper with interactive children');
  await until(async()=>await sourcePixel(395,155)==='255,255,0,255','reaction animation');
  await until(async()=>await sourcePixel(395,130)==='255,255,0,255','moving reaction');
  await until(()=>views.get(current)?.areas.length===1, 'dismiss');
  await delay(100);
  click(110,30);
  await until(()=>original("document.activeElement.tagName==='INPUT'"),'reply focus');
  await delay(80);
  win.webContents.sendInputEvent({type:'keyDown',keyCode:'A'});
  win.webContents.sendInputEvent({type:'char',keyCode:'a'});
  win.webContents.sendInputEvent({type:'keyUp',keyCode:'A'});
  await until(()=>original("document.activeElement.value.toLowerCase()==='a'"),'reply typing');
  await original("let sends=0; document.activeElement.onkeydown=e=>{ if(e.key==='Enter') sends++ }; void 0");
  const ime = win.webContents.debugger;
  ime.attach();
  try {
    await ime.sendCommand('Input.imeSetComposition', {text:'にほんご', selectionStart:4,selectionEnd:4});
    await until(()=>rendered("document.querySelector('#ime').value==='にほんご'"), 'IME preedit');
    assert.equal(await original("document.activeElement.value"),'a');
    await rendered("document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',isComposing:true,bubbles:true}))");
    await ime.sendCommand('Input.insertText', {text:'日本語'});
    await until(()=>original("document.activeElement.value==='a日本語'"), 'Japanese commit');
    await ime.sendCommand('Input.imeSetComposition', {text:'とりけし', selectionStart:4, selectionEnd:4});
    await ime.sendCommand('Input.imeSetComposition', {text:'', selectionStart:0, selectionEnd:0});
    await delay(100);
    assert.equal(await original('document.activeElement.value'), 'a日本語');
    assert.equal(await original('sends'),0);
    win.webContents.sendInputEvent({type:'keyDown',keyCode:'Enter'});
    win.webContents.sendInputEvent({type:'keyUp',keyCode:'Enter'});
    await until(()=>original('sends===1'), 'separate send Enter');
    console.log('PASS: Japanese IME preedit, commit once, Enter to send');
  } finally { ime.detach(); }
  click(10,10);
  await until(async()=>await pixel(200,55)==='171,205,239,255','second popup');
  click(55,10);
  await until(async()=>await original('count')===2,'second reaction');
  await delay(100);
  assert.equal(views.get(current)?.win, win);
  assert.equal(win.isDestroyed(), false);
  assert.equal(await sourcePixel(600,310), '255,0,0,255');
  await until(async()=>await sourcePixel(395,120)==='255,255,0,255','effect outlives toast');
  await delay(620);
  assert.equal(extraWindows, 0, 'extra window during reaction');
  assert.equal(views.size, 1);
  assert.equal(views.get(current).win, win);
  assert.equal(await sourcePixel(600,310), '255,0,0,255');
  assert.equal(BrowserWindow.getAllWindows().length, 3);
  // A distinct message can still arrive before the previous animation ends.
  assert.equal(extraWindows, 0);

  await original(`document.body.insertAdjacentHTML('beforeend',
    '<div data-testid="notification-wrapper" aria-labelledby="message-43" style="position:absolute;top:330px;left:300px;width:320px;height:100px"><button>New message</button></div>')`);
  await until(()=>extraWindows===1 && views.size===2,'independent new toast');
  await until(()=>win.isDestroyed(),'close');
  assert.equal(views.size, 1);
  assert.equal(extraWindows, 1);
  owner.destroy();
  server.close();
  console.log('PASS: native hover, parent background, transparent gap, reaction animation, reply, post-dismissal animation');
}
app.whenReady().then(test).then(()=>app.exit(0),err=>{console.error(err);app.exit(1)});
