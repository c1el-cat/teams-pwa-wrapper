const { ipcRenderer } = require('electron');

let revision;
// Keep the last unobstructed toast in memory only for this window's lifetime.
const base = document.createElement('canvas');
const layer = document.createElement('canvas');
let hasBase = false;
ipcRenderer.on('osr-frame', (_, frame) => {
  revision = frame.revision;
  const canvas = document.querySelector('canvas') || document.body.appendChild(document.createElement('canvas'));
  const { width, height, pixels } = frame;
  if (canvas.width !== width) canvas.width = width;
  if (canvas.height !== height) canvas.height = height;
  canvas.style.width = frame.cssWidth + 'px';
  canvas.style.height = frame.cssHeight + 'px';
  const bytes = new Uint8ClampedArray(pixels.buffer, pixels.byteOffset, pixels.byteLength);
  for (let i = 0; i < bytes.length; i += 4) {
    const alpha = bytes[i+3];
    if (!alpha) continue;
    const b = bytes[i];
    bytes[i] = bytes[i+2] * 255 / alpha;
    bytes[i+1] = bytes[i+1] * 255 / alpha;
    bytes[i+2] = b * 255 / alpha;
  }
  const ctx = canvas.getContext('2d');
  const image = new ImageData(bytes, width, height);
  const { x, y, width: w, height: h } = frame.toast;
  if (frame.frozen && hasBase) {
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(base, x, y, w, h);
    layer.width = width;
    layer.height = height;
    layer.getContext('2d').putImageData(image, 0, 0);
    ctx.drawImage(layer, 0, 0);
  } else {
    ctx.putImageData(image, 0, 0);
    if (!frame.frozen && (frame.remember || !hasBase)) {
      base.width = w;
      base.height = h;
      base.getContext('2d').drawImage(canvas, x, y, w, h, 0, 0, w, h);
      hasBase = true;
    }
  }
});

for (const [name, type] of Object.entries({
  mousemove: 'mouseMove', mousedown: 'mouseDown', mouseup: 'mouseUp',
  mouseleave: 'mouseLeave', wheel: 'mouseWheel'
})) {
  const target = name === 'mouseleave' ? document : window;
  target.addEventListener(name, event => {
    if (!event.isTrusted || event.button > 0) return;
    ipcRenderer.send('osr-pointer', { revision, type, x: event.clientX, y: event.clientY,
      deltaX: -event.deltaX, deltaY: -event.deltaY, count: event.detail });
  });
}

// A canvas cannot host an input method. Keep the real Teams field as the
// document being edited and let a native textarea collect committed text.
window.addEventListener('DOMContentLoaded', () => {
  const editor = document.getElementById('ime');
  let composing = false;
  ipcRenderer.on('osr-editor', (_, box) => {
    if (!box) {
      editor.hidden = true;
      editor.blur();
      editor.value = '';
      editor.classList.remove('composing');
      composing = false;
      return;
    }
    Object.assign(editor.style, {
      left: box.x + 'px', top: box.y + 'px', width: box.width + 'px', height: box.height + 'px'
    });
    editor.hidden = false;
    editor.focus({ preventScroll: true });
  });
  function commit() {
    if (editor.hidden || composing || !editor.value) return;
    ipcRenderer.send('osr-reply', { text: editor.value });
    editor.value = '';
  }
  editor.addEventListener('compositionstart', () => {
    composing = true;
    editor.classList.add('composing');
  });
  editor.addEventListener('compositionend', () => {
    composing = false;
    editor.classList.remove('composing');
    commit();
  });
  editor.addEventListener('input', e => {
    if (!e.isComposing) commit();
  });
  editor.addEventListener('keydown', e => {
    // The Enter that accepts a Japanese candidate belongs to the IME.
    if (composing || e.isComposing || e.keyCode === 229 || e.metaKey || e.ctrlKey || e.altKey) return;
    const key = e.key.replace(/^Arrow/, '');
    if (!['Enter','Escape','Backspace','Delete','Left','Right','Up','Down','Home','End'].includes(key)) return;
    e.preventDefault();
    ipcRenderer.send('osr-reply', { key, shift: e.shiftKey });
  });
});
