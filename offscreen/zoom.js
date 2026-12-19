const fs = require('node:fs');
const path = require('node:path');
const { app } = require('electron');

// Older offscreen builds persisted Retina page zoom in the shared partition.
// Migrate each affected origin only once so later manual zoom changes survive.
const affectedOrigins = new Set([
  'https://teams.microsoft.com', 'https://teams.live.com',
  'https://login.microsoftonline.com', 'https://teams.cloud.microsoft'
]);
module.exports = function restorePageZoom(contents, origins = affectedOrigins) {
  const checked = new Set();
  const restore = () => {
    const url = URL.parse(contents.getURL());
    if (!url || !origins.has(url.origin) || checked.has(url.hostname)) return;
    const marker = path.join(app.getPath('userData'), 'zoom-restored-' + url.hostname);
    if (fs.existsSync(marker)) return;
    const zoom = contents.getZoomFactor();
    if (Math.abs(zoom - 2) > 0.001) return;
    contents.setZoomFactor(1);
    checked.add(url.hostname);
    try {
      fs.writeFileSync(marker, '1');
    } catch (error) {
      console.warn('Could not save zoom migration marker:', error.message);
    }
  };
  contents.on('did-navigate', restore);
  contents.on('dom-ready', restore);
};
