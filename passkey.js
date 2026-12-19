const { spawnSync } = require('node:child_process');

function openPasskeyWindow() {
  const url = 'https://teams.microsoft.com/v2/';
  const candidates = process.platform === 'darwin'
    ? ['Google Chrome', 'Microsoft Edge'].map(name => ['/usr/bin/open', ['-na', name, '--args', '--app=' + url]])
    : ['google-chrome', 'microsoft-edge', 'chromium'].map(name => [name, ['--app=' + url]]);
  for (const [command, args] of candidates) {
    const result = spawnSync(command, args, { stdio: 'inherit' });
    if (result.status === 0) return;
    if (!result.error && process.platform !== 'darwin') break;
  }
  throw new Error('Teams を開けませんでした。Chrome または Edge のインストールを確認してください。');
}

if (require.main === module) openPasskeyWindow();
module.exports = openPasskeyWindow;
