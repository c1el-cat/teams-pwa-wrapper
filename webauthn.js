const { execFileSync } = require('node:child_process');

// Only use the dedicated group granted to this signed build.
function touchIdGroup(entitlements) {
  const id = entitlements['com.apple.application-identifier'];
  if (!id) return;
  const group = id + '.webauthn';
  if (entitlements['keychain-access-groups']?.includes(group)) return group;
}

function configureTouchId(app) {
  if (process.platform !== 'darwin') return;
  try {
    const plist = execFileSync('/usr/bin/codesign', ['-d', '--entitlements', '-', process.execPath],
      { stdio: ['ignore', 'pipe', 'ignore'] });
    if (!plist.length) return false;
    const json = execFileSync('/usr/bin/plutil', ['-convert', 'json', '-o', '-', '-'], { input: plist });
    const keychainAccessGroup = touchIdGroup(JSON.parse(json));
    if (!keychainAccessGroup) return false;
    app.configureWebAuthn({ touchID: { keychainAccessGroup } });
    return true;
  } catch (error) {
    console.warn('Touch ID の初期化に失敗しました', error.message);
    return false;
  }
}

function installAccountPicker(session, dialog) {
  session.on('select-webauthn-account', async (_event, details, callback) => {
    let selected;
    try {
      const { accounts, relyingPartyId } = details;
      if (!accounts.length) return;
      const buttons = accounts.map((a, i) => a.name || a.displayName || `アカウント ${i + 1}`);
      const cancelId = buttons.length;
      buttons.push('キャンセル');
      const { response } = await dialog.showMessageBox({
        message: `${relyingPartyId} にサインイン`, detail: '使用するパスキーを選択してください。',
        buttons, cancelId, defaultId: cancelId
      });
      selected = accounts[response]?.credentialId;
    } catch {
      console.warn('パスキー選択画面を開けませんでした');
    } finally {
      callback(selected);
    }
  });
}

module.exports = { configureTouchId, installAccountPicker, touchIdGroup };
