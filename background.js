// Service Worker: ツールバーのアイコンが押されたら操作ウィンドウを開く（既に開いていれば前面へ）。
// 撮影タイマーと Excel 書き込みは操作ウィンドウ (control.html) 側で実行する。
// 理由: Service Worker は数十秒で停止され得る / DOMParser・ファイル選択ダイアログが使えないため。

const CONTROL_URL = chrome.runtime.getURL('control.html');

chrome.action.onClicked.addListener(openControlWindow);

// キーボードショートカット（既定 Alt+Shift+S）→ 操作ウィンドウに「今すぐ撮影」を頼む。
// 操作ウィンドウが開いていなければ開く（撮影は「開始」してから）。
chrome.commands.onCommand.addListener((command) => {
  if (command === 'toggle-recording') toggleRecording();
  if (command === 'take-screenshot') takeScreenshot();
});

async function takeScreenshot() {
  try {
    await chrome.runtime.sendMessage({ type: 'ss2xl-shortcut' });
  } catch {
    await openControlWindow();
  }
}

/**
 * 開始／停止のショートカット（既定 Alt+Shift+R）。
 * 「すべてのサイト」の許可ダイアログは、キー操作の直後にしか出せない。
 * そのため、他の処理を待つ前に、ここで最初に権限を求める（撮影中ならすでに持っているので何も出ない）。
 */
function toggleRecording() {
  const accessPromise = chrome.permissions.request({ origins: ['<all_urls>'] })
    .then((ok) => (ok ? 'granted' : 'denied'))
    .catch(() => 'error'); // キー操作として扱われなかった等
  (async () => {
    const access = await accessPromise;
    try {
      await chrome.runtime.sendMessage({ type: 'ss2xl-toggle', access });
    } catch {
      // 操作ウィンドウが開いていない → 開いて、開始を依頼する
      await chrome.storage.session.set({ pendingShortcutStart: { at: Date.now(), access } });
      await openControlWindow();
    }
  })();
}

async function openControlWindow() {
  const { controlWindowId } = await chrome.storage.session.get('controlWindowId');
  if (controlWindowId != null) {
    try {
      await chrome.windows.update(controlWindowId, { focused: true });
      return;
    } catch {
      // ウィンドウが既に閉じられている → 作り直す
    }
  }
  const win = await chrome.windows.create({
    url: CONTROL_URL,
    type: 'popup',
    width: 440,
    height: 820,
  });
  await chrome.storage.session.set({ controlWindowId: win.id });
}

chrome.windows.onRemoved.addListener(async (windowId) => {
  const { controlWindowId } = await chrome.storage.session.get('controlWindowId');
  if (windowId === controlWindowId) {
    await chrome.storage.session.remove('controlWindowId');
    // 操作ウィンドウが閉じられたら撮影は止まるので、バッジも消す
    await chrome.action.setBadgeText({ text: '' });
    await chrome.action.setTitle({ title: 'Screenshot to Excel を開く' });
    // 撮影中に閉じられた場合も、サイトへのアクセス権限を必ず返す
    await releaseSiteAccess();
  }
});

// ブラウザ起動・拡張機能の更新時も、権限を持たない状態から始める
chrome.runtime.onStartup.addListener(releaseSiteAccess);
chrome.runtime.onInstalled.addListener(releaseSiteAccess);

/** クリック検知を止め、登録したスクリプトを外し、「すべてのサイト」の権限を返す */
async function releaseSiteAccess() {
  await chrome.storage.local.set({ clickArmed: false });
  await chrome.scripting.unregisterContentScripts({ ids: ['ss2xl-click'] }).catch(() => {});
  await chrome.permissions.remove({ origins: ['<all_urls>'] }).catch(() => {});
}
