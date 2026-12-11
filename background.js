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
 * 開始／停止のショートカット（既定 Alt+Shift+E）。
 * 「すべてのサイト」の許可ダイアログは、キー操作の直後にしか出せない。
 * そのため、他の処理を待つ前に、ここで最初に権限を求める（撮影中ならすでに持っているので何も出ない）。
 * ただし停止は権限と無関係なので、許可の結果を待たずにすぐ行う。
 */
const ACCESS_TIMEOUT_MS = 120_000;

function toggleRecording() {
  let accessPromise;
  try {
    accessPromise = chrome.permissions.request({ origins: ['<all_urls>'] })
      .then((ok) => (ok ? 'granted' : 'denied'))
      .catch(() => 'error'); // キー操作として扱われなかった等
  } catch {
    accessPromise = Promise.resolve('error');
  }
  // 許可ダイアログが応答しないまま残っても、処理が止まらないようにする。
  // 打ち切った後で「許可」されたときは、その権限を使う人がいないので返す。
  const access = () => new Promise((resolve) => {
    const timer = setTimeout(() => {
      resolve('error');
      accessPromise.then((r) => { if (r === 'granted') releaseSiteAccessIfIdle(); });
    }, ACCESS_TIMEOUT_MS);
    accessPromise.then((r) => { clearTimeout(timer); resolve(r); });
  });

  (async () => {
    // 1) 操作ウィンドウが開いているか・撮影中かを確認
    let status = null;
    try {
      status = await chrome.runtime.sendMessage({ type: 'ss2xl-status' });
    } catch {
      status = null; // 操作ウィンドウが開いていない
    }

    // 2) 撮影中なら、許可を待たずに停止
    if (status?.running) {
      await chrome.runtime.sendMessage({ type: 'ss2xl-toggle', action: 'stop' }).catch(() => {});
      return;
    }

    // 3) 開始: 許可の結果を待ってから操作ウィンドウに依頼する
    const result = await access();
    let delivered = false;
    try {
      if (status) {
        await chrome.runtime.sendMessage({ type: 'ss2xl-toggle', action: 'start', access: result });
      } else {
        await chrome.storage.session.set({ pendingShortcutStart: { at: Date.now(), access: result } });
        await openControlWindow();
      }
      delivered = true;
    } catch {
      // 待っている間に操作ウィンドウが閉じられた／開けなかった
    }
    // 開始の依頼を届けられなかったのに権限だけ残らないようにする
    if (!delivered && result === 'granted') await releaseSiteAccessIfIdle();
  })();
}

/** 撮影していなければ（操作ウィンドウが無い・停止中なら）権限を返す */
async function releaseSiteAccessIfIdle() {
  const status = await chrome.runtime.sendMessage({ type: 'ss2xl-status' }).catch(() => null);
  if (status?.running || status?.starting) return;
  await releaseSiteAccess();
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
