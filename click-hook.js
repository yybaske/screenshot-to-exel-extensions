// ページ内のクリックを検知して操作ウィンドウに知らせる（「クリックしたら撮る」用）。
// 撮影中かつ「クリックしたら撮る」がオンのとき（clickArmed = true）だけ通知する。
// 送るのは「クリックがあった」という合図だけ。ページの内容・クリックした要素・入力値は一切送らない。
(() => {
  // 二重登録防止。ただし拡張機能の再読み込みで古いスクリプトが無効になっていれば登録し直す
  if (typeof window.__ss2xlClickHookAlive === 'function' && window.__ss2xlClickHookAlive()) return;
  window.__ss2xlClickHookAlive = () => { try { return !!chrome.runtime?.id; } catch { return false; } };

  let armed = false;
  try {
    chrome.storage.local.get('clickArmed').then((v) => { armed = !!v.clickArmed; }).catch(() => {});
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area === 'local' && changes.clickArmed) armed = !!changes.clickArmed.newValue;
    });
  } catch {
    return; // 拡張機能が更新・削除された後の古いスクリプト
  }

  window.addEventListener('click', (e) => {
    if (!armed || !e.isTrusted) return; // スクリプトで作られた偽のクリックは無視
    try {
      chrome.runtime.sendMessage({ type: 'ss2xl-click' }).catch(() => {});
    } catch {
      armed = false; // Extension context invalidated
    }
  }, true);
})();
