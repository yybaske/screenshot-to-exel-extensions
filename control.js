import { buildWorkbook, readWorkbook, formatDateTime, XLSX_MIME } from './lib/xlsx.js';

// ---------------------------------------------------------------------------
// 状態
// ---------------------------------------------------------------------------
const $ = (id) => document.getElementById(id);
const SETTING_KEYS = [
  'captureMode', 'timerOn', 'navOn', 'clickOn', 'intervalSec', 'eventDelayMs',
  'warnSec', 'format', 'quality', 'imageWidth', 'autosaveEvery', 'maxShots', 'overlay', 'beep', 'stripQuery',
];
const ALL_SITES = { origins: ['<all_urls>'] };
const CLICK_SCRIPT_ID = 'ss2xl-click';
const XLSX_TYPES = [{
  description: 'Excel ブック',
  accept: {
    [XLSX_MIME]: ['.xlsx'],
    'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'],
  },
}];
const XLSX_NEW_TYPES = [{ description: 'Excel ブック', accept: { [XLSX_MIME]: ['.xlsx'] } }];

const state = {
  running: false,
  starting: false,
  paused: false,
  capturing: false,
  nextAt: 0,          // 一定間隔撮影の次回予定時刻
  lastSec: null,
  pendingEvent: null, // 画面切替・クリックによる撮影予約 {triggers:Set, due}
  shots: [],          // {no,time,url,bytes,ext,width,height}
  savedCount: 0,
  saving: false,
  pendingSave: null,  // 保存中に頼まれた次の保存 {interactive}
  sessionSheet: '',
  baseEntries: null,  // セッション開始時点の既存ブックの中身（readWorkbook の結果。null = 新規）
  fileStamp: null,    // 最後に読み書きした時点のファイルの {lastModified, size}（他所での変更検知用）
  fileHandle: null,
  fileMode: 'existing', // 'existing' = 既存ブックにシート追加 / 'new' = 新規作成（上書き）
  stream: null,       // 画面全体モードの画面共有ストリーム
  video: null,
  overlayTabId: null,
  settings: {},
  audio: null,
  thumbUrl: null,
  sessionId: 0,       // 撮影セッションの番号（開始・保存先の切り替えで変わる。古い保存の結果を新しいセッションに反映しないため）
  savePromise: null,  // 実行中の保存（完了を待つため）
  capturePromise: null, // 実行中の撮影（停止時に待つため）
};

const worker = new Worker('timer-worker.js');
worker.onmessage = () => onTick();

// ---------------------------------------------------------------------------
// 設定
// ---------------------------------------------------------------------------
function readSettings() {
  const num = (id, min, max, def) => {
    const v = Number($(id).value);
    const n = Number.isFinite(v) ? Math.min(max, Math.max(min, Math.round(v))) : def;
    $(id).value = n;
    return n;
  };
  state.settings = {
    captureMode: getCaptureMode(),
    timerOn: $('timerOn').checked,
    navOn: $('navOn').checked,
    clickOn: $('clickOn').checked,
    intervalSec: num('intervalSec', 1, 3600, 5),
    eventDelayMs: num('eventDelayMs', 0, 10000, 800),
    warnSec: num('warnSec', 0, 60, 3),
    format: $('format').value === 'png' ? 'png' : 'jpeg',
    quality: num('quality', 10, 100, 80),
    imageWidth: num('imageWidth', 120, 1600, 480),
    autosaveEvery: num('autosaveEvery', 0, 1000, 10),
    maxShots: num('maxShots', 1, 5000, 300),
    overlay: $('overlay').checked,
    beep: $('beep').checked,
    stripQuery: $('stripQuery').checked,
  };
  chrome.storage.local.set({ settings: state.settings });
  showModeHint();
  showTriggerSummary();
  return state.settings;
}

async function loadSettings() {
  const { settings } = await chrome.storage.local.get('settings');
  if (settings) {
    for (const k of SETTING_KEYS) {
      if (!(k in settings)) continue;
      if (k === 'captureMode') { setCaptureMode(settings[k]); continue; }
      const el = $(k);
      if (el.type === 'checkbox') el.checked = !!settings[k]; else el.value = settings[k];
    }
  }
  readSettings();
}

// 撮影範囲はラジオボタン（セグメントボタン）
function getCaptureMode() {
  return document.querySelector('input[name="captureMode"]:checked')?.value === 'tab' ? 'tab' : 'screen';
}
function setCaptureMode(mode) {
  const radio = document.querySelector(`input[name="captureMode"][value="${mode === 'tab' ? 'tab' : 'screen'}"]`);
  if (radio) radio.checked = true;
}

for (const k of SETTING_KEYS) $(k).addEventListener('change', () => {
  const before = { ...state.settings };
  readSettings();
  if (!state.running && !state.starting) return;
  if (before.captureMode !== state.settings.captureMode) {
    // 撮影範囲は開始時に決まる（画面共有の選択が必要なため）
    setCaptureMode(before.captureMode);
    readSettings();
    log('撮影範囲は、停止してから変更してください。', 'info');
    return;
  }
  if (before.intervalSec !== state.settings.intervalSec || before.timerOn !== state.settings.timerOn) {
    state.nextAt = Date.now() + state.settings.intervalSec * 1000;
    state.lastSec = null;
    if (!state.settings.timerOn) showIdleWaiting();
  }
  updateClickArmed();
});

function showModeHint() {
  $('modeHint').textContent = state.settings.captureMode === 'screen'
    ? '開始時に「画面全体」を選んで共有してください。アドレスバーやタスクバーの時計まで写るのでエビデンス向きです。この操作ウィンドウも画面上にあれば写ります（邪魔なら別モニターへ移動するか最小化）。'
    : 'ブラウザで表示中のタブのうち、見えている範囲だけを撮ります（アドレスバーは写りません）。';
}

function showTriggerSummary() {
  const s = state.settings;
  const list = [];
  if (s.timerOn) list.push(`${s.intervalSec}秒ごと`);
  if (s.navOn) list.push('画面切替時');
  if (s.clickOn) list.push('クリック時');
  $('triggerSummary').textContent = `撮るタイミング: ${list.length ? list.join(' / ') : '手動のみ（今すぐ撮影ボタン）'}`;
}

// ---------------------------------------------------------------------------
// ファイルハンドル（IndexedDB に保存して次回も使えるようにする）
// ---------------------------------------------------------------------------
function idb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('ss2xl', 1);
    req.onupgradeneeded = () => req.result.createObjectStore('kv');
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function idbGet(key) {
  const db = await idb();
  return new Promise((resolve, reject) => {
    const r = db.transaction('kv').objectStore('kv').get(key);
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}
async function idbSet(key, value) {
  const db = await idb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('kv', 'readwrite');
    tx.objectStore('kv').put(value, key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

function showFile(note = '') {
  if (!state.fileHandle) {
    $('fileName').textContent = '未選択（保存時はダウンロードになります）';
    return;
  }
  const mode = state.fileMode === 'new' ? '新規作成' : '既存ブックにシート追加';
  $('fileName').textContent = `${state.fileHandle.name}（${mode}）${note}`;
}

/** 選んだファイルが今の保存先と同じか */
async function isSameFile(handle) {
  if (!state.fileHandle || !handle) return false;
  try { return await state.fileHandle.isSameEntry(handle); } catch { return false; }
}

/**
 * 保存先を切り替えてよいか確かめる。未保存の撮影があれば破棄してよいか尋ねる。
 * @returns {Promise<boolean>} false なら切り替えない
 */
async function confirmFileSwitch(handle) {
  if (await isSameFile(handle)) return true;
  if (state.shots.length > state.savedCount) {
    const unsaved = state.shots.length - state.savedCount;
    return confirm(`保存していない撮影が ${unsaved} 枚あります。保存先を切り替えると破棄されます。切り替えますか？`);
  }
  return true;
}

/** 撮影済みの枚数・サムネイルを 0 に戻す（保存先の切り替え時） */
function resetShots() {
  state.sessionId += 1;
  state.shots = [];
  state.savedCount = 0;
  state.sessionSheet = '';
  state.baseEntries = null;
  state.fileStamp = null;
  $('shotCount').textContent = '0';
  $('thumbFigure').hidden = true;
  $('thumb').removeAttribute('src');
  $('thumb').alt = '';
  $('thumbCaption').textContent = '';
  if (state.thumbUrl) { URL.revokeObjectURL(state.thumbUrl); state.thumbUrl = null; }
  updateButtons();
}

async function setFile(handle, mode) {
  if (!(await isSameFile(handle)) && state.shots.length) {
    resetShots();
    log('保存先を切り替えたため、撮影済みの枚数を 0 に戻しました。', 'info');
  }
  state.fileHandle = handle;
  state.fileMode = mode;
  await idbSet('file', { handle, mode });
  showFile();
  updateButtons();
}

async function ensurePermission(interactive, h = state.fileHandle) {
  if (!h) return true;
  const opts = { mode: 'readwrite' };
  if ((await h.queryPermission(opts)) === 'granted') return true;
  if (!interactive) return false;
  return (await h.requestPermission(opts)) === 'granted';
}

$('btnPickExisting').addEventListener('click', async () => {
  try {
    const [handle] = await window.showOpenFilePicker({ types: XLSX_TYPES, multiple: false });
    if (!(await confirmFileSwitch(handle))) { log('保存先の切り替えを取りやめました。', 'info'); return; }
    if (!(await ensurePermission(true, handle))) { log('書き込み許可が得られませんでした。', 'err'); return; }
    // 読めるブックだと確かめてから保存先にする（不正なファイルが保存先として残らないように）
    const f = await handle.getFile();
    if (f.size > 0) await readWorkbook(await f.arrayBuffer());
    await setFile(handle, 'existing');
    log(`貼り付け先: ${handle.name}`, 'info');
  } catch (e) {
    if (e.name !== 'AbortError') log(`ファイルを選択できません: ${e.message}`, 'err');
  }
});

$('btnPickNew').addEventListener('click', async () => {
  try {
    // 新規ブックはマクロなしの中身なので .xlsx に限る（.xlsm だと Excel が「拡張子が正しくない」で開けない）
    const handle = await window.showSaveFilePicker({ types: XLSX_NEW_TYPES, suggestedName: `evidence_${stamp()}.xlsx` });
    if (!(await confirmFileSwitch(handle))) { log('保存先の切り替えを取りやめました。', 'info'); return; }
    if (!(await ensurePermission(true, handle))) { log('書き込み許可が得られませんでした。', 'err'); return; }
    await setFile(handle, 'new');
    log(`新規作成: ${handle.name}（最初の保存時に作成されます）`, 'info');
  } catch (e) {
    if (e.name !== 'AbortError') log(`ファイルを作成できません: ${e.message}`, 'err');
  }
});

// ---------------------------------------------------------------------------
// 画面全体モード（画面共有ストリームから静止画を切り出す）
// ---------------------------------------------------------------------------
/**
 * 共有する画面を選んでもらい、そのストリームを開く。
 * ブラウザの画面選択ダイアログ（chrome.desktopCapture）は、ボタン操作がなくても出せるので、
 * ショートカットからの開始でも使える。選択肢は「画面全体」だけに絞る。
 */
function chooseScreen() {
  return new Promise((resolve, reject) => {
    chrome.desktopCapture.chooseDesktopMedia(['screen'], (streamId) => {
      if (streamId) resolve(streamId);
      else reject(Object.assign(new Error('画面の選択がキャンセルされました。'), { name: 'NotAllowedError' }));
    });
  });
}

async function startScreenShare() {
  const streamId = await chooseScreen();
  const stream = await navigator.mediaDevices.getUserMedia({
    audio: false,
    video: {
      mandatory: {
        chromeMediaSource: 'desktop',
        chromeMediaSourceId: streamId,
        maxWidth: 7680,
        maxHeight: 4320,
        maxFrameRate: 5,
      },
    },
  });
  // 途中で失敗しても stopScreenShare() で必ず止められるよう、先に state に入れる
  state.stream = stream;
  try {
    stream.getVideoTracks()[0].addEventListener('ended', () => {
      if (!state.running) return;
      log('画面共有が終了したため、撮影を停止します。', 'err');
      stop();
    });
    // 背面でもフレームが更新され続けるよう、DOM 上に置いて再生しておく
    const video = document.createElement('video');
    video.muted = true;
    video.playsInline = true;
    video.srcObject = stream;
    video.style.cssText = 'position:fixed;left:0;bottom:0;width:2px;height:2px;opacity:0;pointer-events:none';
    document.body.appendChild(video);
    state.video = video;
    await video.play();
  } catch (e) {
    stopScreenShare();
    throw e;
  }
}

function stopScreenShare() {
  state.stream?.getTracks().forEach((t) => t.stop());
  state.video?.remove();
  state.stream = null;
  state.video = null;
}

async function grabScreen() {
  const track = state.stream?.getVideoTracks()[0];
  if (!track || track.readyState !== 'live') throw new Error('画面共有が終了しています。');
  let source = state.video;
  let w = source?.videoWidth || 0;
  let h = source?.videoHeight || 0;
  let bitmap = null;
  if (!w && 'ImageCapture' in window) {
    // 動画のフレームがまだ無い場合の予備
    bitmap = await Promise.race([
      new ImageCapture(track).grabFrame(),
      new Promise((_, reject) => setTimeout(() => reject(new Error('画面のフレームを取得できません。')), 3000)),
    ]);
    source = bitmap;
    w = bitmap.width;
    h = bitmap.height;
  }
  if (!w) throw new Error('画面のフレームを取得できません。');
  const canvas = new OffscreenCanvas(w, h);
  canvas.getContext('2d').drawImage(source, 0, 0, w, h);
  bitmap?.close();
  const blob = await canvas.convertToBlob({
    type: state.settings.format === 'png' ? 'image/png' : 'image/jpeg',
    quality: state.settings.quality / 100,
  });
  return { blob, width: w, height: h };
}

async function grabTab(windowId) {
  const dataUrl = await chrome.tabs.captureVisibleTab(windowId, {
    format: state.settings.format,
    ...(state.settings.format === 'jpeg' ? { quality: state.settings.quality } : {}),
  });
  const blob = await (await fetch(dataUrl)).blob();
  const bmp = await createImageBitmap(blob);
  const result = { blob, width: bmp.width, height: bmp.height };
  bmp.close();
  return result;
}

// ---------------------------------------------------------------------------
// 開始・一時停止・停止
// ---------------------------------------------------------------------------
$('btnStart').addEventListener('click', () => start());
$('btnPause').addEventListener('click', togglePause);
$('btnStop').addEventListener('click', stop);
$('btnShotNow').addEventListener('click', () => capture('手動'));
$('btnSave').addEventListener('click', () => save({ interactive: true }));
$('btnDownload').addEventListener('click', downloadCopy);

/**
 * 撮影を開始する。
 * @param {{viaShortcut?: boolean}} opts ショートカットからの開始。このときはブラウザの許可ダイアログを
 *   出せない（ボタン操作が必要な）ので、サイトの権限は background.js が先に取得済みであること。
 */
async function start({ viaShortcut = false } = {}) {
  if (state.running || state.starting) return;
  state.starting = true;
  updateButtons(); // 開始処理中は撮影範囲・保存先を変えられないようにする
  try {
    await startInner(viaShortcut);
  } finally {
    state.starting = false;
    updateButtons();
  }
}

async function startInner(viaShortcut) {
  readSettings();

  // 撮影中だけ「すべてのサイト」へのアクセス権限を借りる（停止時に返す）。
  // ボタンからの開始では、許可ダイアログはボタン操作の直後にしか出せないので、他の処理より先に求める
  // （すでに許可済みならダイアログは出ずに true が返る）。ショートカットでは background.js が取得済み。
  try {
    const ok = viaShortcut ? await chrome.permissions.contains(ALL_SITES) : await chrome.permissions.request(ALL_SITES);
    if (!ok) {
      if (viaShortcut) await requireManualStart('サイトへのアクセス許可');
      else log('サイトへのアクセスが許可されなかったため開始できません（撮影中だけ使い、停止時に自動で返します）。', 'err');
      return;
    }
  } catch (e) {
    log(`サイトへのアクセス許可を取得できません: ${e?.message || e}`, 'err');
    return;
  }

  // 前回の保存が終わってから、未保存の撮影があるか判断する
  await state.savePromise;
  if (state.shots.length > state.savedCount) {
    if (viaShortcut) await focusControlWindow();
    if (!confirm('保存していない撮影があります。破棄して新しく開始しますか？')) {
      await releaseSiteAccess();
      return;
    }
  }

  // 音の準備（ボタン操作中でないと一時停止状態で作られるので、その場合は再開を試みる）
  if (!state.audio) state.audio = new AudioContext();
  state.audio.resume?.().catch(() => {});

  try {
    if (state.fileHandle) {
      if (!(await ensurePermission(!viaShortcut))) {
        await releaseSiteAccess();
        if (viaShortcut) await requireManualStart('Excel ファイルへの書き込み許可');
        else log('Excel ファイルへの書き込み許可がないため開始できません。', 'err');
        return;
      }
    } else {
      log('Excel が未選択のため、保存時は .xlsx をダウンロードします。', 'info');
    }
  } catch (e) {
    log(`開始できません: ${e.message}`, 'err');
    await releaseSiteAccess();
    return;
  }

  if (state.settings.captureMode === 'screen') {
    // 画面選択ダイアログは操作ウィンドウの上に出るので、いったん前面に出し、選んだら元のウィンドウに戻す
    const prev = await chrome.windows.getLastFocused({ windowTypes: ['normal'] }).catch(() => null);
    await focusControlWindow();
    try {
      await startScreenShare();
    } catch (e) {
      if (e?.name === 'NotAllowedError') log('画面の選択がキャンセルされました。選ばないと画面全体は撮影できません。', 'err');
      else log(`画面共有を開始できません: ${e?.message || e}`, 'err');
      await releaseSiteAccess();
      return; // エラーを読めるよう、操作ウィンドウを前面にしたままにする
    }
    if (prev?.id != null) chrome.windows.update(prev.id, { focused: true }).catch(() => {});
  }

  // 元ブックはここで一度だけ展開し、このセッションの保存では使い回す
  let baseEntries = null;
  let fileStamp = null;
  try {
    if (state.fileHandle) {
      const f = await state.fileHandle.getFile().catch(() => null); // 新規作成でまだ無い場合は null
      if (f) fileStamp = stampOf(f);
      if (f && f.size > 0 && state.fileMode === 'existing') baseEntries = await readWorkbook(await f.arrayBuffer());
    }
  } catch (e) {
    stopScreenShare();
    log(`開始できません: ${e.message}`, 'err');
    await releaseSiteAccess();
    return;
  }

  state.sessionId += 1;
  state.baseEntries = baseEntries;
  state.fileStamp = fileStamp;
  state.shots = [];
  state.savedCount = 0;
  state.sessionSheet = `SS_${stamp()}`;
  state.running = true;
  state.paused = false;
  state.pendingEvent = null;
  state.nextAt = Date.now() + state.settings.intervalSec * 1000;
  state.lastSec = null;
  $('shotCount').textContent = '0';
  worker.postMessage('start');
  await startClickHook();
  updateClickArmed();
  showTriggerSummary();
  const modeLabel = state.settings.captureMode === 'screen' ? '画面全体' : '表示中のタブ';
  log(`撮影開始（${modeLabel} / シート「${state.sessionSheet}」）`, 'info');
  if (!state.settings.timerOn) showIdleWaiting();
  updateButtons();
  onTick();
}

function togglePause() {
  if (!state.running) return;
  state.paused = !state.paused;
  state.pendingEvent = null;
  if (state.paused) {
    removeOverlay();
    setBadge('||', '#9a6700', '一時停止中');
    $('countdown').textContent = '--';
    $('countdownLabel').textContent = '一時停止中（再開すると撮影を続けます）';
    $('nextAt').textContent = '--:--:--';
    setProgress(0);
    setCardClass('');
  } else {
    state.nextAt = Date.now() + state.settings.intervalSec * 1000;
    state.lastSec = null;
    if (!state.settings.timerOn) showIdleWaiting();
    onTick();
  }
  updateClickArmed();
  updateButtons();
}

async function stop() {
  if (!state.running) return;
  state.running = false;
  state.paused = false;
  state.pendingEvent = null;
  worker.postMessage('stop');
  updateClickArmed();
  // 撮影の途中なら、その1枚が撮り終わるのを待ってから片付ける（停止時の保存に含めるため）
  await state.capturePromise;
  stopScreenShare();
  await removeOverlay();
  await releaseSiteAccess();
  setBadge('', '#636c76', 'Screenshot to Excel を開く');
  $('countdown').textContent = '--';
  $('countdownLabel').textContent = '停止しました';
  $('nextAt').textContent = '--:--:--';
  setProgress(0);
  setCardClass('');
  log(`撮影停止（${state.shots.length} 枚）`, 'info');
  updateButtons();
  if (state.shots.length > state.savedCount) await save({ interactive: true });
}

function showIdleWaiting() {
  $('countdown').textContent = '--';
  $('countdownLabel').textContent = '待機中（画面切替・クリックで撮影します）';
  $('nextAt').textContent = '操作時';
  setProgress(0);
  setCardClass('');
  setBadge('REC', '#636c76', '撮影待機中（画面切替・クリックで撮影）');
}

// ---------------------------------------------------------------------------
// タイマー（Worker から 200ms ごとに呼ばれる）
// ---------------------------------------------------------------------------
function onTick() {
  if (!state.running || state.paused) return;
  const now = Date.now();

  // 画面切替・クリックによる撮影予約
  const ev = state.pendingEvent;
  if (ev && now >= ev.due && !state.capturing) {
    state.pendingEvent = null;
    capture([...ev.triggers].join('→'));
    return;
  }

  if (!state.settings.timerOn) return;
  const { intervalSec, warnSec } = state.settings;
  const remainMs = state.nextAt - now;

  if (remainMs <= 0) {
    if (!state.capturing) {
      state.nextAt = Math.max(state.nextAt + intervalSec * 1000, now + 1000);
      state.lastSec = null;
      capture('定期');
    }
    return;
  }

  const sec = Math.ceil(remainMs / 1000);
  const pct = Math.min(100, Math.max(0, 100 - (remainMs / (intervalSec * 1000)) * 100));
  setProgress(pct);
  if (sec === state.lastSec) return;
  state.lastSec = sec;

  const warn = warnSec > 0 && sec <= warnSec;
  const at = formatDateTime(new Date(state.nextAt)).slice(11);
  $('countdown').textContent = String(sec);
  $('countdownLabel').textContent = warn ? `まもなく撮影します（${sec} 秒後）` : '次の定期撮影まで（秒）';
  $('nextAt').textContent = at;
  setCardClass(warn ? 'warn' : '');
  setBadge(String(sec), warn ? '#d1242f' : '#636c76', `次の撮影まで ${sec} 秒（${at}）`);
  if (warn && state.settings.beep && sec <= 3) beep(660, 0.07);
  if (warn && state.settings.overlay) showOverlay('countdown', sec);
}

// ---------------------------------------------------------------------------
// 画面切替・クリックで撮る
// ---------------------------------------------------------------------------
function armed(key) {
  return state.running && !state.paused && state.settings[key];
}

/** 撮影を予約する。待ち時間内に続けて起きた操作は1枚にまとめる */
function scheduleEvent(trigger) {
  const due = Date.now() + state.settings.eventDelayMs;
  const ev = state.pendingEvent;
  if (ev) {
    ev.triggers.add(trigger);
    ev.due = due;
  } else {
    state.pendingEvent = { triggers: new Set([trigger]), due };
  }
}

async function isInFocusedBrowserWindow(tab) {
  if (!tab?.active) return false;
  try {
    const win = await chrome.windows.getLastFocused({ windowTypes: ['normal'] });
    return tab.windowId === win.id;
  } catch {
    return false;
  }
}

chrome.tabs.onUpdated.addListener(async (tabId, info, tab) => {
  if (!armed('navOn')) return;
  const changed = info.status === 'complete' || (info.url && !info.status);
  if (changed && await isInFocusedBrowserWindow(tab)) scheduleEvent('画面切替');
});

chrome.tabs.onActivated.addListener(async ({ tabId }) => {
  if (!armed('navOn')) return;
  try {
    const tab = await chrome.tabs.get(tabId);
    if (await isInFocusedBrowserWindow(tab)) scheduleEvent('タブ切替');
  } catch { /* タブが閉じられた */ }
});

/**
 * 拡張機能内のメッセージ。
 * - ss2xl-click: click-hook.js（ページ内）からの「クリックがあった」合図
 * - ss2xl-status / ss2xl-toggle / ss2xl-shortcut: background.js から中継されるショートカット
 * 返事が要るものは同期的に sendResponse する（false を返してチャネルを閉じる）。
 */
chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  // 自分の拡張機能以外からは受け付けない（externally_connectable は未設定だが念のため）
  if (sender.id !== chrome.runtime.id) return false;
  switch (msg?.type) {
    case 'ss2xl-click':
      // クリックの合図はページ内（コンテンツスクリプト）からだけ
      if (sender.tab && armed('clickOn')) isInFocusedBrowserWindow(sender.tab).then((ok) => { if (ok) scheduleEvent('クリック'); });
      return false;
    case 'ss2xl-status':
      sendResponse({ running: state.running, starting: state.starting });
      return false;
    case 'ss2xl-toggle':
      // ページ（コンテンツスクリプト）からの開始・停止は受け付けない
      if (sender.tab) return false;
      sendResponse({ ok: true });
      if (msg.action === 'stop') stop();
      else handleToggleShortcut(msg.access);
      return false;
    case 'ss2xl-shortcut':
      if (sender.tab) return false;
      sendResponse({ ok: true });
      onShotShortcut();
      return false;
    default:
      return false;
  }
});

function onShotShortcut() {
  if (!state.running) log('ショートカットでの撮影は、「開始」を押した後に使えます。', 'info');
  else if (state.paused) log('一時停止中のため、ショートカットでは撮影しませんでした。', 'info');
  else capture('ショートカット');
}

/** @param {'granted'|'denied'|'error'} access background.js でのサイト権限の取得結果 */
async function handleToggleShortcut(access) {
  if (state.starting) return;
  if (state.running) return; // 停止は background.js から action: 'stop' で届く
  if (access === 'denied') {
    log('サイトへのアクセスが許可されなかったため、開始しませんでした。', 'err');
    return;
  }
  if (access !== 'granted') { await requireManualStart('サイトへのアクセス許可'); return; }
  await start({ viaShortcut: true });
}

/** 操作ウィンドウを前面に出す */
async function focusControlWindow() {
  try {
    const win = await chrome.windows.getCurrent();
    await chrome.windows.update(win.id, { focused: true, ...(win.state === 'minimized' ? { state: 'normal' } : {}) });
  } catch { /* 前面に出せなくても続行 */ }
}

/**
 * ショートカットだけでは開始できない場合（ブラウザの許可ダイアログにボタン操作が必要なとき）。
 * 操作ウィンドウを前面に出して「開始」ボタンにフォーカスを移し、Enter キー1回で開始できるようにする。
 */
async function requireManualStart(what) {
  await focusControlWindow();
  updateButtons();
  $('btnStart').focus();
  log(`${what}が必要なため、ショートカットだけでは開始できませんでした。「開始」ボタンを選択したので、Enter キーを押して開始してください。`, 'err');
}

/** 設定されているショートカットを画面に表示する（ユーザーが変更していることがあるので毎回取得） */
async function showShortcut() {
  try {
    const cmds = await chrome.commands.getAll();
    const show = (name, kbdId, buttonIds) => {
      const key = cmds.find((c) => c.name === name)?.shortcut || '';
      $(kbdId).textContent = key || '未設定';
      $(kbdId).classList.toggle('unset', !key);
      for (const id of buttonIds) {
        if (key) $(id).setAttribute('aria-keyshortcuts', key.replace(/\s+/g, ''));
        else $(id).removeAttribute('aria-keyshortcuts');
      }
    };
    show('take-screenshot', 'shortcutKey', ['btnShotNow']);
    show('toggle-recording', 'toggleKey', ['btnStart', 'btnStop']);
  } catch { /* 取得できない環境では表示を変えない */ }
}
window.addEventListener('focus', showShortcut);

$('btnShortcutSettings').addEventListener('click', () => {
  const isEdge = navigator.userAgentData?.brands?.some((b) => /Edge/i.test(b.brand));
  chrome.tabs.create({ url: isEdge ? 'edge://extensions/shortcuts' : 'chrome://extensions/shortcuts' });
});

function updateClickArmed() {
  chrome.storage.local.set({ clickArmed: armed('clickOn') });
}

/**
 * 撮影中だけクリック検知を入れる。
 * - これから開くページ: 撮影中だけ有効なコンテンツスクリプトとして登録（停止時に登録解除）
 * - いま開いているページ: その場で注入
 * スクリプトは clickArmed が true のときだけ動くので、「クリックしたら撮る」を途中でオンにしても効く。
 */
async function startClickHook() {
  await chrome.scripting.unregisterContentScripts({ ids: [CLICK_SCRIPT_ID] }).catch(() => {});
  try {
    await chrome.scripting.registerContentScripts([{
      id: CLICK_SCRIPT_ID,
      matches: ['<all_urls>'],
      js: ['click-hook.js'],
      allFrames: true,
      runAt: 'document_start',
      persistAcrossSessions: false,
    }]);
  } catch (e) {
    log(`クリック検知を開始できません: ${e?.message || e}`, 'err');
  }
  const tabs = await chrome.tabs.query({ url: ['http://*/*', 'https://*/*', 'file:///*'] });
  await Promise.all(tabs.map((t) => chrome.scripting.executeScript({
    target: { tabId: t.id, allFrames: true },
    files: ['click-hook.js'],
  }).catch(() => {})));
}

// ---------------------------------------------------------------------------
// サイトへのアクセス権限（撮影中だけ持つ）
// ---------------------------------------------------------------------------

/** クリック検知を止め、登録したスクリプトを外し、権限を返す */
async function releaseSiteAccess() {
  await chrome.storage.local.set({ clickArmed: false });
  await chrome.scripting.unregisterContentScripts({ ids: [CLICK_SCRIPT_ID] }).catch(() => {});
  await chrome.permissions.remove(ALL_SITES).catch(() => {});
}

// 撮影中に拡張機能の管理画面などで権限を外された場合は、撮影を止める
chrome.permissions.onRemoved.addListener((p) => {
  if (state.running && p.origins?.length) {
    log('サイトへのアクセス権限が外されたため、撮影を停止します。', 'err');
    stop();
  }
});

// ---------------------------------------------------------------------------
// 撮影
// ---------------------------------------------------------------------------
async function getTargetTab() {
  // 操作ウィンドウ自身ではなく、最後に使っていた通常のブラウザウィンドウを対象にする
  const win = await chrome.windows.getLastFocused({ populate: true, windowTypes: ['normal'] });
  const tab = win?.tabs?.find((t) => t.active);
  if (!win || !tab) throw new Error('撮影対象のブラウザウィンドウが見つかりません。');
  return { win, tab };
}

/**
 * Excel に記録する URL。「URL の『?』以降を記録しない」がオンなら、クエリと # 以降を除く。
 * （例: https://example.com/login?code=abc#x → https://example.com/login）
 * ユーザー名・パスワード付きの URL（https://user:pass@host/）は、設定にかかわらず認証情報を除く。
 */
function recordedUrl(url) {
  if (!url) return '';
  // URL を組み立て直すと日本語のドメインやパスが xn-- や %E3… に変わるので、文字列のまま切り取る
  let s = url.replace(/^([a-z][a-z0-9+.-]*:\/\/)[^/?#@]*@/i, '$1'); // 「ユーザー名:パスワード@」を除く
  if (state.settings.stripQuery) s = s.split(/[?#]/)[0];
  return s;
}

/** 1枚撮影する。撮影中は重ねて撮らない。停止処理が完了を待てるよう Promise を state に持つ */
function capture(trigger) {
  if (state.capturing || !state.running) return state.capturePromise;
  state.capturing = true;
  updateButtons();
  state.capturePromise = captureInner(trigger);
  return state.capturePromise;
}

async function captureInner(trigger) {
  const sid = state.sessionId;
  try {
    const screen = state.settings.captureMode === 'screen';
    let target = null;
    try { target = await getTargetTab(); } catch (e) { if (!screen) throw e; }
    if (!screen && target.win.state === 'minimized') throw new Error('ブラウザウィンドウが最小化されているため撮影できません。');

    if (state.settings.overlay) await showOverlay('hide'); // 予告表示が写り込まないよう隠す
    const img = screen ? await grabScreen() : await grabTab(target.win.id);

    const shot = {
      no: state.shots.length + 1,
      time: new Date(),
      url: recordedUrl(target?.tab.url),
      bytes: new Uint8Array(await img.blob.arrayBuffer()),
      ext: state.settings.format,
      width: img.width,
      height: img.height,
    };
    if (sid !== state.sessionId) return; // 撮影中に別のセッションへ切り替わった
    state.shots.push(shot);

    // どの撮影でも、定期撮影の次回予定を引き直す（直後の重複撮影を防ぐ）
    state.nextAt = Date.now() + state.settings.intervalSec * 1000;
    state.lastSec = null;

    // 撮影したことを知らせる
    if (state.settings.beep) beep(1320, 0.12);
    if (state.settings.overlay) showOverlay('flash');
    setBadge('●', '#1a7f37', '撮影しました');
    setCardClass('flash');
    setTimeout(() => {
      setCardClass('');
      if (state.running && !state.paused && !state.settings.timerOn) showIdleWaiting();
    }, 500);
    if (state.thumbUrl) URL.revokeObjectURL(state.thumbUrl);
    state.thumbUrl = URL.createObjectURL(img.blob);
    const when = formatDateTime(shot.time).slice(11);
    $('thumb').src = state.thumbUrl;
    $('thumb').alt = `${shot.no} 枚目のスクリーンショット（${when} 撮影${shot.url ? `、${shot.url}` : ''}）`;
    $('thumbCaption').textContent = `${shot.no} 枚目 ・ ${when} ・ ${trigger}`;
    $('thumbFigure').hidden = false;
    $('shotCount').textContent = String(state.shots.length);
    log(`${shot.no} 枚目を撮影（${trigger}）${shot.url ? ' ' + shot.url : ''}`);

    const { autosaveEvery, maxShots } = state.settings;
    if (state.running && state.shots.length >= maxShots) {
      log(`最大撮影枚数（${maxShots} 枚）に達したため停止します。`, 'info');
      // stop() はこの撮影の完了を待つので、ここでは待たずに、撮影を終えてから実行する
      setTimeout(stop, 0);
    } else if (state.fileHandle && autosaveEvery > 0 && state.shots.length % autosaveEvery === 0) {
      // 自動保存はファイルに上書きする場合だけ（未選択＝ダウンロード方式で毎回ダウンロードされるのを防ぐ）
      save({ interactive: false });
    }
  } catch (e) {
    const msg = String(e?.message || e);
    const hint = /cannot be scripted|chrome:\/\/|edge:\/\/|extensions gallery|Cannot access|permission/i.test(msg)
      ? '（ブラウザの設定画面・拡張機能ストア等は「表示中のタブ」モードでは撮影できません。「画面全体」なら撮影できます）' : '';
    log(`撮影をスキップ: ${msg}${hint}`, 'err');
  } finally {
    state.capturing = false;
    updateButtons();
  }
}

// ---------------------------------------------------------------------------
// ページ上の予告表示（content script を都度注入）
// ---------------------------------------------------------------------------
function withTimeout(promise, ms) {
  return Promise.race([promise, new Promise((resolve) => setTimeout(resolve, ms))]);
}

async function showOverlay(mode, sec = 0) {
  try {
    const { tab } = await getTargetTab();
    if (state.overlayTabId != null && state.overlayTabId !== tab.id) removeOverlay();
    state.overlayTabId = tab.id;
    await withTimeout(chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: renderOverlay,
      args: [mode, sec],
    }), mode === 'hide' ? 300 : 1000);
  } catch {
    // chrome:// 等、注入できないページでは何もしない
  }
}

async function removeOverlay() {
  const tabId = state.overlayTabId;
  state.overlayTabId = null;
  if (tabId == null) return;
  await withTimeout(
    chrome.scripting.executeScript({ target: { tabId }, func: renderOverlay, args: ['remove', 0] }).catch(() => {}),
    1000,
  );
}

// ※ この関数は対象ページ内で実行される（外側の変数は参照できない）
function renderOverlay(mode, sec) {
  const ID = '__ss2xl_overlay__';
  let el = document.getElementById(ID);
  if (mode === 'remove') { el?.remove(); document.getElementById(ID + 'flash')?.remove(); return true; }
  if (mode === 'hide') {
    if (!el) return true;
    el.style.display = 'none';
    // 非表示が画面に反映されるまで待つ（2フレーム）
    return new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))));
  }
  if (!el) {
    el = document.createElement('div');
    el.id = ID;
    // 毎秒変わる表示なので、ページを読み上げ中の人の邪魔をしないよう読み上げ対象外にする
    // （音で知りたい場合は「音で知らせる」をオン）
    el.setAttribute('aria-hidden', 'true');
    // 背景は不透明にして、どんなページの上でも白文字のコントラスト 4.5:1 以上を確保する
    el.style.cssText = [
      'position:fixed', 'top:12px', 'right:12px', 'z-index:2147483647', 'padding:10px 16px',
      'border-radius:999px', 'color:#fff', 'font:600 15px/1.4 "Yu Gothic UI","Meiryo UI","Segoe UI",sans-serif',
      'box-shadow:0 2px 8px rgba(0,0,0,.4)', 'outline:2px solid #fff', 'pointer-events:none', 'display:none',
    ].join(';');
    (document.body || document.documentElement).appendChild(el);
  }
  if (mode === 'countdown') {
    el.style.background = '#b3261e';
    el.textContent = `${sec} 秒後にスクリーンショットを撮影します`;
    el.style.display = 'block';
    return true;
  }
  if (mode === 'flash') {
    el.style.background = '#146c2e';
    el.textContent = '✔ スクリーンショットを撮影しました';
    el.style.display = 'block';
    // 画面の縁を光らせる演出は、「視差効果を減らす」設定の人には出さない
    if (!matchMedia('(prefers-reduced-motion: reduce)').matches) {
      const f = document.createElement('div');
      f.id = ID + 'flash';
      f.setAttribute('aria-hidden', 'true');
      f.style.cssText = 'position:fixed;inset:0;z-index:2147483646;pointer-events:none;border:6px solid #146c2e;box-sizing:border-box;';
      (document.body || document.documentElement).appendChild(f);
      setTimeout(() => f.remove(), 350);
    }
    setTimeout(() => { if (el.textContent.startsWith('✔')) el.style.display = 'none'; }, 1200);
    return true;
  }
  return false;
}

// ---------------------------------------------------------------------------
// 保存
// ---------------------------------------------------------------------------
/** ファイルの更新日時とサイズ（他所で書き換えられたかの判定に使う） */
function stampOf(file) {
  return { lastModified: file.lastModified, size: file.size };
}

/** 開始時点の元ブックに、撮影一覧シートを追加したブックを作る */
function buildSessionWorkbook({ baseEntries, sessionSheet, shots }) {
  return buildWorkbook(baseEntries, sessionSheet, shots, { imageWidthPx: state.settings.imageWidth });
}

/** 今のセッションの保存に必要な値を、その時点で固定する（保存中に変わっても混ざらないように） */
function sessionSnapshot() {
  return {
    sid: state.sessionId,
    handle: state.fileHandle,
    baseEntries: state.baseEntries,
    sessionSheet: state.sessionSheet,
    shots: state.shots.slice(),
  };
}

/**
 * 撮影開始後に、保存先のファイルが別の場所（Excel など）で書き換えられていないか。
 * 書き換えられていたら、上書きするとその変更が消える。
 */
async function changedElsewhere(handle) {
  if (!state.fileStamp) return false;
  const f = await handle.getFile().catch(() => null);
  if (!f) return false;
  return f.lastModified !== state.fileStamp.lastModified || f.size !== state.fileStamp.size;
}

/**
 * 保存する。保存中に呼ばれた場合は、終わってからもう一度保存する（許可を求めるかどうかは引き継ぐ）。
 * @returns {Promise<void>} 予約した保存まで含めて完了したら解決する
 */
function save({ interactive }) {
  if (state.saving) {
    state.pendingSave = { interactive: !!(state.pendingSave?.interactive || interactive) };
    return state.savePromise;
  }
  state.savePromise = runSave({ interactive });
  return state.savePromise;
}

async function runSave({ interactive }) {
  if (!state.shots.length) { log('保存する撮影がありません。', 'info'); return; }
  state.saving = true;
  updateButtons();
  const snap = sessionSnapshot();
  const count = snap.shots.length;
  try {
    const { blob, sheetName } = await buildSessionWorkbook(snap);
    if (!snap.handle) {
      downloadBlob(blob, `evidence_${snap.sessionSheet.slice(3)}.xlsx`);
      log(`${count} 枚を .xlsx としてダウンロードしました。`, 'info');
    } else {
      if (!(await ensurePermission(interactive, snap.handle))) {
        throw new Error('ファイルへの書き込み許可がありません。「Excelへ保存」を押して許可してください。');
      }
      if (await changedElsewhere(snap.handle)) {
        const msg = `${snap.handle.name} は撮影開始後に別の場所で変更されています。上書きすると、その変更は消えます。`;
        if (!interactive || !confirm(`${msg}\n上書きしますか？（「キャンセル」なら保存しません。「ダウンロード」で別ファイルとして保存できます）`)) {
          throw new Error(`${msg}上書きせずに保存を中止しました（撮影データは保持しています）。「ダウンロード」で別ファイルとして保存するか、「Excelへ保存」で上書きしてください。`);
        }
      }
      const w = await snap.handle.createWritable();
      try {
        await w.write(blob);
        await w.close();
      } catch (e) {
        await w.abort().catch(() => {});
        throw e;
      }
      const written = stampOf(await snap.handle.getFile());
      log(`${snap.handle.name} のシート「${sheetName}」に ${count} 枚を保存しました。`, 'info');
      if (snap.sid === state.sessionId) {
        state.fileStamp = written;
        if (state.fileMode === 'new') {
          // 次回の開始からは、このファイルにシートを追加していく
          // （このセッション中は新規扱い＝baseEntries が null のまま上書きを続ける）
          state.fileMode = 'existing';
          await idbSet('file', { handle: snap.handle, mode: 'existing' });
          showFile();
        }
      }
    }
    // 保存中に別のセッションに切り替わっていたら、新しいセッションの記録は変えない
    if (snap.sid === state.sessionId) state.savedCount = count;
  } catch (e) {
    const locked = ['NoModificationAllowedError', 'InvalidStateError', 'InvalidModificationError'].includes(e?.name);
    log(locked
      ? 'Excel でファイルを開いていると保存できません。Excel を閉じてから「Excelへ保存」を押してください（撮影データは保持しています）。'
      : `保存に失敗しました: ${e?.message || e}`, 'err');
  } finally {
    state.saving = false;
    const next = state.pendingSave;
    state.pendingSave = null;
    updateButtons();
    if (next && state.shots.length > state.savedCount) await runSave(next);
  }
}

async function downloadCopy() {
  if (!state.shots.length) return;
  try {
    const snap = sessionSnapshot();
    const { blob } = await buildSessionWorkbook(snap);
    // 元のファイルの拡張子（.xlsx / .xlsm）を引き継ぐ。中身と合わないと Excel で開けない
    const name = snap.handle?.name || 'evidence.xlsx';
    const ext = name.match(/\.xls[xm]$/i)?.[0] ?? '.xlsx';
    const base = name.replace(/\.xls[xm]$/i, '');
    downloadBlob(blob, `${base}_${snap.sessionSheet.slice(3)}${ext}`);
  } catch (e) {
    log(`ダウンロードに失敗しました: ${e?.message || e}`, 'err');
  }
}
function downloadBlob(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 30_000);
}

// ---------------------------------------------------------------------------
// 表示ユーティリティ
// ---------------------------------------------------------------------------
let badgeCache = '';
function setBadge(text, color, title) {
  const key = `${text}|${color}`;
  if (key !== badgeCache) {
    badgeCache = key;
    chrome.action.setBadgeText({ text });
    chrome.action.setBadgeBackgroundColor({ color });
    chrome.action.setBadgeTextColor?.({ color: '#ffffff' });
  }
  chrome.action.setTitle({ title });
}

function setCardClass(cls) {
  const card = document.querySelector('.status-card');
  card.classList.remove('warn', 'flash');
  if (cls) card.classList.add(cls);
}

let progressCache = -1;
function setProgress(pct) {
  const v = Math.round(pct);
  if (v === progressCache) return; // 200ms ごとに呼ばれるので、変化したときだけ DOM を触る
  progressCache = v;
  $('progressBar').style.width = `${v}%`;
  $('progress').setAttribute('aria-valuenow', String(v));
}

function updateButtons() {
  const { running, paused, saving, shots } = state;
  const focused = document.activeElement;
  // 開始処理中・保存中は、開始し直したり保存先を変えたりできないようにする（記録の食い違いを防ぐ）
  const locked = running || state.starting;
  $('btnStart').disabled = locked || saving;
  $('btnPause').disabled = !running;
  $('btnPauseLabel').textContent = paused ? '再開' : '一時停止';
  $('btnPauseIcon').setAttribute('href', paused ? '#i-play' : '#i-pause');
  $('btnStop').disabled = !running;
  $('btnShotNow').disabled = !running || state.capturing;
  $('btnSave').disabled = saving || !shots.length;
  $('btnDownload').disabled = saving || !shots.length;
  const fsa = 'showOpenFilePicker' in window;
  $('btnPickExisting').disabled = locked || saving || !fsa;
  $('btnPickNew').disabled = locked || saving || !fsa;
  $('captureMode').disabled = locked;
  const badge = $('stateBadge');
  badge.className = `state-chip ${running ? (paused ? 'paused' : 'running') : 'idle'}`;
  badge.textContent = running ? (paused ? '一時停止中' : '撮影中') : (saving ? '保存中…' : '停止中');

  // 押したボタンが無効になったときに、キーボードのフォーカスが行方不明にならないようにする
  if (focused instanceof HTMLButtonElement && focused.disabled) {
    const next = ['btnStop', 'btnPause', 'btnStart', 'btnSave'].map($).find((b) => !b.disabled);
    next?.focus();
  }
}

/**
 * 履歴に1行追加する。
 * level = 'err' はエラー（スクリーンリーダーで即時に読み上げ）、'info' はお知らせ（区切りで読み上げ）、
 * '' は撮影の記録（頻繁なので読み上げない）。
 */
function log(message, level = '') {
  const li = document.createElement('li');
  const text = level === 'err' ? `エラー: ${message}` : message;
  li.textContent = `${formatDateTime(new Date()).slice(11)} ${text}`;
  if (level) li.className = level;
  const list = $('log');
  list.prepend(li);
  while (list.children.length > 50) list.lastChild.remove();
  if (level === 'err') announce(text, true);
  else if (level === 'info') announce(text);
}

/** スクリーンリーダーへの通知（同じ文言でも読み上げられるよう、一度空にしてから入れる） */
function announce(message, urgent = false) {
  const region = $(urgent ? 'srAlert' : 'srStatus');
  region.textContent = '';
  setTimeout(() => { region.textContent = message; }, 50);
}

function beep(freq, seconds) {
  const ctx = state.audio;
  if (!ctx) return;
  const osc = ctx.createOscillator();
  const gain = ctx.createGain();
  osc.frequency.value = freq;
  gain.gain.value = 0.08;
  osc.connect(gain).connect(ctx.destination);
  osc.start();
  osc.stop(ctx.currentTime + seconds);
}

function stamp() {
  const d = new Date();
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
}

window.addEventListener('beforeunload', (e) => {
  if (state.running || state.shots.length > state.savedCount) e.preventDefault();
});
// 閉じられたときの権限返却は background.js でも行う（ここは念のため）
window.addEventListener('pagehide', () => { releaseSiteAccess(); });

// ---------------------------------------------------------------------------
// 初期化
// ---------------------------------------------------------------------------
(async () => {
  // ショートカットで開かれた場合は、background.js が取得した権限と開始の依頼が残っている
  const { pendingShortcutStart } = await chrome.storage.session.get('pendingShortcutStart');
  await chrome.storage.session.remove('pendingShortcutStart');
  const startRequested = pendingShortcutStart && Date.now() - pendingShortcutStart.at < 15_000;

  // 前回異常終了していても、権限を持たない状態から始める（ショートカット開始の直後を除く）
  if (!startRequested) await releaseSiteAccess();
  await loadSettings();
  await showShortcut();
  try {
    const saved = await idbGet('file');
    if (saved?.handle) {
      state.fileHandle = saved.handle;
      state.fileMode = saved.mode || 'existing';
      showFile('　※前回のファイル（開始時に許可を確認）');
    } else {
      showFile();
    }
  } catch {
    showFile();
  }
  if (!('showOpenFilePicker' in window)) {
    log('このブラウザはファイルへの直接書き込みに未対応です。保存はダウンロードになります。', 'err');
  }
  updateButtons();
  if (startRequested) await handleToggleShortcut(pendingShortcutStart.access);
})();
