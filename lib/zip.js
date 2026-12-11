// 依存ライブラリなしの最小 ZIP 読み書き（.xlsx は ZIP パッケージ）。
// 圧縮・展開はブラウザ標準の CompressionStream / DecompressionStream('deflate-raw') を使用。
// 制約: ZIP64（4GB超 / 65535エントリ超）と暗号化 ZIP は未対応。

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32(u8) {
  let c = 0xffffffff;
  for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

// 保存のたびに同じ画像・同じ元ブックの部品を書き出すので、CRC と圧縮結果をデータごとに覚えておく。
// （キーは Uint8Array そのもの。撮影データが破棄されれば自動で消える）
const crcCache = new WeakMap();
const deflateCache = new WeakMap();

function cachedCrc32(u8) {
  let v = crcCache.get(u8);
  if (v === undefined) { v = crc32(u8); crcCache.set(u8, v); }
  return v;
}

async function pipe(u8, transform) {
  const stream = new Blob([u8]).stream().pipeThrough(transform);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
const inflateRaw = (u8) => pipe(u8, new DecompressionStream('deflate-raw'));

function cachedDeflateRaw(u8) {
  let p = deflateCache.get(u8);
  if (!p) {
    p = pipe(u8, new CompressionStream('deflate-raw')).catch((e) => { deflateCache.delete(u8); throw e; });
    deflateCache.set(u8, p);
  }
  return p;
}

/** 画像など圧縮しても縮まない形式と、小さすぎるデータは無圧縮で格納する */
const STORE_RE = /\.(png|jpe?g|gif|bmp|emf|wmf)$/i;
const shouldStore = (name, data) => STORE_RE.test(name) || data.length < 128;

/**
 * ZIP を読み込み、Map<パス, Uint8Array> を返す（挿入順は ZIP 内の順序）。
 * @param {ArrayBuffer|Uint8Array} buffer
 */
export async function readZip(buffer) {
  const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);

  let eocd = -1;
  const minPos = Math.max(0, u8.length - 22 - 0xffff);
  for (let i = u8.length - 22; i >= minPos; i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) {
    throw new Error('ZIP 形式ではありません。.xlsx / .xlsm を指定してください（パスワード保護されたブックや .xls は未対応）。');
  }
  const count = dv.getUint16(eocd + 10, true);
  const cdOffset = dv.getUint32(eocd + 16, true);
  if (count === 0xffff || cdOffset === 0xffffffff) throw new Error('ZIP64 形式のファイルは未対応です。');

  const dec = new TextDecoder();
  const entries = new Map();
  let p = cdOffset;
  for (let i = 0; i < count; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('ZIP の中央ディレクトリが不正です。');
    const flags = dv.getUint16(p + 8, true);
    const method = dv.getUint16(p + 10, true);
    const compSize = dv.getUint32(p + 20, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOff = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
    p += 46 + nameLen + extraLen + commentLen;

    if (flags & 0x1) throw new Error('暗号化された ZIP エントリは未対応です。');
    if (name.endsWith('/')) continue;

    if (dv.getUint32(localOff, true) !== 0x04034b50) throw new Error(`ZIP のローカルヘッダが不正です: ${name}`);
    const lNameLen = dv.getUint16(localOff + 26, true);
    const lExtraLen = dv.getUint16(localOff + 28, true);
    const start = localOff + 30 + lNameLen + lExtraLen;
    const raw = u8.subarray(start, start + compSize);

    let data;
    if (method === 0) data = raw.slice();
    else if (method === 8) data = await inflateRaw(raw);
    else throw new Error(`未対応の圧縮方式です (method=${method}): ${name}`);
    entries.set(name, data);
  }
  return entries;
}

function dosDateTime(d) {
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
    date: ((Math.max(1980, d.getFullYear()) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  };
}

/**
 * Map<パス, Uint8Array> から ZIP(Blob) を作成する。画像は無圧縮、XML は deflate。
 * @param {Map<string, Uint8Array>} entries
 * @param {string} mimeType
 */
export async function writeZip(entries, mimeType = 'application/zip') {
  if (entries.size >= 0xffff) throw new Error('エントリ数が多すぎます（ZIP64 未対応）。');
  const enc = new TextEncoder();
  const { time, date } = dosDateTime(new Date());
  const parts = [];
  const central = [];
  let offset = 0;

  // 圧縮は並列に行う（結果は順番どおりに並べる）
  const list = [...entries];
  const compressed = await Promise.all(list.map(([name, data]) => (shouldStore(name, data) ? null : cachedDeflateRaw(data))));

  for (let i = 0; i < list.length; i++) {
    const [name, data] = list[i];
    const nameBytes = enc.encode(name);
    const crc = cachedCrc32(data);
    const method = compressed[i] ? 8 : 0;
    const comp = compressed[i] || data;

    const local = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8 ファイル名
    lv.setUint16(8, method, true);
    lv.setUint16(10, time, true);
    lv.setUint16(12, date, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, comp.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    local.set(nameBytes, 30);

    const cd = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, method, true);
    cv.setUint16(12, time, true);
    cv.setUint16(14, date, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, comp.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    cd.set(nameBytes, 46);

    parts.push(local, comp);
    central.push(cd);
    offset += local.length + comp.length;
    if (offset > 0xffffffff) throw new Error('ファイルサイズが 4GB を超えます（ZIP64 未対応）。');
  }

  const cdSize = central.reduce((s, c) => s + c.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, entries.size, true);
  ev.setUint16(10, entries.size, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);

  return new Blob([...parts, ...central, end], { type: mimeType });
}
