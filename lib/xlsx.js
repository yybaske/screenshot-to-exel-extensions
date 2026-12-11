// .xlsx に「スクリーンショット一覧シート」を追加する。
// 既存ブックの既存シート・書式・数式には手を触れず、新しいシートと画像だけを追加する方式。
// （sharedStrings / styles を変更しないよう、文字列はインライン文字列で書き込む）

import { readZip, writeZip } from './zip.js';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const NS = {
  main: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  strictMain: 'http://purl.oclc.org/ooxml/spreadsheetml/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  pkgRel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
};
const REL = {
  officeDocument: `${NS.r}/officeDocument`,
  worksheet: `${NS.r}/worksheet`,
  drawing: `${NS.r}/drawing`,
  image: `${NS.r}/image`,
  styles: `${NS.r}/styles`,
};
const CT = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
};
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const EMU_PER_PX = 9525;
const MAX_IMAGE_HEIGHT_PX = 530; // Excel の行の高さ上限 409pt に収まるように
const MAX_CELL_CHARS = 32000;     // Excel のセルの上限は 32,767 文字（超えると「修復」が必要になる）
const MAX_ALT_CHARS = 1000;       // 画像の代替テキストは短めに
const enc = new TextEncoder();
const dec = new TextDecoder();

function esc(s) {
  return String(s ?? '')
    // XML 1.0 で使えない制御文字を除去
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function parseXml(entries, path) {
  const bytes = entries.get(path);
  if (!bytes) throw new Error(`ブック内に ${path} が見つかりません。`);
  const doc = new DOMParser().parseFromString(dec.decode(bytes), 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error(`${path} の XML を解析できません。`);
  return doc;
}

function putXml(entries, path, docOrString) {
  let s = typeof docOrString === 'string' ? docOrString : new XMLSerializer().serializeToString(docOrString);
  if (!s.startsWith('<?xml')) s = XML_DECL + s;
  entries.set(path, enc.encode(s));
}

function dirOf(path) { const i = path.lastIndexOf('/'); return i < 0 ? '' : path.slice(0, i + 1); }
function relsPathOf(path) { return `${dirOf(path)}_rels/${path.slice(dirOf(path).length)}.rels`; }
function resolvePath(baseDir, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = [];
  for (const seg of (baseDir + target).split('/')) {
    if (seg === '..') out.pop(); else if (seg !== '.' && seg !== '') out.push(seg);
  }
  return out.join('/');
}
function maxIndex(entries, regex) {
  let max = 0;
  for (const k of entries.keys()) { const m = k.match(regex); if (m) max = Math.max(max, Number(m[1])); }
  return max;
}
/** 長すぎる文字列を上限で切り、切ったことが分かるよう末尾に … を付ける */
function clip(s, max) {
  const str = String(s ?? '');
  return str.length > max ? `${str.slice(0, max - 1)}…` : str;
}
const escapeRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
function colName(i) { // 0 -> A
  let s = ''; i += 1;
  while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
  return s;
}

/** 新規ブック（シート0枚）の最小構成 */
function blankWorkbookEntries() {
  const e = new Map();
  putXml(e, '[Content_Types].xml',
    `<Types xmlns="${NS.ct}"><Default Extension="rels" ContentType="${CT.rels}"/><Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="${CT.workbook}"/><Override PartName="/xl/styles.xml" ContentType="${CT.styles}"/></Types>`);
  putXml(e, '_rels/.rels',
    `<Relationships xmlns="${NS.pkgRel}"><Relationship Id="rId1" Type="${REL.officeDocument}" Target="xl/workbook.xml"/></Relationships>`);
  putXml(e, 'xl/workbook.xml',
    `<workbook xmlns="${NS.main}" xmlns:r="${NS.r}"><bookViews><workbookView/></bookViews><sheets></sheets></workbook>`);
  putXml(e, 'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${NS.pkgRel}"><Relationship Id="rId1" Type="${REL.styles}" Target="styles.xml"/></Relationships>`);
  putXml(e, 'xl/styles.xml',
    `<styleSheet xmlns="${NS.main}"><fonts count="1"><font><sz val="11"/><name val="游ゴシック"/><family val="3"/><charset val="128"/></font></fonts>` +
    `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
    `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
    `<cellStyles count="1"><cellStyle name="標準" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return e;
}

/** 既存シート名と重複しない、Excel で有効なシート名を返す */
function uniqueSheetName(wanted, existing) {
  const lower = new Set(existing.map((n) => n.toLowerCase()));
  let base = String(wanted).replace(/[\\/?*[\]:]/g, '_').replace(/^'+|'+$/g, '').slice(0, 31) || 'Screenshots';
  let name = base;
  for (let i = 2; lower.has(name.toLowerCase()); i++) {
    const suffix = `(${i})`;
    name = base.slice(0, 31 - suffix.length) + suffix;
  }
  return name;
}

function fitImage(w, h, targetWidth) {
  let dw = targetWidth;
  let dh = Math.round((h * targetWidth) / w);
  if (dh > MAX_IMAGE_HEIGHT_PX) { dh = MAX_IMAGE_HEIGHT_PX; dw = Math.round((w * MAX_IMAGE_HEIGHT_PX) / h); }
  return { dw, dh };
}

/**
 * スクリーンショット一覧シートを追加した .xlsx を Blob で返す。
 * @param {Map<string,Uint8Array>|null} baseEntries 既存ブックの中身（readWorkbook の結果。null なら新規ブック）。
 *   この Map 自体は変更しないので、同じセッションの保存で何度でも使い回せる（毎回 ZIP を展開し直さずに済む）。
 * @param {string} sheetName 追加するシート名（重複時は自動で連番）
 * @param {Array<{no:number,time:Date,url:string,bytes:Uint8Array,ext:'jpeg'|'png',width:number,height:number}>} shots
 * @param {{imageWidthPx?:number}} opts
 * @returns {Promise<{blob:Blob, sheetName:string}>}
 */
export async function buildWorkbook(baseEntries, sheetName, shots, opts = {}) {
  const imageWidthPx = Math.max(120, Math.min(1600, Number(opts.imageWidthPx) || 480));
  const entries = baseEntries ? new Map(baseEntries) : blankWorkbookEntries();

  // --- ブック本体の場所を特定 ---
  const rootRels = parseXml(entries, '_rels/.rels');
  const officeRel = [...rootRels.getElementsByTagNameNS(NS.pkgRel, 'Relationship')]
    .find((r) => r.getAttribute('Type') === REL.officeDocument);
  if (!officeRel) throw new Error('Excel ブックではありません（officeDocument が見つかりません）。');
  const wbPath = resolvePath('', officeRel.getAttribute('Target'));
  const wbDir = dirOf(wbPath);
  const wbRelsPath = relsPathOf(wbPath);

  const wbDoc = parseXml(entries, wbPath);
  const wbNs = wbDoc.documentElement.namespaceURI;
  if (wbNs === NS.strictMain) throw new Error('Strict Open XML 形式のブックは未対応です。通常の「Excel ブック (*.xlsx)」で保存し直してください。');
  const sheetsEl = wbDoc.getElementsByTagNameNS(NS.main, 'sheets')[0];
  if (!sheetsEl) throw new Error('workbook.xml に <sheets> がありません。');
  const sheetEls = [...sheetsEl.getElementsByTagNameNS(NS.main, 'sheet')];
  const finalName = uniqueSheetName(sheetName, sheetEls.map((s) => s.getAttribute('name') || ''));
  const sheetId = sheetEls.reduce((m, s) => Math.max(m, Number(s.getAttribute('sheetId')) || 0), 0) + 1;

  // --- 新しいパーツ名 ---
  const dirRe = escapeRe(wbDir);
  const wsIdx = maxIndex(entries, new RegExp(`^${dirRe}worksheets/sheet(\\d+)\\.xml$`)) + 1;
  const drIdx = maxIndex(entries, new RegExp(`^${dirRe}drawings/drawing(\\d+)\\.xml$`)) + 1;
  let mediaIdx = maxIndex(entries, new RegExp(`^${dirRe}media/image(\\d+)\\.\\w+$`));
  const wsPath = `${wbDir}worksheets/sheet${wsIdx}.xml`;
  const drPath = `${wbDir}drawings/drawing${drIdx}.xml`;

  // --- workbook.xml.rels にシートを登録 ---
  const wbRels = entries.has(wbRelsPath)
    ? parseXml(entries, wbRelsPath)
    : new DOMParser().parseFromString(`<Relationships xmlns="${NS.pkgRel}"/>`, 'application/xml');
  const existingIds = new Set([...wbRels.getElementsByTagNameNS(NS.pkgRel, 'Relationship')].map((r) => r.getAttribute('Id')));
  let relId = `rIdSS${wsIdx}`;
  for (let i = 1; existingIds.has(relId); i++) relId = `rIdSS${wsIdx}_${i}`;
  const relEl = wbRels.createElementNS(NS.pkgRel, 'Relationship');
  relEl.setAttribute('Id', relId);
  relEl.setAttribute('Type', REL.worksheet);
  relEl.setAttribute('Target', `worksheets/sheet${wsIdx}.xml`);
  wbRels.documentElement.appendChild(relEl);
  putXml(entries, wbRelsPath, wbRels);

  // --- workbook.xml にシートを追加 ---
  const rPrefix = wbDoc.documentElement.lookupPrefix(NS.r) || 'r';
  const sheetEl = wbDoc.createElementNS(sheetsEl.namespaceURI, sheetsEl.prefix ? `${sheetsEl.prefix}:sheet` : 'sheet');
  sheetEl.setAttribute('name', finalName);
  sheetEl.setAttribute('sheetId', String(sheetId));
  sheetEl.setAttributeNS(NS.r, `${rPrefix}:id`, relId);
  sheetsEl.appendChild(sheetEl);
  putXml(entries, wbPath, wbDoc);

  // --- 画像・シート・図形の XML を組み立て ---
  const rows = [];
  const anchors = [];
  const drawingRels = [];
  const usedExts = new Set();
  // 列定義（最後の列に画像を貼る）
  const columns = [
    { title: 'No', width: 6, value: (s) => Number(s.no), number: true },
    { title: '撮影日時', width: 21, value: (s) => formatDateTime(s.time) },
    { title: 'URL', width: 50, value: (s) => clip(s.url, MAX_CELL_CHARS) },
  ];
  const imgCol = columns.length;
  const imgColLetter = colName(imgCol);
  const header = [...columns.map((c) => c.title), 'スクリーンショット'];
  rows.push(`<row r="1">${header.map((h, i) => `<c r="${colName(i)}1" t="inlineStr"><is><t>${esc(h)}</t></is></c>`).join('')}</row>`);

  shots.forEach((s, i) => {
    const r = i + 2;
    const { dw, dh } = fitImage(s.width, s.height, imageWidthPx);
    const ht = Math.min(409, Math.ceil(dh * 0.75) + 8);
    const cells = columns.map((c, ci) => {
      const ref = `${colName(ci)}${r}`;
      const v = c.value(s);
      return c.number
        ? `<c r="${ref}"><v>${Number(v) || 0}</v></c>`
        : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    });
    rows.push(`<row r="${r}" ht="${ht}" customHeight="1">${cells.join('')}</row>`);

    mediaIdx += 1;
    const ext = s.ext === 'png' ? 'png' : 'jpeg';
    usedExts.add(ext);
    const mediaName = `image${mediaIdx}.${ext}`;
    entries.set(`${wbDir}media/${mediaName}`, s.bytes);
    const imgRel = `rId${i + 1}`;
    drawingRels.push(`<Relationship Id="${imgRel}" Type="${REL.image}" Target="../media/${mediaName}"/>`);

    const cx = dw * EMU_PER_PX;
    const cy = dh * EMU_PER_PX;
    anchors.push(
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${imgCol}</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>${r - 1}</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from>` +
      `<xdr:ext cx="${cx}" cy="${cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${i + 2}" name="Screenshot ${esc(s.no)}" descr="${esc(clip(`${formatDateTime(s.time)} ${s.url}`, MAX_ALT_CHARS))}"/>` +
      `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
      `<xdr:blipFill><a:blip r:embed="${imgRel}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
      `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
      `</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
  });

  const imgColWidth = Math.ceil(imageWidthPx / 7) + 3;
  const lastRow = shots.length + 1;
  putXml(entries, wsPath,
    `<worksheet xmlns="${NS.main}" xmlns:r="${NS.r}">` +
    `<dimension ref="A1:${imgColLetter}${lastRow}"/>` +
    `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="18"/>` +
    `<cols>${columns.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width}" customWidth="1"/>`).join('')}` +
    `<col min="${imgCol + 1}" max="${imgCol + 1}" width="${imgColWidth}" customWidth="1"/></cols>` +
    `<sheetData>${rows.join('')}</sheetData>` +
    (shots.length ? `<drawing r:id="rId1"/>` : '') +
    `</worksheet>`);

  const ctDoc = parseXml(entries, '[Content_Types].xml');
  const ctRoot = ctDoc.documentElement;
  const addOverride = (partName, type) => {
    const el = ctDoc.createElementNS(NS.ct, 'Override');
    el.setAttribute('PartName', partName);
    el.setAttribute('ContentType', type);
    ctRoot.appendChild(el);
  };
  const defaults = [...ctRoot.getElementsByTagNameNS(NS.ct, 'Default')].map((d) => (d.getAttribute('Extension') || '').toLowerCase());
  const addDefault = (ext, type) => {
    if (defaults.includes(ext)) return;
    const el = ctDoc.createElementNS(NS.ct, 'Default');
    el.setAttribute('Extension', ext);
    el.setAttribute('ContentType', type);
    ctRoot.insertBefore(el, ctRoot.firstChild);
    defaults.push(ext);
  };
  addDefault('rels', CT.rels);
  for (const ext of usedExts) addDefault(ext, ext === 'png' ? 'image/png' : 'image/jpeg');
  addOverride(`/${wsPath}`, CT.worksheet);

  if (shots.length) {
    putXml(entries, relsPathOf(wsPath),
      `<Relationships xmlns="${NS.pkgRel}"><Relationship Id="rId1" Type="${REL.drawing}" Target="../drawings/drawing${drIdx}.xml"/></Relationships>`);
    putXml(entries, drPath,
      `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
      `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS.r}">${anchors.join('')}</xdr:wsDr>`);
    putXml(entries, relsPathOf(drPath), `<Relationships xmlns="${NS.pkgRel}">${drawingRels.join('')}</Relationships>`);
    addOverride(`/${drPath}`, CT.drawing);
  }
  putXml(entries, '[Content_Types].xml', ctDoc);

  // [Content_Types].xml を ZIP の先頭に置く（互換性のため）
  const ordered = new Map([['[Content_Types].xml', entries.get('[Content_Types].xml')]]);
  for (const [k, v] of entries) if (k !== '[Content_Types].xml') ordered.set(k, v);

  return { blob: await writeZip(ordered, XLSX_MIME), sheetName: finalName };
}

export function formatDateTime(d) {
  const p = (n, w = 2) => String(n).padStart(w, '0');
  return `${d.getFullYear()}/${p(d.getMonth() + 1)}/${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

/**
 * 既存ブックを読み込み、中身（Map<パス, Uint8Array>）を返す。Excel ブックでなければ例外。
 * @param {ArrayBuffer} bytes
 */
export async function readWorkbook(bytes) {
  const entries = await readZip(bytes);
  if (!entries.has('[Content_Types].xml') || !entries.has('_rels/.rels')) throw new Error('Excel ブック (.xlsx) ではありません。');
  return entries;
}
