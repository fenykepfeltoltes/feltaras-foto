'use strict';
/* Feltárás fotó – PWA. Minden adat (lista, fotók) a telefonon, IndexedDB-ben tárolódik. */

// ================= IndexedDB =================
let dbp;
function db() {
  if (!dbp) dbp = new Promise((res, rej) => {
    const r = indexedDB.open('feltaras-foto', 1);
    r.onupgradeneeded = () => {
      const d = r.result;
      d.createObjectStore('kv');
      d.createObjectStore('photos', { keyPath: 'id', autoIncrement: true }).createIndex('point', 'point');
    };
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  return dbp;
}
async function tx(store, mode, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode);
    let out; const r = fn(t.objectStore(store));
    if (r) r.onsuccess = () => { out = r.result; };
    t.oncomplete = () => res(out);
    t.onerror = () => rej(t.error);
  });
}
const kvGet = k => tx('kv', 'readonly', s => s.get(k));
const kvSet = (k, v) => tx('kv', 'readwrite', s => s.put(v, k));
const photoAdd = p => tx('photos', 'readwrite', s => s.add(p));
const photoPut = p => tx('photos', 'readwrite', s => s.put(p));
const photoDel = id => tx('photos', 'readwrite', s => s.delete(id));
const photosOf = pt => tx('photos', 'readonly', s => s.index('point').getAll(pt));
const photosAll = () => tx('photos', 'readonly', s => s.getAll());

// ================= Lista beolvasása =================
async function readTable(file) {
  const buf = await file.arrayBuffer();
  if (/\.xlsx$/i.test(file.name)) return readXlsx(buf);
  let text;
  try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { text = new TextDecoder('windows-1250').decode(buf); } // magyar Excel CSV
  return parseCsv(text.replace(/^﻿/, ''));
}
function parseCsv(text) {
  const first = text.split(/\r?\n/)[0];
  const delim = [';', '\t', ','].map(d => [d, first.split(d).length]).sort((a, b) => b[1] - a[1])[0][0];
  const rows = []; let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += ch; }
    else if (ch === '"') q = true;
    else if (ch === delim) { row.push(cell); cell = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
    else cell += ch;
  }
  if (cell || row.length) { row.push(cell); rows.push(row); }
  return rows.filter(r => r.some(c => c.trim() !== ''));
}
// Minimális .xlsx olvasó (ZIP + XML), külső könyvtár nélkül – offline is működik.
async function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('Nem érvényes Excel (.xlsx) fájl');
  const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true); const files = {};
  for (let k = 0; k < n; k++) {
    const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
    files[name] = { method: dv.getUint16(p + 10, true), csize: dv.getUint32(p + 20, true), off: dv.getUint32(p + 42, true) };
    p += 46 + nl + el + cl;
  }
  return async name => {
    const f = files[name]; if (!f) return null;
    const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
    const data = u8.subarray(start, start + f.csize);
    if (f.method === 0) return new TextDecoder().decode(data);
    const s = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return await new Response(s).text();
  };
}
async function readXlsx(buf) {
  const get = await unzip(buf), P = new DOMParser(), xml = t => P.parseFromString(t, 'application/xml');
  const ss = [], sst = await get('xl/sharedStrings.xml');
  if (sst) for (const si of xml(sst).getElementsByTagName('si')) ss.push([...si.getElementsByTagName('t')].map(t => t.textContent).join(''));
  const sh = xml(await get('xl/workbook.xml')).getElementsByTagName('sheet')[0];
  const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  let target = 'worksheets/sheet1.xml';
  const rels = await get('xl/_rels/workbook.xml.rels');
  if (rels) for (const r of xml(rels).getElementsByTagName('Relationship')) if (r.getAttribute('Id') === rid) target = r.getAttribute('Target');
  target = target.replace(/^\/?xl\//, '').replace(/^\//, '');
  const doc = xml(await get('xl/' + target)), rows = [];
  for (const r of doc.getElementsByTagName('row')) {
    const row = [];
    for (const c of r.getElementsByTagName('c')) {
      const ref = c.getAttribute('r'); let col = row.length;
      if (ref) { col = 0; for (const ch of ref.replace(/\d+/, '')) col = col * 26 + ch.charCodeAt(0) - 64; col--; }
      const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
      row[col] = t === 's' ? (ss[+(v && v.textContent)] ?? '')
        : t === 'inlineStr' ? [...c.getElementsByTagName('t')].map(x => x.textContent).join('')
        : (v ? v.textContent : '');
    }
    rows.push(Array.from(row, x => x ?? ''));
  }
  return rows.filter(r => r.some(c => String(c).trim() !== ''));
}
function toPoints(rows) {
  if (!rows.length) return [];
  const norm = s => String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
  const h = rows[0].map(norm);
  const find = (...keys) => {
    let i = h.findIndex(c => keys.includes(c));
    if (i < 0) i = h.findIndex(c => keys.some(k => c.startsWith(k)));
    return i;
  };
  let iId = find('azonosito', 'jel', 'feltaras', 'pont', 'nev', 'id');
  const iY = find('eovy', 'y'), iX = find('eovx', 'x'), iN = find('megjegyzes', 'megj', 'leiras', 'tipus');
  let body = rows.slice(1);
  if (iId < 0) { iId = 0; if (iY < 0 && iX < 0) body = rows; } // nincs fejléc
  const num = v => { const n = parseFloat(String(v).replace(/\s/g, '').replace(',', '.')); return isFinite(n) ? n : null; };
  const seen = new Set(), out = [];
  for (const r of body) {
    const id = String(r[iId] ?? '').trim();
    if (!id || seen.has(id)) continue;
    seen.add(id);
    let y = iY >= 0 ? num(r[iY]) : null, x = iX >= 0 ? num(r[iX]) : null;
    if (y != null && x != null && y < x) [y, x] = [x, y]; // EOV: Y mindig nagyobb
    out.push({ id, y, x, note: iN >= 0 ? String(r[iN] ?? '').trim() : '' });
  }
  return out;
}

// ================= WGS84 -> EOV (HD72, EPSG:23700) =================
// PROJ somerc képlet + 3 paraméteres eltolás; pyproj-jal ellenőrizve (cm-es egyezés).
const EOV = (() => {
  const d = Math.PI / 180, a = 6378160, f = 1 / 298.247167427, es = f * (2 - f), e = Math.sqrt(es);
  const phi0 = 47.14439372222222 * d, lam0 = 19.04857177777778 * d, k0 = 0.99993;
  const cp = Math.cos(phi0) ** 2, c = Math.sqrt(1 + es * cp * cp / (1 - es));
  let sp = Math.sin(phi0); const phip0 = Math.asin(sp / c), cosp0 = Math.cos(phip0), sinp0 = Math.sin(phip0); sp *= e;
  const K = Math.log(Math.tan(Math.PI / 4 + phip0 / 2)) - c * (Math.log(Math.tan(Math.PI / 4 + phi0 / 2)) - e / 2 * Math.log((1 + sp) / (1 - sp)));
  const kR = k0 * Math.sqrt(1 - es) / (1 - sp * sp);
  return (lat, lon) => {
    const A = 6378137, F = 1 / 298.257223563, E2 = F * (2 - F), la = lat * d, lo = lon * d;
    const N = A / Math.sqrt(1 - E2 * Math.sin(la) ** 2);
    const X = N * Math.cos(la) * Math.cos(lo) - 52.17, Y = N * Math.cos(la) * Math.sin(lo) + 71.82, Z = N * (1 - E2) * Math.sin(la) + 14.9;
    const lo2 = Math.atan2(Y, X), p = Math.hypot(X, Y); let la2 = Math.atan2(Z, p * (1 - es));
    for (let i = 0; i < 8; i++) { const N2 = a / Math.sqrt(1 - es * Math.sin(la2) ** 2); la2 = Math.atan2(Z + es * N2 * Math.sin(la2), p); }
    const s = e * Math.sin(la2);
    const php = 2 * Math.atan(Math.exp(c * (Math.log(Math.tan(Math.PI / 4 + la2 / 2)) - e / 2 * Math.log((1 + s) / (1 - s))) + K)) - Math.PI / 2;
    const lamp = c * (lo2 - lam0), cpp = Math.cos(php);
    const phipp = Math.asin(cosp0 * Math.sin(php) - sinp0 * cpp * Math.cos(lamp));
    const lampp = Math.asin(cpp * Math.sin(lamp) / Math.cos(phipp));
    return { y: a * kR * lampp + 650000, x: a * kR * Math.log(Math.tan(Math.PI / 4 + phipp / 2)) + 200000 };
  };
})();

// ================= GPS =================
let lastFix = null, gpsErr = null, watchId = null;
function startGps() {
  if (watchId != null || !navigator.geolocation) { renderGps(); return; }
  watchId = navigator.geolocation.watchPosition(p => {
    lastFix = { lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, alt: p.coords.altitude, t: Date.now() };
    gpsErr = null; renderGps();
  }, e => { gpsErr = e.code === 1 ? 'Helymeghatározás letiltva – engedélyezd a böngészőben!' : e.message; renderGps(); },
  { enableHighAccuracy: true, maximumAge: 5000, timeout: 30000 });
}
const freshFix = () => (lastFix && Date.now() - lastFix.t < 120000) ? { ...lastFix } : null;

// ================= Fotó feldolgozás =================
async function decodeImage(file) {
  try { return await createImageBitmap(file, { imageOrientation: 'from-image' }); }
  catch {
    const url = URL.createObjectURL(file);
    try { const img = new Image(); img.src = url; await img.decode(); return img; }
    finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
  }
}
const toBlob = (cv, q) => new Promise(r => cv.toBlob(r, 'image/jpeg', q));
const pad = n => String(n).padStart(2, '0');
const fmtDate = (t, sep = '.') => `${t.getFullYear()}${sep}${pad(t.getMonth() + 1)}${sep}${pad(t.getDate())}`;
const fmtTime = t => `${pad(t.getHours())}:${pad(t.getMinutes())}:${pad(t.getSeconds())}`;
const fmt0 = v => v == null ? '' : Math.round(v).toLocaleString('hu-HU');

// Vízjel: csak a feltárás jele, bal alsó sarokban, áttetsző dobozban.
function drawWatermark(g, w, h, text) {
  const fs = Math.round(Math.max(w, h) * 0.03), padd = Math.round(fs * 0.45), m = Math.round(fs * 0.5);
  g.font = `bold ${fs}px sans-serif`; g.textBaseline = 'top';
  const tw = g.measureText(text).width, bw = tw + padd * 2, bh = fs * 1.2 + padd * 2;
  g.fillStyle = 'rgba(0,0,0,0.55)'; g.fillRect(m, h - bh - m, bw, bh);
  g.fillStyle = '#fff'; g.fillText(text, m + padd, h - bh - m + padd + fs * 0.1);
}

async function processPhoto(file, point, seq) {
  const fix = freshFix(), now = new Date();
  const img = await decodeImage(file);
  const iw = img.width, ih = img.height, sc = Math.min(1, settings.maxPx / Math.max(iw, ih));
  const w = Math.round(iw * sc), h = Math.round(ih * sc);
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
  const g = cv.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(img, 0, 0, w, h);
  if (img.close) img.close();
  const eov = fix ? EOV(fix.lat, fix.lon) : null;
  const dist = eov && point.y != null && point.x != null ? Math.hypot(eov.y - point.y, eov.x - point.x) : null;
  if (settings.watermark) drawWatermark(g, w, h, point.id);
  // tömörítés a célméretre (kb. settings.targetKB)
  const target = settings.targetKB * 1024; let q = 0.85, blob;
  for (let i = 0; i < 6; i++) {
    blob = await toBlob(cv, q);
    if (blob.size <= target * 1.1 || q <= 0.5) break;
    q = Math.max(0.5, q * Math.min(0.95, Math.sqrt(target / blob.size)));
  }
  blob = await addExif(blob, fix, now, point.id);
  const tc = document.createElement('canvas'), ts = 240 / Math.max(w, h);
  tc.width = Math.round(w * ts); tc.height = Math.round(h * ts);
  tc.getContext('2d').drawImage(cv, 0, 0, tc.width, tc.height);
  const thumb = await toBlob(tc, 0.7);
  const name = `${safeName(point.id)}_img${String(seq).padStart(3, '0')}.jpg`;
  return { point: point.id, seq, name, uuid: newUuid(), blob, thumb, time: now.toISOString(), w, h, quality: Math.round(q * 100),
    lat: fix?.lat ?? null, lon: fix?.lon ?? null, acc: fix?.acc ?? null, alt: fix?.alt ?? null,
    eovY: eov?.y ?? null, eovX: eov?.x ?? null, dist, sent: false, uploaded: false };
}
const safeName = s => String(s).replace(/[\\/:*?"<>|\s]+/g, '_');

// ---------- EXIF (dátum + GPS) beírása a JPEG-be ----------
const u16 = v => [v >> 8 & 255, v & 255], u32 = v => [v >>> 24 & 255, v >> 16 & 255, v >> 8 & 255, v & 255];
function ent(tag, type, vals) {
  let bytes = [];
  if (type === 2) bytes = [...new TextEncoder().encode(vals), 0];
  else if (type === 1) bytes = vals.slice();
  else if (type === 3) vals.forEach(v => bytes.push(...u16(v)));
  else if (type === 4) vals.forEach(v => bytes.push(...u32(v)));
  else if (type === 5) vals.forEach(([n, dd]) => bytes.push(...u32(n), ...u32(dd)));
  const size = { 1: 1, 2: 1, 3: 2, 4: 4, 5: 8 }[type];
  return { tag, type, count: bytes.length / size, bytes };
}
const ifdSize = es => 2 + 12 * es.length + 4 + es.reduce((s, x) => s + (x.bytes.length > 4 ? (x.bytes.length + 1) & ~1 : 0), 0);
function writeIfd(out, es, start) {
  es.sort((p, q) => p.tag - q.tag);
  const dataOff = start + 2 + 12 * es.length + 4, data = [];
  out.push(...u16(es.length));
  for (const x of es) {
    out.push(...u16(x.tag), ...u16(x.type), ...u32(x.count));
    if (x.bytes.length <= 4) { const b = x.bytes.slice(); while (b.length < 4) b.push(0); out.push(...b); }
    else { out.push(...u32(dataOff + data.length)); data.push(...x.bytes); if (data.length & 1) data.push(0); }
  }
  out.push(0, 0, 0, 0, ...data);
}
async function addExif(blob, fix, date, desc) {
  const dt = `${fmtDate(date, ':')} ${fmtTime(date)}`;
  const ifd0 = [ent(0x010E, 2, String(desc)), ent(0x0132, 2, dt), ent(0x8769, 4, [0])];
  const exif = [ent(0x9003, 2, dt)];
  let gps = null;
  if (fix) {
    const dms = v => { v = Math.abs(v); const dg = Math.floor(v), mf = (v - dg) * 60, m = Math.floor(mf); return [[dg, 1], [m, 1], [Math.round((mf - m) * 60 * 10000), 10000]]; };
    gps = [ent(0, 1, [2, 3, 0, 0]), ent(1, 2, fix.lat >= 0 ? 'N' : 'S'), ent(2, 5, dms(fix.lat)), ent(3, 2, fix.lon >= 0 ? 'E' : 'W'), ent(4, 5, dms(fix.lon))];
    if (fix.alt != null) gps.push(ent(5, 1, [fix.alt < 0 ? 1 : 0]), ent(6, 5, [[Math.round(Math.abs(fix.alt) * 100), 100]]));
    if (fix.acc != null) gps.push(ent(0x1F, 5, [[Math.round(fix.acc * 100), 100]]));
    ifd0.push(ent(0x8825, 4, [0]));
  }
  const oE = 8 + ifdSize(ifd0), oG = oE + ifdSize(exif);
  ifd0[2] = ent(0x8769, 4, [oE]);
  if (gps) ifd0[3] = ent(0x8825, 4, [oG]);
  const tiff = [0x4D, 0x4D, 0, 42, 0, 0, 0, 8];
  writeIfd(tiff, ifd0, 8); writeIfd(tiff, exif, oE); if (gps) writeIfd(tiff, gps, oG);
  const head = [0x45, 0x78, 0x69, 0x66, 0, 0, ...tiff];
  const app1 = new Uint8Array([0xFF, 0xE1, ...u16(head.length + 2), ...head]);
  const u8 = new Uint8Array(await blob.arrayBuffer());
  let p = 2; if (u8[2] === 0xFF && u8[3] === 0xE0) p = 4 + (u8[4] << 8 | u8[5]); // JFIF után
  return new Blob([u8.subarray(0, p), app1, u8.subarray(p)], { type: 'image/jpeg' });
}

// ================= Export: CSV, ZIP =================
const CSV_HEAD = ['fajlnev', 'feltaras', 'datum', 'ido', 'szelesseg_WGS84', 'hosszusag_WGS84', 'EOV_Y', 'EOV_X',
  'GPS_pontossag_m', 'tavolsag_tervezett_ponttol_m', 'tervezett_EOV_Y', 'tervezett_EOV_X', 'meret_kB'];
function csvRow(p) { // a kép készítésének ideje és helye (GPS a fotózás pillanatában)
  const dec = v => v == null ? '' : String(v).replace('.', ',');
  const t = new Date(p.time), pt = points.find(x => x.id === p.point) || {};
  return [p.name, p.point, fmtDate(t), fmtTime(t), dec(p.lat?.toFixed(7)), dec(p.lon?.toFixed(7)),
    dec(p.eovY?.toFixed(2)), dec(p.eovX?.toFixed(2)), dec(p.acc?.toFixed(1)), dec(p.dist?.toFixed(1)),
    dec(pt.y?.toFixed(2)), dec(pt.x?.toFixed(2)), String(Math.round(p.blob.size / 1024))];
}
function makeCsv(photos) {
  const lines = photos.map(p => csvRow(p).join(';'));
  return new Blob(['﻿' + CSV_HEAD.join(';') + '\r\n' + lines.join('\r\n') + '\r\n'], { type: 'text/csv' });
}
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
async function makeZip(files) { // tömörítés nélküli ZIP (a JPEG már tömörített)
  const parts = [], central = [], enc = new TextEncoder(), now = new Date(); let off = 0;
  const dtime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const ddate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  for (const f of files) {
    const data = new Uint8Array(await f.blob.arrayBuffer()), name = enc.encode(f.name), crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true);
    lh.setUint16(10, dtime, true); lh.setUint16(12, ddate, true); lh.setUint32(14, crc, true);
    lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true);
    parts.push(lh, name, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
    ch.setUint16(12, dtime, true); ch.setUint16(14, ddate, true); ch.setUint32(16, crc, true);
    ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true); ch.setUint32(42, off, true);
    central.push(ch, name);
    off += 30 + name.length + data.length;
  }
  const csize = central.reduce((s, p) => s + p.byteLength, 0), end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, files.length, true); end.setUint16(10, files.length, true);
  end.setUint32(12, csize, true); end.setUint32(16, off, true);
  return new Blob([...parts, ...central, end], { type: 'application/zip' });
}
function download(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 20000);
}
// ================= Feltöltés (Google Drive, Apps Script) =================
// A feltöltési cím (Apps Script web app URL) telepítéskor ide kerül; a Beállításokban felülírható.
const APP_CONFIG = { uploadUrl: 'https://script.google.com/macros/s/AKfycby7rqU5VAGWoffoPg9kwCujG8dtzXiKAqlcoL8u43vSBNHM7pIoMaDF0twcZt4gwcSX/exec' };
const uploadUrl = () => settings.uploadUrl || APP_CONFIG.uploadUrl;
function newUuid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
}
const blobToB64 = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = () => rej(r.error); r.readAsDataURL(b); });
async function postJson(body) {
  let r;
  try { r = await fetch(uploadUrl(), { method: 'POST', body: JSON.stringify(body) }); } // text/plain: nincs CORS-előkérés
  catch { throw new Error('Nem érhető el a szerver (nincs internet?).'); }
  if (!r.ok) throw new Error(`Szerverhiba (${r.status})`);
  let j; try { j = await r.json(); } catch { throw new Error('Érvénytelen válasz a szervertől – ellenőrizd a feltöltési címet.'); }
  if (!j.ok) throw new Error(j.error || 'Ismeretlen hiba');
  return j;
}
// Csak a még fel nem töltött képek mennek, egyesével. "Feltöltve" jelzés csak a szerver visszaigazolása után.
async function uploadPhotos(list, onProgress) {
  if (!uploadUrl()) throw new Error('Nincs beállítva a feltöltési cím (⚙ Beállítások).');
  if (!settings.code) throw new Error('Add meg a hozzáférési kódot (⚙ Beállítások).');
  if (!navigator.onLine) throw new Error('Nincs internetkapcsolat. A képek a telefonon maradnak, később töltsd fel őket.');
  let done = 0, failed = 0, lastErr = null;
  for (let i = 0; i < list.length; i++) {
    const p = list[i]; onProgress(i + 1, list.length);
    if (!p.uuid) { p.uuid = newUuid(); await photoPut(p); }
    try {
      const j = await postJson({ action: 'upload', code: settings.code, project: project || 'Projekt nélkül', point: p.point,
        name: p.name, uuid: p.uuid, meta: csvRow(p), data: await blobToB64(p.blob) });
      p.uploaded = true; p.remoteName = j.name; p.uploadedAt = new Date().toISOString(); await photoPut(p); done++;
    } catch (e) {
      failed++; lastErr = e;
      if (/kód|cím|szerver/i.test(e.message)) { failed = list.length - done; break; } // értelmetlen folytatni
    }
  }
  return { done, failed, lastErr };
}
async function doUpload(list, after) {
  if (!list.length) { toast('Nincs feltöltésre váró kép'); return; }
  busy(true);
  try {
    const r = await uploadPhotos(list, (i, n) => { $('#busy div').textContent = `Feltöltés: ${i} / ${n}`; });
    if (r.failed) alert(`${r.done} kép feltöltve, ${r.failed} nem sikerült.\n${r.lastErr ? r.lastErr.message : ''}\nA hiányzók a gomb újbóli megnyomásával pótolhatók.`);
    else toast(`${r.done} kép feltöltve ✓`);
  } catch (e) { alert(e.message); }
  finally { busy(false); $('#busy div').textContent = 'Feldolgozás…'; await after(); }
}

// ================= UI =================
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
let points = [], project = '', settings = { maxPx: 2048, targetKB: 500, watermark: true }, current = null, urls = [];

function toast(msg) { const t = $('#toast'); t.textContent = msg; t.classList.add('on'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('on'), 2500); }
const busy = on => { $('#busy').hidden = !on; };
function show(v) { $('#v-list').hidden = v !== 'list'; $('#v-point').hidden = v !== 'point'; window.scrollTo(0, 0); }

async function renderList() {
  current = null; show('list');
  const all = await photosAll(), cnt = {}, unsent = {};
  all.forEach(p => { cnt[p.point] = (cnt[p.point] || 0) + 1; if (!p.uploaded) unsent[p.point] = (unsent[p.point] || 0) + 1; });
  $('#projName').textContent = project || '';
  const q = $('#search').value.trim().toLowerCase();
  const list = points.filter(p => !q || p.id.toLowerCase().includes(q) || (p.note || '').toLowerCase().includes(q));
  $('#empty').hidden = points.length > 0;
  $('#search').hidden = points.length === 0;
  $('#points').innerHTML = list.map(p => {
    const n = cnt[p.id] || 0, u = unsent[p.id] || 0;
    const st = !n ? '' : u ? `<span class="badge warn">${n} kép · ${u} feltöltésre vár</span>` : `<span class="badge ok">${n} kép · mind feltöltve ✓</span>`;
    return `<li><button data-id="${esc(p.id)}"><b>${esc(p.id)}</b>${p.note ? `<small>${esc(p.note)}</small>` : ''}${st}</button></li>`;
  }).join('');
  const total = Object.values(unsent).reduce((a, b) => a + b, 0);
  $('#sendAll').hidden = !total; $('#sendAll').textContent = `Összes új kép feltöltése (${total})`;
}

async function openPoint(id, push = true) {
  current = points.find(p => p.id === id); if (!current) return;
  if (push) history.pushState({ point: id }, '');
  show('point');
  $('#ptTitle').textContent = current.id;
  $('#ptNote').textContent = current.note || '';
  $('#ptCoord').textContent = current.y != null ? `Tervezett hely: EOV Y ${fmt0(current.y)} · X ${fmt0(current.x)}` : 'Nincs tervezett koordináta';
  startGps(); await renderPhotos();
}
function renderGps() {
  const el = $('#gps'); if (!el || !current) return;
  const fix = freshFix(); el.className = 'gps';
  if (!navigator.geolocation) { el.textContent = 'A készülék nem ad helyadatot.'; return; }
  if (gpsErr && !fix) { el.textContent = 'GPS: ' + gpsErr; el.classList.add('warn'); return; }
  if (!fix) { el.textContent = 'GPS: helymeghatározás folyamatban…'; return; }
  const eov = EOV(fix.lat, fix.lon);
  let txt = `GPS: ±${Math.round(fix.acc)} m · EOV Y ${fmt0(eov.y)} X ${fmt0(eov.x)}`, warn = fix.acc > 20;
  if (current.y != null) {
    const d = Math.hypot(eov.y - current.y, eov.x - current.x);
    txt += ` · ${d < 1000 ? Math.round(d) + ' m' : (d / 1000).toFixed(1) + ' km'} a tervezett ponttól`;
    if (d > 30 + fix.acc) { warn = true; txt += ' ⚠'; }
  }
  el.textContent = txt; el.classList.add(warn ? 'warn' : 'good');
}
async function renderPhotos() {
  urls.forEach(u => URL.revokeObjectURL(u)); urls = [];
  const list = (await photosOf(current.id)).sort((a, b) => a.seq - b.seq);
  $('#photos').innerHTML = list.map(p => {
    const u = URL.createObjectURL(p.thumb); urls.push(u);
    return `<div class="ph"><img src="${u}" data-id="${p.id}" alt="${esc(p.name)}">${p.uploaded ? '<b class="sent">✓ fent</b>' : ''}
      <button class="del" data-del="${p.id}" aria-label="Törlés">✕</button><span>${esc(p.name)} · ${Math.round(p.blob.size / 1024)} kB</span></div>`;
  }).join('');
  const unsent = list.filter(p => !p.uploaded).length, sb = $('#sendPoint');
  sb.hidden = !list.length; sb.disabled = !unsent;
  sb.textContent = unsent ? `Feltöltés az irodába (${unsent} új kép)` : `Minden kép feltöltve ✓ (${list.length})`;
}
async function addPhotos(fileList) {
  const files = [...fileList]; if (!files.length || !current) return;
  busy(true);
  try {
    for (const f of files) {
      const seq = ((await kvGet('seq:' + current.id)) || 0) + 1;
      const rec = await processPhoto(f, current, seq);
      await kvSet('seq:' + current.id, seq);
      await photoAdd(rec);
    }
    toast(files.length > 1 ? `${files.length} kép mentve` : 'Kép mentve');
  } catch (e) { alert('Hiba a kép feldolgozásakor: ' + e.message); }
  finally { busy(false); await renderPhotos(); }
}

async function importFile(file) {
  try {
    const pts = toPoints(await readTable(file));
    if (!pts.length) throw new Error('Nem találtam feltárást a fájlban.');
    if (points.length && !confirm(`Új lista: ${pts.length} feltárás. A jelenlegi lista lecserélődik, a már elkészült fotók megmaradnak. Folytatod?`)) return;
    points = pts; project = file.name.replace(/\.[^.]+$/, '');
    await kvSet('points', points); await kvSet('project', project);
    toast(`${pts.length} feltárás beolvasva`); await renderList();
  } catch (e) { alert('Hiba a lista beolvasásakor: ' + e.message); }
}

function bind() {
  $('#fileList').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importFile(f); };
  $('#search').oninput = renderList;
  $('#points').onclick = e => { const b = e.target.closest('button[data-id]'); if (b) openPoint(b.dataset.id); };
  $('#back').onclick = () => history.back();
  window.onpopstate = () => { if (current) renderList(); };
  $('#cam').onchange = e => { const f = e.target.files; addPhotos(f).then(() => { e.target.value = ''; }); };
  $('#gallery').onchange = e => { const f = e.target.files; addPhotos(f).then(() => { e.target.value = ''; }); };
  $('#photos').onclick = async e => {
    const del = e.target.closest('[data-del]');
    if (del) {
      const p = (await photosOf(current.id)).find(x => x.id === +del.dataset.del);
      const msg = p && !p.uploaded ? 'Ez a kép még NINCS feltöltve! Biztosan törlöd?' : 'Törlöd a képet a telefonról? (A feltöltött példány megmarad a Drive-on.)';
      if (confirm(msg)) { await photoDel(+del.dataset.del); renderPhotos(); }
      return;
    }
    const im = e.target.closest('img[data-id]');
    if (im) {
      const p = (await photosOf(current.id)).find(x => x.id === +im.dataset.id); if (!p) return;
      const v = $('#viewer'), u = URL.createObjectURL(p.blob);
      v.querySelector('img').src = u;
      v.querySelector('p').textContent = `${p.name} · ${p.w}×${p.h} px · ${Math.round(p.blob.size / 1024)} kB${p.dist != null ? ` · ${Math.round(p.dist)} m a tervezett ponttól` : ''} — koppints a bezáráshoz`;
      v.hidden = false; v.onclick = () => { v.hidden = true; URL.revokeObjectURL(u); };
    }
  };
  $('#sendPoint').onclick = async () => {
    const list = (await photosOf(current.id)).filter(p => !p.uploaded).sort((a, b) => a.seq - b.seq);
    await doUpload(list, renderPhotos);
  };
  $('#sendAll').onclick = async () => {
    const list = (await photosAll()).filter(p => !p.uploaded).sort((a, b) => a.point.localeCompare(b.point) || a.seq - b.seq);
    await doUpload(list, renderList);
  };
  $('#btnPing').onclick = async () => {
    const saved = { ...settings };
    settings.code = $('#setCode').value.trim(); settings.uploadUrl = $('#setUrl').value.trim();
    try { const j = await postJson({ action: 'ping', code: settings.code }); alert(`A kapcsolat rendben, a kód helyes ✓${j.name ? '\nFeltöltő: ' + j.name : ''}`); }
    catch (e) { alert('Sikertelen: ' + e.message); }
    finally { settings = saved; }
  };
  $('#btnSettings').onclick = async () => {
    $('#setProject').value = project; $('#setMaxPx').value = settings.maxPx; $('#setTarget').value = settings.targetKB; $('#setWm').checked = settings.watermark;
    $('#setCode').value = settings.code || ''; $('#setUrl').value = settings.uploadUrl || APP_CONFIG.uploadUrl;
    const est = await navigator.storage?.estimate?.();
    $('#storageInfo').textContent = est ? `Foglalt tárhely: ${(est.usage / 1048576).toFixed(1)} MB` : '';
    $('#dlgSettings').showModal();
  };
  $('#btnSaveSet').onclick = async () => {
    project = $('#setProject').value.trim();
    const url = $('#setUrl').value.trim();
    settings = { maxPx: +$('#setMaxPx').value, targetKB: +$('#setTarget').value, watermark: $('#setWm').checked,
      code: $('#setCode').value.trim(), uploadUrl: url === APP_CONFIG.uploadUrl ? '' : url };
    await kvSet('project', project); await kvSet('settings', settings);
    if (current) openPoint(current.id, false); else renderList();
  };
  $('#btnZip').onclick = async () => {
    const list = await photosAll(); if (!list.length) { toast('Nincs kép'); return; }
    busy(true);
    try {
      const files = [...list.map(p => ({ name: p.name, blob: p.blob })), { name: 'adatok.csv', blob: makeCsv(list) }];
      download(await makeZip(files), `${safeName(project || 'fotok')}_${fmtDate(new Date(), '')}.zip`);
    } finally { busy(false); }
  };
  $('#btnWipe').onclick = async () => {
    if (!confirm('Minden lista és fotó törlődik erről a telefonról. Biztosan?')) return;
    const d = await db(); d.close(); dbp = null;
    await new Promise(r => { const q = indexedDB.deleteDatabase('feltaras-foto'); q.onsuccess = q.onerror = q.onblocked = r; });
    location.reload();
  };
}

async function init() {
  points = (await kvGet('points')) || [];
  project = (await kvGet('project')) || '';
  settings = { ...settings, ...((await kvGet('settings')) || {}) };
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
  bind(); await renderList();
}
window.App = { EOV, toPoints, parseCsv, processPhoto, makeZip, makeCsv, addExif }; // hibakereséshez
init();
