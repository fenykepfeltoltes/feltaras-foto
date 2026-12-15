'use strict';
/* TerraSnap (korábban: Feltárás fotó) – PWA v0.4
 * Több projekt, csapatonkénti listák az irodából (Apps Script), kézi lista tartaléknak, terepi új pontok,
 * kész jelölés és megjegyzés feltárásonként, automatikus feltöltés, tájolás rögzítése.
 * Minden adat a telefonon is megvan (IndexedDB), így offline is működik.
 *
 * Felépítés: adatréteg (IndexedDB) → feldolgozás (lista, EOV, GPS, iránytű, fotó, EXIF) → hálózat (szinkron)
 * → képernyők (SCREENS: képernyőnként egy render-függvény) → menü (MENU: konfigurációs lista).
 */
const VERSION = '0.5.5';
const UPLOAD_PARALLEL = 5; // egyszerre feltöltött képek száma
const APP_CONFIG = { uploadUrl: 'https://script.google.com/macros/s/AKfycby7rqU5VAGWoffoPg9kwCujG8dtzXiKAqlcoL8u43vSBNHM7pIoMaDF0twcZt4gwcSX/exec' };

// ================= IndexedDB =================
let dbp;
function db() {
  if (!dbp) dbp = new Promise((res, rej) => {
    const r = indexedDB.open('feltaras-foto', 2);
    r.onupgradeneeded = () => {
      const d = r.result, t = r.transaction;
      if (!d.objectStoreNames.contains('kv')) d.createObjectStore('kv');
      const ps = d.objectStoreNames.contains('photos') ? t.objectStore('photos') : d.createObjectStore('photos', { keyPath: 'id', autoIncrement: true });
      if (!ps.indexNames.contains('pkey')) ps.createIndex('pkey', 'pkey');
      if (!ps.indexNames.contains('project')) ps.createIndex('project', 'project');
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
const kvDel = k => tx('kv', 'readwrite', s => s.delete(k));
const photoAdd = p => tx('photos', 'readwrite', s => s.add(p));
const photoPut = p => tx('photos', 'readwrite', s => s.put(p));
const photoDel = id => tx('photos', 'readwrite', s => s.delete(id));
/** Mezők frissítése a tárolt rekordon (közben törölt képet nem hoz vissza, más mezőt nem ír felül). */
const photoPatch = (id, fields) => tx('photos', 'readwrite', s => {
  const g = s.get(id);
  g.onsuccess = () => { if (g.result) s.put(Object.assign(g.result, fields)); };
});
const photosAll = () => tx('photos', 'readonly', s => s.getAll());
const pk = (proj, pt) => proj + '\u0001' + pt;
const photosOf = (proj, pt) => tx('photos', 'readonly', s => s.index('pkey').getAll(pk(proj, pt)));
const photosOfProject = proj => tx('photos', 'readonly', s => s.index('project').getAll(proj));

// ================= Lista beolvasása (kézi betöltés) =================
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
  const sheets = [...xml(await get('xl/workbook.xml')).getElementsByTagName('sheet')];
  const rels = await get('xl/_rels/workbook.xml.rels'), relMap = {};
  if (rels) for (const r of xml(rels).getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
  let firstRows = null;
  for (const sh of sheets) { // az a lap, amelynek fejlécében van "Jel"; különben az első
    const rid = sh.getAttribute('r:id') || sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const target = (relMap[rid] || 'worksheets/sheet1.xml').replace(/^\/?xl\//, '').replace(/^\//, '');
    const rows = sheetXmlRows(xml(await get('xl/' + target)), ss);
    if (!firstRows) firstRows = rows;
    if (rows.length && rows[0].some(c => norm(c) === 'jel')) return rows;
  }
  return firstRows || [];
}
function sheetXmlRows(doc, ss) {
  const rows = [];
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
const norm = s => String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
const numv = v => { if (v == null || v === '') return null; const n = parseFloat(String(v).replace(/\s/g, '').replace(',', '.')); return isFinite(n) ? n : null; };
/** Fejléc alapján (bármilyen sorrendben): Jel | Típus | EOV Y | EOV X | Mélység (m) | Közmű | Megjegyzés. Csak a Jel kötelező. */
function toPoints(rows) {
  if (!rows.length) return [];
  const h = rows[0].map(norm);
  const find = (...keys) => {
    let i = h.findIndex(c => keys.includes(c));
    if (i < 0) i = h.findIndex(c => keys.some(k => k.length > 2 && c.startsWith(k)));
    return i;
  };
  let iId = find('jel', 'azonosito', 'feltaras', 'pont', 'id');
  const iT = find('tipus'), iY = find('eovy', 'y'), iX = find('eovx', 'x'), iD = find('melyseg'), iN = find('megjegyzes', 'megj', 'leiras'),
    iK = find('kozmu', 'kozmuvek');
  let body = rows.slice(1);
  if (iId < 0) { iId = 0; if (iY < 0 && iX < 0) body = rows; } // nincs fejléc
  const seen = new Set(), out = [];
  for (const r of body) {
    const id = String(r[iId] ?? '').trim();
    if (!id || seen.has(id)) continue;
    seen.add(id);
    let y = iY >= 0 ? numv(r[iY]) : null, x = iX >= 0 ? numv(r[iX]) : null;
    if (y != null && x != null && y < x) [y, x] = [x, y]; // EOV: Y mindig nagyobb
    out.push({ id, type: iT >= 0 ? String(r[iT] ?? '').trim() : '', y, x, depth: iD >= 0 ? numv(r[iD]) : null,
      note: iN >= 0 ? String(r[iN] ?? '').trim() : '', kozmu: iK >= 0 ? String(r[iK] ?? '').trim() : '' });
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
const compass8 = deg => ['É', 'ÉK', 'K', 'DK', 'D', 'DNy', 'Ny', 'ÉNy'][Math.round((((deg % 360) + 360) % 360) / 45) % 8];
/** Távolság a tervezett ponttól, merre áll a fotós a ponthoz képest, a kamera a pont felé nézett-e (±45°). */
function derive(p, py, px) {
  const out = { dist: null, from: '', facing: '' };
  if (p.eovY == null || p.eovX == null || py == null || px == null) return out;
  const dy = p.eovY - py, dx = p.eovX - px, dist = Math.hypot(dy, dx);
  out.dist = dist;
  if (dist < 1) return out;
  const bearing = (Math.atan2(dy, dx) * 180 / Math.PI + 360) % 360;
  out.from = compass8(bearing);
  if (p.heading != null && dist >= 2) {
    const toPoint = (bearing + 180) % 360, diff = Math.abs(((p.heading - toPoint) % 360 + 540) % 360 - 180);
    out.facing = diff <= 45 ? 'igen' : 'nem';
  }
  return out;
}

// ================= GPS =================
let lastFix = null, gpsErr = null, watchId = null;
function startGps() {
  if (watchId != null || !navigator.geolocation) { liveUpdate(); return; }
  watchId = navigator.geolocation.watchPosition(p => {
    lastFix = { lat: p.coords.latitude, lon: p.coords.longitude, acc: p.coords.accuracy, alt: p.coords.altitude, t: Date.now() };
    gpsErr = null; liveUpdate();
  }, e => { gpsErr = e.code === 1 ? 'a helymeghatározás le van tiltva – engedélyezd a böngésző beállításaiban!' : e.message; liveUpdate(); },
  { enableHighAccuracy: true, maximumAge: 5000, timeout: 30000 });
}
function stopGps() { if (watchId != null) { navigator.geolocation.clearWatch(watchId); watchId = null; } }
const freshFix = () => (lastFix && Date.now() - lastFix.t < 120000) ? { ...lastFix } : null;

// ================= Iránytű (tájolás) =================
// A hátlapi kamera iránya a vízszintes síkban, a telefon helyzetéből (alpha, beta, gamma) számolva.
// Android: deviceorientationabsolute; iPhone: webkitCompassHeading (engedély kell, gombnyomásra).
const Compass = {
  heading: null, t: 0, started: false, denied: false,
  get needsPermission() { return typeof DeviceOrientationEvent !== 'undefined' && typeof DeviceOrientationEvent.requestPermission === 'function' && this.heading == null && !this.denied; },
  start() {
    if (this.started || typeof window.DeviceOrientationEvent === 'undefined') return;
    this.started = true;
    const ev = 'ondeviceorientationabsolute' in window ? 'deviceorientationabsolute' : 'deviceorientation';
    window.addEventListener(ev, e => this.onEvent(e, ev === 'deviceorientationabsolute'), true);
  },
  async askPermission() {
    try { const s = await DeviceOrientationEvent.requestPermission(); if (s === 'granted') { this.started = false; this.start(); } else this.denied = true; }
    catch { this.denied = true; }
  },
  onEvent(e, absolute) {
    let alpha;
    if (e.webkitCompassHeading != null) alpha = 360 - e.webkitCompassHeading;
    else if (absolute || e.absolute) alpha = e.alpha;
    if (alpha == null || e.beta == null || e.gamma == null) return;
    this.heading = cameraHeading(alpha, e.beta, e.gamma); this.t = Date.now();
  },
  current() { return this.heading != null && Date.now() - this.t < 3000 ? Math.round(this.heading) % 360 : null; },
};
function cameraHeading(alpha, beta, gamma) {
  const r = Math.PI / 180, sA = Math.sin(alpha * r), cA = Math.cos(alpha * r), sB = Math.sin(beta * r), cB = Math.cos(beta * r), sG = Math.sin(gamma * r), cG = Math.cos(gamma * r);
  // a hátlapi kamera (−z tengely) iránya a föld koordinátarendszerében (x kelet, y észak)
  let E = -(cG * sA * sB + cA * sG), N = -(sA * sG - cA * cG * sB);
  if (Math.hypot(E, N) < 0.35) { E = -cB * sA; N = cA * cB; } // laposan tartva: a telefon teteje felé
  return (Math.atan2(E, N) / r + 360) % 360;
}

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
const fmtDist = d => d < 1000 ? Math.round(d) + ' m' : (d / 1000).toFixed(1).replace('.', ',') + ' km';
const fmtMB = b => (b / 1048576).toFixed(1).replace('.', ',') + ' MB';
function fmtWhen(iso) {
  if (!iso) return '';
  const t = new Date(iso), now = new Date();
  return t.toDateString() === now.toDateString() ? `${pad(t.getHours())}:${pad(t.getMinutes())}` : `${pad(t.getMonth() + 1)}.${pad(t.getDate())}. ${pad(t.getHours())}:${pad(t.getMinutes())}`;
}

// Vízjel: csak a feltárás jele, bal alsó sarokban, áttetsző dobozban.
function drawWatermark(g, w, h, text) {
  const fs = Math.round(Math.max(w, h) * 0.03), padd = Math.round(fs * 0.45), m = Math.round(fs * 0.5);
  g.font = `bold ${fs}px sans-serif`; g.textBaseline = 'top';
  const tw = g.measureText(text).width, bw = tw + padd * 2, bh = fs * 1.2 + padd * 2;
  g.fillStyle = 'rgba(0,0,0,0.55)'; g.fillRect(m, h - bh - m, bw, bh);
  g.fillStyle = '#fff'; g.fillText(text, m + padd, h - bh - m + padd + fs * 0.1);
}

async function processPhoto(file, proj, point, seq, heading) {
  const fix = freshFix(), now = new Date(), st = S.settings;
  const img = await decodeImage(file);
  const iw = img.width, ih = img.height, sc = Math.min(1, st.maxPx / Math.max(iw, ih));
  const w = Math.round(iw * sc), h = Math.round(ih * sc);
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
  const g = cv.getContext('2d'); g.imageSmoothingQuality = 'high'; g.drawImage(img, 0, 0, w, h);
  if (img.close) img.close();
  const eov = fix ? EOV(fix.lat, fix.lon) : null;
  if (st.watermark) drawWatermark(g, w, h, point.id);
  const target = st.targetKB * 1024; let q = 0.85, blob;
  for (let i = 0; i < 6; i++) {
    blob = await toBlob(cv, q);
    if (blob.size <= target * 1.1 || q <= 0.5) break;
    q = Math.max(0.5, q * Math.min(0.95, Math.sqrt(target / blob.size)));
  }
  blob = await addExif(blob, fix, now, point.id, heading);
  const tc = document.createElement('canvas'), ts = 240 / Math.max(w, h);
  tc.width = Math.round(w * ts); tc.height = Math.round(h * ts);
  tc.getContext('2d').drawImage(cv, 0, 0, tc.width, tc.height);
  const thumb = await toBlob(tc, 0.7);
  const name = `${safeName(point.id)}_img${String(seq).padStart(3, '0')}.jpg`;
  const rec = { project: proj.name, point: point.id, pkey: pk(proj.name, point.id), seq, name, uuid: newUuid(), blob, thumb,
    time: now.toISOString(), w, h, quality: Math.round(q * 100),
    lat: fix?.lat ?? null, lon: fix?.lon ?? null, acc: fix?.acc ?? null, alt: fix?.alt ?? null,
    eovY: eov?.y ?? null, eovX: eov?.x ?? null, heading: heading ?? null, uploaded: false };
  rec.dist = derive(rec, point.y, point.x).dist;
  return rec;
}
const safeName = s => String(s).replace(/[\\/:*?"<>|\s]+/g, '_');

// ---------- EXIF (dátum, GPS, tájolás) beírása a JPEG-be ----------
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
async function addExif(blob, fix, date, desc, heading) {
  const dt = `${fmtDate(date, ':')} ${fmtTime(date)}`;
  const ifd0 = [ent(0x010E, 2, String(desc)), ent(0x0132, 2, dt), ent(0x8769, 4, [0])];
  const exif = [ent(0x9003, 2, dt)];
  let gps = null;
  if (fix || heading != null) gps = [ent(0, 1, [2, 3, 0, 0])];
  if (fix) {
    const dms = v => { v = Math.abs(v); const dg = Math.floor(v), mf = (v - dg) * 60, m = Math.floor(mf); return [[dg, 1], [m, 1], [Math.round((mf - m) * 60 * 10000), 10000]]; };
    gps.push(ent(1, 2, fix.lat >= 0 ? 'N' : 'S'), ent(2, 5, dms(fix.lat)), ent(3, 2, fix.lon >= 0 ? 'E' : 'W'), ent(4, 5, dms(fix.lon)));
    if (fix.alt != null) gps.push(ent(5, 1, [fix.alt < 0 ? 1 : 0]), ent(6, 5, [[Math.round(Math.abs(fix.alt) * 100), 100]]));
    if (fix.acc != null) gps.push(ent(0x1F, 5, [[Math.round(fix.acc * 100), 100]]));
  }
  if (heading != null) gps.push(ent(0x10, 2, 'M'), ent(0x11, 5, [[Math.round(heading * 100), 100]])); // GPSImgDirection (mágneses)
  if (gps) ifd0.push(ent(0x8825, 4, [0]));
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

// ================= Tartalék export: CSV + ZIP =================
const CSV_HEAD = ['kep_neve', 'feltaras_jele', 'tipus', 'datum', 'ido', 'szelesseg_WGS84', 'hosszusag_WGS84', 'EOV_Y', 'EOV_X',
  'GPS_pontossag_m', 'tajolas_fok', 'tajolas_egtaj', 'tavolsag_tervezett_ponttol_m', 'irany_a_ponttol', 'pont_fele_nezett',
  'tervezett_EOV_Y', 'tervezett_EOV_X', 'tervezett_melyseg_m', 'kozmu_lista', 'megjegyzes_lista', 'megjegyzes_terepi', 'kesz', 'meret_kB', 'feltoltve'];
/** v0.5.4 képletvédelem: =, +, @ vagy „-betű” kezdetű szöveg elé aposztróf, hogy az Excel ne képletként nyissa meg. */
const csvSafe = v => /^-/.test(v) ? (/^-\s*\d+([.,]\d+)?\s*$/.test(v) ? v : "'" + v) : /^[=+@\t\r"]/.test(v) ? "'" + v : v;
/** Egy CSV-mező: képletvédelem + idézőjelek közé (a belső " → ""). */
const csvField = v => '"' + csvSafe(String(v ?? '').replace(/[\r\n\t]+/g, ' ')).replace(/"/g, '""') + '"';
function makeCsv(photos) {
  const dec = (v, n) => v == null ? '' : Number(v).toFixed(n).replace('.', ',');
  const lines = photos.map(p => {
    const proj = findProject(p.project), pt = proj?.points.find(x => x.id === p.point) || {}, s = proj ? pstat(proj, p.point) : {};
    const d = derive(p, pt.y, pt.x), t = new Date(p.time);
    return [p.remoteName || p.name, p.point, pt.type || '', fmtDate(t), fmtTime(t), dec(p.lat, 7), dec(p.lon, 7), dec(p.eovY, 2), dec(p.eovX, 2),
      dec(p.acc, 1), p.heading == null ? '' : p.heading, p.heading == null ? '' : compass8(p.heading), dec(d.dist, 1), d.from, d.facing,
      dec(pt.y, 2), dec(pt.x, 2), dec(pt.depth, 1), pt.kozmu || '', pt.note || '', s.note || '', s.done ? 'igen' : 'nem',
      Math.round(p.blob.size / 1024), p.uploaded ? 'igen' : 'nem'].map(csvField).join(';');
  });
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
/** A készítő monogramja a fájlnevekhez (v0.5.3): „Krekk Zoltán” → „KZ”. */
function monogram() {
  return String(S.me?.name || '').normalize('NFD').replace(/[̀-ͯ]/g, '').split(/[\s.\-]+/).filter(Boolean)
    .map(w => w[0].toUpperCase()).join('');
}
/** ZIP-név (v0.5.3): projekt → Tervszám_Projektnév_Monogram, pont → Tervszám_Projektnév_Pont_Monogram. */
const zipBase = (proj, point) => [proj, point, monogram()].filter(Boolean).join('_');
async function zipPhotos(list, base, whole) { // whole: projekt/összes ZIP – letöltés + útmutató (v0.5.3)
  if (!list.length) { toast('Nincs kép'); return; }
  busy(true, 'ZIP készítése…');
  let zip, loose, csv;
  try {
    csv = makeCsv(list);
    const files = list.map(p => ({ name: `${safeName(p.point)}/${p.remoteName || p.name}`, blob: p.blob }));
    files.push({ name: 'adatok.csv', blob: csv });
    zip = new File([await makeZip(files)], `${safeName(base)}.zip`, { type: 'application/zip' });
    // Androidra: a Chrome ZIP-et nem oszt meg, képet és CSV-t igen – ezért a képek külön fájlokként is mehetnek.
    loose = list.map(p => new File([p.blob], p.remoteName || p.name, { type: 'image/jpeg' }))
      .concat(new File([csv], `${safeName(base)}_adatok.csv`, { type: 'text/csv' }));
  } catch (err) { toast(`A ZIP nem készült el [${err.name}: ${err.message}]`, 9000); return; } // v0.5.3: ne akadjon be a „ZIP készítése…”
  finally { busy(false); }
  zipOffer(zip, loose, list.length, whole);
}
/** A kész ZIP felkínálása. A megosztást a böngésző csak friss gombnyomásra engedi, a ZIP készítése után ez
 *  már lejárt – ezért egy ablak jön fel a gombokkal.
 *  iPhone: a ZIP megosztható (Mail csatolmány). Android (Chrome): a canShare igent mond a ZIP-re, de a share
 *  „Permission denied”-del elutasítja (v0.4.5 telefonos próba) – ott a képek + CSV mennek külön csatolmányként,
 *  a ZIP pedig a Letöltésekbe menthető.
 *  v0.5.3: az Android Chrome egy megosztásban legfeljebb 10 fájlt (és kb. 50 MB-ot) enged – fölötte szintén
 *  „Permission denied”. Ezért a külön csatolmányok legfeljebb 10 fájlos részekben mennek, részenként egy gombbal. */
const ZIP_MAIL_MB = 20; // e fölött az e-mail jellemzően nem megy át
const SHARE_MAX_FILES = 10, SHARE_MAX_BYTES = 45 * 1048576;
function shareChunks(files) {
  const out = []; let cur = [], bytes = 0;
  for (const f of files) {
    if (cur.length && (cur.length >= SHARE_MAX_FILES || bytes + f.size > SHARE_MAX_BYTES)) { out.push(cur); cur = []; bytes = 0; }
    cur.push(f); bytes += f.size;
  }
  if (cur.length) out.push(cur);
  return out;
}
/*  v0.5.3: a projekt (és az összes kép) ZIP-je – whole – Androidon csak letölthető, lépésenkénti útmutatóval, hogy egy
 *  levélben menjen; iPhone-on is így, ha a ZIP túl nagy a levélhez, egyébként ott egy gombbal megosztható. */
function zipOffer(file, loose, n, whole) {
  const big = file.size > ZIP_MAIL_MB * 1048576;
  const canZip = isIOS && !(whole && big) && !!navigator.canShare?.({ files: [file] });
  const csvFile = loose[loose.length - 1], chunks = canZip || whole ? [] : shareChunks([csvFile, ...loose.slice(0, -1)]); // a CSV az 1. részbe
  const canLoose = !canZip && !whole && chunks.length && chunks.every(c => !!navigator.canShare?.({ files: c }));
  const guide = `<ol class="zipsteps"><li>Nyomd meg: <b>⬇ ZIP mentése</b> – a fájl a ${isIOS ? '<b>Fájlok</b> app <b>Letöltések</b>' : '<b>Letöltések</b>'} mappájába kerül.</li>
    <li>Nyisd meg a levelezőt, írj <b>új levelet</b> (címzett, tárgy).</li>
    <li>${isIOS ? 'Koppints a levél szövegébe → a billentyűzet feletti sávban a <b>dokumentum / gemkapocs</b> ikon → <b>Letöltések</b>' : '<b>Csatolás</b> (gemkapocs) → <b>Fájlok</b> → <b>Letöltések</b>'} → válaszd ki: <b>${esc(file.name)}</b>.</li>
    <li>Küldd el a levelet.</li></ol>`;
  let d = $('#dlgZip');
  if (!d) { d = document.createElement('dialog'); d.id = 'dlgZip'; document.body.appendChild(d); }
  const label = (c, i) => { const k = c.filter(f => f !== csvFile).length;
    return `📤 Küldés e-mailben${chunks.length > 1 ? ` – ${i + 1}/${chunks.length}. levél` : ''} (${k} kép${c.includes(csvFile) ? ' + CSV' : ''})`; };
  d.innerHTML = `<h2>A ZIP elkészült</h2>
    <p><b>${esc(file.name)}</b><br>${n} kép + adatok.csv · ${fmtMB(file.size)}</p>
    ${big ? `<p class="msg warn">⚠ ${ZIP_MAIL_MB} MB fölött van – e-mailben valószínűleg nem megy át. Jobb, ha a képek feltöltődnek az irodai tárhelyre.</p>` : ''}
    ${canZip ? '<button class="btn" data-z="share">📤 ZIP megosztása (e-mail, …)</button>' : ''}
    ${canLoose && chunks.length > 1 ? `<p class="hint">Az Android egyszerre legfeljebb ${SHARE_MAX_FILES} fájlt enged csatolni, ezért ${chunks.length} levélben megy. Nyomd meg sorban a gombokat.</p>` : ''}
    ${canLoose ? chunks.map((c, i) => `<button class="btn" data-z="loose" data-i="${i}">${label(c, i)}</button>`).join('') : ''}
    <button class="btn${canZip || canLoose ? ' secondary' : ''}" data-z="dl">⬇ ZIP mentése a Letöltések mappába</button>
    ${whole && !canZip ? `<p class="hint"><b>Küldés egy levélben, a ZIP csatolásával:</b></p>${guide}`
      : `${!canZip && !canLoose ? `<p class="msg warn">Ez a böngésző nem enged fájlt megosztani (${navigator.canShare ? 'a fájltípust elutasította' : 'nincs fájlmegosztás'}). Androidon Chrome-ból telepített appal működik.</p>` : ''}
    ${canZip ? '' : '<p class="hint">A ZIP-et a böngésző nem tudja közvetlenül megosztani. Mentés után a levelezőben: <b>Csatolás → Fájlok → Letöltések</b> → a ZIP fájl.</p>'}`}
    <button class="btn secondary" data-z="close">Bezárás</button>`;
  const share = async (files, btn) => {
    try {
      await navigator.share({ files });
      if (btn && chunks.length > 1) { btn.classList.add('secondary'); btn.textContent = '✓ ' + btn.textContent.replace(/^📤 /, ''); }
      else d.close();
    } catch (err) {
      if (err.name === 'AbortError') return;
      // v0.5.3: a pontos hibaszöveg is látszik, hogy a terepi hibabejelentésből kiderüljön az ok
      toast((err.name === 'NotAllowedError' ? 'A telefon ezt nem engedi megosztani – mentsd a ZIP-et a Letöltésekbe, és onnan csatold.'
        : 'A megosztás nem sikerült.') + ` [${err.name}: ${err.message}]`, 9000);
    }
  };
  d.onclick = async e => {
    const b = e.target.closest('[data-z]'), z = b?.dataset.z;
    if (z === 'share') await share([file]);
    else if (z === 'loose') await share(chunks[+b.dataset.i], b);
    else if (z === 'dl') { download(file, file.name); toast('A ZIP a Letöltések mappába került', 4000); d.close(); }
    else if (z === 'close') d.close();
  };
  d.showModal();
}

/** Képek mentése a telefon galériájába. Webes app ezt csak gombnyomásra teheti meg:
 *  iPhone-on a Megosztás lap nyílik („Mentés a Fotókba” / „Kép mentése”), máshol letöltés (Galéria → Download album). */
const isIOS = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
async function saveToGallery(list) {
  if (!list.length) { toast('Nincs kép'); return; }
  const files = list.map(p => new File([p.blob], p.remoteName || p.name, { type: 'image/jpeg', lastModified: Date.parse(p.time) || Date.now() }));
  if (isIOS && navigator.canShare?.({ files })) {
    try { await navigator.share({ files }); }
    catch (e) { if (e.name === 'AbortError') return; toast('A mentés nem sikerült: ' + e.message, 5000); return; }
  } else {
    for (let i = 0; i < files.length; i++) { download(files[i], files[i].name); if (i < files.length - 1) await new Promise(r => setTimeout(r, 400)); }
    toast(`${files.length} kép letöltve – a Galéria „Download” albumában találod`, 4500);
  }
  for (const p of list) if (!p.gallery) { p.gallery = true; await photoPatch(p.id, { gallery: true }); }
  render();
}

// ================= Állapot =================
const S = {
  settings: { maxPx: 2048, targetKB: 500, watermark: true, autoUpload: true, code: '', sort: 'id', theme: 'light' },
  authBad: false, // v0.5.4: a szerver elutasította a kódot – automatikusan nem próbálkozik újra, csak gombnyomásra
  projects: [],   // { name, tervszam, munka, source: 'server'|'manual', closed, team, error, points:[...], status:{jel:{...}} }
  queue: [],      // szerverre váró jelölések: { qid, project, tervszam, munka, point, kind: 'done'|'note'|'newpoint', value, data, at }
  me: null,       // { name, team }
  lastSync: 0, lastFetch: 0, syncErr: '', progress: null, filter: 'all', search: '',
  changes: [],    // v0.4.7: lista-változások (értesítő sáv): { at, project, isNew, n, added:[], removed:[], moved:[], changed:[], seen }
  marks: {},      // v0.4.7: ÚJ / ÚJ HELY / MÓDOSULT jelölés a pontokon: { 'projekt|jel': { k: 'new'|'moved'|'mod', at } }
};
const MARK_DAYS = 3; // ennyi napig látszik a pontokon az ÚJ / MÓDOSULT jelölés
const findProject = name => S.projects.find(p => p.name === name);
const saveProjects = () => kvSet('projects', S.projects);
const saveQueue = () => kvSet('queue', S.queue);
/** Egy pont állapota (szerver + a még el nem küldött saját jelölések). */
function pstat(proj, id) {
  const s = { ...(proj.status?.[id] || {}) };
  if (S.queue.some(q => q.project === proj.name && q.point === id)) s.pending = true;
  return s;
}
function applyLocal(proj, q) {
  const s = proj.status[q.point] || (proj.status[q.point] = {}), me = S.me?.name || 'én';
  if (q.kind === 'done') Object.assign(s, { done: !!q.value, doneBy: me, doneAt: q.at });
  if (q.kind === 'note') Object.assign(s, { note: q.value, noteBy: me, noteAt: q.at });
}
async function enqueue(proj, point, kind, value, data) {
  const q = { qid: newUuid(), project: proj.name, tervszam: proj.tervszam || '', munka: proj.munka || '', point, kind, value, data, at: new Date().toISOString() };
  if (proj.szemle) q.szemle = proj.szemle; // v0.5.4: a szerver a szemle mappájába teszi
  // ugyanarra a pontra és fajtára csak a legutóbbi jelölés marad
  if (kind !== 'newpoint' && kind !== 'szemle') S.queue = S.queue.filter(x => !(x.project === q.project && x.point === point && x.kind === kind));
  S.queue.push(q); applyLocal(proj, q);
  await saveQueue(); await saveProjects();
  sync();
}
/** Fotók száma pontonként: { pkey: { n, unsent, bytes } } */
async function photoCounts() {
  const out = {};
  for (const p of await photosAll()) {
    const c = out[p.pkey] || (out[p.pkey] = { n: 0, unsent: 0, bytes: 0 });
    c.n++; if (!p.uploaded) { c.unsent++; c.bytes += p.blob.size; }
  }
  return out;
}

// ================= Hálózat, szinkron =================
// v0.5.4: a feltöltési cím rögzített (a Beállításokból kikerült; egy korábban tárolt egyéni címet az app figyelmen kívül hagy)
const uploadUrl = () => APP_CONFIG.uploadUrl;
function newUuid() {
  if (crypto.randomUUID) return crypto.randomUUID();
  return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
}
const blobToB64 = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = () => rej(r.error); r.readAsDataURL(b); });
async function postJson(body, code = S.settings.code) {
  let r;
  const err = (msg, kind) => Object.assign(new Error(msg), kind ? { [kind]: true } : {});
  try { r = await fetch(uploadUrl(), { method: 'POST', body: JSON.stringify({ ...body, code }) }); } // text/plain: nincs CORS-előkérés
  catch { throw err('Nem érhető el a szerver (nincs internet?).', 'net'); }
  if (!r.ok) throw err(`Szerverhiba (${r.status})`, 'net');
  let j; try { j = await r.json(); } catch { throw err('Érvénytelen válasz a szervertől – próbáld újra később.', 'net'); }
  if (!j.ok) {
    if (j.auth && code === S.settings.code) S.authBad = true;
    throw err(j.error || 'Ismeretlen hiba', j.auth ? 'auth' : null);
  }
  if (code === S.settings.code) S.authBad = false;
  return j;
}

let syncP = null, syncAgain = false;
/** Szinkron: jelölések elküldése → képek feltöltése (ha be van kapcsolva) → projektek frissítése. */
function sync(opts = {}) {
  if (syncP) {
    // v0.5.1: az új kép nem várja meg a futó kör végét (pl. a projektlista letöltését) – a feltöltés azonnal indul
    if (opts.upload ?? S.settings.autoUpload) kickUpload();
    syncAgain = { ...(syncAgain || {}), ...opts }; return syncP;
  }
  syncP = doSync(opts).finally(() => {
    syncP = null;
    if (syncAgain) { const o = syncAgain; syncAgain = false; sync(o); }
  });
  return syncP;
}
async function doSync({ upload = S.settings.autoUpload, only = null, manual = false } = {}) {
  if (!S.settings.code) return;
  if (S.authBad && !manual) return; // elutasított kód: csak a Frissítés gomb (vagy új kód) próbálja újra
  if (!navigator.onLine) { S.syncErr = 'Nincs internet – a képek és jelölések a telefonon várnak.'; refresh(); if (manual) toast('Nincs internet'); return; }
  setNet('sync');
  let up = null;
  try {
    await flushQueue();
    if (upload) up = await uploadRun(only);
    // A CSV-t és a Haladás lapot a szerver 5 percenként magától írja; a Frissítés gomb azonnal kiíratja.
    if (manual) await postJson({ action: 'finish' });
    // Fotózás közben (az utolsó 2 percben kép ment fel) a projektlistát legfeljebb 5 percenként kérjük le.
    const busyShooting = !manual && Date.now() - lastUpAt < 120e3;
    if (!busyShooting || Date.now() - S.lastFetch > 5 * 60e3) { await fetchProjects(); S.lastFetch = Date.now(); }
    await szemleCleanup();
    S.lastSync = Date.now(); S.syncErr = up && up.failed ? `${up.failed} kép feltöltése nem sikerült: ${up.lastErr}` : '';
    kvSet('lastSync', S.lastSync);
    if (manual) toast(up && up.done ? `${up.done} kép feltöltve ✓` : 'Frissítve ✓');
  } catch (e) {
    S.syncErr = e.message;
    if (manual || e.auth) toast(e.message, 5000);
  } finally {
    S.progress = null; setNet(); refresh();
  }
}
async function flushQueue() {
  if (!S.queue.length) return;
  const batch = S.queue.slice();
  await postJson({ action: 'update', changes: batch, fast: true });
  const sent = new Set(batch.map(q => q.qid));
  S.queue = S.queue.filter(q => !sent.has(q.qid));
  await saveQueue();
}
/* v0.5.1: egyszerre egy feltöltési kör fut (upRun). Ha közben új kép készül, a futó kör felveszi (upMore),
   ha pedig épp nincs kör (a szinkron a listát tölti le), a kickUpload azonnal indít egyet. */
let upRun = null, upMore = false, upWake = null, lastUpAt = 0;
function uploadRun(only) {
  if (upRun) { upMore = true; if (upWake) upWake(); return upRun; }
  upRun = uploadPending(only).finally(() => { upRun = null; });
  return upRun;
}
function kickUpload() {
  if (!S.settings.code || !navigator.onLine || S.authBad) return;
  const running = !!upRun;
  const p = uploadRun();
  if (running) return; // a futó kör felveszi az új képet
  p.then(up => { if (up.failed) S.syncErr = `${up.failed} kép feltöltése nem sikerült: ${up.lastErr}`; })
    .catch(e => { S.syncErr = e.message; if (e.auth) toast(e.message, 5000); refresh(); })
    .finally(() => { if (!upRun && !syncP) { S.progress = null; showProgress(); } });
}
/** A feltöltött kép csempéjén azonnal „✓ fent” jelenik meg (nem csak a szinkron végén). */
function markUploaded(id) {
  const img = document.querySelector(`#photos img[data-view="${CSS.escape(String(id))}"]`);
  const tag = img && img.parentElement.querySelector('.tag');
  if (tag) { tag.className = 'tag ok'; tag.textContent = '✓ fent'; }
  const b = document.querySelector('#tabbar [data-tab="upload"] .bdg');
  if (b) { const n = (parseInt(b.textContent, 10) || 0) - 1; if (n > 0) b.textContent = n; else b.remove(); }
  if (route.s === 'upload') { clearTimeout(markUploaded.t); markUploaded.t = setTimeout(refresh, 800); }
}
async function uploadPending(only) {
  const cmp = (a, b) => a.project.localeCompare(b.project) || a.point.localeCompare(b.point, 'hu', { numeric: true }) || a.seq - b.seq;
  const list = [], taken = new Set(), running = new Set();
  let done = 0, failed = 0, lastErr = '', next = 0, fatal = null;
  // Egyszerre legfeljebb UPLOAD_PARALLEL kép megy (a szerver a lassú fájlmentést párhuzamosan végzi).
  const one = async p => {
    const proj = findProject(p.project) || {}, pt = proj.points?.find(x => x.id === p.point) || {};
    try {
      const j = await postJson({ action: 'upload', fast: true, project: p.project, tervszam: proj.tervszam || '', munka: proj.munka || '', szemle: proj.szemle,
        point: p.point, name: p.name, uuid: p.uuid, data: await blobToB64(p.blob),
        meta: { time: p.time, lat: p.lat, lon: p.lon, acc: p.acc, eovY: p.eovY, eovX: p.eovX, heading: p.heading,
          type: pt.type || '', py: pt.y ?? null, px: pt.x ?? null, depth: pt.depth ?? null, listNote: pt.note || '', listKozmu: pt.kozmu || '' } });
      await photoPatch(p.id, { uploaded: true, remoteName: j.name, uploadedAt: new Date().toISOString(), err: '' }); done++;
      lastUpAt = Date.now(); markUploaded(p.id);
    } catch (e) {
      if (e.net || e.auth) { fatal = fatal || e; return; } // értelmetlen folytatni: a többi szál is leáll
      await photoPatch(p.id, { err: e.message }); failed++; lastErr = e.message;
    }
    S.progress = { i: done + failed, n: list.length }; showProgress();
  };
  const worker = async () => { while (!fatal && next < list.length) await one(list[next++]); };
  // a még fel nem töltött képek felvétele a listára, és szabad szálak indítása
  const fill = async () => {
    upMore = false;
    const add = (await photosAll()).filter(p => !p.uploaded && !taken.has(p.id) && (!only || p.project === only)).sort(cmp);
    add.forEach(p => taken.add(p.id)); list.push(...add);
    let need = list.length - next; // a még el nem kezdett képek – a futó szálak a sajátjukkal foglaltak
    while (!fatal && running.size < UPLOAD_PARALLEL && need-- > 0) {
      const w = worker().finally(() => running.delete(w)); running.add(w);
    }
    S.progress = { i: done + failed, n: list.length }; showProgress();
  };
  try {
    await fill();
    while (running.size || (upMore && !fatal)) {
      if (upMore && !fatal) { await fill(); continue; }
      await Promise.race([...running, new Promise(r => { upWake = r; })]);
      upWake = null;
    }
  } finally { upWake = null; }
  if (fatal) throw fatal;
  return { done, failed, lastErr };
}
async function fetchProjects() {
  const j = await postJson({ action: 'projects' });
  S.me = { name: j.name || '', team: j.team || '', warning: j.warning || '', admin: !!j.admin, szemle: !!j.szemle };
  await kvSet('me', S.me);
  await mergeProjects(j.projects || []);
}

// ================= Gyors szemle (v0.5.4) =================
/* A szemle a telefonon egy saját „projekt” (source: 'szemle'), egy „Általános” ponttal. A szerver az első
   jelölésnél / képnél veszi nyilvántartásba (_Szemlék/<dátum>_<helyszín>). Ha minden képe fent van és nincs váró
   jelölés, 10 nap múlva magától eltűnik a telefonról; a „Szemle lezárása” gomb azonnal eltávolítja. */
const SZEMLE_DAYS = 10, SZEMLE_POINT = 'Általános';
const isSzemle = p => p?.source === 'szemle';
const pTitle = p => isSzemle(p) ? `Szemle: ${p.szemle.helyszin}` : p.name;
async function createSzemle(helyszin, note) {
  const fix = freshFix(), e = fix ? EOV(fix.lat, fix.lon) : null, now = new Date();
  const day = now.toLocaleDateString('sv-SE'); // ÉÉÉÉ-HH-NN
  const safe = helyszin.replace(/[\\/:*?"<>|]/g, '_').trim();
  let name = `Szemle_${day}_${safe}`;
  for (let n = 2; findProject(name); n++) name = `Szemle_${day}_${safe}_${n}`;
  const sz = { id: newUuid(), helyszin, note, at: now.toISOString(), by: S.me?.name || '',
    eovY: e ? Math.round(e.y * 100) / 100 : null, eovX: e ? Math.round(e.x * 100) / 100 : null };
  const p = { name, tervszam: '', munka: name, source: 'szemle', closed: false, szemle: sz, status: {},
    points: [{ id: SZEMLE_POINT, type: 'szemle', y: sz.eovY, x: sz.eovX, depth: null, note, field: true, local: true }] };
  S.projects.push(p);
  await enqueue(p, SZEMLE_POINT, 'szemle', null, null); // nyilvántartásba vétel (kép nélkül is)
  return p;
}
/** A 10 napja teljesen feltöltött szemlék eltávolítása (a feltöltött képekkel együtt). */
async function szemleCleanup() {
  const list = S.projects.filter(isSzemle);
  if (!list.length) return;
  const counts = await photoCounts(), now = Date.now();
  let changed = false;
  for (const p of list) {
    const unsent = p.points.some(pt => counts[pk(p.name, pt.id)]?.unsent) || S.queue.some(q => q.project === p.name);
    if (unsent) { if (p.allUpAt) { delete p.allUpAt; changed = true; } continue; }
    if (!p.allUpAt) { p.allUpAt = now; changed = true; continue; }
    if (now - p.allUpAt > SZEMLE_DAYS * 864e5) { await dropPhotos(p.name); S.projects = S.projects.filter(x => x !== p); changed = true; }
  }
  if (changed) await saveProjects();
}
async function saveSzemle() {
  const h = $('#szHely').value.trim();
  if (!h) { $('#szHely').focus(); return; }
  const p = await createSzemle(h, $('#szNote').value.trim());
  $('#dlgSzemle').close();
  toast('Szemle elindítva');
  go({ s: 'point', p: p.name, id: SZEMLE_POINT });
}
/** A szerver listáinak beépítése. A helyi, még fel nem töltött munka soha nem vész el. */
async function mergeProjects(list) {
  const counts = await photoCounts(), seen = new Set();
  const unsentOf = (proj, id) => counts[pk(proj, id)]?.unsent || 0;
  // Első belépéskor (még nincs szerveres projekt a telefonon) nincs értesítés – minden „új” lenne.
  const notify = S.projects.some(p => p.source === 'server'), found = [];
  for (const sp of list) {
    seen.add(sp.name);
    let lp = findProject(sp.name);
    if (sp.closed) { if (lp) lp.closed = true; continue; }
    if (notify) { const ch = listDiff(lp, sp); if (ch) found.push(ch); }
    if (!lp) { lp = { name: sp.name, points: [], status: {} }; S.projects.push(lp); }
    Object.assign(lp, { source: 'server', closed: false, tervszam: sp.tervszam, munka: sp.munka, team: sp.team, error: sp.error || '' });
    const ids = new Set(sp.points.map(p => p.id));
    const keep = lp.points.filter(p => !ids.has(p.id) && (p.local || unsentOf(lp.name, p.id)))
      .map(p => ({ ...p, removed: !p.local }));
    for (const p of lp.points) if (!ids.has(p.id) && !p.local && !unsentOf(lp.name, p.id)) await dropPhotos(lp.name, p.id);
    lp.points = [...sp.points, ...keep];
    lp.status = sp.status || {};
    S.queue.filter(q => q.project === lp.name).forEach(q => applyLocal(lp, q));
  }
  // a szerverről eltűnt (lezárt vagy visszavont) projektek: csak a képeik feltöltése után tűnnek el
  for (const lp of S.projects) if (lp.source === 'server' && !seen.has(lp.name)) lp.closed = true;
  for (const lp of [...S.projects]) {
    if (!lp.closed) continue;
    const waiting = lp.points.some(p => unsentOf(lp.name, p.id)) || S.queue.some(q => q.project === lp.name);
    if (!waiting) { await dropPhotos(lp.name); S.projects = S.projects.filter(x => x !== lp); }
  }
  await saveProjects();
  await noteChanges(found);
}
/** Mi változott egy projekt listájában az előző letöltéshez képest (új projekt / új, törölt, áthelyezett, módosult pont). */
function listDiff(lp, sp) {
  if (!lp) return { project: sp.name, isNew: true, n: sp.points.length, added: [], removed: [], moved: [], changed: [] };
  if (lp.source !== 'server') return null;
  const old = new Map(lp.points.filter(p => !p.local && !p.removed).map(p => [p.id, p]));
  const mine = new Set(lp.points.filter(p => p.local).map(p => p.id)); // a saját terepi pontom visszajön a szerverről – nem új
  const ch = { project: sp.name, isNew: false, added: [], removed: [], moved: [], changed: [], fields: {} };
  const far = (a, b) => (a == null) !== (b == null) || (a != null && Math.abs(a - b) > 0.05);
  for (const np of sp.points) {
    const o = old.get(np.id);
    if (!o) { if (!mine.has(np.id)) ch.added.push(np.id); continue; }
    old.delete(np.id);
    // v0.5.3: pontosan mely adatok változtak (a pont képernyőn ezek látszanak és ki vannak emelve)
    const f = [far(o.y, np.y) || far(o.x, np.x) ? 'EOV' : '', (o.depth ?? null) !== (np.depth ?? null) ? 'mélység' : '',
      (o.kozmu || '') !== (np.kozmu || '') ? 'közmű' : '', (o.note || '') !== (np.note || '') ? 'megjegyzés' : '',
      (o.type || '') !== (np.type || '') ? 'típus' : ''].filter(Boolean);
    if (!f.length) continue;
    ch.fields[np.id] = f;
    (f.includes('EOV') ? ch.moved : ch.changed).push(np.id);
  }
  ch.removed = [...old.keys()];
  return ch.added.length || ch.removed.length || ch.moved.length || ch.changed.length ? ch : null;
}
async function noteChanges(found) {
  const now = Date.now(), old = now - 7 * 864e5;
  S.changes = S.changes.filter(c => c.at > old || !c.seen);
  for (const k in S.marks) if (now - S.marks[k].at > MARK_DAYS * 864e5) delete S.marks[k];
  for (const c of found) {
    S.changes.push({ ...c, at: now, seen: false });
    c.added.forEach(id => { S.marks[c.project + '|' + id] = { k: 'new', f: [], at: now }; });
    [...c.moved, ...c.changed].forEach(id => { // a még élő korábbi jelzés mezőit megtartjuk (pl. előbb közmű, aztán EOV)
      const key = c.project + '|' + id, prev = markInfoKey(key), f = [...new Set([...(prev?.f || []), ...(c.fields?.[id] || [])])];
      if (prev?.k === 'new') { S.marks[key] = { ...prev, at: now }; return; }
      S.marks[key] = { k: f.includes('EOV') || c.moved.includes(id) ? 'moved' : 'mod', f, at: now };
    });
  }
  await kvSet('changes', S.changes); await kvSet('marks', S.marks);
  if (found.length) toast('🔔 Változás a feltáráslistákban – részletek a Projektek oldalon', 4500);
}
const markInfoKey = key => { const m = S.marks[key]; if (!m || Date.now() - m.at >= MARK_DAYS * 864e5) return null;
  return { k: m.k, at: m.at, f: m.f || (m.k === 'moved' ? ['EOV'] : []) }; }; // régi (v0.5.3 előtti) jelzés: mezők nélkül
const markInfo = (proj, id) => markInfoKey(proj + '|' + id);
const markOf = (proj, id) => markInfo(proj, id)?.k || '';
/** A pont képernyő értesítője: csak a ténylegesen módosult adatok. */
function markText(m) {
  if (m.k === 'new') return 'Új pont a listában.';
  const f = m.f.filter(x => x !== 'EOV' && x !== 'típus');
  if (m.k === 'moved' && !f.length) return 'Az iroda módosította ennek a pontnak a koordinátáját (EOV) – a nyíl már az új helyre mutat.';
  if (!m.f.length) return 'Az iroda módosította ennek a pontnak az adatait.';
  return `Az iroda módosította ennek a pontnak az adatait (${m.f.filter(x => x !== 'típus').join(', ') || 'típus'})`
    + (m.f.includes('EOV') ? ' – a nyíl már az új helyre mutat.' : '.');
}
const unseenChanges = () => S.changes.filter(c => !c.seen);
/** Az értesítő sáv a Projektek oldal tetején: projektenként mi változott. */
function changesBox() {
  const list = unseenChanges();
  if (!list.length) return '';
  const ids = a => a.slice(0, 5).map(esc).join(', ') + (a.length > 5 ? ` és még ${a.length - 5}` : '');
  const lines = list.map(c => {
    if (c.isNew) return `<li><b>Új projekt:</b> ${esc(c.project)} (${c.n} pont)</li>`;
    const parts = [c.added.length && `${c.added.length} új pont (${ids(c.added)})`, c.removed.length && `${c.removed.length} pont törölve (${ids(c.removed)})`,
      c.moved.length && `új EOV: ${ids(c.moved)}`, c.changed.length && `módosult adat: ${ids(c.changed)}`].filter(Boolean);
    return `<li><b>${esc(c.project)}:</b> ${parts.join('; ')}</li>`;
  });
  return `<div class="msg info changes"><p>🔔 Változás a feltáráslistákban</p><ul>${lines.join('')}</ul>
    <button class="btn small secondary" data-act="changes-seen">Rendben, láttam</button></div>`;
}
async function dropPhotos(proj, point) {
  const list = point ? await photosOf(proj, point) : await photosOfProject(proj);
  for (const p of list) if (p.uploaded) await photoDel(p.id);
}

// ================= UI alapok =================
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function toast(msg, ms = 2500) { const t = $('#toast'); t.textContent = msg; t.classList.add('on'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('on'), ms); }
function busy(on, msg = 'Feldolgozás…') { $('#busy').hidden = !on; $('#busy div').textContent = msg; }
function setNet(state) {
  const n = $('#net');
  n.className = 'net ' + (state === 'sync' ? 'sync' : navigator.onLine ? 'on' : 'off');
  n.title = state === 'sync' ? 'Szinkronizálás…' : navigator.onLine ? 'Online' : 'Nincs internet';
}
function showProgress() {
  const el = $('#progress');
  if (el) el.textContent = S.progress ? `Feltöltés folyamatban: ${S.progress.i} / ${S.progress.n}` : '';
}
const ICON = {
  projects: '<svg viewBox="0 0 24 24"><path d="M3 6.5A1.5 1.5 0 0 1 4.5 5H10l2 2h7.5A1.5 1.5 0 0 1 21 8.5v9a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z"/></svg>',
  upload: '<svg viewBox="0 0 24 24"><path d="M12 3l6 6h-4v6h-4V9H6zM4 17h16v3H4z"/></svg>',
  help: '<svg viewBox="0 0 24 24"><path d="M12 2a10 10 0 1 0 0 20 10 10 0 0 0 0-20zm1 16h-2v-2h2zm2.1-7.7l-.9.9c-.8.8-1.2 1.4-1.2 2.8h-2v-.5c0-1.1.4-2.1 1.2-2.8l1.2-1.3c.4-.3.6-.8.6-1.4a2 2 0 0 0-4 0H8a4 4 0 1 1 8 0c0 .9-.4 1.7-.9 2.3z"/></svg>',
};

// ================= Menü (konfigurációs lista – itt rendezhető át vagy bővíthető) =================
const MENU = [
  { id: 'projects', label: 'Projektek', icon: ICON.projects, screens: ['projects', 'project', 'point'], badge: () => unseenChanges().length },
  { id: 'upload', label: 'Feltöltés', icon: ICON.upload, screens: ['upload'], badge: c => c.unsentTotal },
  { id: 'help', label: 'Súgó', icon: ICON.help, screens: ['help', 'settings'] },
];

// ================= Navigáció =================
let route = { s: 'projects' }, renderSeq = 0, dirty = false, urls = [];
function go(r, push = true) {
  if (push) history.pushState(r, ''); else history.replaceState(r, '');
  route = r; dirty = false; render().then(() => window.scrollTo(0, 0));
}
/** GPS kell: a feltárás képernyőn, és a projektlistán, ha távolság szerint rendez. */
const needGps = () => route.s === 'point' || (route.s === 'project' && nearSort());
/** Távolság szerinti rendezésnél a lista 3 mp-enként frissül (csak ha változott, és nem épp koppintás közben). */
let lastTouch = 0, plistHtml = '';
async function plistUpdate() {
  const p = curProject(), ul = $('#plist');
  if (!p || !ul || Date.now() - lastTouch < 1500) return;
  const html = pointRows(p, await photoCounts());
  if (html !== plistHtml && $('#plist') === ul) { plistHtml = html; ul.innerHTML = html; }
}
/** Háttérfrissítés: ha a felhasználó éppen gépel, a képernyő csak utána frissül. */
function refresh() {
  const a = document.activeElement;
  if (a && $('#view').contains(a) && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName)) { dirty = true; return; }
  if ($('#dlgNew').open || $('#dlgSzemle').open) { dirty = true; return; }
  render();
}
async function render() {
  const seq = ++renderSeq;
  const counts = await photoCounts();
  counts.unsentTotal = Object.values(counts).reduce((s, c) => s + (c.unsent || 0), 0);
  const scr = (SCREENS[route.s] || SCREENS.projects)(route, counts);
  if (seq !== renderSeq) return;
  urls.forEach(u => URL.revokeObjectURL(u)); urls = [];
  $('#title').textContent = scr.title; $('#sub').textContent = scr.sub || '';
  $('#btnBack').hidden = !scr.back; $('#logo').hidden = !!scr.back;
  $('#view').innerHTML = scr.html; plistHtml = '';
  $('#tabbar').innerHTML = MENU.map(m => {
    const b = m.badge ? m.badge(counts) : 0;
    return `<button data-tab="${m.id}" class="${m.screens.includes(route.s) ? 'on' : ''}">${m.icon}<span>${esc(m.label)}</span>${b ? `<b class="bdg">${b}</b>` : ''}</button>`;
  }).join('');
  if (needGps()) startGps(); else stopGps();
  if (scr.after) await scr.after();
  showProgress(); liveUpdate();
}

// ================= Képernyők =================
const SCREENS = {};

SCREENS.projects = (r, counts) => {
  if (!S.settings.code) return { title: 'TerraSnap', sub: 'Belépés', html: `
    <div class="card">
      <h2>Belépés</h2>
      <p>Írd be az irodától kapott <b>személyes kódot</b>. Elég egyszer: a telefon megjegyzi.</p>
      <label class="fld">Hozzáférési kód<input id="loginCode" type="password" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="••••-••••"></label>
      <label class="row"><input type="checkbox" data-act="show-code" data-for="loginCode"> Kód megjelenítése</label>
      <button class="btn" data-act="login">Belépés</button>
    </div>
    ${SHOW_IMPORT ? `<p class="hint">Internet nélkül is dolgozhatsz: a feltáráslista kézzel is betölthető (CSV vagy Excel).</p>
    <button class="btn secondary" data-act="import">Lista betöltése kézzel</button>` : ''}
    ${S.projects.length ? projectCards(counts) : ''}` };
  const me = S.me, hasProj = S.projects.some(p => !isSzemle(p)), szl = S.projects.filter(isSzemle);
  return { title: 'Projektek', sub: me ? me.name + (me.admin ? ' · Admin' : '') : '', html: `
    ${me?.warning ? `<p class="msg bad">${esc(me.warning)}</p>` : ''}
    ${S.authBad ? '<p class="msg bad">A szerver nem fogadja el a kódodat (hibás vagy letiltott). Szólj az irodának, vagy írd be az új kódot a Beállításokban (⚙).</p>' : ''}
    ${changesBox()}
    ${syncLine()}
    ${me?.szemle ? '<button class="btn secondary" data-act="szemle-new">🔎 Gyors szemle (tervszám nélkül)</button>' : ''}
    ${szl.length ? `<h2 class="sect">Helyszíni szemlék</h2>${szemleCards(szl, counts)}` : ''}
    ${hasProj ? `${szl.length ? '<h2 class="sect">Projektek</h2>' : ''}${projectCards(counts)}` : `<div class="card empty"><p><b>Nincs projekted.</b></p><p class="hint">Az iroda a Projektek lapon osztja ki a listákat a csapatodnak.${SHOW_IMPORT ? ' Ha nincs internet, a listát kézzel is betöltheted.' : ''}</p></div>`}
    ${SHOW_IMPORT ? '<button class="btn secondary" data-act="import">Lista betöltése kézzel (CSV / Excel)</button>' : ''}` };
};
function szemleCards(list, counts) {
  return `<ul class="cards">${[...list].sort((a, b) => b.szemle.at.localeCompare(a.szemle.at)).map(p => {
    let n = 0, waiting = 0;
    for (const pt of p.points) { const c = counts[pk(p.name, pt.id)]; n += c?.n || 0; waiting += c?.unsent || 0; }
    const left = p.allUpAt ? Math.max(1, Math.ceil((p.allUpAt + SZEMLE_DAYS * 864e5 - Date.now()) / 864e5)) : null;
    return `<li><button class="pcard szcard" data-act="open-project" data-p="${esc(p.name)}">
      <span class="pname">🔎 ${esc(p.szemle.helyszin)}</span>
      <span class="pmeta">${fmtWhen(p.szemle.at)} · ${p.points.length} pont · ${n} kép</span>
      <span class="chips">${waiting ? `<em class="chip warn">⇪ ${waiting} kép vár</em>` : n ? '<em class="chip ok">✓ minden kép fent</em>' : ''}${left ? `<em class="chip">${left} nap múlva eltűnik</em>` : ''}</span>
    </button></li>`;
  }).join('')}</ul>`;
}
/** v0.5.4: kész-e a pont – a saját jelölés, vagy (Adminnál) egy másik csapaté. */
const isDone = s => !!(s.done || s.others?.done);
/** v0.5.3: a kézi listabetöltés (CSV / Excel) rejtve – a kód megmaradt, true-ra állítva visszajön (gombok + súgó). */
const SHOW_IMPORT = false;
function syncLine() {
  const t = S.lastSync ? `Frissítve: ${fmtWhen(new Date(S.lastSync).toISOString())}` : 'Még nem volt frissítés';
  return `<div class="syncline"><span>${navigator.onLine ? '' : '<b>Nincs internet</b> · '}${t}${S.queue.length ? ` · ${S.queue.length} jelölés vár` : ''}</span>
    <button class="btn small secondary" data-act="sync">↻ Frissítés</button></div>
    ${S.syncErr ? `<p class="msg warn">${esc(S.syncErr)}</p>` : ''}`;
}
/** v0.4.7: a projekt gombján a még nem kész pontok típusonként (leggyakoribb elöl); a kész pontok kiesnek,
 *  a teljesen kész típus eltűnik. A „fúrás” és „Fúrás” egy típus; a listából törölt pont nem számít. */
function typeSummary(p) {
  const by = {};
  for (const pt of p.points) {
    if (pt.removed || isDone(pstat(p, pt.id))) continue;
    const t = String(pt.type || '').trim(), k = t.toLowerCase() || '—';
    (by[k] || (by[k] = { name: t ? t[0].toUpperCase() + t.slice(1) : '', n: 0 })).n++;
  }
  const list = Object.values(by).sort((a, b) => !a.name - !b.name || b.n - a.n || a.name.localeCompare(b.name, 'hu'));
  if (!list.length) return p.points.length ? '<span class="ok">✓ Minden pont kész</span>' : 'nincs pont a listában';
  return list.map(x => x.name ? `<b>${esc(x.name)}</b> ${x.n}` : `típus nélkül ${x.n}`).join(' · ');
}
function projectCards(counts) {
  const list = S.projects.filter(p => !isSzemle(p)).sort((a, b) => (a.closed - b.closed) || a.name.localeCompare(b.name, 'hu', { numeric: true }));
  return `<ul class="cards">${list.map(p => {
    let done = 0, own = 0, shot = 0, waiting = 0;
    for (const pt of p.points) {
      const s = pstat(p, pt.id), c = counts[pk(p.name, pt.id)];
      if (isDone(s)) { done++; if (s.done) own++; } // v0.5.4 Admin: a többi csapat jelölése is számít
      if (s.photos || s.others?.photos || c?.n) shot++;
      waiting += c?.unsent || 0;
    }
    const total = p.points.length, pct = total ? Math.round(done / total * 100) : 0, pOwn = total ? Math.round(own / total * 100) : 0;
    return `<li><button class="pcard" data-act="open-project" data-p="${esc(p.name)}">
      <span class="pname">${esc(p.name)}</span>
      <span class="pmeta">${typeSummary(p)}</span>
      <span class="pbar"><i style="width:${pOwn}%"></i>${pct > pOwn ? `<i class="oth" style="width:${pct - pOwn}%"></i>` : ''}</span>
      <span class="pnums"><b>${done} / ${total}</b> kész · ${shot} lefotózva</span>
      <span class="chips">${unseenChanges().some(c => c.project === p.name) ? '<em class="chip new">🔔 változott</em>' : ''}${waiting ? `<em class="chip warn">⇪ ${waiting} kép vár</em>` : ''}${p.closed ? '<em class="chip bad">LEZÁRT – a feltöltés után eltűnik</em>' : ''}${p.error ? `<em class="chip bad">${esc(p.error)}</em>` : ''}</span>
    </button></li>`;
  }).join('')}</ul>`;
}

SCREENS.project = (r, counts) => {
  const p = findProject(r.p);
  if (!p) return SCREENS.projects(r, counts);
  const f = S.filter, sz = isSzemle(p);
  const sub = sz ? `helyszíni szemle · ${fmtWhen(p.szemle.at)}` : p.source === 'manual' ? 'kézzel betöltött lista' : S.me?.admin ? 'Admin nézet: minden csapat jelölése' : '';
  return { title: pTitle(p), sub, back: true, html: `
    ${p.closed ? '<p class="msg bad">A projektet az iroda lezárta. A még fel nem töltött képeket töltsd fel; utána eltűnik a telefonról.</p>' : ''}
    ${p.error ? `<p class="msg bad">${esc(p.error)}</p>` : ''}
    ${sz && p.szemle.note ? `<div class="card info"><p class="note">${esc(p.szemle.note)}</p></div>` : ''}
    <div class="searchrow">
      <input id="search" type="search" placeholder="Keresés jelre, típusra…" value="${esc(S.search)}" autocomplete="off" data-input="search">
      ${p.closed ? '' : '<button class="btn small" data-act="new-point" aria-label="Új pont felvétele">＋ Új</button>'}
    </div>
    ${sz ? '' : `<div class="seg">${[['all', 'Mind'], ['todo', 'Hátravan'], ['done', 'Kész']].map(([k, l]) => `<button data-act="filter" data-f="${k}" class="${f === k ? 'on' : ''}">${l}</button>`).join('')}</div>`}
    <div class="seg">${[['id', 'Jel szerint'], ['near', '📍 Legközelebb']].map(([k, l]) => `<button data-act="sort" data-o="${k}" class="${S.settings.sort === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    <ul id="plist" class="plist">${pointRows(p, counts)}</ul>
    ${sz ? `<p class="hint">Ha minden kép fent van, a szemle ${SZEMLE_DAYS} nap múlva magától eltűnik a telefonról (a Drive-on megmarad).</p>
      <button class="btn danger" data-act="szemle-close">Szemle lezárása (eltávolítás a telefonról)</button>` : ''}
    ${p.source === 'manual' ? '<button class="btn danger" data-act="remove-project">Projekt eltávolítása a telefonról</button>' : ''}` };
  // v0.5.3: a projekt szintű galéria-gomb kikerült (a pont képernyő alján van, a ZIP-küldéssel együtt)
};
/** A pont alján: galéria-mentés + ZIP e-mailben; a képlista előre betöltve, mert az iPhone a Megosztás lapot csak
 *  közvetlen gombnyomásra nyitja meg. */
let galList = [];
function galleryButton(list, what) {
  const g = $('#galBtn');
  if (!g) return;
  galList = list;
  const news = list.filter(x => !x.gallery).length;
  g.innerHTML = !list.length ? '' : (news
    ? `<button class="btn secondary" data-act="gallery-save">🖼 Mentés a telefon galériájába (${news} új kép)</button>`
    : `<button class="btn small secondary" data-act="gallery-save" data-all="1">🖼 ${what} képei a galériában ✓ – újra mentés</button>`)
    + `<button class="btn small secondary" data-act="zip-point">📤 Küldés e-mailben / ZIP (${list.length} kép)</button>`;
}
/** Távolság szerinti rendezésnél (v0.4.7) a saját GPS-helytől mért távolság és égtáj; koordináta nélküli pont a végére. */
const nearSort = () => S.settings.sort === 'near';
function pointRows(p, counts) {
  const q = S.search.trim().toLowerCase(), me = S.me?.name;
  const fix = nearSort() ? freshFix() : null, here = fix && EOV(fix.lat, fix.lon);
  const byId = (a, b) => a.pt.id.localeCompare(b.pt.id, 'hu', { numeric: true });
  const rows = p.points.filter(pt => !q || pt.id.toLowerCase().includes(q) || (pt.type || '').toLowerCase().includes(q) || (pt.note || '').toLowerCase().includes(q) || (pt.kozmu || '').toLowerCase().includes(q))
    .map(pt => ({ pt, s: pstat(p, pt.id), c: counts[pk(p.name, pt.id)] || { n: 0, unsent: 0 },
      d: here && pt.y != null && pt.x != null ? Math.hypot(pt.y - here.y, pt.x - here.x) : null,
      b: here && pt.y != null && pt.x != null ? (Math.atan2(pt.y - here.y, pt.x - here.x) * 180 / Math.PI + 360) % 360 : null }))
    .filter(x => S.filter === 'all' || isSzemle(p) || (S.filter === 'done') === isDone(x.s))
    .sort(here ? (a, b) => (a.d == null) - (b.d == null) || (a.d ?? 0) - (b.d ?? 0) || byId(a, b) : byId);
  const head = nearSort() && !here ? `<li class="hint">${gpsErr && !fix ? 'GPS: ' + esc(gpsErr) : 'GPS-hely keresése… addig jel szerinti a sorrend.'}</li>` : '';
  if (!rows.length) return head + `<li class="hint">Nincs ilyen feltárás.</li>`;
  return head + rows.map(({ pt, s, c, d, b }) => {
    const info = [pt.type, pt.depth != null ? `${String(pt.depth).replace('.', ',')} m` : '', pt.field ? 'terepi pont' : '', pt.removed ? 'törölve a listából' : ''].filter(Boolean).join(' · ');
    const other = s.lastBy && s.lastBy !== me ? `${esc(s.lastBy)}: ${s.photos} kép · ${fmtWhen(s.lastAt)}` : s.photos ? `${s.photos} kép a szerveren` : '';
    // v0.5.4 Admin: a többi csapat jelölése (csak olvasásra) – körvonalas pipa, név és idő
    const o = s.others, oth = o && (o.done || o.photos) ? (o.done ? `✓ ${esc(o.team || '')}: ${esc(o.doneBy || '')} · ${fmtWhen(o.doneAt)}` : `${esc(o.lastBy || '')}: ${o.photos} kép · ${fmtWhen(o.lastAt)}`) : '';
    const rowCls = s.done ? 'isdone' : o?.done ? 'othdone' : '';
    return `<li><button class="prow ${rowCls}" data-act="open-point" data-id="${esc(pt.id)}">
      <span class="pl"><b class="jel">${esc(pt.id)}</b>${info ? `<small>${esc(info)}</small>` : ''}${pt.kozmu ? `<small class="kozmu">⚡ ${esc(pt.kozmu)}</small>` : ''}${pt.note ? `<small>${esc(pt.note)}</small>` : ''}${s.note ? `<small class="team">📝 ${esc(s.note)}</small>` : ''}${other ? `<small class="team">${other}</small>` : ''}${oth ? `<small class="team oth">${oth}</small>` : ''}</span>
      <span class="pr">${(m => m ? `<em class="chip new">${{ new: 'ÚJ', moved: 'ÚJ EOV', mod: 'MÓDOSULT' }[m]}</em>` : '')(markOf(p.name, pt.id))}${d != null ? `<em class="chip dist">${d < Math.max(3, fix.acc) ? 'itt vagy' : `${fmtDist(d)} ${compass8(b)}`}</em>` : ''}${s.done ? '<em class="chip ok">✓ KÉSZ</em>' : o?.done ? '<em class="chip okout">✓ KÉSZ</em>' : ''}${c.n ? `<em class="chip">📷 ${c.n}</em>` : ''}${c.unsent ? `<em class="chip warn">⇪ ${c.unsent}</em>` : ''}</span>
    </button></li>`;
  }).join('');
}

SCREENS.point = (r, counts) => {
  const p = findProject(r.p), pt = p?.points.find(x => x.id === r.id);
  if (!pt) return SCREENS.project(r, counts);
  const s = pstat(p, pt.id), me = S.me?.name, sz = isSzemle(p), o = s.others;
  const team = (s.photos ? `A szerveren <b>${s.photos} kép</b> van erről a pontról.` : 'A szerveren még nincs kép erről a pontról.')
    + (o && (o.done || o.photos) ? `<br><span class="oth">Másik csapat: ${o.photos} kép${o.done ? ` · <b>✓ késznek jelölte</b> ${esc(o.doneBy || '')} (${esc(o.team || '')}), ${fmtWhen(o.doneAt)}` : ''} – ezt csak látod, nem módosíthatod.</span>` : '');
  const mk = markInfo(p.name, pt.id), ch = f => mk && mk.f.includes(f) ? ' chg' : ''; // v0.5.3: a módosult adat kiemelve
  const done = p.points.filter(x => isDone(pstat(p, x.id))).length;
  const depth = pt.depth != null ? `<span class="${ch('mélység').trim()}">Mélység ${String(pt.depth).replace('.', ',')} m</span>` : '';
  return { title: pTitle(p), sub: sz ? `helyszíni szemle · ${p.points.length} pont` : `${done} / ${p.points.length} pont kész`, back: true, html: `
    ${mk ? `<p class="msg info">🔔 ${esc(markText(mk))}</p>` : ''}
    ${pt.removed ? '<p class="msg warn">Ezt a pontot az iroda törölte a listából. A még fel nem töltött képei feltöltés után eltűnnek a telefonról.</p>' : ''}
    <div class="card info">
      <p class="ptline"><b>${esc(pt.id)}</b>${pt.type ? ` <span>${esc(pt.type)}</span>` : ''}${depth ? ` · ${depth}` : ''}</p>
      <p class="eov${ch('EOV')}">${pt.y != null ? `EOV Y ${fmt0(pt.y)} · EOV X ${fmt0(pt.x)}` : 'Nincs koordináta'}${pt.field ? ' · terepen felvett pont' : ''}</p>
      <p class="kozmu${pt.kozmu ? '' : ' none'}${ch('közmű')}"><b>⚡ Közmű:</b> ${pt.kozmu ? esc(pt.kozmu) : 'nincs'}</p>
      ${pt.note ? `<p class="note${ch('megjegyzés')}">${esc(pt.note)}</p>` : ''}
    </div>
    ${pt.y != null ? `<div class="card navcard">
      <svg id="navArrow" class="navarrow" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 1l8.5 10H15v12H9V11H3.5z"/></svg>
      <div class="navtxt"><b id="navDist">GPS…</b><small id="navSub"></small></div>
    </div>` : ''}
    <p id="gps" class="gps"></p>
    <p id="compass" class="gps"></p>
    ${p.closed ? '' : `<button class="btn big" data-act="shoot">📷 FOTÓ KÉSZÍTÉSE</button>`}
    ${/* v0.4.5: a „Kép választása a galériából” gomb kivezetve. Visszaépítés: ide
       <button class="btn secondary" data-act="gallery">Kép választása a galériából</button>
       (az ACT.gallery és az #inGallery input megmaradt). */ ''}
    <div id="photos" class="grid"></div>
    <div class="card">
      <p class="hint">${team}</p>
      <label class="fld">Megjegyzés<textarea id="ptNote" rows="3">${esc(s.note || '')}</textarea></label>
      ${s.note && s.noteBy ? `<p class="hint">Utoljára: ${esc(s.noteBy === me ? 'te' : s.noteBy)}, ${fmtWhen(s.noteAt)}</p>` : ''}
      <button class="btn secondary" data-act="save-note">Megjegyzés mentése</button>
      ${sz ? '' : `<button class="btn ${s.done ? 'okbtn' : 'secondary'}" data-act="toggle-done">${s.done ? '✓ KÉSZ' : 'Megjelölés késznek'}</button>
      ${s.done ? `<p class="hint">Kész: ${esc(s.doneBy === me ? 'te' : s.doneBy || '')}, ${fmtWhen(s.doneAt)}${s.pending ? ' · még nincs elküldve' : ''} — koppints a gombra a visszavonáshoz.</p>` : ''}`}
    </div>
    <div id="galBtn"></div>`,
    after: () => renderPhotos(p, pt) };
};
async function renderPhotos(p, pt) {
  const list = (await photosOf(p.name, pt.id)).sort((a, b) => a.seq - b.seq), el = $('#photos');
  if (!el) return;
  el.innerHTML = list.map(ph => {
    const u = URL.createObjectURL(ph.thumb); urls.push(u);
    return `<div class="ph"><img src="${u}" data-view="${ph.id}" alt="${esc(ph.name)}">
      ${ph.uploaded ? '<b class="tag ok">✓ fent</b>' : '<b class="tag warn">vár</b>'}
      <button class="del" data-act="del-photo" data-id="${ph.id}" aria-label="Törlés">✕</button>
      <span>${esc(ph.remoteName || ph.name)}${ph.heading != null ? ` · ${ph.heading}° ${compass8(ph.heading)}` : ''}${ph.gallery ? ' · 🖼' : ''}</span></div>`;
  }).join('');
  galleryButton(list, 'A pont');
}
/** Nyíl a tervezett pont felé: irány = (a pont iránya tőlem) − (amerre a telefon néz). Ugrás nélkül fordul 359°→0°-nál. */
let navRot = 0;
function updateNav(pt, fix) {
  const a = $('#navArrow'), dist = $('#navDist'), sub = $('#navSub');
  if (!a || !pt || pt.y == null) return;
  if (!fix) { a.classList.add('off'); dist.textContent = gpsErr ? 'Nincs GPS' : 'GPS keresése…'; sub.textContent = gpsErr || ''; return; }
  const eov = EOV(fix.lat, fix.lon), d = Math.hypot(eov.y - pt.y, eov.x - pt.x);
  const brg = (Math.atan2(pt.y - eov.y, pt.x - eov.x) * 180 / Math.PI + 360) % 360, h = Compass.current();
  const acc = Math.round(fix.acc), here = d < Math.max(3, fix.acc);
  dist.textContent = here ? 'A ponton vagy' : `${fmtDist(d)}, ${compass8(brg)}`;
  sub.textContent = `GPS ±${acc} m${fix.acc > 20 ? ' – pontatlan' : ''}${!here && h == null ? ' · nincs iránytű' : ''}`;
  sub.className = fix.acc > 20 ? 'warn' : '';
  a.classList.toggle('off', here || h == null);
  a.classList.toggle('here', here);
  if (h != null && !here) {
    const want = brg - h, step = ((want - navRot) % 360 + 540) % 360 - 180;
    navRot += step; a.style.transform = `rotate(${navRot}deg)`;
  } else { navRot = 0; a.style.transform = ''; } // iránytű nélkül / a ponton: ne mutasson félrevezető irányt
}
/** GPS és iránytű kijelzése a pont képernyőn (élőben frissül). */
function liveUpdate() {
  const g = $('#gps'), c = $('#compass');
  if (route.s === 'project' && nearSort() && freshFix() && !$('#plist .chip.dist')) plistUpdate(); // az első GPS-hely után azonnal
  if (route.s === 'point') updateNav(findProject(route.p)?.points.find(x => x.id === route.id), navigator.geolocation ? freshFix() : null);
  if (g && route.s === 'point') {
    const pt = findProject(route.p)?.points.find(x => x.id === route.id), fix = freshFix();
    g.className = 'gps';
    if (!navigator.geolocation) g.textContent = 'A készülék nem ad helyadatot.';
    else if (gpsErr && !fix) { g.textContent = 'GPS: ' + gpsErr; g.classList.add('warn'); }
    else if (!fix) g.textContent = 'GPS: helymeghatározás folyamatban…';
    else { // a távolság és az irány a nyílnál, a koordináta alatta látszik; itt csak a figyelmeztetés
      const eov = EOV(fix.lat, fix.lon), d = pt && pt.y != null ? Math.hypot(eov.y - pt.y, eov.x - pt.x) : 0;
      g.textContent = d > 30 + fix.acc ? '⚠ Messze vagy a tervezett ponttól – biztosan jó feltárásnál fotózol?' : '';
      g.classList.add('warn');
    }
    g.hidden = !g.textContent;
  }
  if (c && route.s === 'point') { // a saját hely EOV-ban (v0.4.5-től a tájolás-sor helyett); iPhone-on az iránytű engedélye
    const fix = freshFix(), e = fix && EOV(fix.lat, fix.lon);
    const html = (e ? `<span class="pos">Saját hely (EOV): <b>Y ${fmt0(e.y)} · X ${fmt0(e.x)}</b></span>` : '') // a pontosság a nyíl alatt látszik
      + (Compass.needsPermission ? '<button class="btn small secondary" data-act="compass">🧭 Iránytű bekapcsolása</button>' : '');
    if (c._h !== html) { c._h = html; c.innerHTML = html; } // csak változáskor, hogy a gomb kattintható maradjon
    c.className = 'gps' + (fix && fix.acc > 20 ? ' warn' : e ? ' good' : '');
    c.hidden = !html;
  }
  for (const [gid, did] of [['#newGps', '#dlgNew'], ['#szGps', '#dlgSzemle']]) {
    const ng = $(gid);
    if (!ng || !$(did).open) continue;
    const fix = freshFix();
    if (fix) { const e = EOV(fix.lat, fix.lon); ng.textContent = `EOV Y ${fmt0(e.y)} · X ${fmt0(e.x)} (±${Math.round(fix.acc)} m)`; }
    else ng.textContent = gpsErr ? 'GPS: ' + gpsErr : 'GPS: helymeghatározás folyamatban…';
  }
}

SCREENS.upload = (r, counts) => {
  const by = {};
  for (const p of S.projects) for (const pt of p.points) {
    const c = counts[pk(p.name, pt.id)];
    if (!c || !c.n) continue;
    const b = by[p.name] || (by[p.name] = { n: 0, unsent: 0, bytes: 0, pts: [], title: pTitle(p) });
    b.n += c.n; b.unsent += c.unsent; b.bytes += c.bytes;
    if (c.unsent) b.pts.push(`${pt.id}: ${c.unsent}`);
  }
  const total = Object.values(by).reduce((s, b) => s + b.unsent, 0), bytes = Object.values(by).reduce((s, b) => s + b.bytes, 0);
  return { title: 'Feltöltés', sub: S.settings.autoUpload ? 'automatikus feltöltés: BE' : 'automatikus feltöltés: KI', html: `
    ${syncLine()}
    <p id="progress" class="msg"></p>
    ${total ? `<button class="btn big" data-act="upload-all">⇪ Minden kép feltöltése (${total} kép · ${fmtMB(bytes)})</button>`
      : '<p class="msg ok">✓ Minden kép fent van az irodai tárhelyen.</p>'}
    ${S.queue.length ? `<p class="hint">${S.queue.length} jelölés (kész / megjegyzés / új pont) vár elküldésre.</p>` : ''}
    <ul class="cards">${Object.keys(by).sort().map(name => { const b = by[name]; return `<li class="card">
      <p class="pname">${esc(b.title)}</p>
      ${b.unsent ? `<p><b>${b.unsent} kép vár</b> · ${fmtMB(b.bytes)} · összesen ${b.n} kép</p><p class="hint">${esc(b.pts.join(' · '))}</p>
        <button class="btn" data-act="upload-proj" data-p="${esc(name)}">Feltöltés</button>`
        : `<p class="ok">✓ mind a ${b.n} kép fent van</p>`}
      <button class="btn small secondary" data-act="zip-project" data-p="${esc(name)}">ZIP letöltése (e-mailhez)</button>
    </li>`; }).join('')}</ul>
    <p class="hint">A képek automatikusan feltöltődnek, amikor van internet. Ha sokáig nincs térerő, a ZIP-pel a projekt képei
      (és az adatok.csv) egy ZIP fájlba menthetők, és egy levélben elküldhetők.</p>` };
};

SCREENS.help = () => ({ title: 'Súgó', sub: `v${VERSION}`, html: `
  <div class="card help">
    <h2>Röviden</h2>
    <ol>
      <li><b>Projektek</b>: a csapatod listái maguktól megjelennek, ha van internet. Válaszd ki a projektet, majd a feltárást.</li>
      <li><b>📷 Fotó készítése</b>: a telefon kamerája nyílik meg. A GPS-helyet és az iránytű szerinti tájolást a gomb megnyomásakor rögzíti az app – ezért a gombot már a pont felé fordulva nyomd meg.</li>
      <li>A kép neve pl. <b>F_1500_img001.jpg</b>, a sarkában a feltárás jele. A helyadat a képfájlba is bekerül.</li>
      <li>Ha az irodai listában közmű-információ van a ponthoz, sárga <b>⚡ Közmű</b> sorban látod – feltárás előtt olvasd el.</li>
      <li>Ha végeztél a ponttal: <b>Megjelölés késznek</b>. A csapattársad is látja; a megjegyzést is.</li>
      <li><b>Feltöltés</b>: a képek maguktól feltöltődnek, amikor van internet. A Feltöltés menüben látod, mi vár még.</li>
    </ol>
    <h2>Telepítés a telefonra</h2>
    <p><b>iPhone:</b> nyisd meg az appot a <b>Safari</b>ban → alul a <b>Megosztás</b> gomb (négyzet felfelé nyíllal) →
      <b>Főképernyőhöz adás</b> → Hozzáadás. Ezután a főképernyőn lévő ikonnal indítsd.
      (Újabb iOS-en Chrome-ból és Edge-ből is működik ugyanígy a Megosztás menüből.)</p>
    <p><b>Android:</b> Chrome-ban a jobb felső ⋮ menü → <b>Telepítés</b> vagy <b>Hozzáadás a kezdőképernyőhöz</b>.</p>
    <p class="hint">Fontos: a telepített app és a böngésző külön tárolja az adatokat. Mindig ugyanonnan indítsd (a főképernyő
      ikonjáról). Ha váltanál, előbb tölts fel minden képet. iPhone-on a telepítés azért is kell, hogy a rendszer ne törölje
      a régóta nem használt app adatait.</p>
    <h2>Hol vannak a képek?</h2>
    <p>Az app a saját tárhelyén őrzi a képeket, nem a Fotók / Galéria alkalmazásban. Feltöltés után az iroda tárhelyén is
      megvannak. Ha a telefon galériájába is kellenek: a feltárás képernyő alján
      <b>🖼 Mentés a telefon galériájába</b>. iPhone-on a Megosztás lap nyílik meg: válaszd a <b>Képek mentése</b>
      (Mentés a Fotókba) lehetőséget. Androidon a képek letöltődnek, és a Galéria <b>Download</b> albumában jelennek meg.
      Webes app ezt magától nem teheti meg, csak gombnyomásra.</p>
    <h2>Képek küldése e-mailben (ZIP)</h2>
    <p>A képek és az adatok.csv egy ZIP fájlba kerülnek (neve: Tervszám_Projekt[_Feltárás]_monogram).</p>
    <p><b>Egy feltárás képei:</b> a feltárás képernyő alján <b>📤 Küldés e-mailben / ZIP</b>. iPhone-on a
      <b>📤 ZIP megosztása</b> gombbal rögtön a Mail (vagy más app) nyílik a csatolt ZIP-pel. Androidon a
      <b>📤 Küldés e-mailben</b> gomb a képeket és a CSV-t külön csatolmányként adja a levelezőnek (ZIP-et az Android
      böngésző nem oszt meg). Az Android egyszerre legfeljebb 10 fájlt enged: több kép esetén több levél megy, nyomd meg
      sorban a gombokat.</p>
    <p><b>A projekt összes képe:</b> Feltöltés menü → a projektnél <b>ZIP letöltése (e-mailhez)</b>. A ZIP a
      <b>Letöltések</b> mappába kerül, és egy levélben, csatolmányként küldhető: a levelezőben Csatolás → Fájlok →
      Letöltések → a ZIP fájl (az ablak lépésenként leírja). iPhone-on, ha a ZIP nem túl nagy, a Megosztás gomb is ott van.</p>
    <p>20 MB fölött az e-mail általában nem megy át – ilyenkor inkább a feltöltést használd.</p>
    <h2>Új feltárás a terepen</h2>
    <p>A projekt listájának tetején, a kereső mellett: <b>＋ Új</b> (jel, típus, a jelenlegi GPS-hely, megjegyzés). Az iroda is látja.</p>
    <h2>Gyors szemle (tervszám nélkül)</h2>
    <p>Ha az irodától jogot kaptál, a Projektek oldalon <b>🔎 Gyors szemle</b> gomb van. Add meg a helyszín nevét (és ha
      kell, megjegyzést): a dátum, az idő, a GPS-hely és a neved magától kitöltődik. A szemle egy „Általános” ponttal indul;
      a <b>＋ Új</b> gombbal további pontok vehetők fel. A képek a szokásos módon feltöltődnek (az iroda a Szemlék
      lapon és a napi összefoglalóban látja). Ha minden kép fent van, a szemle 10 nap múlva magától eltűnik a telefonról;
      a <b>Szemle lezárása</b> gombbal azonnal is eltávolítható.</p>
    ${S.me?.admin ? `<h2>Admin nézet</h2>
    <p>A Projektek lap minden projektjét látod. A projekten a számláló és a csík a többi csapat kész-jelöléseit is mutatja (sötétzöld: a tiéd, világoszöld: a
      többi csapaté). A listában a másik csapat által késznek jelölt pont körvonalas <b>✓ KÉSZ</b> jelet kap, a csapat, a
      név és az idő látszik. Ezeket csak látod, nem vonhatod vissza. A te jelöléseidet és képeidet a csapatok nem látják
      (a képeid az „Admin” mappába kerülnek).</p>` : ''}
    <h2>Ha az iroda módosítja a listát</h2>
    <p>Frissítéskor az app összeveti a listát az előzővel. Ha új projekt, új pont, törölt pont, új koordináta vagy
      módosult adat érkezett, a Projektek oldal tetején <b>🔔 Változás</b> sáv jelenik meg (a Projektek menüponton
      jelvénnyel), amíg meg nem nyomod a <b>Rendben, láttam</b> gombot. Az érintett pontokon 3 napig
      <b>ÚJ</b> / <b>ÚJ HELY</b> / <b>MÓDOSULT</b> jelölés látszik. Az app csak megnyitva, frissítéskor értesít.</p>
    <h2>Legközelebbi pont</h2>
    <p>A projekt listáján a <b>📍 Legközelebb</b> gombbal a lista a saját helyedtől mért távolság szerint rendeződik:
      a legközelebbi pont van elöl, mellette a távolság és az égtáj. A lista pár másodpercenként frissül, ahogy mozogsz.
      A koordináta nélküli pontok a lista végén vannak. A <b>Jel szerint</b> gomb visszaállítja a sorrendet.</p>
    <h2>Sötét mód</h2>
    <p>Beállítások (⚙) → <b>Megjelenés</b>: Világos, Sötét, vagy Telefon szerint (a telefon sötét módját követi).
      Erős napfényben a Világos a legjobban olvasható.</p>
    <h2>Iránytű</h2>
    <p><b>Nyíl a ponthoz:</b> a feltárás képernyőn a zöld nyíl a tervezett pont felé mutat, mellette a távolság és az
      égtáj. Tartsd a telefont magad előtt (vízszintesen vagy függőlegesen), és fordulj arra, amerre a nyíl mutat.
      Ha a GPS pontosságán belül vagy, zöld „A ponton vagy” felirat jelenik meg. A nyíl a GPS pontossága miatt
      néhány méteren belül már bizonytalan. A nyíl alatt a GPS pontossága, lejjebb a saját helyed látszik EOV-ban.</p>
    <p><b>Tájolás a képen:</b> az, amerre a kamera (a telefon hátulja) nézett a fotó gomb megnyomásakor – pl. „ÉK felé (45°)”.
      A képre koppintva látszik, a fotók adatai (adatok.csv) is tartalmazzák.</p>
    <p>A tájolás pontossága kb. ±10–20°. Fém (autó, fúrógép, vasbeton, csövek) a közelben elronthatja: lépj el tőle pár métert.
      iPhone-on egyszer engedélyezni kell: a feltárás képernyőn <b>🧭 Iránytű bekapcsolása</b>.</p>
    <h2>Ha nincs internet</h2>
    <p>Minden a telefonon marad, és később magától feltöltődik. Ne töröld az appot és a böngésző adatait, amíg van feltöltésre váró kép!</p>
    ${SHOW_IMPORT ? `<h2>Lista kézzel</h2>
    <p>Ha az iroda e-mailben küldi a listát (CSV vagy Excel), a Projektek alján betöltheted. Oszlopok: Jel, Típus, EOV Y, EOV X, Mélység (m), Közmű, Megjegyzés – csak a Jel kötelező.</p>` : ''}
  </div>
  <button class="btn secondary" data-act="settings">⚙ Beállítások</button>
  <p class="hint center">TerraSnap v${VERSION}</p>` });

SCREENS.settings = () => {
  const st = S.settings;
  return { title: 'Beállítások', back: true, html: `
    <div class="card">
      <h2>Megjelenés</h2>
      <div class="seg">${[['light', 'Világos'], ['dark', 'Sötét'], ['auto', 'Telefon szerint']].map(([v, l]) => `<button data-act="theme" data-o="${v}" class="${(st.theme || 'light') === v ? 'on' : ''}">${l}</button>`).join('')}</div>
      <p class="hint">A „Telefon szerint” a telefon sötét módját követi. Erős napfényben a Világos a legjobban olvasható.</p>
    </div>
    <div class="card">
      <h2>Hozzáférés</h2>
      ${S.me ? `<p>Belépve: <b>${esc(S.me.name)}</b>${S.me.team ? ` · csapat: <b>${esc(S.me.team)}</b>` : ''}</p>` : ''}
      <label class="fld">Hozzáférési kód<input id="setCode" type="password" value="${esc(st.code)}" autocomplete="off" autocapitalize="off" spellcheck="false"></label>
      <label class="row"><input type="checkbox" data-act="show-code" data-for="setCode"> Kód megjelenítése</label>
      <button class="btn small secondary" data-act="ping">Kapcsolat ellenőrzése</button>
    </div>
    <div class="card">
      <h2>Fotók</h2>
      <label class="row"><input id="setAuto" type="checkbox" ${st.autoUpload ? 'checked' : ''}> Automatikus feltöltés, ha van internet</label>
      <label class="row"><input id="setWm" type="checkbox" ${st.watermark ? 'checked' : ''}> Vízjel a képen (a feltárás jele)</label>
      <label class="fld">Kép mérete (hosszabbik oldal)<select id="setMaxPx">${[1600, 2048, 2560].map(v => `<option value="${v}" ${st.maxPx === v ? 'selected' : ''}>${v} px</option>`).join('')}</select></label>
      <label class="fld">Célméret képenként<select id="setTarget">${[[300, '0,3'], [500, '0,5'], [800, '0,8']].map(([v, l]) => `<option value="${v}" ${st.targetKB === v ? 'selected' : ''}>kb. ${l} MB</option>`).join('')}</select></label>
    </div>
    <button class="btn" data-act="save-settings">Mentés</button>
    <div class="card">
      <h2>Tartalék, karbantartás</h2>
      <button class="btn secondary" data-act="zip-all">Összes kép letöltése ZIP-ben</button>
      <button class="btn danger" data-act="wipe">Minden adat törlése a telefonról</button>
      <p class="hint" id="storageInfo"></p>
    </div>`,
    after: async () => { const est = await navigator.storage?.estimate?.(); const el = $('#storageInfo'); if (el && est) el.textContent = `Foglalt tárhely: ${fmtMB(est.usage)}`; } };
};

// Téma (v0.4.8): világos / sötét / telefon szerint. A localStorage-másolat miatt már betöltéskor jó a szín (index.html).
function applyTheme() {
  const t = ['light', 'dark', 'auto'].includes(S.settings.theme) ? S.settings.theme : 'light';
  document.documentElement.dataset.theme = t;
  try { localStorage.setItem('ts-theme', t); } catch (e) { /* nem baj */ }
}

// ================= Műveletek (data-act) =================
let shot = null; // a "Fotó készítése" gombnyomás pillanatában rögzített tájolás
const curProject = () => findProject(route.p);
const curPoint = () => curProject()?.points.find(x => x.id === route.id);
const ACT = {
  'open-project': el => { S.search = ''; S.filter = 'all'; go({ s: 'project', p: el.dataset.p }); },
  'open-point': el => go({ s: 'point', p: route.p, id: el.dataset.id }),
  'filter': el => { S.filter = el.dataset.f; render(); },
  'changes-seen': async () => { S.changes.forEach(c => { c.seen = true; }); await kvSet('changes', S.changes); render(); },
  'sort': async el => { S.settings.sort = el.dataset.o; await kvSet('settings', S.settings); render(); },
  'theme': async el => { S.settings.theme = el.dataset.o; applyTheme(); await kvSet('settings', S.settings); render(); },
  'sync': () => sync({ manual: true }),
  'settings': () => go({ s: 'settings' }),
  'import': () => $('#inList').click(),
  'login': async () => {
    const code = $('#loginCode').value.trim();
    if (!code) { toast('Írd be a kódot'); return; }
    busy(true, 'Ellenőrzés…');
    try {
      const j = await postJson({ action: 'ping' }, code);
      S.settings.code = code; S.authBad = false; S.me = { name: j.name || '', team: j.team || '', admin: !!j.admin, szemle: !!j.szemle };
      await kvSet('settings', S.settings); await kvSet('me', S.me);
      toast(`Üdv, ${j.name || 'kolléga'}!`);
    } catch (e) { alert('Sikertelen belépés: ' + e.message); return; }
    finally { busy(false); }
    render(); sync({ manual: true });
  },
  'shoot': () => { shot = { h: Compass.current(), t: Date.now() }; $('#inCam').click(); },
  'gallery': () => { shot = null; $('#inGallery').click(); },
  'compass': async () => { await Compass.askPermission(); setTimeout(liveUpdate, 600); },
  'toggle-done': async () => { const p = curProject(); await enqueue(p, route.id, 'done', !pstat(p, route.id).done); render(); },
  'save-note': async () => {
    const p = curProject(), v = $('#ptNote').value.trim();
    if (v === (pstat(p, route.id).note || '')) { toast('Nincs változás'); return; }
    $('#ptNote').blur(); await enqueue(p, route.id, 'note', v); toast('Megjegyzés mentve'); render();
  },
  'del-photo': async el => {
    const id = +el.dataset.id, ph = (await photosOf(route.p, route.id)).find(x => x.id === id);
    if (!ph) return;
    if (!confirm(ph.uploaded ? 'Törlöd a képet a telefonról? (A feltöltött példány megmarad a Drive-on.)' : 'Ez a kép még NINCS feltöltve! Biztosan törlöd?')) return;
    await photoDel(id); render();
  },
  'new-point': () => {
    $('#frmNew').reset(); $('#newUseGps').checked = true; startGps();
    if (isSzemle(curProject())) $('#newType').value = 'szemle';
    $('#dlgNew').showModal(); liveUpdate();
  },
  // v0.5.4: a kód csillagozva látszik; a jelölőnégyzettel megjeleníthető
  'show-code': el => { const i = $('#' + el.dataset.for); if (i) i.type = el.checked ? 'text' : 'password'; },
  'szemle-new': () => {
    if (!S.me?.szemle) { toast('Nincs jogosultságod szemlét indítani'); return; }
    $('#frmSzemle').reset(); startGps();
    $('#dlgSzemle').showModal(); liveUpdate();
  },
  'szemle-close': async () => {
    const p = curProject(), list = await photosOfProject(p.name), unsent = list.filter(x => !x.uploaded).length;
    if (unsent || S.queue.some(q => q.project === p.name)) { alert(`Előbb töltsd fel a szemle képeit (${unsent} kép vár)! A lezárás csak utána lehetséges.`); return; }
    if (!confirm('Lezárod a szemlét? A telefonról eltűnik a képeivel együtt; a feltöltött képek a Drive-on megmaradnak.')) return;
    for (const x of list) await photoDel(x.id);
    S.projects = S.projects.filter(x => x !== p); await saveProjects();
    toast('Szemle lezárva'); go({ s: 'projects' }, false);
  },
  'remove-project': async () => {
    const p = curProject(), list = await photosOfProject(p.name), unsent = list.filter(x => !x.uploaded).length;
    if (!confirm(unsent ? `FIGYELEM: ${unsent} kép még nincs feltöltve, ezek is törlődnek! Biztosan eltávolítod a projektet?` : 'Eltávolítod a projektet és a képeit a telefonról? (A feltöltött képek megmaradnak a Drive-on.)')) return;
    for (const x of list) await photoDel(x.id);
    S.projects = S.projects.filter(x => x !== p); await saveProjects();
    go({ s: 'projects' }, false);
  },
  'gallery-save': el => saveToGallery(el.dataset.all ? galList : galList.filter(x => !x.gallery)), // nincs await előtte (iPhone)
  'zip-project': async el => zipPhotos(await photosOfProject(el.dataset.p), zipBase(el.dataset.p), true),
  'zip-point': async () => zipPhotos(galList, zipBase(curProject().name, curPoint().id)),
  'zip-all': async () => zipPhotos(await photosAll(), zipBase('TerraSnap_osszes'), true),
  'upload-all': () => sync({ upload: true, manual: true }),
  'upload-proj': el => sync({ upload: true, only: el.dataset.p, manual: true }),
  'ping': async () => {
    try { const j = await postJson({ action: 'ping' }, $('#setCode').value.trim()); alert(`A kapcsolat rendben, a kód helyes ✓\n${j.name || ''}${j.team ? ' · csapat: ' + j.team : ''}`); }
    catch (e) { alert('Sikertelen: ' + e.message); }
  },
  'save-settings': async () => {
    const code = $('#setCode').value.trim(), changed = code !== S.settings.code;
    Object.assign(S.settings, { code, autoUpload: $('#setAuto').checked,
      watermark: $('#setWm').checked, maxPx: +$('#setMaxPx').value, targetKB: +$('#setTarget').value });
    delete S.settings.uploadUrl; // v0.5.4: a régi egyéni feltöltési cím törlése
    await kvSet('settings', S.settings);
    if (changed) { S.me = null; S.authBad = false; await kvDel('me'); }
    toast('Mentve'); history.back(); sync({ manual: changed });
  },
  'wipe': async () => {
    const unsent = (await photosAll()).filter(p => !p.uploaded).length;
    if (!confirm((unsent ? `FIGYELEM: ${unsent} kép még nincs feltöltve!\n` : '') + 'Minden projekt, fotó és beállítás törlődik erről a telefonról. Biztosan?')) return;
    const d = await db(); d.close(); dbp = null;
    await new Promise(r => { const q = indexedDB.deleteDatabase('feltaras-foto'); q.onsuccess = q.onerror = q.onblocked = r; });
    location.reload();
  },
};

async function addPhotos(files, heading) {
  const p = curProject(), pt = curPoint();
  if (!files.length || !p || !pt) return;
  busy(true);
  try {
    for (const f of files) {
      const key = 'seq:' + pk(p.name, pt.id);
      const seq = Math.max((await kvGet(key)) || 0, pstat(p, pt.id).photos || 0) + 1;
      const rec = await processPhoto(f, p, pt, seq, heading);
      await kvSet(key, seq);
      await photoAdd(rec);
    }
    toast(files.length > 1 ? `${files.length} kép mentve` : 'Kép mentve');
  } catch (e) { alert('Hiba a kép feldolgozásakor: ' + e.message); }
  finally { busy(false); await render(); }
  if (S.settings.autoUpload) sync();
}

async function importFile(file) {
  try {
    const pts = toPoints(await readTable(file));
    if (!pts.length) throw new Error('Nem találtam feltárást a fájlban (kell egy Jel oszlop).');
    const def = file.name.replace(/\.[^.]+$/, '').replace(/__.*$/, '');
    const name = (prompt(`${pts.length} feltárás. A projekt neve (Tervszám_Munka neve):`, def) || '').trim().replace(/[\\/:*?"<>|]/g, '_');
    if (!name) return;
    const old = findProject(name);
    if (old && old.source === 'server') { alert('Ilyen nevű projektet az iroda már kiosztott neked – annak a listája az irodában frissül.'); return; }
    if (old && !confirm('Már van ilyen nevű projekt. Lecseréled a listáját? (A fotók megmaradnak.)')) return;
    const k = /^(\d[\d.\-/]*)_(.+)$/.exec(name);
    if (old) old.points = [...pts, ...old.points.filter(x => x.local && !pts.some(y => y.id === x.id))];
    else S.projects.push({ name, tervszam: k ? k[1] : '', munka: k ? k[2] : name, source: 'manual', closed: false, points: pts, status: {} });
    await saveProjects();
    toast(`${pts.length} feltárás betöltve`);
    go({ s: 'project', p: name });
  } catch (e) { alert('Hiba a lista beolvasásakor: ' + e.message); }
}

async function saveNewPoint() {
  const p = curProject(), id = $('#newId').value.trim(), type = $('#newType').value.trim();
  if (!p) return;
  if (!id || !type) { alert(!id ? 'A jel kitöltése kötelező.' : 'A típus kitöltése kötelező (pl. fúrás, CPT, szonda).'); ($('#' + (!id ? 'newId' : 'newType'))).focus(); return; }
  if (p.points.some(x => x.id.toLowerCase() === id.toLowerCase())) { alert(`A(z) ${id} jel már szerepel a listában.`); return; }
  const fix = $('#newUseGps').checked ? freshFix() : null;
  if ($('#newUseGps').checked && !fix && !confirm('Még nincs GPS-hely. Felveszed a pontot hely nélkül?')) return;
  const e = fix ? EOV(fix.lat, fix.lon) : null;
  const pt = { id, type, y: e ? Math.round(e.y * 100) / 100 : null, x: e ? Math.round(e.x * 100) / 100 : null,
    depth: null, note: $('#newNote').value.trim(), field: true, local: true };
  p.points.push(pt);
  await enqueue(p, id, 'newpoint', null, { type: pt.type, y: pt.y, x: pt.x, note: pt.note });
  $('#dlgNew').close();
  go({ s: 'point', p: p.name, id });
}

function bind() {
  const view = $('#view');
  view.addEventListener('click', e => {
    const v = e.target.closest('[data-view]');
    if (v) { openViewer(+v.dataset.view); return; }
    const el = e.target.closest('[data-act]');
    if (el && ACT[el.dataset.act]) { if (el.type !== 'checkbox') e.preventDefault(); ACT[el.dataset.act](el, e); }
  });
  view.addEventListener('input', e => {
    if (e.target.dataset.input === 'search') {
      S.search = e.target.value; plistHtml = '';
      photoCounts().then(c => { const p = curProject(); if (p && $('#plist')) $('#plist').innerHTML = pointRows(p, c); });
    }
  });
  view.addEventListener('focusout', () => setTimeout(() => { if (dirty) refresh(); }, 300));
  $('#tabbar').addEventListener('click', e => {
    const b = e.target.closest('[data-tab]'); if (!b) return;
    const m = MENU.find(x => x.id === b.dataset.tab);
    go({ s: m.screens[0] }, !m.screens.includes(route.s));
  });
  $('#btnBack').onclick = () => history.back();
  $('#btnSet').onclick = () => go({ s: 'settings' });
  window.addEventListener('popstate', e => { route = e.state || { s: 'projects' }; render(); });
  $('#inCam').onchange = e => { const f = [...e.target.files], h = shot && Date.now() - shot.t < 600000 ? shot.h : null; e.target.value = ''; addPhotos(f, h); };
  $('#inGallery').onchange = e => { const f = [...e.target.files]; e.target.value = ''; addPhotos(f, null); };
  $('#inList').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) importFile(f); };
  // v0.4.6: a típus kézzel írandó és kötelező (a legördülő lista Androidon nem volt választható); a kötelező
  // mezőket a böngésző jelzi (a preventDefault miatt a reportValidity-t külön kell hívni).
  $('#btnNewOk').onclick = e => { e.preventDefault(); if ($('#frmNew').reportValidity()) saveNewPoint(); };
  $('#dlgNew').addEventListener('close', () => { if (!needGps()) stopGps(); if (dirty) refresh(); });
  $('#btnSzOk').onclick = e => { e.preventDefault(); if ($('#frmSzemle').reportValidity()) saveSzemle(); }; // v0.5.4
  $('#dlgSzemle').addEventListener('close', () => { if (!needGps()) stopGps(); if (dirty) refresh(); });
  view.addEventListener('pointerdown', () => { lastTouch = Date.now(); });
  window.addEventListener('online', () => { setNet(); sync(); });
  window.addEventListener('offline', () => { setNet(); refresh(); });
  document.addEventListener('visibilitychange', () => { if (!document.hidden && Date.now() - S.lastSync > 30000) sync(); });
  setInterval(() => { if (!document.hidden && navigator.onLine && Date.now() - S.lastSync > 120000) sync(); }, 30000);
  setInterval(() => { if (route.s === 'point' && !document.hidden) liveUpdate(); }, 250); // a nyíl folyamatos forgásához
  setInterval(() => { if (route.s === 'project' && nearSort() && !document.hidden) plistUpdate(); }, 3000);
}
async function openViewer(id) {
  const p = (await photosAll()).find(x => x.id === id); if (!p) return;
  const v = $('#viewer'), u = URL.createObjectURL(p.blob);
  v.querySelector('img').src = u;
  // v0.5.3: px/kB kivéve; a tájolás = amerre a kamera (a telefon hátulja) nézett az exponáláskor
  v.querySelector('p').innerHTML = `${esc(p.remoteName || p.name)}${p.dist != null ? ` · ${Math.round(p.dist)} m a tervezett ponttól` : ''}${p.heading != null ? ` · a kamera ${compass8(p.heading)} felé nézett (${p.heading}°)` : ''}<br><u>koppints a bezáráshoz</u>`;
  v.hidden = false; v.onclick = () => { v.hidden = true; URL.revokeObjectURL(u); };
}

// ================= Indítás =================
async function migrateV03() { // a v0.3 egyetlen listája kézi projektté alakul, a képei megmaradnak
  const oldPts = await kvGet('points');
  if (!oldPts) return;
  const name = ((await kvGet('project')) || 'Régi lista').replace(/[\\/:*?"<>|]/g, '_');
  if (!findProject(name)) S.projects.push({ name, tervszam: '', munka: name, source: 'manual', closed: false, status: {},
    points: oldPts.map(p => ({ id: p.id, type: '', y: p.y, x: p.x, depth: null, note: p.note || '' })) });
  for (const ph of await photosAll()) {
    if (ph.project) continue;
    Object.assign(ph, { project: name, pkey: pk(name, ph.point) });
    await photoPut(ph);
    const s = await kvGet('seq:' + ph.point); if (s) await kvSet('seq:' + ph.pkey, s);
  }
  await saveProjects(); await kvDel('points'); await kvDel('project');
}
async function init() {
  S.settings = { ...S.settings, ...((await kvGet('settings')) || {}) };
  applyTheme();
  S.projects = (await kvGet('projects')) || [];
  S.queue = (await kvGet('queue')) || [];
  S.changes = (await kvGet('changes')) || []; S.marks = (await kvGet('marks')) || {};
  S.me = (await kvGet('me')) || null;
  S.lastSync = (await kvGet('lastSync')) || 0;
  if (S.settings.uploadUrl) { delete S.settings.uploadUrl; await kvSet('settings', S.settings); } // v0.5.4: nincs egyéni cím
  await migrateV03();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    const sw = navigator.serviceWorker, hadCtrl = !!sw.controller;
    sw.register('sw.js').then(reg => {
      // a háttérből visszatérő app is nézze meg, van-e új verzió (a telefon sokszor nem indítja újra az appot)
      document.addEventListener('visibilitychange', () => { if (!document.hidden) reg.update().catch(() => {}); });
    }).catch(() => {});
    // új verzió vette át az irányítást: újraindítás felajánlása (nem automatikus, hogy fotózás közben ne zavarjon)
    if (hadCtrl) sw.addEventListener('controllerchange', () => {
      if ($('#updBar')) return;
      const b = document.createElement('button');
      b.id = 'updBar'; b.className = 'updbar'; b.textContent = '⟳ Új verzió érhető el – koppints az újraindításhoz';
      b.onclick = () => location.reload();
      document.body.appendChild(b);
    });
  }
  bind(); setNet(); Compass.start();
  history.replaceState(route, '');
  await render();
  sync();
}
window.App = { EOV, toPoints, parseCsv, processPhoto, makeZip, makeCsv, addExif, cameraHeading, derive, S, sync, go, ACT, addPhotos,
  importFile, Compass, photosAll, route: () => route }; // hibakereséshez és a helyi teszthez
init();
