/* Parkoviště – SPZ: offline vyhledání majitele vozidla podle registrační značky. */
'use strict';

// ===== Nastavení =====
const CONFIG = {
  // false = jen offline: data se do telefonu nahrají ze souboru (Excel), server se nekontaktuje.
  SERVER_SYNC: false,
  // Soubory na stejném serveru (NAS), dostupné jen z firemní sítě. Zkouší se v tomto pořadí.
  DATA_FILES: ['data/Registr_Vozidel_Akt.xlsx', 'data/vozidla.xlsx', 'data/vozidla.csv'],
  FETCH_TIMEOUT_MS: 8000,
  AUTO_CHECK_EVERY_MS: 60 * 60 * 1000, // při otevření aplikace zkusí aktualizaci nejvýš 1× za hodinu
  STORE_KEY: 'spz.data.v2',
  // Data jsou na listu „Komplet“ v Registr_Vozidel_Akt.xlsx. Když list chybí, vezme se první, kde je sloupec RZ.
  SHEET: 'Komplet',
  // Sloupce evidence (názvy ze záhlaví; velikost písmen a diakritika nevadí; u seznamu platí první nalezený).
  COLUMNS: {
    plate: ['RZ'],
    owner: ['Jméno opravené', 'Jméno'],
    validFrom: ['DatOD'],      // platí od (prázdné = odjakživa)
    validTo: ['DatDO'],        // platí do včetně (prázdné = bez omezení)
    valid: ['Platná'],         // případný sloupec ano/ne
    staff: ['Os. č.', 'Os. číslo'], // osobní číslo – podle něj se doplní mobil
    show: ['Firma', 'Telefon', 'Mobil'], // detail v mobilu
    expiry: 'End Time', // sloupec I „Start Time,End Time,…“ – zobrazí se jako „Vjezd do“ (jinak DatDO)
  },
  // Volitelný seznam mobilů: CSV se sloupci „Os. č.“ a „Mobil“ (např. export z AD). Když chybí, nic se neděje.
  PHONES_FILE: 'data/telefony.csv',
  INVALID: 'hide', // řádky, které nejsou platné: 'dim' = zobrazit šedě s „NEPLATNÁ“, 'hide' = vůbec nezobrazit
};

// ===== Normalizace a porovnávání značek =====
// Na českých SPZ se nepoužívají písmena G, O, Q, W – OCR je ale často "vidí" místo číslic.
function canon(s) {
  return String(s || '')
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase().replace(/[^A-Z0-9]/g, '')
    .replace(/[OQ]/g, '0').replace(/I/g, '1').replace(/G/g, '6');
}
// Dvojice znaků, které si OCR plete – záměna stojí jen půl chyby.
const CONFUSABLE = new Set(['8B', '5S', '2Z', '0D', '1L', '1T', '7T', '4A', '0U', '6B', '1J', '3B', 'MN', 'VY', 'EF', 'KX']
  .flatMap(p => [p, p[1] + p[0]]));
function wdist(a, b) {
  const n = a.length, m = b.length;
  let prev = new Array(m + 1), cur = new Array(m + 1);
  for (let j = 0; j <= m; j++) prev[j] = j;
  for (let i = 1; i <= n; i++) {
    cur[0] = i;
    for (let j = 1; j <= m; j++) {
      const ca = a[i - 1], cb = b[j - 1];
      const sub = ca === cb ? 0 : (CONFUSABLE.has(ca + cb) ? 0.5 : 1);
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + sub);
    }
    [prev, cur] = [cur, prev];
  }
  return prev[m];
}
// Nejlepší shoda značky p uvnitř rozpoznaného textu t (OCR přidá "CZ", šum okolo apod.)
function bestWithin(p, t) {
  if (!t) return Infinity;
  if (t.includes(p)) return 0;
  let best = wdist(p, t) - Math.max(0, t.length - p.length);
  for (let len = p.length - 1; len <= p.length + 1; len++) {
    if (len < 3 || len > t.length) continue;
    for (let i = 0; i + len <= t.length; i++) best = Math.min(best, wdist(p, t.slice(i, i + len)));
  }
  return Math.max(0, best);
}

// ===== CSV =====
function decodeBytes(buf) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf).replace(/^﻿/, ''); }
  catch (e) { return new TextDecoder('windows-1250').decode(buf); } // Excel "CSV (oddělený středníkem)"
}
function parseCSV(text) {
  text = String(text).replace(/^﻿/, '');
  const firstLine = text.split(/\r?\n/).find(l => l.trim()) || '';
  const counts = { ';': 0, ',': 0, '\t': 0 };
  for (const ch of firstLine) if (ch in counts) counts[ch]++;
  const d = Object.keys(counts).sort((a, b) => counts[b] - counts[a])[0];
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
      else f += c;
    } else if (c === '"') q = true;
    else if (c === d) { row.push(f); f = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(f); f = ''; if (row.some(x => x.trim())) rows.push(row); row = [];
    } else f += c;
  }
  row.push(f); if (row.some(x => x.trim())) rows.push(row);
  return rows.map(r => r.map(x => x.trim()));
}
const RE_PLATE_H = /(spz|^rz$|^rz\b|rzv|registra|zna[cč]k|plate|e[cč]v|^auto$|vozidl)/i;
const RE_NAME_H = /(jm[eé]no|p[rř][ií]jmen|majitel|owner|name|zam[eě]stnan|osoba|u[zž]ivatel|[rř]idi[cč])/i;
const looksLikePlate = s => { const c = canon(s); return /\d/.test(String(s)) && c.length >= 4 && c.length <= 10 && /\d/.test(c) && /[A-Z]/.test(c); };
const hkey = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
// Hodnota ve sloupci Platná: prázdná = platná; ne / 0 / false / neplatná / zrušeno = neplatná.
const isValidValue = v => !/^(ne|n|no|0|false|nepravda|neplatn|zrus|zrušen)/i.test(String(v || '').trim());
// Datum z buňky → číslo dne (Excel serial). Umí Excel číslo, 2030-12-31 i 31.12.2030.
function dayNum(v) {
  v = String(v || '').trim(); if (!v) return null;
  if (/^\d+(\.\d+)?$/.test(v)) return Math.floor(+v);
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(v), y, mo, d;
  if (m) [y, mo, d] = [+m[1], +m[2], +m[3]];
  else if ((m = /^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/.exec(v))) [d, mo, y] = [+m[1], +m[2], +m[3]];
  else return NaN;
  return Math.round((Date.UTC(y, mo - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
}
const todayNum = () => { const t = new Date(); return Math.round((Date.UTC(t.getFullYear(), t.getMonth(), t.getDate()) - Date.UTC(1899, 11, 30)) / 86400000); };
const staffKey = v => String(v || '').replace(/\D/g, '').replace(/^0+/, '');
// Excel ukládá datum jako číslo dne od 30. 12. 1899.
const excelDate = v => {
  const n = Number(v);
  if (!/^\d+(\.\d+)?$/.test(String(v)) || n < 20000 || n > 80000) return v;
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n * 86400000));
  return `${d.getUTCDate()}. ${d.getUTCMonth() + 1}. ${d.getUTCFullYear()}`;
};

// Ze seznamu tabulek (listů) vybere tu, kde je záhlaví se značkou, a vrátí řádky od záhlaví dál.
function pickTable(tables) {
  const wants = [].concat(CONFIG.COLUMNS.plate).map(hkey);
  for (const pass of [0, 1]) {
    for (const t of tables) {
      for (let i = 0; i < Math.min(t.length, 30); i++) {
        const row = t[i] || [];
        const hit = pass === 0 ? row.some(h => wants.includes(hkey(h))) : row.some(h => RE_PLATE_H.test(String(h).trim()));
        if (hit) return t.slice(i);
      }
    }
  }
  return tables.find(t => t.some(r => r && r.some(x => String(x).trim()))) || [];
}

function buildRecords(rows, phones) {
  rows = (rows || []).map(r => (r || []).map(x => String(x ?? '').trim()));
  while (rows.length && !rows[0].some(Boolean)) rows.shift();
  if (!rows.length) return [];
  const C = CONFIG.COLUMNS;
  const head = rows[0];
  const plateNames = [].concat(C.plate).map(hkey);
  const hasHeader = head.some(h => plateNames.includes(hkey(h)))
    || (head.some(h => RE_PLATE_H.test(h) || RE_NAME_H.test(h)) && !head.some(looksLikePlate));
  const headers = hasHeader ? head : head.map((_, i) => i === 0 ? 'SPZ' : i === 1 ? 'Jméno' : 'Sloupec ' + (i + 1));
  const body = hasHeader ? rows.slice(1) : rows;
  const find = names => { for (const n of [].concat(names || [])) { const i = headers.findIndex(h => hkey(h) === hkey(n)); if (i >= 0) return i; } return -1; };

  let plateCols = find(C.plate) >= 0 ? [find(C.plate)] : headers.map((h, i) => RE_PLATE_H.test(h) ? i : -1).filter(i => i >= 0);
  if (!plateCols.length) plateCols = [0];
  let nameCols = find(C.owner) >= 0 ? [find(C.owner)]
    : headers.map((h, i) => RE_NAME_H.test(h) && !plateCols.includes(i) ? i : -1).filter(i => i >= 0);
  if (!nameCols.length) nameCols = [headers.findIndex((_, i) => !plateCols.includes(i))].filter(i => i >= 0);
  const validCol = find(C.valid), fromCol = find(C.validFrom), toCol = find(C.validTo), staffCol = find(C.staff);
  const shown = [].concat(C.show || []).map(n => find(n)).filter(i => i >= 0);
  const detailCols = shown.length ? shown
    : headers.map((_, i) => i).filter(i => !plateCols.includes(i) && !nameCols.includes(i) && ![validCol, fromCol, toCol].includes(i));
  const today = todayNum();
  // Sloupec, jehož záhlaví je seznam oddělený čárkou (export ze závory) – pozice „End Time“ v něm.
  const expKey = hkey(C.expiry || '');
  const expCol = expKey ? headers.findIndex(h => h.split(',').map(hkey).includes(expKey)) : -1;
  const expPos = expCol >= 0 ? headers[expCol].split(',').map(hkey).indexOf(expKey) : -1;
  const fmtDay = n => { const d = new Date(Date.UTC(1899, 11, 30) + n * 86400000); return `${d.getUTCDate()}. ${d.getUTCMonth() + 1}. ${d.getUTCFullYear()}`; };

  const recs = [];
  for (const r of body) {
    const plates = plateCols.flatMap(i => String(r[i] || '').split(/[,/|;\n]+/)).map(s => s.trim()).filter(s => canon(s).length >= 2);
    if (!plates.length) continue;
    let valid = validCol < 0 ? true : isValidValue(r[validCol]);
    const from = fromCol < 0 ? null : dayNum(r[fromCol]), to = toCol < 0 ? null : dayNum(r[toCol]);
    if (from != null && !isNaN(from) && from > today) valid = false;
    if (to != null && !isNaN(to) && to < today) valid = false;
    if (!valid && CONFIG.INVALID === 'hide') continue;
    const owner = nameCols.map(i => r[i] || '').filter(Boolean).join(' ');
    const fields = detailCols.map(i => [headers[i], /datum|^dat/i.test(headers[i]) ? excelDate(r[i] || '') : (r[i] || '')]).filter(([, v]) => v);
    let exp = expCol >= 0 ? dayNum(String(r[expCol] || '').split(',')[expPos]) : null;
    if ((exp == null || isNaN(exp)) && toCol >= 0) exp = dayNum(r[toCol]);
    if (exp != null && !isNaN(exp)) fields.push(['Vjezd do', fmtDay(exp) + (exp - today <= 30 ? ' ⚠' : '')]);
    const mob = phones && staffCol >= 0 ? phones[staffKey(r[staffCol])] : null;
    if (mob && !fields.some(([h]) => /tel|mobil/i.test(h))) fields.push(['Mobil', mob]);
    for (const p of plates) recs.push({ plate: p, key: canon(p), owner: owner || '(bez jména)', fields, valid });
  }
  return recs;
}
// CSV s mobily → { osobní číslo: mobil }
function phonesFromBuffer(buf) {
  const rows = parseCSV(decodeBytes(buf)); if (!rows.length) return {};
  const h = rows[0].map(hkey);
  const ki = h.findIndex(x => /^os\.? ?c|osobni|employee|personal/.test(x)), mi = h.findIndex(x => /mobil|mobile|telefon|phone/.test(x));
  if (ki < 0 || mi < 0) return {};
  const out = {};
  for (const r of rows.slice(1)) { const k = staffKey(r[ki]), m = String(r[mi] || '').trim(); if (k && m) out[k] = m; }
  return out;
}
// Soubor (xlsx nebo csv) → řádky tabulky
async function rowsFromBuffer(buf) {
  if (XLSX_MIN.isXlsx(buf)) {
    const sheets = await XLSX_MIN.read(buf);
    const named = sheets.find(s => CONFIG.SHEET && hkey(s.name) === hkey(CONFIG.SHEET));
    if (named) { const t = pickTable([named.rows]); if (t.length) return t; }
    const visible = sheets.filter(s => !s.hidden);
    return pickTable((visible.length ? visible : sheets).map(s => s.rows));
  }
  return pickTable([parseCSV(decodeBytes(buf))]);
}
const fold = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();

// Hledání podle textu z klávesnice
function searchManual(recs, query) {
  const k = canon(query), f = fold(query).trim();
  if (!k && !f) return [];
  const out = [];
  for (const r of recs) {
    let kind = null, score = 9;
    if (k && r.key === k) { kind = 'exact'; score = 0; }
    else if (k.length >= 2 && r.key.includes(k)) { kind = 'part'; score = 1 + (r.key.length - k.length) / 10; }
    else if (k.length >= 5) { const d = wdist(k, r.key); if (d <= 1) { kind = 'fuzzy'; score = 2 + d; } }
    if (!kind && f.length >= 3 && fold(r.owner).includes(f)) { kind = 'name'; score = 3; }
    if (kind) out.push({ r, kind, score: score + (r.valid ? 0 : 0.6) });
  }
  return out.sort((a, b) => a.score - b.score).slice(0, 30);
}
// Hledání v textu z kamery
function searchOCR(recs, ocrText) {
  const t = canon(ocrText);
  if (t.length < 4) return [];
  const out = [];
  for (const r of recs) {
    if (r.key.length < 4) continue;
    const d = bestWithin(r.key, t);
    const limit = r.key.length >= 7 ? 1.5 : 1;
    if (d <= limit) out.push({ r, kind: d === 0 ? 'exact' : 'fuzzy', score: d + (r.valid ? 0 : 0.01) });
  }
  return out.sort((a, b) => a.score - b.score).slice(0, 5);
}

if (typeof module !== 'undefined') module.exports = { CONFIG, dayNum, phonesFromBuffer, canon, wdist, bestWithin, parseCSV, buildRecords, pickTable, rowsFromBuffer, isValidValue, searchManual, searchOCR, decodeBytes };

// ===== UI =====
if (typeof document !== 'undefined') (function () {
  const $ = id => document.getElementById(id);
  let records = [];

  // --- data ---
  function loadStored() {
    try { return JSON.parse(localStorage.getItem(CONFIG.STORE_KEY) || 'null'); } catch (e) { return null; }
  }
  function applyData(stored) {
    records = stored ? buildRecords(stored.rows, stored.phones) : [];
    const n = new Set(records.filter(r => r.valid).map(r => r.key)).size;
    const bad = new Set(records.filter(r => !r.valid).map(r => r.key)).size;
    $('dataInfo').textContent = stored
      ? `Značek: ${n}${bad ? ` (+${bad} neplatných)` : ''} · data z ${new Date(stored.ts).toLocaleString('cs-CZ')} (${stored.source})`
      : (CONFIG.SERVER_SYNC ? 'Zatím žádná data – připoj se k firemní Wi-Fi a dej Aktualizovat.' : 'Zatím žádná data – nahraj Excel tlačítkem dole.');
    render();
  }
  async function saveData(buf, source, phones) {
    const rows = await rowsFromBuffer(buf);
    if (phones === undefined) phones = (loadStored() || {}).phones || null; // ruční načtení: ponechat mobily
    const recs = buildRecords(rows, phones);
    if (!recs.length) throw new Error('V souboru jsem nenašel žádné platné značky (chybí list „' + CONFIG.SHEET + '“ nebo sloupec „' + [].concat(CONFIG.COLUMNS.plate)[0] + '“?).');
    const stored = { rows, phones, source, ts: Date.now() };
    try { localStorage.setItem(CONFIG.STORE_KEY, JSON.stringify(stored)); }
    catch (e) { throw new Error('Nelze uložit data do telefonu: ' + e.message); }
    try { localStorage.removeItem('spz.data.v1'); } catch (e) {}
    applyData(stored);
    return recs.length;
  }
  async function fetchFirst() {
    let last = null;
    for (const url of CONFIG.DATA_FILES) {
      const ctl = new AbortController();
      const t = setTimeout(() => ctl.abort(), CONFIG.FETCH_TIMEOUT_MS);
      try {
        const res = await fetch(url + '?t=' + Date.now(), { cache: 'no-store', signal: ctl.signal, credentials: 'same-origin' });
        if (res.ok) return { buf: await res.arrayBuffer(), url };
        last = new Error('HTTP ' + res.status);
        if (res.status !== 404) break;
      } catch (e) { last = e; break; } // síť nedostupná – další soubor nezkoušet
      finally { clearTimeout(t); }
    }
    throw last || new Error('Soubor s daty nenalezen.');
  }
  async function refreshFromServer(manual) {
    localStorage.setItem('spz.lastCheck', String(Date.now()));
    if (manual) msg('Stahuji data…');
    try {
      const { buf, url } = await fetchFirst();
      let phones = null;
      if (CONFIG.PHONES_FILE) {
        try {
          const r = await fetch(CONFIG.PHONES_FILE + '?t=' + Date.now(), { cache: 'no-store', credentials: 'same-origin' });
          if (r.ok) phones = phonesFromBuffer(await r.arrayBuffer());
        } catch (e) { /* mobily jsou volitelné */ }
      }
      const n = await saveData(buf, 'firemní síť, ' + url.split('/').pop(), phones);
      msg(`Aktualizováno: ${n} záznamů.`);
    } catch (e) {
      if (manual) msg('Aktualizace se nepovedla (nejsi na firemní Wi-Fi?) – používám uložená data. ' + (e.name === 'AbortError' ? '' : e.message));
      else msg('');
    }
  }
  function msg(s) { $('msg').textContent = s; }

  // --- výsledky ---
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const LABEL = { exact: 'shoda', part: 'část značky', fuzzy: 'podobná – ověř', name: 'podle jména' };
  function card({ r, kind }) {
    const dl = r.fields.map(([h, v]) => {
      const tel = /tel|mobil|phone/i.test(h) || /^\+?[\d\s]{9,}$/.test(v);
      const val = tel ? `<a href="tel:${esc(v.replace(/\s/g, ''))}">${esc(v)}</a>`
        : /@/.test(v) ? `<a href="mailto:${esc(v)}">${esc(v)}</a>` : esc(v);
      return `<dt>${esc(h)}</dt><dd>${val}</dd>`;
    }).join('');
    const cls = !r.valid ? 'invalid' : kind === 'exact' ? 'exact' : kind === 'fuzzy' ? 'fuzzy' : '';
    return `<div class="card ${cls}">
      <span class="tag">${LABEL[kind]}</span><span class="plate">${esc(r.plate)}</span>${r.valid ? '' : '<span class="badge">NEPLATNÁ</span>'}
      <div class="owner">${esc(r.owner)}</div>${dl ? `<dl>${dl}</dl>` : ''}</div>`;
  }
  function show(list, emptyText) {
    $('results').innerHTML = list.length ? list.map(card).join('') : (emptyText ? `<div class="empty">${esc(emptyText)}</div>` : '');
  }
  function render() {
    const q = $('q').value;
    if (!q.trim()) return show([], '');
    show(searchManual(records, q), 'Značka v seznamu není.');
  }

  // --- kamera + OCR ---
  let stream = null, worker = null, scanning = false, lastKey = null, psmToggle = false;
  async function getWorker() {
    if (worker) return worker;
    $('ocrStatus').textContent = 'Načítám rozpoznávání textu…';
    worker = await Tesseract.createWorker('eng', 1, {
      workerPath: 'vendor/worker.min.js', corePath: 'vendor/core', langPath: 'vendor/lang',
      gzip: true, workerBlobURL: false,
    });
    await worker.setParameters({
      tessedit_char_whitelist: 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789',
      tessedit_pageseg_mode: '7',
    });
    return worker;
  }
  function grabGuide() {
    const v = $('video'), vp = v.parentElement, g = vp.querySelector('.guide');
    const vw = v.videoWidth, vh = v.videoHeight; if (!vw) return null;
    const W = vp.clientWidth, H = vp.clientHeight, s = Math.max(W / vw, H / vh);
    const ox = (vw * s - W) / 2, oy = (vh * s - H) / 2;
    const sx = (g.offsetLeft + ox) / s, sy = (g.offsetTop + oy) / s, sw = g.offsetWidth / s, sh = g.offsetHeight / s;
    const c = $('work'), scale = Math.min(1.5, 900 / sw);
    c.width = Math.round(sw * scale); c.height = Math.round(sh * scale);
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(v, sx, sy, sw, sh, 0, 0, c.width, c.height);
    // šedotón + roztažení kontrastu
    const img = ctx.getImageData(0, 0, c.width, c.height), d = img.data;
    let lo = 255, hi = 0;
    for (let i = 0; i < d.length; i += 4) { const y = (d[i] * 3 + d[i + 1] * 6 + d[i + 2]) / 10; d[i] = y; if (y < lo) lo = y; if (y > hi) hi = y; }
    const k = 255 / Math.max(1, hi - lo);
    for (let i = 0; i < d.length; i += 4) { const y = (d[i] - lo) * k; d[i] = d[i + 1] = d[i + 2] = y; }
    ctx.putImageData(img, 0, 0);
    return c;
  }
  async function scanLoop() {
    const w = await getWorker();
    $('ocrStatus').textContent = 'Hledám značku…';
    while (scanning) {
      const c = grabGuide();
      if (c) {
        psmToggle = !psmToggle;
        await w.setParameters({ tessedit_pageseg_mode: psmToggle ? '7' : '6' });
        const { data } = await w.recognize(c);
        if (!scanning) break;
        const txt = (data.text || '').replace(/\s+/g, ' ').trim();
        const hits = searchOCR(records, txt);
        const top = hits[0];
        if (top && (top.kind === 'exact' || top.r.key === lastKey)) {
          // přesná shoda hned, podobná až po potvrzení ve dvou snímcích po sobě
          $('q').value = top.r.plate; show(hits);
          document.querySelector('.guide').classList.add(top.r.valid ? 'hit' : 'hitbad');
          if (navigator.vibrate) navigator.vibrate(80);
          $('ocrStatus').textContent = 'Nalezeno: ' + top.r.plate + (top.r.valid ? '' : ' – NEPLATNÁ');
          stopCamera(true); return;
        }
        lastKey = top ? top.r.key : null;
        $('ocrStatus').textContent = txt ? `Čtu: ${txt}` + (top ? '' : ' – v seznamu není') : 'Hledám značku…';
      }
      await new Promise(r => setTimeout(r, 120));
    }
  }
  async function startCamera() {
    $('camera').hidden = false; document.querySelector('.guide').classList.remove('hit', 'hitbad');
    try {
      stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1080 } } });
      $('video').srcObject = stream; await $('video').play();
      scanning = true; lastKey = null;
      scanLoop().catch(e => { $('ocrStatus').textContent = 'Chyba OCR: ' + e.message; });
    } catch (e) {
      $('ocrStatus').textContent = 'Kameru nelze spustit: ' + e.message + ' (aplikace musí běžet přes HTTPS a mít povolenou kameru)';
    }
  }
  function stopCamera(keepPanel) {
    scanning = false;
    if (stream) stream.getTracks().forEach(t => t.stop()); stream = null;
    if (!keepPanel) $('camera').hidden = true;
    else setTimeout(() => { if (!scanning) $('camera').hidden = true; }, 900);
  }

  // --- události ---
  $('q').addEventListener('input', render);
  $('camBtn').addEventListener('click', () => (stream ? stopCamera() : startCamera()));
  $('camClose').addEventListener('click', () => stopCamera());
  $('refreshBtn').addEventListener('click', () => refreshFromServer(true));
  $('fileIn').addEventListener('change', async e => {
    const f = e.target.files[0]; if (!f) return;
    try { const n = await saveData(await f.arrayBuffer(), 'soubor ' + f.name); msg(`Načteno: ${n} záznamů.`); }
    catch (err) { msg(err.message); }
    e.target.value = '';
  });
  if (!CONFIG.SERVER_SYNC) $('refreshBtn').hidden = true;
  const maybeAuto = () => {
    if (!CONFIG.SERVER_SYNC) return;
    const last = +localStorage.getItem('spz.lastCheck') || 0;
    if (Date.now() - last > CONFIG.AUTO_CHECK_EVERY_MS) refreshFromServer(false);
  };
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) stopCamera(); else maybeAuto();
  });
  window.addEventListener('online', maybeAuto);

  applyData(loadStored());
  maybeAuto();
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
})();
